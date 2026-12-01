"""
bonds.py — Series sizing, debt service, and sources & uses for each
improvement area.

Par for each series is the smallest of:
  1. Assessment capacity  — lots x maximum assessment per lot (installment-based)
  2. Cost need (optional) — par required to fund the area's improvement costs
  3. Value-to-lien cap (optional) — area value / MIN_VTL
rounded down to ROUND_TO.  Assessments are then levied equal to par.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date

import math

import pandas as pd
from dateutil.relativedelta import relativedelta

from .assessment import LotAssessment, size_lot
from .config import ModelConfig, Phase
from .development import DevelopmentProjection


def days360(a: date, b: date) -> int:
    d1, d2 = min(a.day, 30), b.day
    if d1 == 30 and d2 == 31:
        d2 = 30
    return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)


@dataclass
class DSRow:
    date: date
    principal: float
    coupon: float
    interest: float
    capi: float                       # interest paid from Capitalized Interest Account
    balance: float

    @property
    def total(self) -> float:
        return self.principal + self.interest

    @property
    def net(self) -> float:
        return self.total - self.capi


@dataclass
class SourcesUses:
    par: float
    project_fund: float
    reserve_fund: float
    dp_reserve: float
    capi: float
    admin_fund: float
    uwd: float
    coi: float
    city_fee: float

    @property
    def total_sources(self) -> float:
        return self.par

    @property
    def total_uses(self) -> float:
        return (self.project_fund + self.reserve_fund + self.dp_reserve + self.capi
                + self.admin_fund + self.uwd + self.coi + self.city_fee)


@dataclass
class Series:
    phase: Phase
    series_label: str
    delivery: date
    capi_end: date
    first_prin_year: int
    final_year: int
    par: float = 0.0
    capacity_par: float = 0.0
    cost_par: float = 0.0
    vtl_par: float = 0.0
    binding: str = ""
    lot_assessments: dict[str, LotAssessment] = field(default_factory=dict)
    ds: list[DSRow] = field(default_factory=list)
    su: SourcesUses | None = None
    value_at_issuance: float = 0.0

    @property
    def n_years(self) -> int:
        return self.final_year - self.first_prin_year + 1

    @property
    def lots(self) -> int:
        return sum(self.phase.lots.values())

    @property
    def vtl(self) -> float:
        return self.value_at_issuance / self.par if self.par else 0.0

    def annual_ds(self) -> dict[int, float]:
        """Bond-year (ending Sept 1) debt service, net of capitalized interest."""
        out: dict[int, float] = {}
        for r in self.ds:
            out[r.date.year] = out.get(r.date.year, 0.0) + r.net
        return out

    def annual_ds_gross(self) -> dict[int, float]:
        out: dict[int, float] = {}
        for r in self.ds:
            out[r.date.year] = out.get(r.date.year, 0.0) + r.total
        return out


class BondModel:
    def __init__(self, cfg: ModelConfig, dev: DevelopmentProjection):
        self.cfg = cfg
        self.dev = dev
        self.series: list[Series] = []

    # ── per-series build ─────────────────────────────────────────────────────
    def _admin_shares(self, ph: Phase) -> dict[str, float]:
        """Each lot's share of the per-series admin cost, by gross installment."""
        tot = sum(n * self.cfg.product(p).avg_selling_price for p, n in ph.lots.items())
        return {p: (self.cfg.product(p).avg_selling_price / tot if tot else 0.0)
                for p in ph.lots}

    def _schedule_dates(self, s: Series) -> list[date]:
        cfg = self.cfg
        months = sorted({cfg.prin_maturity, cfg.int_maturity})
        dates, d = [], date(s.delivery.year, 1, 1)
        end = date(s.final_year, cfg.prin_maturity, 1)
        while d <= end:
            if d.month in months and d > s.delivery:
                dates.append(d)
            d += relativedelta(months=1)
        return dates

    def _build_series(self, s: Series, scale: float) -> None:
        cfg = self.cfg
        s.lot_assessments = {
            prod: size_lot(cfg, cfg.product(prod), s.first_prin_year, s.n_years, scale,
                           self._admin_shares(s.phase)[prod])
            for prod, n in s.phase.lots.items() if n > 0}

        k = cfg.tax_collection / cfg.dsc_factor if cfg.dsc_factor else 0.0
        # Principal by bond year = sum of lot principal, rounded; final year plugs
        raw = {}
        for prod, la in s.lot_assessments.items():
            n = s.phase.lots[prod]
            for r in la.schedule:
                # bond principal = the net-revenue share of the billed assessment principal
                raw[r.bond_year] = raw.get(r.bond_year, 0.0) + r.principal * n * k
        prin, assigned = {}, 0.0
        years = sorted(raw)
        for y in years[:-1]:
            p = round(raw[y] / cfg.round_to) * cfg.round_to
            prin[y] = max(0.0, p)
            assigned += prin[y]
        prin[years[-1]] = s.par - assigned

        # Semiannual debt service; CAPI only through the pared last CAPI date
        last_capi = self._last_capi_date(s)
        s.ds, bal, prev = [], s.par, s.delivery
        for d in self._schedule_dates(s):
            frac = days360(prev, d) / 360
            interest = bal * cfg.bond_rate * frac
            p = prin.get(d.year, 0.0) if d.month == cfg.prin_maturity else 0.0
            capi = interest if d <= last_capi else 0.0
            bal -= p
            s.ds.append(DSRow(d, p, cfg.bond_rate, interest, capi, max(0.0, bal)))
            prev = d

    def _reserve(self, s: Series) -> float:
        cfg = self.cfg
        ann = [v for y, v in s.annual_ds_gross().items() if y >= s.first_prin_year]
        if not ann:
            return 0.0
        avg125 = 1.25 * sum(ann) / len(ann)
        mads = max(ann)
        ten = 0.10 * s.par
        m = cfg.reserve_method.lower()
        if m.startswith("max"):
            return mads
        if m.startswith("10"):
            return ten
        if m.startswith("lesser"):
            return min(avg125, mads, ten)
        return avg125

    def _sources_uses(self, s: Series) -> SourcesUses:
        cfg = self.cfg
        par = s.par
        capi = sum(r.capi for r in s.ds)
        su = SourcesUses(
            par=par, project_fund=0.0,
            reserve_fund=self._reserve(s),
            dp_reserve=par * cfg.dp_reserve_deposit,
            capi=capi,
            admin_fund=par * cfg.admin_fee,
            uwd=par * cfg.uwd_fee,
            coi=par * cfg.coi_fee,
            city_fee=par * cfg.city_fee)
        su.project_fund = par - (su.total_uses - su.project_fund)
        return su

    def _non_project_pct(self, s: Series, shares: dict[str, float]) -> float:
        """Uses other than the project fund, as a fraction of par, from the
        unrounded unit schedule (par = 1)."""
        cfg = self.cfg
        ph = s.phase
        cap = s.capacity_par
        if cap <= 0:
            return 1.0
        rs, e = cfg.sizing_rate, cfg.admin_escalator
        lots = {p: n for p, n in ph.lots.items() if n > 0}
        ds, b = [], 1.0
        for t in range(1, s.n_years + 1):
            y = s.first_prin_year + t - 1
            net = cfg.tax_collection / cfg.dsc_factor * sum(
                n * (cfg.product(p).avg_selling_price / 100 * cfg.effective_pid_rate
                     - (cfg.admin_fee_fixed_lot + cfg.admin_fee_fixed_series * shares[p]) * (1 + e) ** (t - 1))
                for p, n in lots.items())
            prin = b if t == s.n_years else net / cap - b * rs
            frac = days360(max(s.delivery, date(y - 1, cfg.prin_maturity, 1)), date(y, cfg.prin_maturity, 1)) / 360
            ds.append(prin + b * cfg.bond_rate * frac)
            b -= prin
        avg125, mads, ten = 1.25 * sum(ds) / len(ds), max(ds), 0.10
        m = cfg.reserve_method.lower()
        res = mads if m.startswith("max") else ten if m.startswith("10") else \
            min(avg125, mads, ten) if m.startswith("lesser") else avg125
        last_capi = self._last_capi_date(s)
        capi = cfg.bond_rate * days360(s.delivery, last_capi) / 360 if last_capi > s.delivery else 0.0
        return (res + capi + cfg.dp_reserve_deposit + cfg.admin_fee + cfg.city_fee
                + cfg.uwd_fee + cfg.coi_fee)

    def _last_capi_date(self, s: Series) -> date:
        """Last interest date paid from CAPI.  Starts from the CAPI_PERIOD input, then is pared
        back so CAPI stops where installment revenue starts: the first annual installment pays the
        whole first installment bond year (net revenue = debt service, 1.00x), so CAPI funds only
        interest dated before that bond year (on or before September 1 of the prior year)."""
        cfg = self.cfg
        y = s.capi_end.year
        cands = [date(yy, m, 1) for yy in (y, y - 1) for m in (cfg.prin_maturity, cfg.int_maturity)]
        input_last = max([s.delivery] + [d for d in cands if d <= s.capi_end])
        first_inst_start = max(s.delivery, date(s.first_prin_year - 1, cfg.prin_maturity, 1))
        return min(input_last, first_inst_start)

    def capi_months(self, s: Series) -> float:
        """Months of capitalized interest actually funded (after paring)."""
        return days360(s.delivery, self._last_capi_date(s)) / 30

    def _try_par(self, s: Series, par: float) -> SourcesUses:
        s.par = par
        scale = par / s.capacity_par if s.capacity_par else 0.0
        self._build_series(s, scale)
        return self._sources_uses(s)

    # ── run ─────────────────────────────────────────────────────────────────
    def series_groups(self) -> list[Phase]:
        """One bond financing per year: improvement areas whose bonds close in the same
        calendar year are combined into one series — dated the earliest of their bond dates,
        with their lots, costs and lot deliveries combined, and the CAPI override of the first
        area (earliest bond date, then table order)."""
        groups: dict[int, list[tuple[int, Phase]]] = {}
        for i, ph in enumerate(self.cfg.phases):
            if sum(ph.lots.values()) > 0:
                groups.setdefault(ph.bond_delivery.year, []).append((i, ph))
        out = []
        for yr in sorted(groups):
            members = [ph for _, ph in sorted(groups[yr], key=lambda t: (t[1].bond_delivery, t[0]))]
            if len(members) == 1:
                out.append(members[0])
                continue
            lots: dict[str, int] = {}
            for m in members:
                for p, n in m.lots.items():
                    lots[p] = lots.get(p, 0) + n
            in_table_order = [ph for _, ph in sorted(groups[yr], key=lambda t: t[0])]
            out.append(Phase(" & ".join(m.name for m in in_table_order),
                             min(m.lot_delivery for m in members), members[0].bond_delivery, lots,
                             sum(m.improvement_costs for m in members), members[0].capi_months,
                             [d for m in members for d in m.schedule()], [m.name for m in members]))
        return out

    def run(self) -> "BondModel":
        cfg = self.cfg
        for ph in self.series_groups():
            capi_m = cfg.capi_period if ph.capi_months is None else ph.capi_months
            capi_end = ph.bond_delivery + relativedelta(months=capi_m)
            first_prin = capi_end.year + (1 if capi_end.month >= cfg.prin_maturity else 0)
            if date(first_prin, cfg.prin_maturity, 1) <= capi_end:
                first_prin += 1
            s = Series(ph, f"Series {ph.bond_delivery.year}", ph.bond_delivery,
                       capi_end, first_prin, ph.bond_delivery.year + cfg.final_mat_yrs)

            # 1. Capacity
            cap, shares = 0.0, self._admin_shares(ph)
            for prod, n in ph.lots.items():
                if n > 0:
                    cap += n * size_lot(cfg, cfg.product(prod), first_prin, s.n_years,
                                        series_share=shares[prod]).capacity
            s.capacity_par = cap
            limit, binding = int(cap // cfg.round_to) * cfg.round_to, "Assessment Capacity"

            # 2. Value-to-lien cap
            s.value_at_issuance = self.dev.phase_value(ph, ph.bond_delivery)
            s.vtl_par = s.value_at_issuance / cfg.min_vtl if cfg.min_vtl else float("inf")
            if cfg.size_to_vtl.lower().startswith("y") and s.vtl_par < limit:
                limit, binding = int(s.vtl_par // cfg.round_to) * cfg.round_to, "Value-to-Lien"

            # 3. Cost need — every use except the project fund scales with par, so
            #    par = costs / (1 - non-project uses as % of par), rounded up.
            #    (Same closed form as the Excel model, so the two agree exactly.)
            if cfg.size_to_costs.lower().startswith("y") and ph.improvement_costs > 0:
                u = self._non_project_pct(s, shares)
                if u < 1:
                    need = math.ceil(round(ph.improvement_costs / (1 - u) / cfg.round_to, 9)) * cfg.round_to
                    s.cost_par = need
                    if need < limit:
                        limit, binding = need, "Improvement Costs"
                else:
                    s.cost_par = float("nan")

            s.binding = binding
            s.su = self._try_par(s, limit)
            self.series.append(s)
        return self

    # ── roll-ups ─────────────────────────────────────────────────────────────
    @property
    def total_par(self) -> float:
        return sum(s.par for s in self.series)

    @property
    def total_project_fund(self) -> float:
        return sum(s.su.project_fund for s in self.series)

    def annual_table(self) -> pd.DataFrame:
        """Bond-year table: installments billed (by component) vs debt service."""
        cfg = self.cfg
        years = sorted({r.date.year for s in self.series for r in s.ds})
        rows = []
        for y in years:
            row = {"Bond Year (9/1)": y}
            prin_inst = int_inst = ai = admin = lots = 0.0
            tot_ds = 0.0
            for s in self.series:
                for prod, la in s.lot_assessments.items():
                    n = s.phase.lots[prod]
                    for r in la.schedule:
                        if r.bond_year == y:
                            prin_inst += r.principal * n
                            int_inst += r.interest * n
                            ai += r.additional_interest * n
                            admin += r.admin * n
                            lots += n
                ds_y = sum(r.net for r in s.ds if r.date.year == y)
                row[f"{s.series_label} Net DS"] = ds_y
                tot_ds += ds_y
            pi = (prin_inst + int_inst) * cfg.tax_collection
            row.update({
                "Assessed Lots": lots,
                "Installment - Principal": prin_inst,
                "Installment - Interest": int_inst,
                "Additional Interest": ai,
                "Administrative Expenses": admin,
                "Total Annual Installments": prin_inst + int_inst + ai + admin,
                "Total Net Debt Service": tot_ds,
                "P&I Coverage": pi / tot_ds if tot_ds else None,
            })
            rows.append(row)
        return pd.DataFrame(rows)


# ── PID revenue schedule ─────────────────────────────────────────────────────
REVENUE_COLUMNS = [
    "Bond Year (9/1)", "Assessed Lots", "Value of Assessed Lots (at ASP)",
    "PID Revenue at Equivalent Tax Rate", "TIRZ Credit", "Net Paid by Property Owners",
    "Annual Installments Levied", "Less: Administrative Expenses", "Less: Additional Interest",
    "Available for Debt Service (P&I)", "Net Revenue for Debt Service (x Collection %)", "Net Debt Service",
    "Coverage", "Taxable Value on Roll", "Revenue at Equivalent Tax Rate on Roll Value",
]


def revenue_table(cfg: ModelConfig, dev: DevelopmentProjection, bm: "BondModel") -> pd.DataFrame:
    """Annual PID revenue by bond year (installments billed ~October 1, due January 31,
    paying the March 1 / September 1 debt service of that bond year).

    * PID Revenue at Equivalent Tax Rate — assessed lots × ASP ÷ 100 × the gross equivalent rate
      (the revenue the rate supports; sets the installment and sizes the bonds).
    * TIRZ Credit — assessed lots × ASP ÷ 100 × the TIRZ rate (city increment), so the
      Net Paid by Property Owners is the revenue less the credit.
    * Annual Installments Levied — what the assessment roll actually bills (lower than the
      revenue at the rate when a series is sized to its costs or to value-to-lien).
    * Available for Debt Service — installments less administrative expenses and the additional
      interest (which funds the Delinquency & Prepayment Reserve); × collection % vs net debt service.
    * Taxable Value on Roll — actual development (homes at ASP + delivered lots at lot value) on
      the roll billed for that bond year, and what the equivalent rate would raise on it.
    """
    at = bm.annual_table().set_index("Bond Year (9/1)")
    proj = dev.annual_table()
    roll = {int(r["Tax Roll Year"]): float(r["Total Taxable Basis"]) for _, r in proj.iterrows()}
    etr, tirz = cfg.effective_pid_rate, min(cfg.tirz_rate, cfg.effective_pid_rate)
    rows = []
    for y, a in at.iterrows():
        if not (a["Total Net Debt Service"] or a["Total Annual Installments"]):
            continue
        value = sum(cfg.product(p).avg_selling_price * s.phase.lots[p]
                    for s in bm.series if s.first_prin_year <= y <= s.final_year
                    for p in s.lot_assessments)
        rev = value / 100 * etr
        credit = value / 100 * tirz
        levied = a["Total Annual Installments"]
        avail = a["Installment - Principal"] + a["Installment - Interest"]
        ds = a["Total Net Debt Service"]
        rv = roll.get(int(y) - 1, 0.0)
        rows.append([int(y), a["Assessed Lots"], value, rev, credit, rev - credit, levied,
                     a["Administrative Expenses"], a["Additional Interest"], avail,
                     avail * cfg.tax_collection, ds, (avail * cfg.tax_collection / ds) if ds else None,
                     rv, rv / 100 * etr])
    return pd.DataFrame(rows, columns=REVENUE_COLUMNS)
