"""
development.py — Home absorption and assessed-value projection.

Builds a monthly closing schedule for each product within each improvement
area (lots must be delivered before homes can close), then rolls it up to
calendar years and tax-roll years.  Feeds the 'Project and PID Rev Analysis'
and value-to-lien tests.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from datetime import date

import pandas as pd
from dateutil.relativedelta import relativedelta

from .config import ModelConfig


def month_start(d: date) -> date:
    return date(d.year, d.month, 1)


@dataclass
class DevelopmentProjection:
    cfg: ModelConfig

    def build(self) -> "DevelopmentProjection":
        cfg = self.cfg
        # closings[(phase, product)][month] = homes closed that month
        self.closings: dict[tuple[str, str], dict[date, int]] = defaultdict(dict)

        start = min(month_start(ph.lot_delivery) for ph in cfg.phases)
        horizon = start + relativedelta(years=cfg.projection_years)

        for prod in cfg.products:
            # Lots of this product released by delivery takedown: FIFO by open month,
            # then by Lot Delivery table order (same rule as the Excel model)
            queue = sorted(
                [(month_start(d.date + relativedelta(months=cfg.months_lot_to_close)), d.seq, k, ph.name,
                  d.lots.get(prod.name, 0))
                 for k, ph in enumerate(cfg.phases) for d in ph.schedule() if d.lots.get(prod.name, 0) > 0],
                key=lambda t: (t[0], t[1], t[2]))
            if not queue:
                continue
            remaining = [n for *_, n in queue]
            carry = 0.0                               # fractional pace carry-over
            m = queue[0][0]
            while m < horizon and sum(remaining) > 0:
                carry += prod.absorption_per_month * cfg.absorption_pace_factor
                can_close = int(carry + 1e-9)
                for j, (open_m, _, _, name, _) in enumerate(queue):    # oldest open takedown first
                    if can_close <= 0:
                        break
                    if open_m <= m and remaining[j] > 0:
                        n = min(can_close, remaining[j])
                        book = self.closings[(name, prod.name)]
                        book[m] = book.get(m, 0) + n
                        remaining[j] -= n
                        can_close -= n
                        carry -= n
                # pace does not bank: pace left unused because no lots were open is dropped
                if can_close > 0:
                    carry = 0.0
                m += relativedelta(months=1)
        return self

    # ── helpers ──────────────────────────────────────────────────────────────
    def asp(self, product: str, year: int) -> float:
        p = self.cfg.product(product)
        yrs = max(0, year - self.cfg.inflation_start + 1)
        return p.avg_selling_price * (1 + self.cfg.inflation_asp) ** yrs

    def homes_closed_by(self, phase: str, product: str, as_of: date) -> int:
        return sum(n for m, n in self.closings.get((phase, product), {}).items()
                   if m < as_of)

    def series_homes_closed_by(self, ph, product: str, as_of: date) -> int:
        """Homes closed before ``as_of`` across the area(s) in a series."""
        return sum(self.homes_closed_by(n, product, as_of) for n in ph.member_names)

    def phase_value(self, ph, as_of: date) -> float:
        """Estimated value of an improvement area / series at ``as_of`` (bond delivery):
        closed homes at ASP, delivered lots not yet built on at as-developed lot value,
        and lots not yet delivered at UNDELIVERED_LOT_VALUE_PCT of lot value.
        ``ph`` is a Phase (or an area name)."""
        if isinstance(ph, str):
            ph = next(p for p in self.cfg.phases if p.name == ph)
        val = 0.0
        for prod_name, lots in ph.lots.items():
            lot_value = self.cfg.product(prod_name).lot_value
            homes = self.series_homes_closed_by(ph, prod_name, as_of)
            delivered = max(ph.delivered_by(prod_name, as_of), homes)
            val += homes * self.asp(prod_name, as_of.year)
            val += (delivered - homes) * lot_value
            val += (lots - delivered) * lot_value * self.cfg.undelivered_lot_value_pct
        return val

    def delivered_by_year_end(self, product: str, year: int) -> int:
        return sum(d.lots.get(product, 0) for ph in self.cfg.phases for d in ph.schedule()
                   if d.date.year <= year)

    def annual_table(self) -> pd.DataFrame:
        """Calendar-year closings and tax-roll AV for the whole district."""
        cfg = self.cfg
        first = min(ph.lot_delivery.year for ph in cfg.phases)
        rows = []
        cum = defaultdict(int)
        for i in range(cfg.projection_years):
            yr = first + i
            row = {"Year No.": i + 1, "Year": yr}
            homes_yr_total, cum_total, basis = 0, 0, 0.0
            for prod in cfg.products:
                n = sum(v for (ph, pr), months in self.closings.items() if pr == prod.name
                        for m, v in months.items() if m.year == yr)
                cum[prod.name] += n
                row[f"{prod.name} Homes"] = n
                row[f"{prod.name} Cumulative"] = cum[prod.name]
                homes_yr_total += n
                cum_total += cum[prod.name]
                basis += cum[prod.name] * self.asp(prod.name, yr)
            # lots delivered by year-end but not yet built on, at lot value
            vacant = 0.0
            for prod in cfg.products:
                vacant += (self.delivered_by_year_end(prod.name, yr) - cum[prod.name]) * prod.lot_value
            row["Lots Delivered"] = sum(d_lots for ph in cfg.phases for d in ph.schedule()
                                        for d_lots in d.lots.values() if d.date.year == yr)
            row["Homes Per Year"] = homes_yr_total
            row["Cumulative Homes"] = cum_total
            row["Home Value"] = basis
            row["Vacant Lot Value"] = vacant
            row["Total Taxable Basis"] = basis + vacant
            row["Tax Roll Year"] = yr + cfg.av_lag_years
            rows.append(row)
        return pd.DataFrame(rows)
