"""
memo.py — Tierra-style PID analysis memo (HTML) for a Texas Public Improvement
District financing, populated from the model outputs.

Same look and structure as the Utah PID, Colorado metro district and Arizona CFD
memos (logo header, title block, addressee, right-floated absorption table,
assumption bullets, financing table, uses of funds, signature, footer), but states
Texas PID assumptions: special assessments levied under the PID Act (Local
Government Code Ch. 372), the annual installment set by an equivalent tax rate,
the 0.50% additional interest under § 372.018, improvement-area series, the
value-to-lien test and the overlapping-tax-rate cap.  The results table carries the
four columns of Tierra's Texas PID memos (effective tax rate, average gross annual
assessment, average assessment per lot, estimated net proceeds to the developer).

The file is HTML that Word opens and saves as .docx (letter size, 0.5" margins,
footer "Preliminary, subject to change.").
"""

from __future__ import annotations

import base64
import os
import re
from datetime import date

from .bonds import BondModel
from .config import ModelConfig
from .development import DevelopmentProjection


def _logo_data_uri() -> str:
    """Tierra wordmark as a base64 PNG data URI (self-contained).  '' if missing."""
    try:
        path = os.path.join(os.path.dirname(__file__), "assets", "tierra_logo.png")
        with open(path, "rb") as fh:
            return "data:image/png;base64," + base64.b64encode(fh.read()).decode("ascii")
    except Exception:
        return ""


# Right-floated table style that Word honors (from the Texas MUD / AZ / UT memos).
_FLOAT_TBL = ("float:right; margin-left:14px; margin-bottom:6px; "
              "mso-table-float:right; mso-table-anchor-vertical:paragraph; "
              "mso-table-anchor-horizontal:column; mso-table-left:right; mso-table-top:0in;")

_CSS = """
@page WordSection1 { size: 8.5in 11.0in; margin: 0.5in;
  mso-margin-top-alt: 0.5in; mso-margin-bottom-alt: 0.5in;
  mso-margin-left: 0.5in; mso-margin-right: 0.5in;
  mso-footer: f1; mso-footer-margin: 0.3in; mso-paper-source: 0; }
div.WordSection1 { page: WordSection1; }
@page { size: letter; margin: 0.5in; }
@media screen { body { margin: 0.5in; } }
.wd-footer { display: none; mso-element: footer; }
body { font-family: Calibri, Arial, sans-serif; font-size: 11pt; color: #000; line-height: 1.35; margin: 0; }
.page-header { width: 100%; border-collapse: collapse; border-bottom: 3px solid #0B1A33; margin-bottom: 12px; }
.page-header td { padding: 0 0 5px 0; vertical-align: middle; }
.brand { font-size: 16pt; font-weight: bold; color: #002060; }
.hdr-right { text-align: right; vertical-align: bottom !important; font-style: italic; font-size: 9pt; color: #000; }
h1 { font-size: 13pt; color: #002060; margin: 4px 0 2px 0; }
h2 { font-size: 12pt; color: #002060; margin: 14px 0 6px 0; }
p { margin: 0 0 7px 0; }
ul { margin: 6px 0 10px 0; padding-left: 0.55in; list-style-type: disc; }
ul.sub { margin: 3px 0 3px 0; padding-left: 0.45in; list-style-type: circle; }
li { margin-bottom: 4px; }
.re-line { font-weight: bold; margin: 0 0 10px 0; }
td.cap { text-align: right; font-size: 8pt; font-style: italic; color: #555;
  border-bottom: none; padding-top: 4px; white-space: nowrap; }
table.data { border-collapse: collapse; font-size: 9pt; white-space: nowrap; }
table.data th { background: #002060; color: #fff; padding: 4px 10px; white-space: normal; text-align: center; font-weight: bold; }
table.data td { padding: 3px 14px; border-bottom: 1px solid #d9d9d9; text-align: right; }
table.data td.c { text-align: center; }
table.data td.l { text-align: left; }
table.data tr.total td { background: #BDD7EE; font-weight: bold; color: #002060; border-top: 2px solid #002060; }
table.data tr.sub td { background: #EBF3FB; font-style: italic; }
.note { font-size: 8pt; font-style: italic; color: #555; }
.sig { margin-top: 18px; }
.disclaimer { font-size: 11pt; color: #000; margin-top: 18px; text-align: justify; }
"""


def _money(x):
    return f"(${abs(x):,.0f})" if x < 0 else f"${x:,.0f}"


def _md(d):
    """m/d/yyyy — non-padded month and day."""
    return f"{d.month}/{d.day}/{d.year}"


def _long(d):
    return f"{d.strftime('%B')} {d.day}, {d.year}"


def _join(items: list[str]) -> str:
    items = [i for i in items if i]
    if len(items) <= 1:
        return "".join(items)
    if len(items) == 2:
        return f"{items[0]} and {items[1]}"
    return ", ".join(items[:-1]) + f", and {items[-1]}"


def _reserve_text(method: str) -> str:
    m = method.lower()
    if m.startswith("max"):
        return "maximum annual debt service"
    if m.startswith("10"):
        return "10% of par"
    if m.startswith("lesser"):
        return "the least of maximum annual debt service, 125% of average annual debt service and 10% of par"
    return "125% of average annual debt service"


# ── File naming (house convention) ───────────────────────────────────────────
def deliverable_basename(cfg: ModelConfig, lots: int | None = None) -> str:
    """``<m.d.yyyy> - PID Analysis - <district> - <N> Lots - Tierra Financial Advisors``.

    The per-file descriptor (`` - Memo``) is appended by the caller.  The date is
    the Date of the Analysis input (the memo date)."""
    d = cfg.analysis_date or date.today()
    parts = [f"{d.month}.{d.day}.{d.year}", cfg.analysis_type or "PID Analysis",
             cfg.pid_name or "Texas Public Improvement District"]
    if lots:
        parts.append(f"{lots:,} Lots")
    parts.append("Tierra Financial Advisors")
    return re.sub(r'[\\/:*?"<>|]+', "", " - ".join(parts)).strip()


def deliverable_path(output_dir: str, base: str, suffix: str = "", ext: str = ".xlsx", limit: int = 250) -> str:
    """Full path, trimming trailing ' - <component>' pieces of the base so the whole
    path stays inside the Windows path limit; suffix and extension are always kept."""
    tail = f"{suffix}{ext}"

    def _full(b):
        return os.path.join(output_dir, f"{b}{tail}")

    if len(_full(base)) <= limit:
        return _full(base)
    parts = base.split(" - ")
    while len(parts) > 1 and len(_full(" - ".join(parts))) > limit:
        parts.pop()
    b = " - ".join(parts)
    if len(_full(b)) > limit:
        room = max(8, limit - len(output_dir) - 1 - len(tail))
        b = b[:room].rstrip(" -")
    return _full(b)


# ── Memo ─────────────────────────────────────────────────────────────────────
def build_memo_html(cfg: ModelConfig, dev: DevelopmentProjection, bm: BondModel,
                    output_path: str = "output/texas_pid_memo.html") -> str:
    """Render the PID analysis memo from the model objects and write it."""
    district = cfg.pid_name or "Texas Public Improvement District"
    developer = cfg.developer or "[Developer]"
    today = _long(cfg.analysis_date or date.today())
    addressee_html = "<br>".join(x for x in [developer, cfg.developer_address, cfg.developer_city_state_zip] if x)
    salutation = cfg.developer_contact or developer
    series = bm.series

    # ── Development / absorption summary ───────────────────────────────────
    at = dev.annual_table()
    closings = {int(r["Year"]): int(r["Homes Per Year"]) for _, r in at.iterrows() if r["Homes Per Year"]}
    deliveries: dict[int, int] = {}
    for ph in cfg.phases:
        for d in ph.schedule():
            deliveries[d.date.year] = deliveries.get(d.date.year, 0) + sum(d.lots.values())
    total_lots = cfg.total_lots
    total_homes = sum(closings.values())
    lot_w = [(cfg.product(p).avg_selling_price, n) for ph in cfg.phases for p, n in ph.lots.items()]
    wasp = sum(a * n for a, n in lot_w) / max(total_lots, 1)
    peak_av = float(at["Total Taxable Basis"].max()) if len(at) else 0.0
    years = sorted(set(closings) | set(deliveries))
    abs_rows = "".join(
        f"<tr style='background:{'#F2F2F2' if i % 2 else '#FFFFFF'}'>"
        f"<td style='text-align:center;padding:0 8px'>{y}</td>"
        f"<td style='text-align:right;padding:0 8px'>{deliveries.get(y, 0):,}</td>"
        f"<td style='text-align:right;padding:0 8px'>{closings.get(y, 0):,}</td></tr>"
        for i, y in enumerate(years))

    # ── Assumption bullets ─────────────────────────────────────────────────
    costs = sum(ph.improvement_costs for ph in cfg.phases)
    def _area_txt(ph):
        sched = sorted(ph.schedule(), key=lambda d: (d.date, d.seq))
        if len(sched) == 1:
            return f"{sum(ph.lots.values()):,} lots in {sched[0].date:%B %Y} ({ph.name})"
        parts = _join([f"{sum(d.lots.values()):,} in {d.date:%B %Y}" for d in sched])
        return f"{sum(ph.lots.values()):,} lots in {ph.name} ({parts})"
    phase_txt = _join([_area_txt(ph) for ph in sorted(cfg.phases, key=lambda p: p.lot_delivery)])
    used = [p for p in cfg.products if any(p.name in ph.lots for ph in cfg.phases)]
    asp_txt = _join([f"{_money(p.avg_selling_price)} ({p.name})" for p in used])
    pace_txt = _join([f"{p.absorption_per_month * cfg.absorption_pace_factor:g} per month ({p.name})"
                      for p in used])
    lot_txt = _join([f"{_money(p.lot_value)} ({p.name})" for p in used])
    ovl, etr, tirz, net_rate = cfg.overlapping_rate, cfg.effective_pid_rate, cfg.tirz_rate, cfg.net_pid_rate
    total_rate = ovl + net_rate
    within = total_rate <= cfg.max_total_tax_rate + 1e-6
    rate_src = ("set at the room remaining under the city&rsquo;s maximum total tax rate"
                if cfg.pid_rate_method.lower().startswith("overlap") else "provided for the analysis")

    def _li(text, subs=()):
        sub = "".join(f"<li>{x}</li>" for x in subs if x)
        return f"<li>{text}" + (f"<ul class='sub'>{sub}</ul>" if sub else "") + "</li>"

    b = []
    b.append(_li(f"Estimated total costs of public improvements of {_money(costs)}",
                 [f"{_money(ph.improvement_costs)} for {ph.name}" for ph in cfg.phases] if len(cfg.phases) > 1 else []))
    b.append(_li(f"{total_lots:,} lots delivered in {len(cfg.phases)} improvement area{'s' if len(cfg.phases) > 1 else ''}",
                 [_area_txt(ph) for ph in sorted(cfg.phases, key=lambda p: p.lot_delivery)]))
    combined = [s.phase for s in bm.series if len(s.phase.member_names) > 1]
    if combined:
        b.append(_li("Improvement areas whose bonds close in the same year are financed by one bond issuance",
                     [f"{' and '.join(ph.member_names)} ({ph.bond_delivery:%B %Y})" for ph in combined]))
    b.append(_li(f"The analysis assumes a {cfg.months_lot_to_close}-month build time from lot delivery to home completion"))
    agg = sum(p.absorption_per_month for p in used) * cfg.absorption_pace_factor
    b.append(_li(f"Aggregate projected {agg:g} homes per month absorption"
                 + (" as provided" if abs(cfg.absorption_pace_factor - 1) < 1e-9 else
                    f" ({cfg.absorption_pace_factor:.0%} of the Developer&rsquo;s pace as a stress case)"),
                 [f"{p.name} &ndash; {p.absorption_per_month * cfg.absorption_pace_factor:g} homes per month "
                  f"({_money(p.avg_selling_price)})" for p in used]))
    ratios = {round(p.lot_value / p.avg_selling_price, 4) for p in used if p.avg_selling_price}
    if len(ratios) == 1 and used:
        b.append(_li(f"Lot values are estimated at {next(iter(ratios)):.0%} of the average selling price"))
    else:
        b.append(_li(f"Lot values are estimated at {lot_txt}"))
    if tirz:
        b.append(_li(f"The analysis assumes an equivalent tax rate of <strong>${net_rate:.4f}</strong> per $100 of assessed "
                     f"valuation paid by homeowners ({rate_src}), plus a TIRZ rate of ${tirz:.4f} from the city&rsquo;s tax "
                     f"increment; the annual installments and bonds are sized on the combined <strong>${etr:.4f}</strong>"))
    else:
        b.append(_li(f"The analysis assumes an equivalent tax rate of <strong>${etr:.4f}</strong> per $100 of assessed "
                     f"valuation ({rate_src}); each lot&rsquo;s annual installment is its average selling price "
                     f"&divide; 100 &times; the rate"))
    b.append(_li(f"With overlapping taxes of ${ovl:.4f}, the homeowner&rsquo;s total tax rate is ${total_rate:.4f} per $100, "
                 + (f"within the ${cfg.max_total_tax_rate:.4f} maximum" if within else
                    f"<strong>above</strong> the ${cfg.max_total_tax_rate:.4f} maximum (the PID rate would need to come "
                    f"down to ${max(0.0, cfg.max_total_tax_rate - ovl):.4f})")))
    if cfg.tax_collection < 1 or abs(cfg.dsc_factor - 1) > 1e-9:
      b.append(_li(f"A {cfg.tax_collection:.0%} tax collection rate is assumed; the bonds are sized to net revenue "
                 f"(installment principal and interest &times; {cfg.tax_collection:.0%})"
                 + (f" at {cfg.dsc_factor:.2f}x debt service coverage" if abs(cfg.dsc_factor - 1) > 1e-9 else "")))
    b.append(_li("We have <u>not</u> assumed inflation or additional assessed valuation growth"
                 if not cfg.inflation_asp else
                 f"A {cfg.inflation_asp:.1%} annual home price appreciation rate is assumed beginning January {cfg.inflation_start}"))
    b.append(_li(f"Bonds are assumed to have a {cfg.final_mat_yrs}-year final maturity with principal on "
                 f"{date(2000, cfg.prin_maturity, 1):%B}&nbsp;1 and interest on {date(2000, cfg.int_maturity, 1):%B}&nbsp;1 and "
                 f"{date(2000, cfg.prin_maturity, 1):%B}&nbsp;1, callable at par after {cfg.first_par_call_yrs} years"))
    b.append(_li(f"An interest rate of {cfg.bond_rate:.2%} has been assumed, plus {cfg.additional_interest:.2%} additional "
                 f"interest under &sect;&nbsp;372.018 of the PID Act funding the Delinquency and Prepayment Reserve"
                 + (f"; assessments are sized at a further {cfg.rate_add:.2%} cushion" if cfg.rate_add else "")))
    capi_over = [ph for ph in cfg.phases if ph.capi_months is not None and ph.capi_months != cfg.capi_period]
    if cfg.capi_period or capi_over:
        b.append(_li(f"Capitalized interest (up to {cfg.capi_period} months"
                     + (f"; {_join([f'{ph.capi_months} months for {ph.name}' for ph in capi_over])}" if capi_over else "")
                     + ") is included only where needed to cover debt service before the first annual installment",
                     [f"The {s.series_label} Bonds assume {bm.capi_months(s):.0f} months of CAPI" for s in bm.series]))
    else:
        b.append(_li("No capitalized interest is assumed"))
    admin = [f"{_money(cfg.admin_fee_fixed_lot) if cfg.admin_fee_fixed_lot >= 100 else f'${cfg.admin_fee_fixed_lot:,.2f}'} per lot"
             if cfg.admin_fee_fixed_lot else "",
             f"{_money(cfg.admin_fee_fixed_series)} per series" if cfg.admin_fee_fixed_series else ""]
    if any(admin):
        b.append(_li(f"Annual collection and maintenance fees of {_join(admin)} (inflating at {cfg.admin_escalator:.0%} per year)"))
    limits = ["the assessments the lots can support",
              "the par required to fund that area&rsquo;s improvement costs"
              if cfg.size_to_costs.lower().startswith("y") else "",
              f"the par allowed by a {cfg.min_vtl:g}:1 value-to-lien" if cfg.size_to_vtl.lower().startswith("y") else ""]
    undeliv = ("" if abs(cfg.undelivered_lot_value_pct - 1) < 1e-9 else
               f", lots not yet delivered at {cfg.undelivered_lot_value_pct:.0%} of lot value")
    b.append(_li(f"Each bond issuance is sized to the lesser of {_join(limits)}; a minimum {cfg.min_vtl:g}:1 value-to-lien "
                 f"is measured at bond delivery (closed homes at sales price, remaining lots at lot value{undeliv})"))
    assumptions_html = "".join(b)

    # ── Current tax rates (Overlapping Taxes sheet) ────────────────────────
    tax_rows = "".join(
        f"<tr><td class='l'>{t.entity}</td><td class='c'>{t.entity_type}</td><td>${t.rate:.4f}</td></tr>"
        for t in cfg.overlapping_taxes)
    tirz_row = (f"<tr><td class='l' style='font-style:italic'>TIRZ Rate</td><td></td>"
                f"<td style='font-style:italic'>${tirz:.4f}</td></tr>" if tirz else "")
    tax_section = f"""
<h2>Current Tax Rates</h2>
<p>The current tax rates (per $100 of taxable value) of the taxing units overlapping the District are:</p>
<table class="data" style="width:4.6in">
  <tr><th style="text-align:left">Taxing Entity</th><th>Type</th><th>Tax Rate</th></tr>
  {tax_rows}
  <tr class="total"><td class="l">Total Overlapping Tax Rate</td><td></td><td>${ovl:.4f}</td></tr>
  {tirz_row}
</table>""" if cfg.overlapping_taxes else ""

    # ── Results table (Texas PID memo columns) ─────────────────────────────
    las = [(la, s.phase.lots[p]) for s in series for p, la in s.lot_assessments.items()]
    n_lots = sum(n for _, n in las) or 1
    avg_gross = sum(la.gross_installment * n for la, n in las) / n_lots
    avg_assess = sum(la.assessment * n for la, n in las) / n_lots
    net = bm.total_project_fund
    series_label = _join([s.series_label for s in series])
    home_avg = avg_gross - wasp / 100 * tirz
    ho_th = "<th>Homeowner Pays (net of TIRZ)</th>" if tirz else ""
    ho_td = f'<td class="c">${net_rate:.4f} &middot; {_money(home_avg)} per year</td>' if tirz else ""
    ncol = 5 if tirz else 4
    etr_th = "Effective Tax Rate (incl. TIRZ)" if tirz else "Effective Tax Rate"
    results_tbl = f"""
<table class="data" style="width:7.4in">
  <tr><th>{etr_th}</th><th>Avg. Gross Annual Assessment</th>{ho_th}
      <th>Avg. Est. Total Assessment Per Lot</th><th>Est. Net Proceeds to Developer</th></tr>
  <tr><td class="c">${etr:.4f}</td><td class="c">{_money(avg_gross)}</td>{ho_td}
      <td class="c">{_money(avg_assess)}</td><td class="c">{_money(net)}</td></tr>
  <tr class="sub"><td class="c" colspan="{ncol}">A {series_label} bond financing {'has' if len(series) == 1 else 'have'} been assumed.</td></tr>
</table>"""

    # ── Financing table ────────────────────────────────────────────────────
    rows, cum = [], 0.0
    for s in series:
        cum += s.su.project_fund
        vtl_cell = (f"{s.vtl:,.2f}x" if s.vtl >= cfg.min_vtl
                    else f"<span style='color:#C00000;font-weight:bold'>{s.vtl:,.2f}x</span>")
        rows.append(
            f"<tr><td class='l'>{cfg.bond_title}, {s.series_label} &mdash; {s.phase.name}</td>"
            f"<td class='c'>{_md(s.delivery)}</td><td>{s.lots:,}</td><td>{_money(s.par)}</td>"
            f"<td class='c'>{cfg.bond_rate:.2%}</td><td>{_money(s.su.project_fund)}</td><td>{_money(cum)}</td>"
            f"<td class='c'>{vtl_cell}</td></tr>")
    rows.append(
        f"<tr class='total'><td class='c'>Total Developer Reimbursement</td><td></td><td>{total_lots:,}</td>"
        f"<td>{_money(bm.total_par)}</td><td></td><td>{_money(net)}</td><td>{_money(net)}</td><td></td></tr>")
    bond_rows = "".join(rows)

    shortfall = costs - net
    binding = sorted({s.binding for s in series})
    gap_p = ""
    if costs:
        if shortfall > 1:
            short_areas = _join([s.phase.name for s in series if s.su.project_fund + 1 < s.phase.improvement_costs])
            gap_p = (f"<p style=\"margin-top:8px\">Estimated reimbursement covers {net / costs:.0%} of the {_money(costs)} of improvement costs, "
                     f"leaving a net developer investment of <strong>{_money(shortfall)}</strong>"
                     + (f"; the assessments in {short_areas} do not support the full cost of that area"
                        if short_areas else "") + ".</p>")
        else:
            gap_p = (f"<p style=\"margin-top:8px\">Estimated reimbursement funds the full {_money(costs)} of improvement costs "
                     f"({_join(binding).lower()} set{'s' if len(binding) == 1 else ''} the size of each series).</p>")

    # ── Uses of funds (by series) ──────────────────────────────────────────
    items = [("Estimated Reimbursement Amount", "project_fund"), ("Debt Service Reserve Fund", "reserve_fund"),
             ("Delinquency &amp; Prepayment Reserve", "dp_reserve"), ("Capitalized Interest", "capi"),
             ("Administrative Fund", "admin_fund"), ("City Development Fee", "city_fee"),
             ("Underwriter's Discount", "uwd"), ("Costs of Issuance", "coi")]
    items = [(lab, k) for lab, k in items if any(getattr(s.su, k) for s in series)]
    multi = len(series) > 1
    body = ""
    for lab, k in items:
        vals = [getattr(s.su, k) for s in series]
        cells = "".join(f"<td>{_money(v)}</td>" for v in vals) if multi else ""
        body += f"<tr><td class='l'>{lab}</td>{cells}<td>{_money(sum(vals))}</td></tr>"
    hdr_cells = "".join(f"<th>{s.series_label}<br>{s.phase.name}</th>" for s in series) if multi else ""
    tot_cells = "".join(f"<td>{_money(s.su.total_uses)}</td>" for s in series) if multi else ""
    width = 3.3 + (1.05 * len(series) if multi else 0) + 1.0
    uses_table = (
        f'<table class="data" style="width:{min(width, 7.4):.1f}in">\n'
        f'  <tr><th style="text-align:left">Uses of Funds</th>{hdr_cells}<th>Total</th></tr>\n'
        f'  {body}\n'
        f'  <tr class="total"><td class="l">Total Uses (Par Amount)</td>{tot_cells}'
        f'<td>{_money(bm.total_par)}</td></tr>\n</table>')

    # ── Assessments by lot type ────────────────────────────────────────────
    arows = ""
    for s in series:
        for p, la in s.lot_assessments.items():
            credit = cfg.tirz_credit(la.product.avg_selling_price)
            tz = (f"<td>{_money(credit)}</td><td>{_money(max(0.0, la.schedule[0].installment - credit))}</td>"
                  if tirz else "")
            arows += (f"<tr><td class='l'>{s.series_label}</td><td class='l'>{p}</td>"
                      f"<td>{s.phase.lots[p]:,}</td><td>{_money(la.product.avg_selling_price)}</td>"
                      f"<td>{_money(la.assessment)}</td><td>{_money(la.schedule[0].installment)}</td>"
                      f"<td class='c'>${la.equivalent_rate:.4f}</td>{tz}</tr>")
    tz_hdr = "<th>TIRZ Credit</th><th>Net Installment</th>" if tirz else ""
    assess_tbl = f"""
<table class="data">
  <tr><th>Series</th><th>Lot Type</th><th>Lots</th><th>Avg. Selling Price</th>
      <th>Assessment / Lot</th><th>Annual Installment</th><th>Equivalent Rate</th>{tz_hdr}</tr>
  {arows}
</table>"""
    scaled = [s.series_label for s in series if s.capacity_par and s.par < s.capacity_par - cfg.round_to]
    if scaled:
        arows_note = (f"<p class=\"note\" style=\"margin-top:4px\">{_join(scaled)} "
                      f"{'is' if len(scaled) == 1 else 'are'} sized below the lots&rsquo; full assessment capacity "
                      f"(to improvement costs or value-to-lien), so assessments are levied below the maximum and the "
                      f"equivalent rate on those lots is under ${etr:.4f}.</p>")
    else:
        arows_note = ""
    avg_price = wasp
    avg_inst = sum(max(0.0, la.schedule[0].installment - cfg.tirz_credit(la.product.avg_selling_price)) * n
                   for la, n in las) / n_lots
    taxes = avg_price / 100 * ovl
    burden = (f"<p style=\"margin-top:10px\">On an average home of {_money(avg_price)}, the first-year annual "
              f"installment{' after the TIRZ credit' if tirz else ''} is {_money(avg_inst)} on an average assessment "
              f"of {_money(avg_assess)}. With "
              f"{_money(taxes)} of overlapping property taxes, the homeowner&rsquo;s total annual tax and assessment "
              f"bill is <strong>{_money(taxes + avg_inst)}</strong> &mdash; {(taxes + avg_inst) / avg_price:.2%} of "
              f"the home&rsquo;s price. The assessment amortizes over the {cfg.final_mat_yrs}-year term and can be "
              f"prepaid at any time.</p>") if avg_price else ""

    # ── Header / assembly ──────────────────────────────────────────────────
    logo_uri = _logo_data_uri()
    brand_cell = (f'<img src="{logo_uri}" alt="Tierra Financial Advisors" width="100" height="75" '
                  f'style="width:100px;height:75px;vertical-align:bottom">' if logo_uri
                  else '<span class="brand">Tierra Financial Advisors</span>')
    title = cfg.analysis_type or "PID Analysis"
    header_html = (f'<table class="page-header"><tr><td>{brand_cell}</td>'
                   f'<td class="hdr-right">{title} &ndash; {district}</td></tr></table>')
    info = (f" as of {_md(cfg.dev_info_date)}" if cfg.dev_info_date else "")
    city = cfg.city or "the City"
    if re.match(r"(?i)^(city|town|village) of ", city):
        city = "the " + city
    city_uc = (city if city.lower().startswith("the ") else "the " + city).upper()
    dev_uc = developer.upper()

    html = f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<title>{title} — {district}</title><style>{_CSS}</style></head><body>

<div class="wd-footer" id="f1">
  <p style="font-style:italic;font-size:8pt;color:#555;margin:0;text-align:left">Preliminary, subject to change.</p>
</div>

<div class="WordSection1">

{header_html}

<p style="margin:0 0 10px 0">{today}</p>
<p style="margin:0 0 10px 0">{addressee_html}</p>
<p class="re-line">RE:&nbsp;&nbsp;{district} &ndash; {title}</p>
<p>{salutation},</p>

<table class="data" style="width:2.1in; {_FLOAT_TBL}">
  <tr><th>Year</th><th>Lots</th><th>Homes</th></tr>
  {abs_rows}
  <tr class="total"><td class="c">Total</td><td>{total_lots:,}</td><td>{total_homes:,}</td></tr>
  <tr><td colspan="3" style="text-align:center;font-size:8pt;font-style:italic;color:#000;border:none;
      padding-top:4px;line-height:1.4">WASP &asymp; {_money(wasp)}<br>Total Est. Residential AV &asymp; {_money(peak_av)}</td></tr>
</table>

<p>We have prepared the attached {title} for {district} (the &ldquo;District&rdquo;) as requested by {developer}
(the &ldquo;Developer&rdquo;). The analysis is based on information provided by {developer}{info}, and sizes
special assessment revenue bonds issued by {city} under Chapter&nbsp;372 of the Texas Local Government Code
(the &ldquo;PID Act&rdquo;). The following is a summary of the assumptions used in the analysis:</p>

<ul>{assumptions_html}</ul>
<div style="clear:both;"></div>

{tax_section}

<p style="margin-top:12px">Based upon these assumptions, the potential reimbursement capacity is summarized in the table below.</p>

{results_tbl}

<h2>Bond Program</h2>
<p>The estimated reimbursement amount is the net proceeds remaining after the debt service reserve fund,
the Delinquency and Prepayment Reserve, capitalized interest, the administrative fund, underwriter&rsquo;s
discount and costs of issuance.</p>
<table class="data">
  <tr><th>Financing</th><th>Delivery Date</th><th>Lots</th><th>Par Amount</th><th>Rate</th>
      <th>Est. Reimbursement</th><th>Cumulative Reimb.</th><th>Value to Lien</th></tr>
  {bond_rows}
</table>
{gap_p}

<p style="margin-top:10px">Bond proceeds are applied as follows:</p>
{uses_table}

<h2>Assessments by Lot Type</h2>
{assess_tbl}
{arows_note}
{burden}

<p style="margin-top:12px">Many factors could influence the potential net proceeds back to the Developer, including
city development fees, final bond pricing, appraised values, the city&rsquo;s PID policy and variations to the
assumptions above.</p>
<p>Please call us with any questions or comments regarding the analysis.</p>
<p class="sig">Sincerely,</p>
<table style="width:100%;border-collapse:collapse;margin-top:4px">
  <tr>
    <td style="width:50%;vertical-align:top;padding:0;line-height:1.4">
      <strong>Evan Kist, CFA</strong><br>O: 817-390-8372<br>
      E: <a href="mailto:edkist@tierrafa.com">edkist@tierrafa.com</a></td>
    <td style="width:50%;vertical-align:top;padding:0;line-height:1.4">
      <strong>Amanda Salome</strong><br>O: 512-230-7196<br>
      E: <a href="mailto:arsalome@tierrafa.com">arsalome@tierrafa.com</a></td>
  </tr>
</table>

<p class="disclaimer">DISCLAIMER: TIERRA FINANCIAL ADVISORS HAS NOT BEEN ENGAGED BY AND DOES NOT SERVE AS MUNICIPAL
ADVISOR TO {city_uc}. THIS PID ANALYSIS IS FOR THE EXCLUSIVE REVIEW OF {dev_uc}, WHICH IS NOT A MUNICIPAL ENTITY. THIS
ANALYSIS IS NOT TO BE SHARED WITH ANY MUNICIPAL ENTITIES, INCLUDING {city_uc}, OR OTHER MUNICIPAL ADVISORS, INCLUDING THE
MUNICIPAL ADVISOR TO {city_uc}. TIERRA HAS PROVIDED THIS ANALYSIS BASED ON THE OVERALL ASSUMPTIONS PROVIDED AND HAS NOT
BEEN PRIVY TO NEGOTIATIONS ON PID ASSESSMENT RATE, VALUE: LIEN RATIOS IN THE CURRENT PID MARKET OR OTHER FACTORS THAT CAN
ONLY BE KNOWN TO {city_uc} AND ITS MUNICIPAL ADVISOR.</p>

</div>
</body></html>"""

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as fh:
        fh.write(html)
    return output_path
