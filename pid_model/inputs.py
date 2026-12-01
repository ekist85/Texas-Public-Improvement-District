"""
inputs.py — Build and read the Texas PID inputs workbook.

Same house layout as the Utah PID, Colorado metro district and Arizona CFD
inputs templates:

  Inputs                — col B Title, col C Value (yellow = edit), col D Range Name, col E Notes;
                          navy title, italic instruction line, mid-blue section bands
  Development Inputs    — PRODUCT SETUP grid (one column per lot type, up to 8),
                          IMPROVEMENT AREAS / BOND SERIES table (one row per series, up to 10) and
                          LOT DELIVERY table (one row per delivery / takedown, up to 30)
  Overlapping Taxes     — taxing entities and rates; total-rate cap test
  Texas PID Reference   — installment calendar, PID Act provisions, typical city policy items
  Deal Comparables      — recent Texas PID financings (reference only — not read by the model)

    build_inputs_template(path, cfg)   -> writes a styled workbook populated from cfg
    load_inputs(path)                  -> ModelConfig
"""

from __future__ import annotations

import warnings
from datetime import date, datetime
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from .config import LotDelivery, ModelConfig, OverlappingTax, Phase, Product, sample_config

# ── House style (Utah / Colorado / Arizona inputs templates) ─────────────────
NAVY, MID_BLUE, LIGHT = "1F4E79", "2E6FA3", "D6E4F0"
YELLOW, GRAY_TXT = "FFF2CC", "595959"
_THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

F_TITLE = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
F_SUB = Font(name="Calibri", size=9, italic=True, color=GRAY_TXT)
F_HDR = Font(name="Calibri", size=9, bold=True, color=NAVY)
F_SECTION = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
F_LABEL = Font(name="Calibri", size=10)
F_INPUT = Font(name="Calibri", size=10, bold=True)
F_CALC = Font(name="Calibri", size=10, color="000000")
F_NOTE = Font(name="Calibri", size=9, italic=True, color=GRAY_TXT)

FILL = lambda c: PatternFill("solid", fgColor=c)  # noqa: E731

FMT_DOLLAR = "#,##0"
FMT_DOLLAR2 = "#,##0.00"
FMT_RATE = '"$"0.0000'
FMT_PCT = "0.000%"
FMT_DATE = "m/d/yyyy"
FMT_NUM = "#,##0"
FMT_X = '0.00"x"'

MAX_PRODUCTS = 8
MAX_PHASES = 10
MAX_TAXES = 12

DEV_SHEET = "Development Inputs"
_DEV_SHEET_OLD = "Developer Information"          # earlier versions of the template

# ── Inputs sheet definition ──────────────────────────────────────────────────
# (label, range_name, attribute, format, note)   — None range = section header
INPUT_ROWS: list[tuple] = [
    ("Basic Inputs", None, None, None, None),
    ("Public Improvement District Name", "TITLE1", "pid_name", None, "appears on every output and the memo"),
    ("City (Issuer)", "CITY", "city", None, "issuer of the special assessment revenue bonds"),
    ("County", "TITLE3", "county", None, None),
    ("Developer", "DEVELOPER_NAME", "developer", None, "memo addressee"),
    ("Developer Address", "DEVELOPER_ADDRESS", "developer_address", None, "memo addressee — street"),
    ("Developer City/State/Zip", "DEVELOPER_CITY_STATE_ZIP", "developer_city_state_zip", None,
     "memo addressee — city/state/zip"),
    ("Developer Contact (salutation)", "DEVELOPER_CONTACT", "developer_contact", None,
     "memo greeting, e.g. first name; blank ⇒ developer name"),
    ("Developer Information Date", "DEV_INFO_DATE", "dev_info_date", FMT_DATE,
     "date the developer provided the assumptions (memo)"),
    ("Analysis", "TITLE2", "analysis_type", None, None),
    ("Bond Title", "BOND_TITLE", "bond_title", None, None),
    ("Date of the Analysis", "DATE_OF_ANALYSIS", "analysis_date", FMT_DATE, "memo date"),

    ("Equivalent Tax Rate", None, None, None, None),
    ("PID Rate Method", "PID_RATE_METHOD", "pid_rate_method", None,
     "Input = TAX_RATE_PID; Overlapping Cap = cap less overlapping taxes"),
    ("Tax Rate for PID (per $100 of value)", "TAX_RATE_PID", "tax_rate_pid", FMT_RATE,
     "annual installment = ASP / 100 × this rate"),
    ("Maximum Total Tax Rate (per $100 of value)", "MAX_TOTAL_TAX_RATE", "max_total_tax_rate", FMT_RATE,
     "city PID policy cap: overlapping taxes + net PID rate"),
    ("TIRZ Rate (per $100 of value)", "TIRZ_RATE", "tirz_rate", FMT_RATE,
     "city TIRZ increment credited against each installment; 0 = none"),

    ("Fees", None, None, None, None),
    ("Costs of Issuance", "COI_FEE", "coi_fee", FMT_PCT, "% of par; legal, MA, trustee, AG, appraisal, SAP"),
    ("Underwriter's Discount", "UWD_FEE", "uwd_fee", FMT_PCT, "% of par; Texas PID deals 2.5%–3.0%"),
    ("Administrative Fund (initial deposit)", "ADMIN_FEE", "admin_fee", FMT_PCT, "% of par"),
    ("City Development / PID Fee", "CITY_FEE", "city_fee", FMT_PCT, "% of par, if the city charges one"),
    ("Fixed Administration Fee Per Lot", "ADMIN_FEE_FIXED_LOT", "admin_fee_fixed_lot", FMT_DOLLAR2,
     "$/lot/yr, collected in the annual installment"),
    ("Fixed Administration Cost Per Series", "ADMIN_FEE_FIXED_SERIES", "admin_fee_fixed_series", FMT_DOLLAR,
     "$/yr per bond series, spread across its lots"),
    ("Administrative Expense Escalator", "ADMIN_ESCALATOR", "admin_escalator", FMT_PCT, "annual growth"),
    ("Delinquency & Prepayment Reserve Deposit", "DP_RESERVE_DEPOSIT", "dp_reserve_deposit", FMT_PCT,
     "% of par at closing; grown from additional interest"),
    ("Reserve Fund Method", "RESERVE_METHOD", "reserve_method", None,
     "125% Avg DS | Maximum Annual DS | 10% of Par | Lesser of 3-Prong"),

    ("Structuring", None, None, None, None),
    ("Bond Interest Rate", "BONDRATE", "bond_rate", FMT_PCT, "coupon; also the assessment interest rate"),
    ("Rate Add (sizing haircut)", "RATE_ADD", "rate_add", FMT_PCT, "added to the sizing rate; 0% = full capacity"),
    ("Additional Interest (PID Act § 372.018)", "ADDITIONAL_INTEREST", "additional_interest", FMT_PCT,
     "up to 0.50% on outstanding assessments"),
    ("Final Maturity (yrs)", "FINAL_MAT_YRS", "final_mat_yrs", None, None),
    ("Principal Maturity Month", "PRIN_MATURITY", "prin_maturity", None, "1-12; Texas PID bonds: September"),
    ("Interest Maturity Month", "INT_MATURITY", "int_maturity", None, "1-12; other coupon date: March"),
    ("Capitalized Interest Period (months)", "CAPI_PERIOD", "capi_period", None,
     "default; override by series on Development Inputs"),
    ("Years to First Par Call", "FIRST_PAR_CALL_YRS", "first_par_call_yrs", None, "recent deals: 7–10 years"),
    ("Tax Collection %", "TAX_COLLECTION_PRC", "tax_collection", FMT_PCT, "applied to sizing revenues"),
    ("Debt Service Coverage Factor", "DSC_FACTOR", "dsc_factor", "#,##0.000", "x; 1.00 = size to the installment"),
    ("Principal Rounding ($)", "ROUND_TO", "round_to", FMT_DOLLAR, "Texas PID bonds: $1,000"),
    ("Minimum Value-to-Lien", "MIN_VTL", "min_vtl", FMT_X, "city policy; often 3:1 (2:1 seen with a TIRZ)"),
    ("Size Bonds to Improvement Costs", "SIZE_TO_COSTS", "size_to_costs", None,
     "Yes/No — Yes = issue only what costs require"),
    ("Cap Bonds at Value-to-Lien", "SIZE_TO_VTL", "size_to_vtl", None, "Yes/No — Yes = par ≤ value ÷ MIN_VTL"),

    ("Stress Testing", None, None, None, None),
    ("Home Sales Pace (% of forecast)", "ABSORPTION_PACE_FACTOR", "absorption_pace_factor", FMT_PCT,
     "100% = base; 50% halves the monthly pace"),

    ("Development & Valuation", None, None, None, None),
    ("Inflation Rate (home prices)", "INFLATION_ASP", "inflation_asp", FMT_PCT, None),
    ("Inflation Start Year", "INFLATION_START", "inflation_start", None, "home-price inflation begins this year"),
    ("Months from Lot Delivery to First Closing", "MONTHS_LOT_TO_CLOSE", "months_lot_to_close", None, None),
    ("AV Lag (years)", "AV_LAG_YEARS", "av_lag_years", None, "closing year to tax roll year"),
    ("Projection Horizon (years)", "PROJECTION_YEARS", "projection_years", None, None),
    ("Value of Undelivered Lots (% of lot value)", "UNDELIVERED_LOT_VALUE_PCT", "undelivered_lot_value_pct", FMT_PCT,
     "value-to-lien: lots not yet delivered at bond delivery; 100% = as complete"),

    ("Homeowner Cost Comparison (PID vs. No PID)", None, None, None, None),
    ("Homeowner Mortgage Rate", "MORTGAGE_RATE", "mortgage_rate", FMT_PCT, None),
    ("Mortgage Term (yrs)", "MORTGAGE_TERM", "mortgage_term", None, None),
    ("Mortgage Loan as % of Home Price", "MORTGAGE_LTV", "mortgage_ltv", FMT_PCT, None),
    ("Home Price as Multiple of Lot Price", "HOME_PRICE_MULTIPLE", "home_price_multiple", "#,##0.00",
     "each $1 of lot cost not PID-funded adds this to price"),
]

INPUT_FIRST_ROW = 5
DATE_ATTRS = {"analysis_date", "dev_info_date"}
CHOICES = {
    "PID_RATE_METHOD": '"Input,Overlapping Cap"',
    "RESERVE_METHOD": '"125% Average Annual DS,Maximum Annual DS,10% of Par,Lesser of 3-Prong"',
    "SIZE_TO_COSTS": '"Yes,No"',
    "SIZE_TO_VTL": '"Yes,No"',
}

# Development Inputs layout (row/column positions are fixed — the Excel model links to them)
DI_PROD_HDR_ROW, DI_PROD_FIRST_COL = 5, 3          # product grid header row / first product col (C)
DI_PROD_FIELDS = [("Product Name", "name", None),
                  ("Base ASP ($)", "avg_selling_price", FMT_DOLLAR),
                  ("As-Developed Lot Value ($)", "lot_value", FMT_DOLLAR),
                  ("Pacing Per Month", "absorption_per_month", "#,##0.0")]
DI_TOTAL_UNITS_ROW = DI_PROD_HDR_ROW + 1 + len(DI_PROD_FIELDS)        # 10 (calculated)
DI_PHASE_HDR_ROW = 13
DI_PHASE_FIXED = [("Improvement Area / Series", 24, None),
                  ("Lot Delivery Date", 13, FMT_DATE),
                  ("Bond Delivery Date", 13, FMT_DATE),
                  ("Improvement Costs ($)", 15, FMT_DOLLAR),
                  ("CAPI Months (blank = default)", 13, None)]
DI_LOT_COL0 = 2 + len(DI_PHASE_FIXED)               # G = lots for product 1
DI_TOTAL_COL = DI_LOT_COL0 + MAX_PRODUCTS           # O = total lots

# Lot Delivery table (below the improvement areas): one row per delivery / takedown
MAX_DELIVERIES = 30
DL_HDR_ROW = DI_PHASE_HDR_ROW + MAX_PHASES + 6      # 29
DL_FIRST_ROW = DL_HDR_ROW + 1                       # 30
DL_LAST_ROW = DL_HDR_ROW + MAX_DELIVERIES           # 59
DL_AREA_COL, DL_DATE_COL, DL_LOT_COL0 = 2, 3, 4     # B area, C date, D..K lots by product
DL_TOTAL_COL = DL_LOT_COL0 + MAX_PRODUCTS           # L
DL_HEADER = "Improvement Area"

# Overlapping Taxes summary rows (the Excel model links to these)
OT_END = 5 + MAX_TAXES
OT_ROW = {"overlap": OT_END, "max": OT_END + 1, "tirz": OT_END + 2, "room": OT_END + 3,
          "pid": OT_END + 4, "net": OT_END + 5, "total": OT_END + 6, "cap_ok": OT_END + 7}


def _title(ws, text: str, sub: str, last_col: int):
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=last_col)
    c = ws.cell(row=1, column=2, value=text)
    c.font, c.fill, c.alignment = F_TITLE, FILL(NAVY), Alignment(vertical="center")
    ws.row_dimensions[1].height = 20
    s = ws.cell(row=2, column=2, value=sub)
    s.font = F_SUB


def _hdr(ws, row: int, col: int, text: str):
    c = ws.cell(row=row, column=col, value=text)
    c.font, c.fill, c.border = F_HDR, FILL(LIGHT), BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return c


def _section(ws, row: int, text: str, first_col: int, last_col: int):
    ws.merge_cells(start_row=row, start_column=first_col, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=first_col, value=text)
    c.font, c.fill = F_SECTION, FILL(MID_BLUE)


def _input_cell(ws, row: int, col: int, value, fmt: Optional[str], align: str = "right"):
    c = ws.cell(row=row, column=col, value=value)
    c.font, c.fill, c.border = F_INPUT, FILL(YELLOW), BORDER
    c.alignment = Alignment(horizontal=align, vertical="center")
    if fmt:
        c.number_format = fmt
    return c


def _ref_table(ws, row: int, title: str, sub: Optional[str], heads: list[str], rows: list[tuple]) -> int:
    """Navy-titled reference block (Utah 'Property Tax Reference' style). Returns next free row."""
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    c = ws.cell(row=row, column=2, value=title)
    c.font, c.fill = F_TITLE, FILL(NAVY)
    row += 1
    if sub:
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
        s = ws.cell(row=row, column=2, value=sub)
        s.font, s.alignment = F_SUB, Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 26
        row += 1
    row += 1
    for j, h in enumerate(heads):
        _hdr(ws, row, 2 + j, h)
    if len(heads) == 2:
        ws.cell(row=row, column=4).fill, ws.cell(row=row, column=4).border = FILL(LIGHT), BORDER
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
    for vals in rows:
        row += 1
        for j, v in enumerate(vals):
            cell = ws.cell(row=row, column=2 + j, value=v)
            cell.border = BORDER
            cell.font = F_LABEL if j == 0 else F_NOTE
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if len(vals) == 2:
            ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
    return row + 3


def _texas_reference(ws):
    ws.sheet_view.showGridLines = False
    for col, w in {"A": 2, "B": 30, "C": 26, "D": 70}.items():
        ws.column_dimensions[col].width = w
    r = _ref_table(
        ws, 1, "Texas PID Annual Installment Calendar",
        "Annual installments are billed and collected with ad valorem taxes; bond principal is structured "
        "on September 1 with interest on March 1 and September 1, so each year's installments are in hand "
        "before the payments they support.",
        ["Date", "Event"],
        [("Summer (before billing)", "City reviews and updates the Service and Assessment Plan and the "
                                     "assessment roll for the coming year (PID Act § 372.013)."),
         ("~October 1", "Annual installments billed with the property tax bill."),
         ("January 31", "Annual installments due; unpaid installments become delinquent February 1 "
                        "(Tax Code § 31.02)."),
         ("March 1", "Bond interest payment."),
         ("September 1", "Bond principal and interest payment.")])
    r = _ref_table(
        ws, r, "Key PID Act Provisions (Local Government Code Chapter 372, Subchapter A)",
        "Reference only — confirm citations with bond counsel before relying on them.",
        ["Provision", "Treatment in the model"],
        [("Special assessments, not taxes", "Each lot carries an assessment levied under the Service and "
                                            "Assessment Plan, payable in annual installments."),
         ("Annual installment components", "Principal and interest on the assessment, additional interest and "
                                           "annual collection (administrative) costs — PID Act § 372.018."),
         ("Additional interest (§ 372.018)", "Up to 0.50% on outstanding assessments; funds the Delinquency & "
                                             "Prepayment Reserve, then redeems bonds (ADDITIONAL_INTEREST)."),
         ("Special assessment revenue bonds", "Issued by the city, secured only by the assessments in the "
                                              "improvement area; approved by the Attorney General (Gov't Code "
                                              "Ch. 1202). Typically not rated, limited offering."),
         ("Improvement areas", "Each improvement area is assessed and financed by its own series when its lots "
                               "are delivered (Development Inputs, one row per series).")])
    _ref_table(
        ws, r, "City PID Policy Items (typical — confirm for each city)",
        "Recent Texas deals in parentheses; see Deal Comparables.",
        ["Item", "Typical / Observed"],
        [("Minimum value-to-lien", "3:1 is common; 2:1 accepted with a TIRZ offset (Princeton Eastridge IA #4, "
                                   "2025: 2.0x)."),
         ("Maximum equivalent tax rate", "Set by the city (Princeton: $0.80 gross; Austin Estancia: no more than "
                                         "125% of the city's tax rate)."),
         ("Maximum total tax rate", "Overlapping taxes plus the PID equivalent rate, often around $3.00 per "
                                    "$100 (MAX_TOTAL_TAX_RATE)."),
         ("Reserve fund", "Lesser of MADS / 125% average annual DS / 10% of par; Austin Estancia IA #3 is 10% "
                          "of par (RESERVE_METHOD)."),
         ("Bond terms", "30-year final, par call in 7–10 years, $1,000 principal increments, $100,000 minimum "
                        "denominations (some smaller deals $25,000).")])


# ── Template builder ─────────────────────────────────────────────────────────
def build_inputs_template(path: Optional[str], cfg: Optional[ModelConfig] = None,
                          comparables: Optional[list[dict]] = None, return_workbook: bool = False):
    cfg = cfg or sample_config()
    wb = openpyxl.Workbook()

    # Inputs ------------------------------------------------------------------
    ws = wb.active
    ws.title = "Inputs"
    ws.sheet_view.showGridLines = False
    for col, w in {"A": 2, "B": 42, "C": 38, "D": 34, "E": 52}.items():
        ws.column_dimensions[col].width = w
    _title(ws, cfg.pid_name,
           "Edit the yellow Value cells, then run the notebook (or python main.py). Range names in column D "
           "are what the model reads; Development Inputs holds the lot types and improvement areas.", 5)
    for col, txt in zip(range(2, 6), ["Title", "Value", "Range Name", "Notes"]):
        _hdr(ws, 4, col, txt)

    r = INPUT_FIRST_ROW
    for label, rng, attr, fmt, note in INPUT_ROWS:
        if rng is None:
            _section(ws, r, label, 2, 5)
        else:
            lc = ws.cell(row=r, column=2, value=label)
            lc.font, lc.border = F_LABEL, BORDER
            v = getattr(cfg, attr)
            _input_cell(ws, r, 3, v, fmt, "left" if isinstance(v, str) else "right")
            dc = ws.cell(row=r, column=4, value=rng)
            dc.font, dc.border = F_NOTE, BORDER
            nc = ws.cell(row=r, column=5, value=note)
            nc.font, nc.border = F_NOTE, BORDER
            if rng in CHOICES:
                dv = DataValidation(type="list", formula1=CHOICES[rng], allow_blank=False)
                ws.add_data_validation(dv)
                dv.add(ws.cell(row=r, column=3))
            wb.defined_names[rng] = DefinedName(rng, attr_text=f"Inputs!$C${r}")
        r += 1
    ws.freeze_panes = "B5"

    # Development Inputs --------------------------------------------------------
    di = wb.create_sheet(DEV_SHEET)
    di.sheet_view.showGridLines = False
    last = DI_TOTAL_COL
    di.column_dimensions["A"].width = 2
    di.column_dimensions["B"].width = 28
    for c in range(3, last + 1):
        di.column_dimensions[get_column_letter(c)].width = 13
    _title(di, "Development Inputs",
           "Per-product grid (up to 8 lot types) and one row per improvement area / bond series (up to 10). "
           "Enter lots by lot type in the yellow cells; lot columns follow the product order above.", last)

    _section(di, 4, "PRODUCT SETUP  (one column per lot type; blank columns are ignored)", 2, 2 + MAX_PRODUCTS)
    _hdr(di, DI_PROD_HDR_ROW, 2, "Parameter")
    for i in range(MAX_PRODUCTS):
        _hdr(di, DI_PROD_HDR_ROW, DI_PROD_FIRST_COL + i, f"Product {i + 1}")
    for j, (label, attr, fmt) in enumerate(DI_PROD_FIELDS):
        row = DI_PROD_HDR_ROW + 1 + j
        c = di.cell(row=row, column=2, value=label)
        c.font, c.border = Font(name="Calibri", size=11), BORDER
        for i in range(MAX_PRODUCTS):
            val = getattr(cfg.products[i], attr) if i < len(cfg.products) else None
            _input_cell(di, row, DI_PROD_FIRST_COL + i, val, fmt, "center" if attr == "name" else "right")
    c = di.cell(row=DI_TOTAL_UNITS_ROW, column=2, value="Total Units")
    c.font, c.border = Font(name="Calibri", size=11), BORDER
    p0, p1 = DI_PHASE_HDR_ROW + 1, DI_PHASE_HDR_ROW + MAX_PHASES
    for i in range(MAX_PRODUCTS):
        L = get_column_letter(DI_LOT_COL0 + i)
        t = di.cell(row=DI_TOTAL_UNITS_ROW, column=DI_PROD_FIRST_COL + i, value=f"=SUM({L}{p0}:{L}{p1})")
        t.font, t.border, t.number_format = F_CALC, BORDER, FMT_NUM
    di.cell(row=DI_TOTAL_UNITS_ROW + 1, column=2,
            value="Total Units is calculated from the improvement areas below. Lot value is the as-developed "
                  "(finished-lot) value used for value-to-lien — commonly ~20% of ASP, or the appraised value. "
                  "Pacing Per Month: homes closed per month once that type's lots are open.").font = F_NOTE

    _section(di, DI_PHASE_HDR_ROW - 1, "IMPROVEMENT AREAS / BOND SERIES  (one row per series; up to 10)", 2, last)
    for j, (label, w, _) in enumerate(DI_PHASE_FIXED):
        _hdr(di, DI_PHASE_HDR_ROW, 2 + j, label)
        if j:
            di.column_dimensions[get_column_letter(2 + j)].width = w
    di.row_dimensions[DI_PHASE_HDR_ROW].height = 30
    for i in range(MAX_PRODUCTS):
        L = get_column_letter(DI_PROD_FIRST_COL + i)
        _hdr(di, DI_PHASE_HDR_ROW, DI_LOT_COL0 + i,
             f'=IF(\'{DEV_SHEET}\'!{L}{DI_PROD_HDR_ROW + 1}="","Lots - Product {i + 1}",'
             f'"Lots - "&\'{DEV_SHEET}\'!{L}{DI_PROD_HDR_ROW + 1})')
    _hdr(di, DI_PHASE_HDR_ROW, DI_TOTAL_COL, "Total Lots")

    names = [p.name for p in cfg.products]
    dA = f"${get_column_letter(DL_AREA_COL)}${DL_FIRST_ROW}:${get_column_letter(DL_AREA_COL)}${DL_LAST_ROW}"
    dD = f"${get_column_letter(DL_DATE_COL)}${DL_FIRST_ROW}:${get_column_letter(DL_DATE_COL)}${DL_LAST_ROW}"
    for k in range(MAX_PHASES):
        row = DI_PHASE_HDR_ROW + 1 + k
        ph = cfg.phases[k] if k < len(cfg.phases) else None
        vals = [ph.name, None, ph.bond_delivery, ph.improvement_costs, ph.capi_months] if ph else [None] * 5
        for j, (v, (_, _, fmt)) in enumerate(zip(vals, DI_PHASE_FIXED)):
            if j == 1:      # first lot delivery — calculated from the Lot Delivery table
                c = di.cell(row=row, column=3,
                            value=f'=IF(OR($B{row}="",COUNTIF({dA},$B{row})=0),"",_xlfn.MINIFS({dD},{dA},$B{row}))')
                c.font, c.border, c.number_format = F_CALC, BORDER, FMT_DATE
                c.alignment = Alignment(horizontal="right")
                continue
            _input_cell(di, row, 2 + j, v, fmt, "left" if j == 0 else "right")
        for i in range(MAX_PRODUCTS):      # lots — calculated from the Lot Delivery table
            L = get_column_letter(DL_LOT_COL0 + i)
            c = di.cell(row=row, column=DI_LOT_COL0 + i,
                        value=f'=IF($B{row}="","",SUMIF({dA},$B{row},${L}${DL_FIRST_ROW}:${L}${DL_LAST_ROW}))')
            c.font, c.border, c.number_format = F_CALC, BORDER, FMT_NUM
        a, b = get_column_letter(DI_LOT_COL0), get_column_letter(DI_LOT_COL0 + MAX_PRODUCTS - 1)
        t = di.cell(row=row, column=DI_TOTAL_COL, value=f"=SUM({a}{row}:{b}{row})")
        t.font, t.border, t.number_format = F_CALC, BORDER, FMT_NUM
    trow = p1 + 1
    c = di.cell(row=trow, column=2, value="Total")
    c.font, c.fill, c.border = F_HDR, FILL(LIGHT), BORDER
    for colx in range(3, DI_TOTAL_COL + 1):
        cc = di.cell(row=trow, column=colx)
        cc.fill, cc.border = FILL(LIGHT), BORDER
        if colx == 5 or colx >= DI_LOT_COL0:
            L = get_column_letter(colx)
            cc.value = f"=SUM({L}{p0}:{L}{p1})"
            cc.font, cc.number_format = F_HDR, FMT_NUM
    di.cell(row=trow + 1, column=2,
            value="Each row is one improvement area financed by its own series of special assessment revenue "
                  "bonds; assessments are levied on that area's lots when its bonds are issued. Lot Delivery "
                  "Date and lots are calculated from the Lot Delivery table below.").font = F_NOTE

    # Lot Delivery table
    _section(di, DL_HDR_ROW - 1, "LOT DELIVERY  (one row per delivery / takedown; up to 30 — lots by type)",
             2, DL_TOTAL_COL)
    _hdr(di, DL_HDR_ROW, DL_AREA_COL, DL_HEADER)
    _hdr(di, DL_HDR_ROW, DL_DATE_COL, "Delivery Date")
    for i in range(MAX_PRODUCTS):
        L = get_column_letter(DI_PROD_FIRST_COL + i)
        _hdr(di, DL_HDR_ROW, DL_LOT_COL0 + i,
             f'=IF(\'{DEV_SHEET}\'!{L}{DI_PROD_HDR_ROW + 1}="","Product {i + 1}",'
             f'\'{DEV_SHEET}\'!{L}{DI_PROD_HDR_ROW + 1})')
    _hdr(di, DL_HDR_ROW, DL_TOTAL_COL, "Total Lots")
    di.row_dimensions[DL_HDR_ROW].height = 30
    rows_out = sorted(((d.seq, ph.name, d) for ph in cfg.phases for d in ph.schedule()), key=lambda t: t[0])
    dv = DataValidation(type="list", formula1=f"=$B${p0}:$B${p1}", allow_blank=True)
    di.add_data_validation(dv)
    for k in range(MAX_DELIVERIES):
        row = DL_FIRST_ROW + k
        item = rows_out[k] if k < len(rows_out) else None
        _input_cell(di, row, DL_AREA_COL, item[1] if item else None, None, "left")
        dv.add(di.cell(row=row, column=DL_AREA_COL))
        _input_cell(di, row, DL_DATE_COL, item[2].date if item else None, FMT_DATE)
        for i in range(MAX_PRODUCTS):
            v = item[2].lots.get(names[i]) if (item and i < len(names)) else None
            _input_cell(di, row, DL_LOT_COL0 + i, v or None, FMT_NUM)
        a, b = get_column_letter(DL_LOT_COL0), get_column_letter(DL_TOTAL_COL - 1)
        t = di.cell(row=row, column=DL_TOTAL_COL, value=f"=SUM({a}{row}:{b}{row})")
        t.font, t.border, t.number_format = F_CALC, BORDER, FMT_NUM
    trow = DL_LAST_ROW + 1
    c = di.cell(row=trow, column=2, value="Total")
    c.font, c.fill, c.border = F_HDR, FILL(LIGHT), BORDER
    for colx in range(3, DL_TOTAL_COL + 1):
        cc = di.cell(row=trow, column=colx)
        cc.fill, cc.border = FILL(LIGHT), BORDER
        if colx >= DL_LOT_COL0:
            L = get_column_letter(colx)
            cc.value = f"=SUM({L}{DL_FIRST_ROW}:{L}{DL_LAST_ROW})"
            cc.font, cc.number_format = F_HDR, FMT_NUM
    di.cell(row=trow + 1, column=2,
            value="Pick the improvement area from the list (names on the table above). Lots open for home closings "
                  "MONTHS_LOT_TO_CLOSE after their delivery date; delivered lots carry their as-developed lot value on "
                  "the tax roll until the home closes. At bond delivery, lots not yet delivered count at "
                  "UNDELIVERED_LOT_VALUE_PCT of lot value for value-to-lien.").font = F_NOTE
    di.freeze_panes = "C6"

    # Overlapping Taxes ---------------------------------------------------------
    ot = wb.create_sheet("Overlapping Taxes")
    ot.sheet_view.showGridLines = False
    for col, w in {"A": 2, "B": 40, "C": 16, "D": 18, "E": 44}.items():
        ot.column_dimensions[col].width = w
    _title(ot, "Overlapping Taxes",
           "Rates per $100 of taxable value for the taxing units overlapping the PID (city, county, ISD, "
           "college, ESD, MUD …). Used for the total-rate cap test and the homeowner comparison.", 5)
    for col, txt in zip(range(2, 5), ["Taxing Entity", "Type", "Tax Rate"]):
        _hdr(ot, 4, col, txt)
    for k in range(MAX_TAXES):
        row = 5 + k
        t = cfg.overlapping_taxes[k] if k < len(cfg.overlapping_taxes) else None
        _input_cell(ot, row, 2, t.entity if t else None, None, "left")
        _input_cell(ot, row, 3, t.entity_type if t else None, None, "center")
        _input_cell(ot, row, 4, t.rate if t else None, FMT_RATE)
    end = OT_END
    R = OT_ROW
    rows = [
        ("Total Overlapping Tax Rate", f"=SUM(D5:D{end - 1})", None),
        ("Maximum Total Tax Rate (Inputs)", "=MAX_TOTAL_TAX_RATE", None),
        ("TIRZ Rate (Inputs)", "=TIRZ_RATE", "credited against each installment"),
        ("Room for PID Equivalent Rate (gross)", f"=D{R['max']}-D{R['overlap']}+D{R['tirz']}",
         "cap less overlapping taxes, plus the TIRZ credit"),
        ("PID Equivalent Rate in Model (gross)",
         f'=IF(PID_RATE_METHOD="Input",TAX_RATE_PID,MAX(0,D{R["room"]}))', "sets the installment; sizes the bonds"),
        ("Net PID Rate to Homeowner", f"=MAX(0,D{R['pid']}-D{R['tirz']})", "gross rate less the TIRZ credit"),
        ("Total Tax Rate incl. PID (net)", f"=D{R['overlap']}+D{R['net']}", None),
        ("Within Cap?", f'=IF(D{R["total"]}<=D{R["max"]}+0.00001,"Yes","No — exceeds cap")', None),
    ]
    for j, (lab, f, note) in enumerate(rows):
        row = end + j
        a = ot.cell(row=row, column=2, value=lab)
        a.font, a.fill, a.border = F_HDR, FILL(LIGHT), BORDER
        for colx in (3, 4):
            ot.cell(row=row, column=colx).fill = FILL(LIGHT)
            ot.cell(row=row, column=colx).border = BORDER
        c = ot.cell(row=row, column=4, value=f)
        c.font = F_HDR
        c.number_format = FMT_RATE
        c.alignment = Alignment(horizontal="right")
        if note:
            ot.cell(row=row, column=5, value=note).font = F_NOTE
    ot.freeze_panes = "B5"

    # Texas PID Reference -------------------------------------------------------
    _texas_reference(wb.create_sheet("Texas PID Reference"))

    # Deal Comparables ----------------------------------------------------------
    dc = wb.create_sheet("Deal Comparables")
    dc.sheet_view.showGridLines = False
    cols = ["Sale Date", "Issuer", "PID / Improvement Area", "Par ($)", "Final Maturity",
            "Call", "Top Coupon / Yield", "MMD Spread", "Value-to-Lien", "Underwriter", "Source"]
    widths = [12, 22, 40, 14, 12, 16, 16, 11, 11, 16, 60]
    for i, (h, w) in enumerate(zip(cols, widths)):
        dc.column_dimensions[get_column_letter(2 + i)].width = w
    dc.column_dimensions["A"].width = 2
    _title(dc, "Recent Texas PID Financings (reference only — not read by the model)",
           "Compiled from EMMA official statements / limited offering memoranda and public pricing books. "
           "Blank = not disclosed in the source reviewed.", 1 + len(cols))
    for i, h in enumerate(cols):
        _hdr(dc, 4, 2 + i, h)
    for k, deal in enumerate(comparables or []):
        row = 5 + k
        for i, h in enumerate(cols):
            v = deal.get(h)
            c = dc.cell(row=row, column=2 + i, value=v)
            c.font, c.border = F_LABEL, BORDER
            if h == "Par ($)" and v:
                c.number_format = FMT_DOLLAR
            if h == "Sale Date" and isinstance(v, (date, datetime)):
                c.number_format = FMT_DATE
    dc.freeze_panes = "C5"

    for name in ("Inputs", DEV_SHEET, "Overlapping Taxes"):
        wb[name].sheet_properties.tabColor = "FFC000"

    if return_workbook:
        return wb
    wb.save(path)
    return path


# ── Loader ───────────────────────────────────────────────────────────────────
def _to_date(v) -> Optional[date]:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return None


def _dev_sheet(wb):
    if DEV_SHEET in wb.sheetnames:
        return wb[DEV_SHEET]
    if _DEV_SHEET_OLD in wb.sheetnames:            # inputs files built before the rename
        return wb[_DEV_SHEET_OLD]
    raise KeyError(f"Inputs workbook has no '{DEV_SHEET}' sheet")


def load_inputs(path: str) -> ModelConfig:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, data_only=True)

    # Inputs: range name (col D) -> value (col C)
    ws = wb["Inputs"]
    named = {}
    for row in ws.iter_rows(min_row=INPUT_FIRST_ROW):
        rn = row[3].value if len(row) > 3 else None
        if isinstance(rn, str) and rn.strip():
            named[rn.strip()] = row[2].value

    cfg = ModelConfig()
    for _, rng, attr, _, _ in INPUT_ROWS:
        if rng is None or named.get(rng) in (None, ""):
            continue
        cur = getattr(cfg, attr)
        v = named[rng]
        if attr in DATE_ATTRS:
            v = _to_date(v) or cur
        elif isinstance(cur, bool):
            v = str(v).lower().startswith("y")
        elif isinstance(cur, int):
            v = int(v)
        elif isinstance(cur, float):
            v = float(v)
        else:
            v = str(v).strip()
        setattr(cfg, attr, v)

    # Products
    di = _dev_sheet(wb)
    products = []
    for i in range(MAX_PRODUCTS):
        col = DI_PROD_FIRST_COL + i
        name = di.cell(row=DI_PROD_HDR_ROW + 1, column=col).value
        if not name:
            continue
        g = lambda j: di.cell(row=DI_PROD_HDR_ROW + 1 + j, column=col).value  # noqa: E731
        products.append((i, Product(str(name).strip(), float(g(1) or 0), float(g(2) or 0),
                                    float(g(3) or 0))))
    cfg.products = [p for _, p in products]

    # Improvement areas, and their lots from the Lot Delivery table
    areas = []
    for k in range(MAX_PHASES):
        row = DI_PHASE_HDR_ROW + 1 + k
        name = di.cell(row=row, column=2).value
        if not name:
            continue
        capi = di.cell(row=row, column=6).value
        areas.append((str(name).strip(), row, _to_date(di.cell(row=row, column=4).value),
                      float(di.cell(row=row, column=5).value or 0),
                      int(capi) if capi not in (None, "") else None))
    has_table = str(di.cell(row=DL_HDR_ROW, column=DL_AREA_COL).value or "").strip() == DL_HEADER
    phases = []
    if has_table:
        by_area: dict[str, list[LotDelivery]] = {}
        unknown = set()
        names_ok = {a[0] for a in areas}
        for k in range(MAX_DELIVERIES):
            row = DL_FIRST_ROW + k
            area = di.cell(row=row, column=DL_AREA_COL).value
            lots = {}
            for i, p in products:
                n = di.cell(row=row, column=DL_LOT_COL0 + i).value
                if n:
                    lots[p.name] = int(n)
            if not lots:
                continue
            area = str(area or "").strip()
            d = _to_date(di.cell(row=row, column=DL_DATE_COL).value)
            if area not in names_ok:
                unknown.add(area or f"(blank, row {row})")
                continue
            if d is None:
                raise ValueError(f"Lot Delivery row {row} ({area}): delivery date is required.")
            by_area.setdefault(area, []).append(LotDelivery(d, lots, k))
        if unknown:
            raise ValueError("Lot Delivery rows name improvement areas that are not on the table above: "
                             + ", ".join(sorted(unknown)))
        for name, _, bond, costs, capi in areas:
            if by_area.get(name):
                phases.append(Phase.from_deliveries(name, bond, by_area[name], costs, capi))
    else:                                           # older files: lots and one delivery date per area
        for name, row, bond, costs, capi in areas:
            lots = {}
            for i, p in products:
                n = di.cell(row=row, column=DI_LOT_COL0 + i).value
                if n:
                    lots[p.name] = int(n)
            if lots:
                phases.append(Phase(name, _to_date(di.cell(row=row, column=3).value), bond, lots, costs, capi))
    cfg.phases = phases

    # Overlapping taxes
    ot = wb["Overlapping Taxes"]
    taxes = []
    for k in range(MAX_TAXES):
        row = 5 + k
        ent, typ, rate = (ot.cell(row=row, column=c).value for c in (2, 3, 4))
        if ent and rate is not None:
            taxes.append(OverlappingTax(str(ent), str(typ or ""), float(rate)))
    cfg.overlapping_taxes = taxes

    _validate(cfg)
    return cfg


def _validate(cfg: ModelConfig) -> None:
    errs = []
    if not cfg.products:
        errs.append(f"No products on {DEV_SHEET}.")
    if not cfg.phases:
        errs.append(f"No improvement areas / series on {DEV_SHEET}.")
    for ph in cfg.phases:
        if ph.lot_delivery is None or ph.bond_delivery is None:
            errs.append(f"{ph.name}: lot delivery and bond delivery dates are required.")
    for p in cfg.products:
        if p.avg_selling_price <= 0:
            errs.append(f"{p.name}: base ASP must be > 0.")
    if cfg.absorption_pace_factor <= 0:
        errs.append("Home Sales Pace must be greater than 0%.")
    if errs:
        raise ValueError("Input errors:\n  " + "\n  ".join(errs))
