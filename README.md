# Texas Public Improvement District (PID) Model

Python model for sizing Chapter 372 special assessment revenue bonds and the
assessments behind them, with an Excel inputs template, a multi-sheet Excel report and a
PID memo. Built to the same methodology as Tierra's existing PID analyses (Pretium Farm,
Springhill South) and the same inputs-template, memo and file-naming conventions as the
Utah PID, Colorado metro district and Arizona CFD models.

## How it fits together

- **Python package (`pid_model/`)** — all of the calculations.
- **Inputs workbook (`inputs/Texas PID Inputs.xlsx`)** — the only thing you edit for a project.
  Copy it, rename it per project, and point the notebook (or `main.py`) at it.
- **Jupyter notebook (`texas_pid_model_notebook.ipynb`)** — the working interface: set
  `INPUTS_PATH`, Run All, review the error-check banners and tables, and the last cell writes the
  Excel report and the PID memo.
- **Excel report and PID memo** — outputs of the Python model; regenerate them whenever inputs change.
- **Recalculating Excel model (`excel_model/Texas PID Model.xlsx`)** — a standalone version of the
  whole model in live Excel formulas. Edit the yellow cells and every tab updates; no Python needed.
  It uses the same input tabs and range names, so the Python model can read it too, and it
  reconciles to the Python results to the cent (see below).

## Quick start

```bash
pip install -r requirements.txt jupyter
jupyter notebook texas_pid_model_notebook.ipynb   # set INPUTS_PATH, then Run All
# or from the command line:
python main.py                    # runs inputs/Texas PID Inputs.xlsx -> inputs/reimbursement analysis/
python main.py --inputs "path/to/My Project Inputs.xlsx"
python main.py --template         # rewrite the sample inputs workbook
python main.py --sample           # run the built-in sample without a workbook
```

## Inputs template (`inputs/Texas PID Inputs.xlsx`)

Same house layout as the Utah, Colorado and Arizona inputs templates (navy title, Title / Value /
Range Name / Notes columns, mid-blue section bands, yellow input cells).

| Sheet | What goes there |
|---|---|
| **Inputs** | Basic inputs incl. the memo addressee (developer, address, city/state/zip, salutation, date the developer's information was received); equivalent tax rate and TIRZ rate; fees; structuring (coupon, additional interest, CAPI, maturity, reserve method, VTL minimum, sizing switches); stress testing (home sales pace %); development & valuation (incl. value of undelivered lots for value-to-lien); homeowner comparison. |
| **Development Inputs** | PRODUCT SETUP grid (one column per lot type: name, base ASP, as-developed lot value, pacing per month; total units calculated); IMPROVEMENT AREAS / BOND SERIES (one row per series: bond delivery, improvement costs, CAPI override — first lot delivery and lots by type are calculated); and LOT DELIVERY (one row per delivery / takedown, up to 30: improvement area, delivery date, lots by type). |
| **Overlapping Taxes** | Taxing entities and rates; shows room under the city's total-rate cap. |
| **Texas PID Reference** | Annual installment calendar, key PID Act provisions and typical city PID policy items (reference only). |

Older inputs files (a "Developer Information" tab, or lots entered directly on the improvement-area rows with
one delivery date per area) still load — each area is treated as a single delivery.

## Methodology

1. **Annual installment per lot** = ASP / 100 × PID equivalent tax rate (or the room left under
   the overlapping-tax cap). A **TIRZ rate** credits the city's tax increment (ASP / 100 × TIRZ rate)
   against each installment: bonds are sized on the gross installment, homeowners pay the net, and the
   net rate is what is tested against the total-tax-rate cap (under the cap method, gross = cap −
   overlapping + TIRZ).
2. **Bond capacity per lot** = PV of **net revenue** at coupon + 0.50% additional interest (+ optional
   sizing haircut), where net revenue = (installment − administrative expenses) × TAX_COLLECTION_PRC
   (÷ DSC_FACTOR). Installments are billed at the full rate; the bonds size to what is collected, so
   net revenue covers debt service 1.00x (× DSC). Each installment pays admin, additional interest
   (to the Delinquency & Prepayment Reserve), interest and principal.
3. **One bond financing per year**: improvement areas whose bonds close in the same calendar year are
   financed by one series (dated the earliest of their bond dates; lots, costs and deliveries combined;
   CAPI override of the first area). **Par by series** = the smallest of assessment capacity, the par
   needed to fund the improvement costs (optional), and value ÷ minimum VTL (optional). Assessments are
   levied at par ÷ collection % (equal to par at 100% collection).
4. **Debt service**: March 1 / September 1 interest, September 1 principal matched to the
   assessment amortization. **Capitalized interest** starts from the CAPI period input and is pared back
   so it funds only interest due before the first installment bond year; the first installment then
   covers that year's debt service 1.00x (e.g. a June 1 delivery with 12 months input funds 3 months).
5. **Sources & uses**: Project Fund (developer reimbursement) is the residual after the reserve fund,
   D&P reserve, CAPI, administrative fund, city fee, underwriter's discount and costs of issuance.
6. **Lot deliveries** drive the development: each delivery's lots open for closings MONTHS_LOT_TO_CLOSE
   later (first-in, first-out by open month, then table order); delivered, unbuilt lots carry their lot
   value on the tax roll; at bond delivery, closed homes count at ASP, delivered lots at lot value and
   lots not yet delivered at UNDELIVERED_LOT_VALUE_PCT of lot value (value-to-lien).
7. **PID Revenue** (by bond year): revenue at the equivalent rate on the assessed lots, TIRZ credit, net
   paid by owners, installments levied, admin and additional interest, available for debt service,
   net debt service and coverage, and the equivalent rate applied to the taxable value on the roll.
8. **Tests**: overlapping tax rate (net of TIRZ) vs. cap, value-to-lien at delivery, annual P&I coverage.
9. **Homeowner Cost Comparison**: PID (net of TIRZ) vs. no-PID annual cost, down payment and home price per lot type.

Administrative expenses can be a fixed amount per lot, a fixed amount per bond series (e.g. the
city's annual PID administration, spread across that series' lots), or both.

Validation:
- With the Emory Lakes IA #1 inputs (2020: $265.8M value, $0.42235 rate, 4.50%, $30k series admin)
  the model sizes $16.67M vs. $16.875M in that analysis (-1.2%; that analysis starts additional
  interest in year 3) with a 3.28x vs. 3.24x value-to-lien.
- With the July 2026 memo assumptions ($500,000 ASP, $0.9117 rate, $75 admin at 2%,
6.50% + 0.50%) the model's per-lot assessment is $55,424 — identical to the memo.

## Recalculating Excel model

`excel_model/Texas PID Model.xlsx` (rebuild with `python main.py --excel-model`):

| Tab | Purpose |
|---|---|
| Inputs, Development Inputs, Overlapping Taxes | the only cells to edit (yellow) — up to 8 lot types, 10 series |
| Summary | memo table, results by series, model checks (OK / CHECK), key assumptions |
| Sources and Uses · PID Revenue · Bond Sizing Analysis · Assessment Roll | output tables across all series |
| Series Map | assigns improvement areas to one series per bond year |
| Annual Installments | per-lot schedule — pick a series (1–10) and lot type (1–8) |
| Project and PID Rev Analysis · Tax Rate and VTL Tests · Homeowner Cost Comparison | as in the Python report |
| Series 1 … Series 10 | each improvement area's full calculation: capacity, sizing, annual bond and installment schedule, reserve, CAPI, sources & uses |
| Absorption | one row per lot delivery (open month, FIFO queue, homes closed before the area's bond delivery) and the monthly lots-open / closings engine (40-year horizon) |

Reconciliation: run on the same workbook, Python and Excel agree to the cent on par, every
sources-and-uses line, per-lot assessments and installments, value at delivery, and every
bond-year debt service — tested on the sample and on a three-series stress case (three lot types,
fractional pace, 80% pace stress, 3% inflation, overlapping-cap rate with a $0.18 TIRZ, per-series
admin, lesser-of-3 reserve, VTL cap binding, CAPI override, October delivery, and six lot deliveries
entered out of order — multiple takedowns per area, same-month ties, and a takedown after its area's
bond delivery valued at 60%).

## Outputs

Like the Utah and Colorado models, deliverables are written to a **"reimbursement analysis"** folder
next to the inputs workbook (e.g. `…\Texas PID\reimbursement analysis\`), not into the code folder.
`python main.py --output <folder>` overrides this; `--sample` writes to `output/`.

Named like the other state models: `<m.d.yyyy> - PID Analysis - <District> - <N> Lots - Tierra
Financial Advisors` (date = Date of the Analysis input).

- **Excel report** (`… .xlsx`): Summary · Sources and Uses · PID Revenue · Bond Sizing Analysis · Debt Service ·
  Assessment Roll · Annual Installments · Project and PID Rev Analysis · Tax Rate and VTL Tests ·
  Homeowner Cost Comparison (plus CSVs).
- **PID memo** (`… - Memo.html`): Word-ready memo in the Utah / Colorado / Arizona format — Tierra
  logo header, title block, addressee, right-floated absorption table (homes and lots by year),
  Texas PID assumption bullets, the Texas memo results table (effective tax rate, average gross
  annual assessment, average assessment per lot, estimated net proceeds), bond program and
  value-to-lien by series, uses of funds by series, assessments by lot type, homeowner cost, and
  signature. Open it in Word and save as .docx.

Memo cross-check: the July 28, 2026 memo's assumptions (103 lots, $500,000 ASP, $0.9117, 6.50% +
0.50%, $75 admin) give $4,558 gross annual assessment and $55,417 per lot vs. $4,559 and $55,424 in
that memo.

## Package layout

```
main.py                 entry point
pid_model/config.py     ModelConfig, Product, Phase, OverlappingTax, sample project
pid_model/inputs.py     builds / reads the inputs workbook
pid_model/development.py absorption and taxable value
pid_model/assessment.py per-lot assessment and installment schedules
pid_model/bonds.py      series sizing, debt service, sources & uses, coverage
pid_model/report.py     Excel report
pid_model/memo.py       PID memo (Word-ready HTML) and deliverable file names
pid_model/excel_model.py recalculating Excel model
research/               Texas PID research notes and recent deal comparables
```

## Not yet modeled

Deferred start of additional interest; term-bond / yield-curve coupons and original issue premium/discount; TIRZ offsets to the
annual installment; major-improvement-area bonds spread across several areas; prepayment and
delinquency stress cases.
