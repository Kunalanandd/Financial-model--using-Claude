"""
Build "Claude Generated FP&A Model.xlsx"
5-statement, formula-driven, scenario-aware FP&A model built from
2_Historical_IS_BS.xlsx (monthly actuals Jan-2024 -> Dec-2025).

Forecast horizon: Jan-2026 -> Dec-2028 (36 months) so that, combined with the
24 months of actuals, the workbook spans a full 5 calendar years (2024-2028).
Year 5 = FY2028, used for all "Year5" KPI references.
"""
import datetime as dt
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

SRC = "uploads/2_Historical_IS_BS.xlsx"
OUT = "outputs/Claude Generated FP&A Model.xlsx"

# ---------------------------------------------------------------- load hist
src = load_workbook(SRC, data_only=True)
inc_hist = list(src["Income"].iter_rows(min_row=2, values_only=True))
bal_hist = list(src["Balance"].iter_rows(min_row=2, values_only=True))
assert len(inc_hist) == 24 and len(bal_hist) == 24

wb = Workbook()
wb.remove(wb.active)

# ---------------------------------------------------------------- styling
NAVY = "1F3864"
GREY = "595959"
LIGHT = "F2F2F2"
ACCENT = "2E75B6"
RED = "C00000"

title_font = Font(name="Calibri", size=14, bold=True, color=NAVY)
h1_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
h1_fill = PatternFill("solid", fgColor=NAVY)
sec_font = Font(name="Calibri", size=11, bold=True, color=NAVY)
label_font = Font(name="Calibri", size=10, color="000000")
note_font = Font(name="Calibri", size=8, italic=True, color=GREY)
kpi_val_font = Font(name="Calibri", size=18, bold=True, color=NAVY)
kpi_lbl_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
kpi_fill = PatternFill("solid", fgColor=ACCENT)
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)

def header_row(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = h1_font
        c.fill = h1_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box

def autosize(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

MONTHS_HIST = [dt.date(2024, m, 1) for m in range(1, 13)] + [dt.date(2025, m, 1) for m in range(1, 13)]
MONTHS_FCST = [dt.date(y, m, 1) for y in (2026, 2027, 2028) for m in range(1, 13)]
DATEFMT = "mmm-yyyy"

print("Loaded historicals: Income", len(inc_hist), "rows; Balance", len(bal_hist), "rows")

# =====================================================================
# SHEET: Drivers  (numeric-only assumption cells; Base/Expansion/Downside)
# =====================================================================
dr = wb.create_sheet("Drivers")
dr.sheet_view.showGridLines = False

dr["A1"] = "Model Drivers — Single Source of Assumptions"
dr["A1"].font = title_font
dr.merge_cells("A1:F1")

dr["A3"] = "Active Scenario (1 = Base, 2 = Expansion, 3 = Downside)"
dr["A3"].font = sec_font
dr["B3"] = 1  # numeric input — the ONLY cell a user needs to change to flip the whole model
dr["B3"].font = Font(bold=True, size=12, color=RED)
dr["B3"].fill = PatternFill("solid", fgColor="FFF2CC")
dr["B3"].border = box
dv = DataValidation(type="list", formula1='"1,2,3"', allow_blank=False)
dr.add_data_validation(dv)
dv.add(dr["B3"])

header_row(dr, 5, ["Driver", "Base", "Expansion", "Downside", "Active", "Notes (used on Dashboard)"])

DRIVERS = [
    # key,                 label,                                         base,     expansion, downside
    ("vol_growth",  "Monthly Volume Growth %",                    0.0035,  0.0090,  -0.0030),
    ("price_chg",   "Monthly Price Change %",                     0.0020,  0.0035,  -0.0010),
    ("gm",          "Gross Margin %",                             0.4300,  0.4400,   0.3900),
    ("dist_cost",   "Distribution Cost (% of Revenue)",           0.0800,  0.0900,   0.0850),
    ("sga_base",    "Baseline Other SG&A ($/month)",              1700,    2700,     1300),
    ("sga_growth",  "Other SG&A Growth Rate (%/month)",           0.0030,  0.0060,   0.0010),
    ("tax_rate",    "Tax Rate %",                                 0.2500,  0.2500,   0.2500),
    ("int_rate",    "Annual Interest Rate % (on debt)",           0.0450,  0.0500,   0.0550),
    ("ar_pct",      "Receivables (% of Revenue)",                 0.1200,  0.1300,   0.1400),
    ("inv_pct",     "Inventory (% of COGS)",                      0.1230,  0.1300,   0.1400),
    ("ap_pct",      "Payables (% of COGS)",                       0.1580,  0.1600,   0.1500),
    ("capex",       "Monthly CapEx ($)",                          3000,    6000,     1000),
    ("depr",        "Monthly Depreciation ($)",                   2000,    2500,     2000),
    ("div_payout",  "Dividend Payout (% of Net Income)",          0.8600,  0.6000,   0.4000),
    ("st_draw",     "ST Debt Net Draw / (Repay) ($/month)",       0,       500,      0),
    ("lt_draw",     "LT Debt Net Draw / (Repay) ($/month)",       0,       1500,     0),
]

NOTES = {
    "vol_growth": "Unit demand growth carried at this monthly rate off the prior month's revenue base.",
    "price_chg":  "Price/mix uplift compounded monthly alongside volume growth.",
    "gm":         "Gross margin held at this % of revenue each forecast month.",
    "dist_cost":  "Distribution & logistics cost modeled as this % of revenue.",
    "sga_base":   "Starting Other SG&A run-rate in the first forecast month (Jan-2026).",
    "sga_growth": "Monthly growth applied to the Other SG&A run-rate thereafter.",
    "tax_rate":   "Effective tax rate applied to EBT.",
    "int_rate":   "Annual rate applied to prior-month total debt balance (avoids circularity).",
    "ar_pct":     "Receivables sized as this % of same-month revenue.",
    "inv_pct":    "Inventory sized as this % of same-month COGS.",
    "ap_pct":     "Payables sized as this % of same-month COGS.",
    "capex":      "Fixed monthly capital expenditure, rolled into PP&E net of depreciation.",
    "depr":       "Fixed monthly depreciation charge, non-cash add-back in the Cash Flow.",
    "div_payout": "Share of Net Income paid out as dividends (reduces retained equity & cash).",
    "st_draw":    "Net monthly change in short-term debt principal.",
    "lt_draw":    "Net monthly change in long-term debt principal.",
}

DRV_ROW = {}
r = 6
for key, label, base, exp, down in DRIVERS:
    DRV_ROW[key] = r
    dr.cell(row=r, column=1, value=label).font = label_font
    dr.cell(row=r, column=2, value=base).border = box
    dr.cell(row=r, column=3, value=exp).border = box
    dr.cell(row=r, column=4, value=down).border = box
    active_cell = dr.cell(row=r, column=5, value=f"=CHOOSE($B$3,B{r},C{r},D{r})")
    active_cell.font = Font(bold=True)
    active_cell.fill = PatternFill("solid", fgColor=LIGHT)
    active_cell.border = box
    dr.cell(row=r, column=6, value=NOTES[key]).font = note_font
    for col in (2, 3, 4):
        cell = dr.cell(row=r, column=col)
        if "%" in label or "Rate" in label or "Payout" in label:
            cell.number_format = "0.00%"
        else:
            cell.number_format = "#,##0"
    if "%" in label or "Rate" in label or "Payout" in label:
        active_cell.number_format = "0.00%"
    else:
        active_cell.number_format = "#,##0"
    r += 1

dr.freeze_panes = "A6"
autosize(dr, {"A": 40, "B": 12, "C": 12, "D": 12, "E": 12, "F": 55})
print("Drivers sheet built. Driver rows:", DRV_ROW)

# =====================================================================
# SHEET: Headcount  (mid-month start/end proration -> monthly payroll)
# =====================================================================
hc = wb.create_sheet("Headcount")
hc.sheet_view.showGridLines = False
hc["A1"] = "Headcount & Payroll Proration (feeds Operating Expenses)"
hc["A1"].font = title_font
hc.merge_cells("A1:D1")

header_row(hc, 2, ["Role", "Monthly Salary ($)", "Start Date", "End Date"] +
           [m.strftime("%b-%Y") for m in MONTHS_FCST])

ROLES = [
    ("Ops Coordinator",        1800, dt.date(2026, 1, 1),  dt.date(2099, 12, 31)),
    ("Sales Associate",        1500, dt.date(2026, 1, 1),  dt.date(2099, 12, 31)),
    ("Contractor - Marketing", 1200, dt.date(2026, 1, 1),  dt.date(2027, 3, 20)),   # mid-month exit
    ("Analyst (new hire)",     1600, dt.date(2026, 7, 15), dt.date(2099, 12, 31)),  # mid-month start
    ("Support Specialist",     1400, dt.date(2027, 4, 1),  dt.date(2099, 12, 31)),
]

HC_FIRST_MONTH_COL = 5  # column E
HC_ROLE_START_ROW = 3
for i, (role, sal, start, end) in enumerate(ROLES):
    row = HC_ROLE_START_ROW + i
    hc.cell(row=row, column=1, value=role).font = label_font
    hc.cell(row=row, column=2, value=sal).number_format = "#,##0"
    hc.cell(row=row, column=3, value=start).number_format = "mmm-yyyy"
    hc.cell(row=row, column=4, value=end).number_format = "mmm-yyyy"
    for j, m in enumerate(MONTHS_FCST):
        col = HC_FIRST_MONTH_COL + j
        cl = get_column_letter(col)
        hdr_cell = f"{cl}$2"
        formula = (f"=IF(OR($D{row}<{hdr_cell},$C{row}>EOMONTH({hdr_cell},0)),0,"
                   f"$B{row}*(MIN(EOMONTH({hdr_cell},0),$D{row})-MAX({hdr_cell},$C{row})+1)"
                   f"/DAY(EOMONTH({hdr_cell},0)))")
        c = hc.cell(row=row, column=col, value=formula)
        c.number_format = "#,##0"

# month header dates (row 2, from column E) — actual date values, used by formulas above
for j, m in enumerate(MONTHS_FCST):
    col = HC_FIRST_MONTH_COL + j
    c = hc.cell(row=2, column=col, value=m)
    c.number_format = "mmm-yyyy"
    c.font = h1_font
    c.fill = h1_fill
    c.alignment = Alignment(horizontal="center")

HC_TOTAL_ROW = HC_ROLE_START_ROW + len(ROLES)  # row 8
hc.cell(row=HC_TOTAL_ROW, column=1, value="Total Monthly Payroll").font = Font(bold=True)
for j, m in enumerate(MONTHS_FCST):
    col = HC_FIRST_MONTH_COL + j
    cl = get_column_letter(col)
    top = HC_ROLE_START_ROW
    bot = HC_TOTAL_ROW - 1
    c = hc.cell(row=HC_TOTAL_ROW, column=col, value=f"=SUM({cl}{top}:{cl}{bot})")
    c.font = Font(bold=True)
    c.number_format = "#,##0"
    c.fill = PatternFill("solid", fgColor=LIGHT)

hc.freeze_panes = "E3"
autosize(hc, {"A": 24, "B": 14, "C": 12, "D": 12})
for j in range(len(MONTHS_FCST)):
    hc.column_dimensions[get_column_letter(HC_FIRST_MONTH_COL + j)].width = 10
print("Headcount sheet built. Total row:", HC_TOTAL_ROW)

# =====================================================================
# SHEET: Income  (actuals rows 2-25 hardcoded facts; forecast rows 26-61 formulas)
# =====================================================================
inc = wb.create_sheet("Income")
inc.sheet_view.showGridLines = False
INC_HEADERS = ["Date", "Revenue", "COGS", "Gross Profit", "Operating Expenses", "EBITDA",
               "Depreciation", "EBIT", "Interest", "EBT", "Tax", "Net Income",
               "Distribution Cost", "Payroll", "Other SG&A"]
header_row(inc, 1, INC_HEADERS)

FIRST_HIST_ROW = 2
FIRST_FCST_ROW = FIRST_HIST_ROW + 24  # 26
LAST_FCST_ROW = FIRST_FCST_ROW + 36 - 1  # 61

# --- historical actuals (facts, untouched) ---
for i, row in enumerate(inc_hist):
    r = FIRST_HIST_ROW + i
    date_val = MONTHS_HIST[i]
    inc.cell(row=r, column=1, value=date_val).number_format = DATEFMT
    for c_idx, val in enumerate(row[1:12], start=2):
        cell = inc.cell(row=r, column=c_idx, value=val)
        cell.number_format = "#,##0"
    # components M:O left blank for actuals (breakdown not available in source)

# --- forecast, fully formula driven ---
E = DRV_ROW  # shorthand
for i, m in enumerate(MONTHS_FCST):
    r = FIRST_FCST_ROW + i
    p = r - 1  # prior row
    inc.cell(row=r, column=1, value=m).number_format = DATEFMT
    # Revenue
    inc.cell(row=r, column=2, value=f"=B{p}*(1+Drivers!$E${E['vol_growth']})*(1+Drivers!$E${E['price_chg']})")
    # COGS
    inc.cell(row=r, column=3, value=f"=B{r}*(1-Drivers!$E${E['gm']})")
    # Gross Profit
    inc.cell(row=r, column=4, value=f"=B{r}-C{r}")
    # Distribution cost component (col M)
    inc.cell(row=r, column=13, value=f"=B{r}*Drivers!$E${E['dist_cost']}")
    # Payroll component (col N) -> Headcount total row, same month column
    hc_col = get_column_letter(HC_FIRST_MONTH_COL + i)
    inc.cell(row=r, column=14, value=f"=Headcount!{hc_col}${HC_TOTAL_ROW}")
    # Other SG&A component (col O)
    if i == 0:
        inc.cell(row=r, column=15, value=f"=Drivers!$E${E['sga_base']}")
    else:
        inc.cell(row=r, column=15, value=f"=O{p}*(1+Drivers!$E${E['sga_growth']})")
    # Operating Expenses = sum of components
    inc.cell(row=r, column=5, value=f"=M{r}+N{r}+O{r}")
    # EBITDA
    inc.cell(row=r, column=6, value=f"=D{r}-E{r}")
    # Depreciation
    inc.cell(row=r, column=7, value=f"=Drivers!$E${E['depr']}")
    # EBIT
    inc.cell(row=r, column=8, value=f"=F{r}-G{r}")
    # Interest — on PRIOR month total debt balance (no circularity)
    inc.cell(row=r, column=9, value=f"=(Balance!$I${p}+Balance!$J${p})*Drivers!$E${E['int_rate']}/12")
    # EBT
    inc.cell(row=r, column=10, value=f"=H{r}-I{r}")
    # Tax
    inc.cell(row=r, column=11, value=f"=J{r}*Drivers!$E${E['tax_rate']}")
    # Net Income
    inc.cell(row=r, column=12, value=f"=J{r}-K{r}")
    for c_idx in range(2, 16):
        inc.cell(row=r, column=c_idx).number_format = "#,##0"

inc.freeze_panes = "B2"
autosize(inc, {get_column_letter(i): 13 for i in range(1, 16)})
inc.column_dimensions["A"].width = 11
print(f"Income sheet built. hist rows {FIRST_HIST_ROW}-{FIRST_HIST_ROW+23}, fcst rows {FIRST_FCST_ROW}-{LAST_FCST_ROW}")

# =====================================================================
# SHEET: Cashflow  (forecast only, Jan-2026 -> Dec-2028; rows 2-37)
# Row cr maps to Income/Balance row br = cr + 24
# =====================================================================
cf = wb.create_sheet("Cashflow")
cf.sheet_view.showGridLines = False
CF_HEADERS = ["Month", "Beginning Cash", "Net Income", "+ Depreciation", "- Inc. in Receivables",
              "- Inc. in Inventory", "+ Inc. in Payables", "Cash from Operations", "CapEx",
              "Cash from Investing", "ST Debt Draw", "LT Debt Draw", "Dividends Paid",
              "Cash from Financing", "Net Change in Cash", "Ending Cash"]
header_row(cf, 1, CF_HEADERS)

CF_FIRST_ROW = 2
CF_LAST_ROW = CF_FIRST_ROW + 36 - 1  # 37

for i in range(36):
    cr = CF_FIRST_ROW + i
    br = cr + 24
    pbr = br - 1
    cf.cell(row=cr, column=1, value=f"=Income!A{br}").number_format = DATEFMT
    cf.cell(row=cr, column=2, value=f"=Balance!$B${pbr}")           # Beginning Cash
    cf.cell(row=cr, column=3, value=f"=Income!$L${br}")              # Net Income
    cf.cell(row=cr, column=4, value=f"=Income!$G${br}")              # + Depreciation
    cf.cell(row=cr, column=5, value=f"=-(Balance!$C${br}-Balance!$C${pbr})")  # -ΔAR
    cf.cell(row=cr, column=6, value=f"=-(Balance!$D${br}-Balance!$D${pbr})")  # -ΔInv
    cf.cell(row=cr, column=7, value=f"=(Balance!$H${br}-Balance!$H${pbr})")   # +ΔAP
    cf.cell(row=cr, column=8, value=f"=SUM(C{cr}:G{cr})")            # CFO
    cf.cell(row=cr, column=9, value=f"=-Drivers!$E${DRV_ROW['capex']}")       # CapEx
    cf.cell(row=cr, column=10, value=f"=I{cr}")                      # CFI
    cf.cell(row=cr, column=11, value=f"=Drivers!$E${DRV_ROW['st_draw']}")     # ST draw
    cf.cell(row=cr, column=12, value=f"=Drivers!$E${DRV_ROW['lt_draw']}")     # LT draw
    cf.cell(row=cr, column=13, value=f"=-(Income!$L${br}*Drivers!$E${DRV_ROW['div_payout']})")  # Dividends
    cf.cell(row=cr, column=14, value=f"=SUM(K{cr}:M{cr})")           # CFF
    cf.cell(row=cr, column=15, value=f"=H{cr}+J{cr}+N{cr}")          # Net change
    cf.cell(row=cr, column=16, value=f"=B{cr}+O{cr}")                # Ending cash
    for c_idx in range(2, 17):
        cf.cell(row=cr, column=c_idx).number_format = "#,##0"

# Column Q: plain (non-array) ABS() cash-tie diff per row — Balance!Cash for the same
# calendar month vs. this row's Ending Cash. Read directly by the Dashboard's MAX().
cf.cell(row=1, column=17, value="Abs Cash-Tie Diff").font = h1_font
cf.cell(row=1, column=17).fill = h1_fill
cf.cell(row=1, column=17).border = box
for i in range(36):
    cr = CF_FIRST_ROW + i
    br = cr + 24
    cf.cell(row=cr, column=17, value=f"=ABS(Balance!$B${br}-P{cr})").number_format = "#,##0.00"

cf.freeze_panes = "B2"
autosize(cf, {get_column_letter(i): 15 for i in range(1, 18)})
cf.column_dimensions["A"].width = 11
print(f"Cashflow sheet built. rows {CF_FIRST_ROW}-{CF_LAST_ROW}")

# =====================================================================
# SHEET: Balance  (actuals rows 2-25 hardcoded facts; forecast rows 26-61 formulas)
# =====================================================================
bal = wb.create_sheet("Balance")
bal.sheet_view.showGridLines = False
BAL_HEADERS = ["Date", "Cash", "Receivables", "Inventory", "Total Current Assets", "PP&E (net)",
               "Total Assets", "Payables", "Short-term Debt", "Long-term Debt", "Total Liabilities",
               "Equity", "Total Liabilities & Equity", "Check (Assets - L&E)"]
header_row(bal, 1, BAL_HEADERS)

for i, row in enumerate(bal_hist):
    r = FIRST_HIST_ROW + i
    date_val = MONTHS_HIST[i]
    bal.cell(row=r, column=1, value=date_val).number_format = DATEFMT
    for c_idx, val in enumerate(row[1:13], start=2):
        bal.cell(row=r, column=c_idx, value=val).number_format = "#,##0"
    # Check column (N) as FORMULA for every row, incl. historicals, for a consistent audit trail
    bal.cell(row=r, column=14, value=f"=G{r}-M{r}").number_format = "#,##0.00"

for i in range(36):
    r = FIRST_FCST_ROW + i
    p = r - 1
    cr = (r - 24)  # matching Cashflow row
    bal.cell(row=r, column=1, value=MONTHS_FCST[i]).number_format = DATEFMT
    bal.cell(row=r, column=2, value=f"=Cashflow!$P${cr}")                       # Cash = CF ending cash
    bal.cell(row=r, column=3, value=f"=Income!$B${r}*Drivers!$E${DRV_ROW['ar_pct']}")   # Receivables
    bal.cell(row=r, column=4, value=f"=Income!$C${r}*Drivers!$E${DRV_ROW['inv_pct']}")  # Inventory
    bal.cell(row=r, column=5, value=f"=B{r}+C{r}+D{r}")                         # Total Current Assets
    bal.cell(row=r, column=6, value=f"=F{p}+Drivers!$E${DRV_ROW['capex']}-Income!$G${r}")  # PP&E net
    bal.cell(row=r, column=7, value=f"=E{r}+F{r}")                              # Total Assets
    bal.cell(row=r, column=8, value=f"=Income!$C${r}*Drivers!$E${DRV_ROW['ap_pct']}")   # Payables
    bal.cell(row=r, column=9, value=f"=I{p}+Drivers!$E${DRV_ROW['st_draw']}")   # ST Debt
    bal.cell(row=r, column=10, value=f"=J{p}+Drivers!$E${DRV_ROW['lt_draw']}")  # LT Debt
    bal.cell(row=r, column=11, value=f"=H{r}+I{r}+J{r}")                        # Total Liabilities
    bal.cell(row=r, column=12, value=f"=L{p}+Income!$L${r}-(Income!$L${r}*Drivers!$E${DRV_ROW['div_payout']})")  # Equity
    bal.cell(row=r, column=13, value=f"=K{r}+L{r}")                             # Total L&E
    bal.cell(row=r, column=14, value=f"=G{r}-M{r}")                             # Check
    for c_idx in range(2, 14):
        bal.cell(row=r, column=c_idx).number_format = "#,##0"
    bal.cell(row=r, column=14).number_format = "#,##0.00"

# Column O: plain (non-array) ABS() of the check, one formula per row — this is what the
# Dashboard MAX() reads, so no SUMPRODUCT/array-formula trickery is needed anywhere.
bal.cell(row=1, column=15, value="Abs Check").font = h1_font
bal.cell(row=1, column=15).fill = h1_fill
bal.cell(row=1, column=15).border = box
for r in range(FIRST_HIST_ROW, LAST_FCST_ROW + 1):
    bal.cell(row=r, column=15, value=f"=ABS(N{r})").number_format = "#,##0.00"

bal.freeze_panes = "B2"
autosize(bal, {get_column_letter(i): 14 for i in range(1, 16)})
bal.column_dimensions["A"].width = 11
print(f"Balance sheet built. hist rows 2-25, fcst rows {FIRST_FCST_ROW}-{LAST_FCST_ROW}")

# =====================================================================
# SHEET: ScenarioCalc  (independent parallel Revenue/EBITDA calc for
# all three scenarios simultaneously, referencing Drivers Base/Exp/Down
# columns directly — this is what feeds the Dashboard scenario bars,
# so the comparison always shows all 3 scenarios regardless of which
# one is "Active" for the main 3-statement model.)
# =====================================================================
sc = wb.create_sheet("ScenarioCalc")
sc.sheet_view.showGridLines = False
SC_HEADERS = ["Month", "Base Revenue", "Base OtherSGA", "Base EBITDA",
              "Expansion Revenue", "Expansion OtherSGA", "Expansion EBITDA",
              "Downside Revenue", "Downside OtherSGA", "Downside EBITDA"]
header_row(sc, 1, SC_HEADERS)

SCEN_COLS = {"Base": "B", "Expansion": "C", "Downside": "D"}  # Drivers columns
OUT_COLS = {"Base": ("B", "C", "D"), "Expansion": ("E", "F", "G"), "Downside": ("H", "I", "J")}

for i in range(36):
    r = 2 + i
    br = r + 24
    p = r - 1
    sc.cell(row=r, column=1, value=f"=Income!A{br}").number_format = DATEFMT
    for scen, drv_col in SCEN_COLS.items():
        rev_col, sga_col, ebitda_col = OUT_COLS[scen]
        if i == 0:
            rev_formula = (f"=Income!$B${FIRST_FCST_ROW-1}*(1+Drivers!${drv_col}${DRV_ROW['vol_growth']})"
                            f"*(1+Drivers!${drv_col}${DRV_ROW['price_chg']})")
            sga_formula = f"=Drivers!${drv_col}${DRV_ROW['sga_base']}"
        else:
            rev_formula = (f"={rev_col}{p}*(1+Drivers!${drv_col}${DRV_ROW['vol_growth']})"
                            f"*(1+Drivers!${drv_col}${DRV_ROW['price_chg']})")
            sga_formula = f"={sga_col}{p}*(1+Drivers!${drv_col}${DRV_ROW['sga_growth']})"
        hc_col = get_column_letter(HC_FIRST_MONTH_COL + i)
        ebitda_formula = (f"={rev_col}{r}*(Drivers!${drv_col}${DRV_ROW['gm']}-Drivers!${drv_col}${DRV_ROW['dist_cost']})"
                           f"-Headcount!{hc_col}${HC_TOTAL_ROW}-{sga_col}{r}")
        sc[f"{rev_col}{r}"] = rev_formula
        sc[f"{sga_col}{r}"] = sga_formula
        sc[f"{ebitda_col}{r}"] = ebitda_formula
    for c_idx in range(2, 11):
        sc.cell(row=r, column=c_idx).number_format = "#,##0"

sc.freeze_panes = "B2"
autosize(sc, {get_column_letter(i): 16 for i in range(1, 11)})
print("ScenarioCalc sheet built (rows 2-37 = Jan-2026..Dec-2028 for all 3 scenarios).")

# =====================================================================
# SHEET: Dashboard  (executive, formula-linked, scenario-aware)
# =====================================================================
db = wb.create_sheet("Dashboard")
db.sheet_view.showGridLines = False

db["A1"] = "Executive Dashboard"
db["A1"].font = Font(name="Calibri", size=18, bold=True, color=NAVY)
db.merge_cells("A1:H1")
db["A2"] = '="Active Scenario:  "&CHOOSE(Drivers!$B$3,"Base","Expansion","Downside")&"   |   Year 5 = FY2028"'
db["A2"].font = Font(size=11, italic=True, color=GREY)
db.merge_cells("A2:H2")

# ---- Year row index map (Income/Balance sheet row ranges by calendar year) ----
YEAR_ROWS = {2024: (2, 13), 2025: (14, 25), 2026: (26, 37), 2027: (38, 49), 2028: (50, 61)}
Y5_START, Y5_END = YEAR_ROWS[2028]

# ---- KPI cards (row 4-7) ----
kpi_specs = [
    ("Total Revenue (Year 5)", f"=SUM(Income!B{Y5_START}:B{Y5_END})", "#,##0",
     f'="Driver: "&Drivers!F{DRV_ROW["vol_growth"]}'),
    ("EBITDA (Year 5)", f"=SUM(Income!F{Y5_START}:F{Y5_END})", "#,##0",
     f'="Driver: "&Drivers!F{DRV_ROW["gm"]}'),
    ("Cash (Year 5, Dec-28)", f"=Balance!B{Y5_END}", "#,##0",
     f'="Driver: "&Drivers!F{DRV_ROW["capex"]}'),
    ("Net Margin (Year 5)", f"=SUM(Income!L{Y5_START}:L{Y5_END})/SUM(Income!B{Y5_START}:B{Y5_END})", "0.0%",
     f'="Driver: "&Drivers!F{DRV_ROW["dist_cost"]}'),
]
kpi_col_start = 1
for i, (label, formula, fmt, note_formula) in enumerate(kpi_specs):
    c0 = kpi_col_start + i * 2
    c1 = c0 + 1
    l0 = get_column_letter(c0)
    l1 = get_column_letter(c1)
    db.merge_cells(f"{l0}4:{l1}4")
    lbl = db.cell(row=4, column=c0, value=label)
    lbl.font = kpi_lbl_font
    lbl.fill = kpi_fill
    lbl.alignment = Alignment(horizontal="center", vertical="center")
    db.merge_cells(f"{l0}5:{l1}6")
    val = db.cell(row=5, column=c0, value=formula)
    val.font = kpi_val_font
    val.number_format = fmt
    val.alignment = Alignment(horizontal="center", vertical="center")
    val.border = box
    db.merge_cells(f"{l0}7:{l1}7")
    nt = db.cell(row=7, column=c0, value=note_formula)
    nt.font = note_font
    nt.alignment = Alignment(horizontal="center", wrap_text=True)

# ---- Error checks (rows 9-13), always visible, no scrolling ----
db["A9"] = "Error Checks"
db["A9"].font = sec_font
db.merge_cells("A9:H9")

db["A10"] = "Balance Sheet Check (max |Assets − L&E| across forecast)"
db["A10"].font = label_font
db["C10"] = f"=MAX(Balance!O{FIRST_FCST_ROW}:O{LAST_FCST_ROW})"
db["C10"].number_format = "#,##0.00"
db["D10"] = '=IF(C10<0.01,"OK","ERROR")'
db["D10"].font = Font(bold=True)

db["A11"] = "Cash Tie (Balance Cash vs. Cash Flow ending cash, max |diff|)"
db["A11"].font = label_font
db["C11"] = f"=MAX(Cashflow!Q{CF_FIRST_ROW}:Q{CF_LAST_ROW})"
db["C11"].number_format = "#,##0.00"
db["D11"] = '=IF(C11<0.01,"OK","ERROR")'
db["D11"].font = Font(bold=True)

db["A12"] = "Formula Integrity (no #REF!/#DIV!/circular-reference errors detected)"
db["A12"].font = label_font
db["C12"] = (f'=IF(AND(ISNUMBER(Balance!N{LAST_FCST_ROW}),ISNUMBER(Cashflow!P{CF_LAST_ROW}),'
             f'ISNUMBER(Income!L{LAST_FCST_ROW})),"OK","ERROR")')
db["D12"] = "See design note: interest uses prior-period debt; Cash = CF ending balance only."
db["D12"].font = note_font

db.freeze_panes = "A2"

# ---- Helper / supporting calculation tables (columns N:R), formula-linked ----
db["N1"] = "Supporting Calculations (formula-linked; source for charts below)"
db["N1"].font = sec_font
db.merge_cells("N1:Q1")

header_row(db, 2, ["Year", "Revenue", "EBITDA"], start_col=14)
yr_row = 3
for yr in (2024, 2025, 2026, 2027, 2028):
    y0, y1 = YEAR_ROWS[yr]
    db.cell(row=yr_row, column=14, value=yr)
    db.cell(row=yr_row, column=15, value=f"=SUM(Income!B{y0}:B{y1})").number_format = "#,##0"
    db.cell(row=yr_row, column=16, value=f"=SUM(Income!F{y0}:F{y1})").number_format = "#,##0"
    yr_row += 1
ANNUAL_LAST_ROW = yr_row - 1  # 7

db["N9"] = "Scenario Comparison — Year 5 (FY2028)"
db["N9"].font = sec_font
db.merge_cells("N9:P9")
header_row(db, 10, ["Scenario", "Revenue Y5", "EBITDA Y5"], start_col=14)
SCEN_ROWS_SC = (26, 37)  # ScenarioCalc rows for 2028
scen_defs = [("Base", "B", "D"), ("Expansion", "E", "G"), ("Downside", "H", "J")]
scr = 11
for name, rev_col, ebitda_col in scen_defs:
    db.cell(row=scr, column=14, value=name)
    db.cell(row=scr, column=15, value=f"=SUM(ScenarioCalc!{rev_col}{SCEN_ROWS_SC[0]}:{rev_col}{SCEN_ROWS_SC[1]})").number_format = "#,##0"
    db.cell(row=scr, column=16, value=f"=SUM(ScenarioCalc!{ebitda_col}{SCEN_ROWS_SC[0]}:{ebitda_col}{SCEN_ROWS_SC[1]})").number_format = "#,##0"
    scr += 1
SCEN_TABLE_LAST_ROW = scr - 1  # 13

autosize(db, {get_column_letter(i): 15 for i in range(1, 17)})
db.column_dimensions["A"].width = 55

# ---- Error badges: red text if any check says "ERROR" ----
for cell_ref in ("D10", "D11", "C12"):
    db.conditional_formatting.add(
        cell_ref,
        CellIsRule(operator="equal", formula=['"ERROR"'], font=Font(color=RED, bold=True))
    )
    db.conditional_formatting.add(
        cell_ref,
        CellIsRule(operator="equal", formula=['"OK"'], font=Font(color="1E7B34", bold=True))
    )

# ---- Charts (Excel-native, reference formula cells only) ----
rev_chart = LineChart()
rev_chart.title = "Revenue — 5 Year Trend (2024–2028)"
rev_chart.style = 10
rev_chart.y_axis.title = "Revenue ($)"
rev_chart.x_axis.title = "Year"
rev_chart.height, rev_chart.width = 8, 16
data = Reference(db, min_col=15, min_row=2, max_row=ANNUAL_LAST_ROW)
cats = Reference(db, min_col=14, min_row=3, max_row=ANNUAL_LAST_ROW)
rev_chart.add_data(data, titles_from_data=True)
rev_chart.set_categories(cats)
db.add_chart(rev_chart, "A15")

ebitda_chart = LineChart()
ebitda_chart.title = "EBITDA — 5 Year Trend (2024–2028)"
ebitda_chart.style = 12
ebitda_chart.y_axis.title = "EBITDA ($)"
ebitda_chart.x_axis.title = "Year"
ebitda_chart.height, ebitda_chart.width = 8, 16
data2 = Reference(db, min_col=16, min_row=2, max_row=ANNUAL_LAST_ROW)
ebitda_chart.add_data(data2, titles_from_data=True)
ebitda_chart.set_categories(cats)
db.add_chart(ebitda_chart, "A32")

scen_chart = BarChart()
scen_chart.type = "col"
scen_chart.grouping = "clustered"
scen_chart.title = "Scenario Comparison — Year 5 (FY2028): Base vs Expansion vs Downside"
scen_chart.style = 11
scen_chart.y_axis.title = "$"
scen_chart.height, scen_chart.width = 9, 16
sdata = Reference(db, min_col=15, max_col=16, min_row=10, max_row=SCEN_TABLE_LAST_ROW)
scats = Reference(db, min_col=14, min_row=11, max_row=SCEN_TABLE_LAST_ROW)
scen_chart.add_data(sdata, titles_from_data=True)
scen_chart.set_categories(scats)
db.add_chart(scen_chart, "A49")

print("Dashboard charts added (Revenue trend, EBITDA trend, Scenario comparison).")

# ---------------------------------------------------------------- order & save
order = ["Dashboard", "Drivers", "Headcount", "Income", "Balance", "Cashflow", "ScenarioCalc"]
wb._sheets = [wb[name] for name in order]
wb.active = 0
for name, color in zip(order, [NAVY, "FFC000", "7F7F7F", "2E75B6", "2E75B6", "2E75B6", "7F7F7F"]):
    wb[name].sheet_properties.tabColor = color

wb.save(OUT)
print("Saved workbook to:", OUT)
