"""Build the generic full-service restaurant P&L model (Excel, live formulas).

Sheets: README, Assumptions, Benchmarks, PL_Monthly, PL_Summary, Scenarios, Sensitivity.
Benchmarks come from clean/benchmark_latest_year.csv (SEC 10-K data).
Run from the project folder:  python scripts/build_excel_model.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "model" / "Restaurant_PL_Model.xlsx"
OUT.parent.mkdir(exist_ok=True)

F = "Arial"
BLUE_IN = Font(name=F, color="0000FF")
GREEN = Font(name=F, color="008000")
BLACK = Font(name=F)
BOLD = Font(name=F, bold=True)
TITLE = Font(name=F, bold=True, size=14, color="1F4E79")
HDR = Font(name=F, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="1F4E79")
YELLOW = PatternFill("solid", fgColor="FFFF00")
SECTION = PatternFill("solid", fgColor="D9E2EF")
thin = Side(style="thin", color="BFBFBF")
TOP = Border(top=Side(style="thin", color="404040"))
USD = '$#,##0;($#,##0);"-"'
USD2 = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
MULT = '0.00'

wb = Workbook()

def setw(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def put(ws, ref, value, font=BLACK, fmt=None, fill=None, bold=False, align=None):
    c = ws[ref]
    c.value = value
    c.font = Font(name=F, bold=bold or font.bold, color=font.color, size=font.size)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    return c

def header_row(ws, row, labels, start_col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lab)
        c.font = HDR
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ============================================================ README
ws = wb.active
ws.title = "README"
setw(ws, {"A": 110})
lines = [
    ("Restaurant P&L Model: generic full-service restaurant", TITLE),
    ("Built by Brandon Means. Change the blue inputs on the Assumptions sheet and every sheet recalculates.", BLACK),
    ("", BLACK),
    ("How to use", BOLD),
    ("1. Assumptions: blue numbers are inputs. Yellow cells are the key levers (average check, table turns, food cost, labor hours).", BLACK),
    ("2. PL_Monthly: month-by-month P&L built from the assumptions, including seasonality.", BLACK),
    ("3. PL_Summary: annual P&L with each cost line compared against public restaurant chains, plus the break-even point.", BLACK),
    ("4. Scenarios: downside / base / upside cases side by side. Edit the blue downside and upside inputs.", BLACK),
    ("5. Sensitivity: restaurant margin for every combination of food cost % and average check.", BLACK),
    ("6. Benchmarks: restaurant-level P&L of 9 public chains from their latest 10-K filings (SEC EDGAR).", BLACK),
    ("", BLACK),
    ("Color code", BOLD),
    ("Blue text = hardcoded input you can change · Black text = formula · Green text = link to another sheet · Yellow fill = key assumption", BLACK),
    ("", BLACK),
    ("What 'restaurant-level profit' means", BOLD),
    ("Sales minus food & beverage, labor, occupancy and other restaurant operating costs, before corporate overhead (G&A), depreciation, interest and taxes. "
     "This is the same line public chains report as 'restaurant margin' or 'restaurant-level operating margin'.", BLACK),
    ("", BLACK),
    ("Default inputs", BOLD),
    ("The defaults describe a 150-seat casual dining restaurant and were chosen so the cost structure lands near the median of the public chains on the "
     "Benchmarks sheet. They are illustrative assumptions, not data from any single restaurant. Replace them with real numbers for an actual location.", BLACK),
    ("", BLACK),
    ("Sources", BOLD),
    ("Benchmarks: company 10-K income statements from SEC EDGAR (sec.gov), restaurant sales and restaurant-level costs, latest fiscal year (FY2025 or FY2026).", BLACK),
    ("Project and code: github.com/brandonlmeans/restaurant-pl-benchmarking", BLACK),
]
for i, (t, f) in enumerate(lines, start=1):
    c = ws.cell(row=i, column=1, value=t)
    c.font = Font(name=F, bold=f.bold, size=f.size, color=f.color)
    c.alignment = Alignment(wrap_text=True, vertical="top")

# ============================================================ Assumptions
A = wb.create_sheet("Assumptions")
setw(A, {"A": 46, "B": 14, "C": 62})
put(A, "A1", "Assumptions (change the blue cells)", TITLE)
put(A, "A2", "Blue = input · Yellow = key lever · All money in US dollars", BLACK)
header_row(A, 3, ["Input", "Value", "Notes"])

inputs = [  # row, label, value, fmt, note, key
    ("Revenue", None),
    (5, "Seats", 150, NUM, "Dining room plus bar seats.", False),
    (6, "Table turns (covers per seat per open day)", 1.8, '0.00', "Average across lunch and dinner. 1.5 to 2.5 is common for casual dining.", True),
    (7, "Average check per cover ($)", 32, USD2, "Food and beverage sales per guest, before tax and tip.", True),
    (8, "Operating days per year", 360, NUM, "Closed about 5 holidays a year.", False),
    ("Cost of sales", None),
    (11, "Food & beverage cost (% of sales)", 0.28, PCT, "Benchmark median for the public chains is shown on PL_Summary.", True),
    ("Labor", None),
    (14, "Hourly labor hours per open day (average month)", 110, NUM, "Total FOH + BOH hours scheduled per day. Scales with the seasonality multiplier.", True),
    (15, "Average hourly wage paid by the restaurant ($)", 17, USD2, "Blended across tipped and non-tipped staff; tipped servers are paid a lower base wage.", False),
    (16, "Payroll taxes & benefits (% of hourly wages)", 0.20, PCT, "Employer payroll taxes, workers' comp, health and other benefits.", False),
    (17, "Management salaries per year ($)", 220000, USD, "General manager, kitchen manager and assistant managers, including their taxes and benefits.", False),
    ("Occupancy & other operating", None),
    (20, "Rent per month ($)", 22000, USD, "Base rent plus common area charges.", False),
    (21, "Other fixed costs per month ($)", 12000, USD, "Utilities, insurance, maintenance contracts, software, licenses.", False),
    (22, "Other variable operating costs (% of sales)", 0.10, PCT, "Supplies, card fees, repairs, marketing, delivery fees, linens.", False),
]
r = 4
for item in inputs:
    if item[1] is None:
        c = A.cell(row=r, column=1, value=item[0])
        c.font = BOLD
        for col in range(1, 4):
            A.cell(row=r, column=col).fill = SECTION
        r += 1
        continue
    row, label, val, fmt, note, key = item
    r = row
    put(A, f"A{r}", label)
    put(A, f"B{r}", val, BLUE_IN, fmt, YELLOW if key else None)
    put(A, f"C{r}", note)
    A[f"C{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    r += 1

# Seasonality block
put(A, "A24", "Seasonality", BOLD)
for col in range(1, 15):
    A.cell(row=24, column=col).fill = SECTION
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
days = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
put(A, "A25", "Month")
put(A, "A26", "Sales multiplier (1.00 = average month)")
put(A, "A27", "Days in month")
for i, m in enumerate(months):
    col = get_column_letter(2 + i)
    put(A, f"{col}25", m, BOLD, align="center")
    put(A, f"{col}26", 1.0, BLUE_IN, MULT, align="center")
    put(A, f"{col}27", days[i], BLUE_IN, NUM, align="center")
    A.column_dimensions[col].width = max(A.column_dimensions[col].width or 0, 9)
A.column_dimensions["B"].width = 14
put(A, "A28", "Average multiplier (check)")
put(A, "B28", "=AVERAGE(B26:M26)", BLACK, MULT)
put(A, "C28", "Keep the average near 1.00 so annual sales match seats x turns x check x days.")
A["C28"].alignment = Alignment(wrap_text=False)
A["B6"].comment = Comment("Key lever. Covers per seat per open day.", "Brandon Means")
A["B26"].comment = Comment("Set a busy-season month above 1.00 and slow months below 1.00 to model seasonality.", "Brandon Means")

# ============================================================ Benchmarks
B = wb.create_sheet("Benchmarks")
bm = pd.read_csv(ROOT / "clean" / "benchmark_latest_year.csv")
setw(B, {"A": 34, "B": 16, "C": 10, "D": 16, "E": 12, "F": 12, "G": 14, "H": 12, "I": 12})
put(B, "A1", "Public restaurant chain benchmarks (latest fiscal year)", TITLE)
put(B, "A2", "Restaurant-level costs as % of restaurant sales. Source: company 10-K income statements, SEC EDGAR. Values are data, not inputs.", BLACK)
header_row(B, 4, ["Company", "Segment", "Fiscal year", "Restaurant sales ($mm)", "Food & bev", "Labor",
                  "Occupancy & other", "Prime cost", "Restaurant margin"])
for i, rw in enumerate(bm.itertuples(), start=5):
    put(B, f"A{i}", rw.company)
    put(B, f"B{i}", rw.segment)
    put(B, f"C{i}", str(int(rw.fiscal_year)), align="center")
    put(B, f"D{i}", float(rw.restaurant_sales), BLUE_IN, USD)
    put(B, f"E{i}", round(rw.food_beverage_pct / 100, 4), BLUE_IN, PCT)
    put(B, f"F{i}", round(rw.labor_pct / 100, 4), BLUE_IN, PCT)
    put(B, f"G{i}", round(rw.occupancy_other_pct / 100, 4), BLUE_IN, PCT)
    put(B, f"H{i}", f"=E{i}+F{i}", BLACK, PCT)
    put(B, f"I{i}", f"=1-H{i}-G{i}", BLACK, PCT)
last = 4 + len(bm)
stats = [("25th percentile", "QUARTILE({r},1)"), ("Median", "MEDIAN({r})"), ("75th percentile", "QUARTILE({r},3)")]
for j, (lab, f) in enumerate(stats):
    row = last + 2 + j
    put(B, f"A{row}", lab, BOLD)
    for col in "EFGHI":
        put(B, f"{col}{row}", "=" + f.format(r=f"{col}5:{col}{last}"), BOLD, PCT)
B_Q1, B_MED, B_Q3 = last + 2, last + 3, last + 4
put(B, f"A{last + 6}", "Darden excludes marketing from restaurant-level costs. Fiscal years end in May (Darden) and June (Brinker).")

# ============================================================ PL_Monthly
M = wb.create_sheet("PL_Monthly")
setw(M, {"A": 40})
for i in range(2, 16):
    M.column_dimensions[get_column_letter(i)].width = 12
put(M, "A1", "Monthly P&L ($)", TITLE)
put(M, "A2", "All values are formulas driven by the Assumptions sheet.", BLACK)
header_row(M, 4, ["Line"] + months + ["Year"])
rows_m = {}
def mrow(row, label, formula_for_col, fmt, total="sum", bold=False, border=False):
    rows_m[label] = row
    put(M, f"A{row}", label, BOLD if bold else BLACK)
    for i in range(12):
        col = get_column_letter(2 + i)
        c = put(M, f"{col}{row}", formula_for_col(col, i), GREEN if formula_for_col.__name__ == "link" else BLACK, fmt, bold=bold)
        if border:
            c.border = TOP
    tc = put(M, f"N{row}", None, BLACK, fmt, bold=True)
    if total == "sum":
        tc.value = f"=SUM(B{row}:M{row})"
    elif total:
        tc.value = total
    if border:
        tc.border = TOP
        M[f"A{row}"].border = TOP

def link(col, i):
    return f"=Assumptions!{col}26"
mrow(5, "Open days", lambda col, i: f"=Assumptions!{col}27*Assumptions!$B$8/365", NUM1)
mrow(6, "Seasonality multiplier", link, MULT, total=None)
mrow(7, "Covers (guests)", lambda col, i: f"=Assumptions!$B$5*Assumptions!$B$6*{col}5*{col}6", NUM)
mrow(8, "Sales", lambda col, i: f"={col}7*Assumptions!$B$7", USD, bold=True)
put(M, "A9", "Restaurant costs", BOLD)
mrow(10, "Food & beverage", lambda col, i: f"={col}8*Assumptions!$B$11", USD)
mrow(11, "Hourly wages", lambda col, i: f"=Assumptions!$B$14*{col}6*{col}5*Assumptions!$B$15", USD)
mrow(12, "Payroll taxes & benefits", lambda col, i: f"={col}11*Assumptions!$B$16", USD)
mrow(13, "Management salaries", lambda col, i: "=Assumptions!$B$17/12", USD)
mrow(14, "Total labor", lambda col, i: f"=SUM({col}11:{col}13)", USD, bold=True)
mrow(15, "Rent", lambda col, i: "=Assumptions!$B$20", USD)
mrow(16, "Other fixed costs", lambda col, i: "=Assumptions!$B$21", USD)
mrow(17, "Other variable operating costs", lambda col, i: f"={col}8*Assumptions!$B$22", USD)
mrow(18, "Total occupancy & other operating", lambda col, i: f"=SUM({col}15:{col}17)", USD, bold=True)
mrow(19, "Total restaurant costs", lambda col, i: f"={col}10+{col}14+{col}18", USD, bold=True, border=True)
mrow(20, "Restaurant-level profit", lambda col, i: f"={col}8-{col}19", USD, bold=True)
mrow(21, "Restaurant margin (% of sales)", lambda col, i: f"=IF({col}8=0,0,{col}20/{col}8)", PCT, total="=IF(N8=0,0,N20/N8)", bold=True)
mrow(22, "Prime cost (food + labor, % of sales)", lambda col, i: f"=IF({col}8=0,0,({col}10+{col}14)/{col}8)", PCT, total="=IF(N8=0,0,(N10+N14)/N8)")
put(M, "A24", "Weighted open days (open days x multiplier)")
put(M, "N24", "=SUMPRODUCT(B5:M5,B6:M6)", BLACK, NUM1)
for col in "BCDEFGHIJKLM":
    M[f"{col}6"].font = GREEN
M.freeze_panes = "B5"

ch = BarChart()
ch.type = "col"
ch.grouping = "clustered"
ch.title = "Monthly sales and restaurant-level profit"
ch.y_axis.title = "$"
ch.y_axis.numFmt = '$#,##0'
data = Reference(M, min_col=1, max_col=13, min_row=8, max_row=8)
data2 = Reference(M, min_col=1, max_col=13, min_row=20, max_row=20)
ch.add_data(data, from_rows=True, titles_from_data=True)
ch.add_data(data2, from_rows=True, titles_from_data=True)
ch.set_categories(Reference(M, min_col=2, max_col=13, min_row=4, max_row=4))
ch.height, ch.width = 8, 22
ch.roundedCorners = False
ch.legend.position = "b"
ch.legend.overlay = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
M.add_chart(ch, "A27")

# ============================================================ PL_Summary
S = wb.create_sheet("PL_Summary")
setw(S, {"A": 40, "B": 15, "C": 12, "D": 14, "E": 14, "F": 14, "G": 24})
put(S, "A1", "Annual P&L vs public restaurant chains", TITLE)
put(S, "A2", "Annual totals from PL_Monthly. Benchmark columns are the 25th percentile, median and 75th percentile of the 9 chains on the Benchmarks sheet.", BLACK)
header_row(S, 4, ["Line", "Annual ($)", "% of sales", "Chains: 25th pct", "Chains: median", "Chains: 75th pct", "Vs. typical range"])
summary = [  # label, monthly row, benchmark col
    ("Sales", 8, None),
    ("Food & beverage", 10, "E"),
    ("Total labor", 14, "F"),
    ("Total occupancy & other operating", 18, "G"),
    ("Prime cost (food + labor)", None, "H"),
    ("Total restaurant costs", 19, None),
    ("Restaurant-level profit", 20, "I"),
]
for i, (lab, mr, bcol) in enumerate(summary, start=5):
    put(S, f"A{i}", lab, BOLD if lab in ("Sales", "Restaurant-level profit") else BLACK)
    if mr:
        put(S, f"B{i}", f"=PL_Monthly!N{mr}", GREEN, USD)
    else:
        put(S, f"B{i}", "=B6+B7", BLACK, USD)
    put(S, f"C{i}", f"=IF($B$5=0,0,B{i}/$B$5)", BLACK, PCT)
    if bcol:
        put(S, f"D{i}", f"=Benchmarks!{bcol}{B_Q1}", GREEN, PCT)
        put(S, f"E{i}", f"=Benchmarks!{bcol}{B_MED}", GREEN, PCT)
        put(S, f"F{i}", f"=Benchmarks!{bcol}{B_Q3}", GREEN, PCT)
        put(S, f"G{i}", f'=IF(C{i}>F{i},"Above typical range",IF(C{i}<D{i},"Below typical range","Within typical range"))', BLACK)
for col in "ABCDEFG":
    S[f"{col}11"].font = Font(name=F, bold=True, color=S[f"{col}11"].font.color)
    S[f"{col}11"].border = TOP

put(S, "A13", "Key operating numbers", BOLD)
for col in "ABCDEFG":
    S[f"{col}13"].fill = SECTION
kpis = [
    (14, "Covers per year", "=PL_Monthly!N7", NUM),
    (15, "Average covers per open day", "=IF(Assumptions!B8=0,0,B14/Assumptions!B8)", NUM),
    (16, "Sales per seat per year", "=IF(Assumptions!B5=0,0,B5/Assumptions!B5)", USD),
    (17, "Labor cost per cover", "=IF(B14=0,0,B7/B14)", USD2),
    (18, "Restaurant-level profit per cover", "=IF(B14=0,0,B11/B14)", USD2),
]
for row, lab, f, fmt in kpis:
    put(S, f"A{row}", lab)
    put(S, f"B{row}", f, BLACK, fmt)

put(S, "A20", "Break-even", BOLD)
for col in "ABCDEFG":
    S[f"{col}20"].fill = SECTION
be = [
    (21, "Variable cost ratio (food + other variable)", "=Assumptions!B11+Assumptions!B22", PCT,
     "Costs that rise and fall with every sale."),
    (22, "Contribution margin ratio", "=1-B21", PCT, "What each $1 of sales contributes toward fixed costs."),
    (23, "Fixed costs per year (labor, rent, other fixed)", "=B7+PL_Monthly!N15+PL_Monthly!N16", USD,
     "Labor treated as fixed because schedules are set ahead of sales."),
    (24, "Break-even sales per year", "=IF(B22<=0,0,B23/B22)", USD, "Sales needed for restaurant-level profit of zero."),
    (25, "Break-even covers per open day", "=IF(OR(Assumptions!B7=0,Assumptions!B8=0),0,B24/Assumptions!B7/Assumptions!B8)", NUM,
     "Guests needed on an average day to break even."),
    (26, "Margin of safety (sales above break-even)", "=IF(B5=0,0,1-B24/B5)", PCT, "How far sales can fall before the restaurant loses money."),
]
for row, lab, f, fmt, note in be:
    put(S, f"A{row}", lab)
    put(S, f"B{row}", f, BLACK, fmt)
    put(S, f"C{row}", note)
S.freeze_panes = "A5"

# ============================================================ Scenarios
SC = wb.create_sheet("Scenarios")
setw(SC, {"A": 44, "B": 15, "C": 15, "D": 15, "E": 50})
put(SC, "A1", "Scenarios: downside / base / upside", TITLE)
put(SC, "A2", "Base links to the Assumptions sheet (green). Edit the blue downside and upside inputs. Other inputs stay at their Assumptions values.", BLACK)
header_row(SC, 4, ["Driver", "Downside", "Base", "Upside", "Notes"])
drivers = [
    (5, "Table turns", 1.5, "=Assumptions!B6", 2.1, '0.00', "Slower or busier dining room."),
    (6, "Average check per cover ($)", 29, "=Assumptions!B7", 35, USD2, "Menu pricing and upselling."),
    (7, "Food & beverage cost (% of sales)", 0.31, "=Assumptions!B11", 0.26, PCT, "Commodity prices, waste, portioning."),
    (8, "Average hourly wage ($)", 18.5, "=Assumptions!B15", 17, USD2, "Wage pressure vs. stable staffing."),
]
for row, lab, d, b, u, fmt, note in drivers:
    put(SC, f"A{row}", lab)
    put(SC, f"B{row}", d, BLUE_IN, fmt)
    put(SC, f"C{row}", b, GREEN, fmt)
    put(SC, f"D{row}", u, BLUE_IN, fmt)
    put(SC, f"E{row}", note)
header_row(SC, 10, ["Result", "Downside", "Base", "Upside", ""])
res = [
    (11, "Sales", "=Assumptions!$B$5*{c}5*{c}6*PL_Monthly!$N$24", USD),
    (12, "Food & beverage", "={c}11*{c}7", USD),
    (13, "Total labor", "=Assumptions!$B$14*PL_Monthly!$N$24*{c}8*(1+Assumptions!$B$16)+Assumptions!$B$17", USD),
    (14, "Total occupancy & other operating", "=12*(Assumptions!$B$20+Assumptions!$B$21)+{c}11*Assumptions!$B$22", USD),
    (15, "Restaurant-level profit", "={c}11-{c}12-{c}13-{c}14", USD),
    (16, "Restaurant margin", "=IF({c}11=0,0,{c}15/{c}11)", PCT),
    (17, "Prime cost (% of sales)", "=IF({c}11=0,0,({c}12+{c}13)/{c}11)", PCT),
]
for row, lab, f, fmt in res:
    put(SC, f"A{row}", lab, BOLD if row in (11, 15, 16) else BLACK)
    for c in "BCD":
        put(SC, f"{c}{row}", f.format(c=c), BLACK, fmt, bold=row in (15, 16))
put(SC, "A19", "Check: base profit matches PL_Summary")
put(SC, "C19", "=IF(ABS(C15-PL_Summary!B11)<1,\"OK\",\"Mismatch\")", BLACK)

# ============================================================ Sensitivity
SE = wb.create_sheet("Sensitivity")
setw(SE, {"A": 30})
put(SE, "A1", "Sensitivity: restaurant margin by food cost and average check", TITLE)
put(SE, "A2", "Each cell recalculates the full annual P&L. Other inputs come from the Assumptions sheet. Edit the blue row and column headers to test other values.", BLACK)
put(SE, "A4", "Food cost % (down) / Average check (across)", BOLD)
checks = [26, 29, 32, 35, 38]
foods = [0.24, 0.26, 0.28, 0.30, 0.32, 0.34]
for j, chk in enumerate(checks):
    col = get_column_letter(2 + j)
    SE.column_dimensions[col].width = 13
    put(SE, f"{col}4", chk, BLUE_IN, USD2, align="center")
for i, fd in enumerate(foods):
    row = 5 + i
    put(SE, f"A{row}", fd, BLUE_IN, PCT, align="center")
    for j in range(len(checks)):
        col = get_column_letter(2 + j)
        sales = f"(Assumptions!$B$5*Assumptions!$B$6*{col}$4*PL_Monthly!$N$24)"
        labor = "(Assumptions!$B$14*PL_Monthly!$N$24*Assumptions!$B$15*(1+Assumptions!$B$16)+Assumptions!$B$17)"
        fixed = "(12*(Assumptions!$B$20+Assumptions!$B$21))"
        f = f"=IF({sales}=0,0,({sales}*(1-$A{row}-Assumptions!$B$22)-{labor}-{fixed})/{sales})"
        put(SE, f"{col}{row}", f, BLACK, PCT, align="center")
put(SE, "A12", "Reading it: move right for a higher check, down for a higher food cost. The base case is $32 and 28%.")

wb.save(OUT)
print("saved", OUT)
