from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.formatting.rule import CellIsRule

FONT = "Arial"
BLUE = Font(name=FONT, color="0000FF")
BLUE_B = Font(name=FONT, color="0000FF", bold=True)
BLACK = Font(name=FONT, color="000000")
BLACK_B = Font(name=FONT, color="000000", bold=True)
GREEN = Font(name=FONT, color="008000")
WHITE_B = Font(name=FONT, color="FFFFFF", bold=True, size=12)
HDR_FILL = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")
SEC_FILL = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
TOTAL_FILL = PatternFill("solid", start_color="FCE4D6", end_color="FCE4D6")
YELLOW = PatternFill("solid", start_color="FFFF00", end_color="FFFF00")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

MONTHS = ["Jan-26","Feb-26","Mar-26","Apr-26","May-26","Jun-26","Jul-26","Aug-26","Sep-26","Oct-26","Nov-26","Dec-26"]
NUM_FMT = "$#,##0;($#,##0);-"
NUM_FMT_LOCAL = "#,##0;(#,##0);-"
PCT_FMT = "0.0%;(0.0%);-"
CUST_FMT = "#,##0.0"

wb = Workbook()

def month_cols():
    return [get_column_letter(2+i) for i in range(12)]  # B..M

MCOLS = month_cols()

def set_title(ws, text):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F4E78")
    ws.row_dimensions[1].height = 20

def month_header(ws, row, label_col_width=30):
    ws.column_dimensions["A"].width = label_col_width
    ws.cell(row=row, column=1, value="Region / Metric").font = WHITE_B
    ws.cell(row=row, column=1).fill = HDR_FILL
    for i, m in enumerate(MONTHS):
        c = ws.cell(row=row, column=2+i, value=m)
        c.font = WHITE_B
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(2+i)].width = 12

def section_header(ws, row, text, span=13):
    ws.cell(row=row, column=1, value=text).font = BLACK_B
    for col in range(1, span+1):
        ws.cell(row=row, column=col).fill = SEC_FILL

# ============================================================
# SHEET 1: ASSUMPTIONS
# ============================================================
ws = wb.active
ws.title = "Assumptions"
set_title(ws, "Northstar Cloud Solutions — FY2026 Assumptions (Multinational SaaS, 3 Regions)")
ws["A2"] = "All blue cells are hardcoded inputs. Change any assumption to flow through Budget Model automatically."
ws["A2"].font = Font(name=FONT, italic=True, size=9, color="808080")
month_header(ws, 3)

REGIONS = [
    {"name": "Americas", "base": 6, "start_cust": 2000, "new_logos": [50,51,52,53,54,55,56,57,58,59,60,61],
     "churn": 0.018, "arpu0": 120, "arpu_g": 0.005, "fx": 1.00, "opex0": 150000, "opex_g": 0.01, "ccy":"USD"},
    {"name": "EMEA", "base": 16, "start_cust": 1200, "new_logos": [35,36,36,37,37,38,38,39,39,40,40,41],
     "churn": 0.022, "arpu0": 110, "arpu_g": 0.004, "fx": 1.08, "opex0": 100000, "opex_g": 0.01, "ccy":"EUR"},
    {"name": "APAC", "base": 26, "start_cust": 900, "new_logos": [30,31,31,32,32,33,33,34,34,35,35,36],
     "churn": 0.025, "arpu0": 140, "arpu_g": 0.006, "fx": 0.74, "opex0": 120000, "opex_g": 0.012, "ccy":"SGD"},
]

for r in REGIONS:
    b = r["base"]
    section_header(ws, b-1, f'{r["name"]}  (local currency: {r["ccy"]})')
    ws.cell(row=b, column=1, value="Starting Customers (BOY)").font = BLACK
    ws.cell(row=b, column=2, value=r["start_cust"]).font = BLUE
    ws.cell(row=b, column=2).number_format = CUST_FMT

    ws.cell(row=b+1, column=1, value="Monthly New Logos").font = BLACK
    for i, v in enumerate(r["new_logos"]):
        c = ws.cell(row=b+1, column=2+i, value=v)
        c.font = BLUE
        c.number_format = CUST_FMT

    ws.cell(row=b+2, column=1, value="Monthly Churn Rate %").font = BLACK
    for i in range(12):
        c = ws.cell(row=b+2, column=2+i, value=r["churn"])
        c.font = BLUE
        c.number_format = PCT_FMT

    ws.cell(row=b+3, column=1, value=f'ARPU (Local {r["ccy"]}/mo)').font = BLACK
    c0 = ws.cell(row=b+3, column=2, value=r["arpu0"])
    c0.font = BLUE
    c0.number_format = NUM_FMT_LOCAL
    for i in range(1, 12):
        col = get_column_letter(2+i); prev = get_column_letter(1+i)
        cell = ws.cell(row=b+3, column=2+i, value=f"={prev}{b+3}*(1+${'B'}${b+4})")
        cell.font = BLACK
        cell.number_format = NUM_FMT_LOCAL

    ws.cell(row=b+4, column=1, value="ARPU Monthly Growth %").font = BLACK
    c = ws.cell(row=b+4, column=2, value=r["arpu_g"]); c.font = BLUE; c.number_format = PCT_FMT

    ws.cell(row=b+5, column=1, value="FX Rate to USD").font = BLACK
    c = ws.cell(row=b+5, column=2, value=r["fx"]); c.font = BLUE; c.number_format = "0.00"

    ws.cell(row=b+6, column=1, value=f'Fixed Opex (Local {r["ccy"]}, Jan)').font = BLACK
    c = ws.cell(row=b+6, column=2, value=r["opex0"]); c.font = BLUE; c.number_format = NUM_FMT_LOCAL

    ws.cell(row=b+7, column=1, value="Opex Monthly Growth %").font = BLACK
    c = ws.cell(row=b+7, column=2, value=r["opex_g"]); c.font = BLUE; c.number_format = PCT_FMT

ws.freeze_panes = "B4"

# ============================================================
# SHEET 2: BUDGET MODEL
# ============================================================
ws2 = wb.create_sheet("Budget Model")
set_title(ws2, "Budget Model — Driver-Based Revenue, Opex & Margin (FY2026)")
ws2["A2"] = "Black cells = formulas. Green cells = links to Assumptions tab. All figures in USD unless noted (Local)."
ws2["A2"].font = Font(name=FONT, italic=True, size=9, color="808080")
month_header(ws2, 3)

MODEL_REGIONS = [
    {"name": "Americas", "base": 6, "asum_base": 6},
    {"name": "EMEA", "base": 15, "asum_base": 16},
    {"name": "APAC", "base": 24, "asum_base": 26},
]

for r in MODEL_REGIONS:
    b, ab = r["base"], r["asum_base"]
    section_header(ws2, b-1, r["name"])

    ws2.cell(row=b, column=1, value="Ending Customers").font = BLACK
    for i in range(12):
        col = get_column_letter(2+i)
        if i == 0:
            f = f"=Assumptions!$B${ab}*(1-Assumptions!{col}{ab+2})+Assumptions!{col}{ab+1}"
        else:
            prev = get_column_letter(1+i)
            f = f"={prev}{b}*(1-Assumptions!{col}{ab+2})+Assumptions!{col}{ab+1}"
        c = ws2.cell(row=b, column=2+i, value=f); c.font = GREEN; c.number_format = CUST_FMT

    ws2.cell(row=b+1, column=1, value="Revenue (Local)").font = BLACK
    for i in range(12):
        col = get_column_letter(2+i)
        c = ws2.cell(row=b+1, column=2+i, value=f"={col}{b}*Assumptions!{col}{ab+3}")
        c.font = GREEN; c.number_format = NUM_FMT_LOCAL

    ws2.cell(row=b+2, column=1, value="Revenue (USD)").font = BLACK
    for i in range(12):
        col = get_column_letter(2+i)
        c = ws2.cell(row=b+2, column=2+i, value=f"={col}{b+1}*Assumptions!$B${ab+5}")
        c.font = GREEN; c.number_format = NUM_FMT

    ws2.cell(row=b+3, column=1, value="Opex (Local)").font = BLACK
    for i in range(12):
        col = get_column_letter(2+i)
        if i == 0:
            f = f"=Assumptions!$B${ab+6}"
        else:
            prev = get_column_letter(1+i)
            f = f"={prev}{b+3}*(1+Assumptions!$B${ab+7})"
        c = ws2.cell(row=b+3, column=2+i, value=f); c.font = GREEN; c.number_format = NUM_FMT_LOCAL

    ws2.cell(row=b+4, column=1, value="Opex (USD)").font = BLACK
    for i in range(12):
        col = get_column_letter(2+i)
        c = ws2.cell(row=b+4, column=2+i, value=f"={col}{b+3}*Assumptions!$B${ab+5}")
        c.font = GREEN; c.number_format = NUM_FMT

    ws2.cell(row=b+5, column=1, value="Gross Margin (USD)").font = BLACK_B
    for i in range(12):
        col = get_column_letter(2+i)
        c = ws2.cell(row=b+5, column=2+i, value=f"={col}{b+2}-{col}{b+4}")
        c.font = BLACK_B; c.number_format = NUM_FMT

    ws2.cell(row=b+6, column=1, value="Gross Margin %").font = BLACK
    for i in range(12):
        col = get_column_letter(2+i)
        c = ws2.cell(row=b+6, column=2+i, value=f"={col}{b+5}/{col}{b+2}")
        c.font = BLACK; c.number_format = PCT_FMT

section_header(ws2, 32, "TOTAL (All Regions)")
ws2.cell(row=33, column=1, value="Total Revenue (USD)").font = BLACK_B
ws2.cell(row=34, column=1, value="Total Opex (USD)").font = BLACK_B
ws2.cell(row=35, column=1, value="Total Gross Margin (USD)").font = BLACK_B
ws2.cell(row=36, column=1, value="Total Gross Margin %").font = BLACK_B
for i in range(12):
    col = get_column_letter(2+i)
    c = ws2.cell(row=33, column=2+i, value=f"={col}8+{col}17+{col}26"); c.font=BLACK_B; c.number_format=NUM_FMT; c.fill=TOTAL_FILL
    c = ws2.cell(row=34, column=2+i, value=f"={col}10+{col}19+{col}28"); c.font=BLACK_B; c.number_format=NUM_FMT; c.fill=TOTAL_FILL
    c = ws2.cell(row=35, column=2+i, value=f"={col}33-{col}34"); c.font=BLACK_B; c.number_format=NUM_FMT; c.fill=TOTAL_FILL
    c = ws2.cell(row=36, column=2+i, value=f"={col}35/{col}33"); c.font=BLACK_B; c.number_format=PCT_FMT; c.fill=TOTAL_FILL

ws2.freeze_panes = "B4"

# ============================================================
# SHEET 3: ACTUALS (hardcoded, blue — independent of budget formulas)
# ============================================================
ws3 = wb.create_sheet("Actuals")
set_title(ws3, "Actuals — FY2026 Reported Results (USD)")
ws3["A2"] = "Blue cells = actual results as reported by regional finance teams (hardcoded, independent of Budget Model)."
ws3["A2"].font = Font(name=FONT, italic=True, size=9, color="808080")
month_header(ws3, 3)

AM_ACT = [(248930.0,151500.0),(239655.0,157560.0),(259776.0,149955.0),(240247.0,159182.0),(255633.0,154530.0),(271297.0,160805.0),(251010.0,167189.0),(266831.0,155996.0),(251198.0,164053.0),(277922.0,167334.0),(270042.0,162379.0),(291944.0,172371.0)]
EM_ACT = [(147028.0,109188.0),(142837.0,113880.0),(152594.0,107747.0),(143534.0,114945.0),(151020.0,111149.0),(158619.0,116006.0),(149206.0,120950.0),(156856.0,111970.0),(149650.0,118235.0),(162412.0,120717.0),(158857.0,116675.0),(169307.0,124468.0)]
AP_ACT = [(97684.0,89599.0),(92864.0,93101.0),(102946.0,89307.0),(92881.0,94520.0),(100574.0,92301.0),(108430.0,95954.0),(97906.0,99681.0),(105852.0,93927.0),(97665.0,98571.0),(111232.0,100643.0),(107009.0,98249.0),(118132.0,103985.0)]

ACT_REGIONS = [("Americas", 6, AM_ACT), ("EMEA", 9, EM_ACT), ("APAC", 12, AP_ACT)]
for name, b, data in ACT_REGIONS:
    section_header(ws3, b-1, name)
    ws3.cell(row=b, column=1, value="Actual Revenue (USD)").font = BLACK
    ws3.cell(row=b+1, column=1, value="Actual Opex (USD)").font = BLACK
    for i in range(12):
        rc = ws3.cell(row=b, column=2+i, value=data[i][0]); rc.font = BLUE; rc.number_format = NUM_FMT
        oc = ws3.cell(row=b+1, column=2+i, value=data[i][1]); oc.font = BLUE; oc.number_format = NUM_FMT

section_header(ws3, 16, "TOTAL (All Regions)")
ws3.cell(row=17, column=1, value="Total Actual Revenue (USD)").font = BLACK_B
ws3.cell(row=18, column=1, value="Total Actual Opex (USD)").font = BLACK_B
ws3.cell(row=19, column=1, value="Total Actual Gross Margin (USD)").font = BLACK_B
ws3.cell(row=20, column=1, value="Total Actual Gross Margin %").font = BLACK_B
for i in range(12):
    col = get_column_letter(2+i)
    c = ws3.cell(row=17, column=2+i, value=f"={col}6+{col}9+{col}12"); c.font=BLACK_B; c.number_format=NUM_FMT; c.fill=TOTAL_FILL
    c = ws3.cell(row=18, column=2+i, value=f"={col}7+{col}10+{col}13"); c.font=BLACK_B; c.number_format=NUM_FMT; c.fill=TOTAL_FILL
    c = ws3.cell(row=19, column=2+i, value=f"={col}17-{col}18"); c.font=BLACK_B; c.number_format=NUM_FMT; c.fill=TOTAL_FILL
    c = ws3.cell(row=20, column=2+i, value=f"={col}19/{col}17"); c.font=BLACK_B; c.number_format=PCT_FMT; c.fill=TOTAL_FILL

ws3.freeze_panes = "B4"

# ============================================================
# SHEET 4: VARIANCE ANALYSIS
# ============================================================
ws4 = wb.create_sheet("Variance Analysis")
set_title(ws4, "Variance Analysis — Actual vs. Budget (FY2026)")
ws4["A2"] = "Flags any month where |variance| > 5% for management review — mirrors monthly close variance commentary."
ws4["A2"].font = Font(name=FONT, italic=True, size=9, color="808080")
month_header(ws4, 3)

# Revenue variance
section_header(ws4, 5, "Total Revenue")
ws4.cell(row=6, column=1, value="Budget Revenue (USD)").font = BLACK
ws4.cell(row=7, column=1, value="Actual Revenue (USD)").font = BLACK
ws4.cell(row=8, column=1, value="Variance ($)").font = BLACK_B
ws4.cell(row=9, column=1, value="Variance (%)").font = BLACK_B
ws4.cell(row=10, column=1, value="Flag").font = BLACK_B
for i in range(12):
    col = get_column_letter(2+i)
    c = ws4.cell(row=6, column=2+i, value=f"='Budget Model'!{col}33"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=7, column=2+i, value=f"=Actuals!{col}17"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=8, column=2+i, value=f"={col}7-{col}6"); c.font=BLACK_B; c.number_format=NUM_FMT
    c = ws4.cell(row=9, column=2+i, value=f"={col}8/{col}6"); c.font=BLACK_B; c.number_format=PCT_FMT
    c = ws4.cell(row=10, column=2+i, value=f'=IF(ABS({col}9)>0.05,"REVIEW","OK")'); c.font=BLACK_B
    c.alignment = Alignment(horizontal="center")

# Opex variance
section_header(ws4, 12, "Total Opex")
ws4.cell(row=13, column=1, value="Budget Opex (USD)").font = BLACK
ws4.cell(row=14, column=1, value="Actual Opex (USD)").font = BLACK
ws4.cell(row=15, column=1, value="Variance ($)").font = BLACK_B
ws4.cell(row=16, column=1, value="Variance (%)").font = BLACK_B
ws4.cell(row=17, column=1, value="Flag").font = BLACK_B
for i in range(12):
    col = get_column_letter(2+i)
    c = ws4.cell(row=13, column=2+i, value=f"='Budget Model'!{col}34"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=14, column=2+i, value=f"=Actuals!{col}18"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=15, column=2+i, value=f"={col}14-{col}13"); c.font=BLACK_B; c.number_format=NUM_FMT
    c = ws4.cell(row=16, column=2+i, value=f"={col}15/{col}13"); c.font=BLACK_B; c.number_format=PCT_FMT
    c = ws4.cell(row=17, column=2+i, value=f'=IF(ABS({col}16)>0.05,"REVIEW","OK")'); c.font=BLACK_B
    c.alignment = Alignment(horizontal="center")

# Gross margin variance
section_header(ws4, 19, "Gross Margin")
ws4.cell(row=20, column=1, value="Budget Gross Margin (USD)").font = BLACK
ws4.cell(row=21, column=1, value="Actual Gross Margin (USD)").font = BLACK
ws4.cell(row=22, column=1, value="Variance ($)").font = BLACK_B
ws4.cell(row=23, column=1, value="Variance (%)").font = BLACK_B
for i in range(12):
    col = get_column_letter(2+i)
    c = ws4.cell(row=20, column=2+i, value=f"='Budget Model'!{col}35"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=21, column=2+i, value=f"=Actuals!{col}19"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=22, column=2+i, value=f"={col}21-{col}20"); c.font=BLACK_B; c.number_format=NUM_FMT
    c = ws4.cell(row=23, column=2+i, value=f"={col}22/{col}20"); c.font=BLACK_B; c.number_format=PCT_FMT

# Regional FY revenue variance (for dashboard bar chart)
section_header(ws4, 26, "FY Revenue Variance by Region")
ws4.cell(row=27, column=1, value="Region").font = BLACK_B
ws4.cell(row=27, column=2, value="FY Budget Revenue").font = BLACK_B
ws4.cell(row=27, column=3, value="FY Actual Revenue").font = BLACK_B
ws4.cell(row=27, column=4, value="FY Variance %").font = BLACK_B
region_rows = [("Americas", 8, 6), ("EMEA", 17, 9), ("APAC", 26, 12)]
for i, (name, bm_row, act_row) in enumerate(region_rows):
    r = 28+i
    ws4.cell(row=r, column=1, value=name).font = BLACK
    c = ws4.cell(row=r, column=2, value=f"=SUM('Budget Model'!B{bm_row}:M{bm_row})"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=r, column=3, value=f"=SUM(Actuals!B{act_row}:M{act_row})"); c.font=GREEN; c.number_format=NUM_FMT
    c = ws4.cell(row=r, column=4, value=f"=(C{r}-B{r})/B{r}"); c.font=BLACK_B; c.number_format=PCT_FMT

for col_letter in ["A","B","C","D"]:
    ws4.column_dimensions[col_letter].width = 20

ws4.freeze_panes = "B4"

# Conditional formatting on Flag rows
red_fill = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
ws4.conditional_formatting.add("B10:M10", CellIsRule(operator="equal", formula=['"REVIEW"'], fill=red_fill))
ws4.conditional_formatting.add("B17:M17", CellIsRule(operator="equal", formula=['"REVIEW"'], fill=red_fill))

# ============================================================
# SHEET 5: DASHBOARD
# ============================================================
ws5 = wb.create_sheet("Dashboard")
set_title(ws5, "FY2026 FP&A Dashboard — Northstar Cloud Solutions")
ws5["A2"] = "Auto-updates from Variance Analysis tab."
ws5["A2"].font = Font(name=FONT, italic=True, size=9, color="808080")

ws5["A4"] = "FY Budget Revenue"; ws5["A5"]="FY Actual Revenue"; ws5["A6"]="FY Revenue Variance %"; ws5["A7"]="FY Actual Gross Margin %"
ws5["B4"] = "=SUM('Variance Analysis'!B6:M6)"
ws5["B5"] = "=SUM('Variance Analysis'!B7:M7)"
ws5["B6"] = "=(B5-B4)/B4"
ws5["B7"] = "='Actuals'!M20"
for row in range(4,8):
    ws5.cell(row=row, column=1).font = BLACK_B
    c = ws5.cell(row=row, column=2)
    c.font = Font(name=FONT, bold=True, size=13, color="1F4E78")
    c.fill = SEC_FILL
ws5["B4"].number_format = NUM_FMT
ws5["B5"].number_format = NUM_FMT
ws5["B6"].number_format = PCT_FMT
ws5["B7"].number_format = PCT_FMT
ws5.column_dimensions["A"].width = 26
ws5.column_dimensions["B"].width = 18

ws5["A10"] = "Month"; ws5["B10"]="Budget Revenue"; ws5["C10"]="Actual Revenue"
for cell in ["A10","B10","C10"]:
    ws5[cell].font = WHITE_B
    ws5[cell].fill = HDR_FILL
for i, m in enumerate(MONTHS):
    r = 11+i
    ws5.cell(row=r, column=1, value=m).font = BLACK
    col = get_column_letter(2+i)
    ws5.cell(row=r, column=2, value=f"='Variance Analysis'!{col}6").font = GREEN
    ws5.cell(row=r, column=2).number_format = NUM_FMT
    ws5.cell(row=r, column=3, value=f"='Variance Analysis'!{col}7").font = GREEN
    ws5.cell(row=r, column=3).number_format = NUM_FMT

ws5["E10"] = "Region"; ws5["F10"]="FY Variance %"
ws5["E10"].font = WHITE_B; ws5["E10"].fill = HDR_FILL
ws5["F10"].font = WHITE_B; ws5["F10"].fill = HDR_FILL
for i in range(3):
    r = 11+i
    ws5.cell(row=r, column=5, value=f"='Variance Analysis'!A{28+i}").font = GREEN
    ws5.cell(row=r, column=6, value=f"='Variance Analysis'!D{28+i}").font = GREEN
    ws5.cell(row=r, column=6).number_format = PCT_FMT
ws5.column_dimensions["E"].width = 14
ws5.column_dimensions["F"].width = 14

line = LineChart()
line.title = "Total Revenue: Budget vs. Actual (FY2026)"
line.style = 10
line.y_axis.title = "USD"
line.x_axis.title = "Month"
data = Reference(ws5, min_col=2, max_col=3, min_row=10, max_row=22)
cats = Reference(ws5, min_col=1, min_row=11, max_row=22)
line.add_data(data, titles_from_data=True)
line.set_categories(cats)
line.height = 8
line.width = 18
ws5.add_chart(line, "A25")

bar = BarChart()
bar.title = "FY Revenue Variance % by Region"
bar.style = 10
bar.y_axis.title = "Variance %"
bdata = Reference(ws5, min_col=6, max_col=6, min_row=10, max_row=13)
bcats = Reference(ws5, min_col=5, min_row=11, max_row=13)
bar.add_data(bdata, titles_from_data=True)
bar.set_categories(bcats)
bar.height = 8
bar.width = 12
ws5.add_chart(bar, "H25")

wb.save("Northstar_FPA_Driver_Model.xlsx")
print("saved")
