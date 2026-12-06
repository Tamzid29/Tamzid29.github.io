"""Bangladesh mobile operator benchmarking model (public data) - builds the Excel workbook."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

OUT = sys.argv[1]
F = "Arial"
BLUE = Font(name=F, color="0000FF")
BLACK = Font(name=F)
BOLD = Font(name=F, bold=True)
GREEN = Font(name=F, color="008000")
H1 = Font(name=F, bold=True, size=14)
HDR = Font(name=F, bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor="1F3864")
YEL = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(bottom=thin)
PCT = '0.0%;(0.0%);-'
BN = '#,##0.00;(#,##0.00);-'
BN1 = '#,##0.0;(#,##0.0);-'
M = '#,##0.00;(#,##0.00);-'

wb = Workbook()


def header(ws, row, labels, widths=None):
    for i, lab in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font, c.fill = HDR, HFILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def put(ws, ref, val, font=BLACK, fmt=None, fill=None):
    c = ws[ref]
    c.value = val
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


# ---------------------------------------------------------------- README
rd = wb.active
rd.title = "README"
rd.column_dimensions["A"].width = 110
lines = [
    ("Bangladesh Mobile Operators: Peer Benchmarking and Robi Revenue Scenarios", H1),
    ("Built from public disclosures only (company results, BTRC subscriber statistics, VEON annual report). Prepared Dec 2026.", BLACK),
    ("", BLACK),
    ("Business question", BOLD),
    ("Where does Robi lead and trail its peers, and what revenue range is plausible for FY2026 and FY2027?", BLACK),
    ("", BLACK),
    ("Sheets", BOLD),
    ("Inputs_FY2025 - reported FY2025 figures per operator, each with its source and a Fact / Estimate label", BLACK),
    ("Benchmark - derived ratios (margins, capex intensity, data and 4G penetration, ARPU gap) and a data validation check", BLACK),
    ("Market_Share - BTRC subscribers Jan, Jun and Sep 2026; share of base and share of net additions", BLACK),
    ("Robi_Run_Rate - quarterly revenue 2025 vs 2026 and three FY2026 scenarios for Q4", BLACK),
    ("Scenarios_2027 - driver-based FY2027 revenue (subscriber growth x ARPU growth) with a 3x3 sensitivity grid", BLACK),
    ("Sources - every source used, with the figures taken from it", BLACK),
    ("", BLACK),
    ("Colour legend", BOLD),
    ("Blue text = hardcoded input from a source or a scenario lever. Black = formula. Green = link to another sheet. Yellow fill = key assumption you can change.", BLACK),
    ("", BLACK),
    ("Labels used", BOLD),
    ("Fact = reported by the company or the regulator. Estimate = derived by this model from facts. Hypothesis = an assumption to be tested with management.", BLACK),
    ("", BLACK),
    ("Limitations", BOLD),
    ("1. Operators define ARPU and subscribers differently (Robi reports active subscribers; BTRC counts all). Ratios are directional, not audited.", BLACK),
    ("2. Company-reported EBITDA uses different bases across operators, so EBITDA margin is taken from one standardised source (StockAnalysis) for both GP and Robi.", BLACK),
    ("3. Banglalink publishes few Bangladesh-level metrics; missing values are left blank, not estimated.", BLACK),
    ("4. Scenarios are illustrative ranges, not forecasts or guidance.", BLACK),
]
for i, (t, f) in enumerate(lines, 1):
    c = rd.cell(row=i, column=1, value=t)
    c.font = f
    c.alignment = Alignment(wrap_text=True)

# ---------------------------------------------------------------- Inputs
ip = wb.create_sheet("Inputs_FY2025")
header(ip, 1, ["Metric (FY2025)", "Unit", "Grameenphone", "Robi", "Banglalink", "Label", "Source ref"],
       [38, 14, 15, 15, 15, 10, 12])
rows = [
    # metric, unit, GP, Robi, BL, label, src
    ("Revenue", "BDT bn", 158.06, 99.922, 55.9, "Fact", "S1,S3,S6"),
    ("Revenue FY2024", "BDT bn", 158.45, 99.52, None, "Fact", "S1,S3"),
    ("Profit after tax", "BDT bn", 29.58, 9.371, None, "Fact", "S1,S3"),
    ("Profit after tax FY2024", "BDT bn", 36.31, 7.028, None, "Fact", "S1,S4"),
    ("Capex", "BDT bn", 13.0, 13.041, None, "Fact", "S2,S3"),
    ("Subscribers, year end", "million", 83.9, 57.4, 37.52, "Fact", "S1,S3,S7"),
    ("Subscribers, prior year end", "million", 84.3, 56.7, None, "Fact", "S1,S3"),
    ("Internet / data users, year end", "million", 48.7, 44.5, None, "Fact", "S1,S3"),
    ("4G users, year end", "million", 44.6, 39.9, None, "Fact", "S5,S3"),
    ("ARPU (reported, monthly)", "BDT", 151.0, 145.8, None, "Fact", "S5"),
    ("ARPU FY2024 (reported, monthly)", "BDT", 155.0, 142.0, None, "Fact", "S5"),
    ("EBITDA margin (standardised basis)", "%", 0.4527, 0.4384, None, "Fact", "S8"),
]
for r, row in enumerate(rows, 2):
    put(ip, f"A{r}", row[0])
    put(ip, f"B{r}", row[1])
    for col, v in zip("CDE", row[2:5]):
        if v is not None:
            put(ip, f"{col}{r}", v, BLUE, PCT if row[1] == "%" else BN)
    put(ip, f"F{r}", row[5])
    put(ip, f"G{r}", row[6])
ip["D3"].comment = Comment("Implied: FY2025 revenue 99.922 / 1.004 (reported +0.4% YoY).", "model")
put(ip, "D3", "=D2/1.004", BLACK, BN)
ip["F3"].value = "Fact / Estimate"
ip["C8"].comment = Comment("GP subscriber base fell by 0.4m in 2025 (S1): 83.9 + 0.4.", "model")
put(ip, "C8", "=C7+0.4", BLACK, BN)
ip["D8"].comment = Comment("Robi added 0.70m active subscribers in 2025 (S3): 57.4 - 0.7.", "model")
put(ip, "D8", "=D7-0.7", BLACK, BN)
ip["F8"].value = "Estimate"
put(ip, "A15", "Rows 3 and 8 for Robi/GP are back-calculated from reported growth; see cell comments.", Font(name=F, italic=True))
ip.freeze_panes = "A2"

# ---------------------------------------------------------------- Benchmark
bm = wb.create_sheet("Benchmark")
header(bm, 1, ["Ratio (FY2025)", "Grameenphone", "Robi", "Robi vs GP", "Label", "How calculated"],
       [36, 15, 15, 14, 10, 60])
I = "Inputs_FY2025!"
ratios = [
    ("Revenue growth YoY", f"={I}C2/{I}C3-1", f"={I}D2/{I}D3-1", "pp", PCT, "Revenue / prior-year revenue - 1"),
    ("PAT growth YoY", f"={I}C4/{I}C5-1", f"={I}D4/{I}D5-1", "pp", PCT, "PAT / prior-year PAT - 1"),
    ("PAT margin", f"={I}C4/{I}C2", f"={I}D4/{I}D2", "pp", PCT, "PAT / revenue"),
    ("EBITDA margin (standardised)", f"={I}C13", f"={I}D13", "pp", PCT, "Single third-party source for comparability"),
    ("Capex intensity", f"={I}C6/{I}C2", f"={I}D6/{I}D2", "pp", PCT, "Capex / revenue"),
    ("Data user penetration", f"={I}C9/{I}C7", f"={I}D9/{I}D7", "pp", PCT, "Internet users / subscribers"),
    ("4G user penetration", f"={I}C10/{I}C7", f"={I}D10/{I}D7", "pp", PCT, "4G users / subscribers"),
    ("Reported ARPU (BDT / month)", f"={I}C11", f"={I}D11", "abs", BN1, "As reported"),
    ("ARPU growth YoY", f"={I}C11/{I}C12-1", f"={I}D11/{I}D12-1", "pp", PCT, "ARPU / prior-year ARPU - 1"),
    ("Revenue per avg subscriber (BDT / month)", f"={I}C2*1000/AVERAGE({I}C7,{I}C8)/12",
     f"={I}D2*1000/AVERAGE({I}D7,{I}D8)/12", "abs", BN1, "Revenue / average subscribers / 12"),
]
for r, (lab, gp, rb, kind, fmt, how) in enumerate(ratios, 2):
    put(bm, f"A{r}", lab)
    put(bm, f"B{r}", gp, GREEN if gp.startswith(f"={I}C1") else BLACK, fmt)
    put(bm, f"C{r}", rb, BLACK, fmt)
    put(bm, f"D{r}", f"=C{r}-B{r}", BLACK, PCT if kind == "pp" else BN1)
    put(bm, f"E{r}", "Estimate")
    put(bm, f"F{r}", how)
bm["E9"].value = "Fact"
bm["E5"].value = "Fact"

put(bm, "A14", "Data validation check: does reported ARPU reconcile to revenue?", BOLD)
header_row = 15
for i, lab in enumerate(["Check", "Grameenphone", "Robi", "", "Tolerance", "Result"], 1):
    c = bm.cell(row=header_row, column=i, value=lab)
    c.font, c.fill = HDR, HFILL
put(bm, "A16", "Implied revenue = ARPU x avg subs x 12 (BDT bn)")
put(bm, "B16", f"={I}C11*AVERAGE({I}C7,{I}C8)*12/1000", BLACK, BN)
put(bm, "C16", f"={I}D11*AVERAGE({I}D7,{I}D8)*12/1000", BLACK, BN)
put(bm, "A17", "Gap vs reported revenue")
put(bm, "B17", f"=B16/{I}C2-1", BLACK, PCT)
put(bm, "C17", f"=C16/{I}D2-1", BLACK, PCT)
put(bm, "E17", 0.02, BLUE, PCT, YEL)
bm["E17"].comment = Comment("Hypothesis: a gap under 2% means ARPU and revenue use a consistent base.", "model")
put(bm, "A18", "Result")
put(bm, "B18", '=IF(ABS(B17)<=$E$17,"Reconciles","Flag: check ARPU definition with Finance")')
put(bm, "C18", '=IF(ABS(C17)<=$E$17,"Reconciles","Flag: check ARPU definition with Finance")')
bm.column_dimensions["B"].width = 34
bm.column_dimensions["C"].width = 34
bm.freeze_panes = "A2"

# ---------------------------------------------------------------- Market share
ms = wb.create_sheet("Market_Share")
header(ms, 1, ["Operator", "Jan 2026 (m)", "Jun 2026 (m)", "Sep 2026 (m)", "Share Jan", "Share Sep",
               "Share change (pp)", "Net adds Jan-Sep (m)", "Share of net adds", "Net adds vs base share (pp)"],
       [16, 13, 13, 13, 11, 11, 13, 14, 13, 16])
subs = [("Grameenphone", 84.33, 86.59, 87.16), ("Robi", 57.24, 58.57, 59.23),
        ("Banglalink", 37.40, 37.86, 38.07), ("Teletalk", 6.83, 6.80, None)]
for r, (op, j, jn, s) in enumerate(subs, 2):
    put(ms, f"A{r}", op)
    put(ms, f"B{r}", j, BLUE, BN)
    put(ms, f"C{r}", jn, BLUE, BN)
    if s is not None:
        put(ms, f"D{r}", s, BLUE, BN)
put(ms, "D5", "=D7-SUM(D2:D4)", BLACK, BN)
ms["D5"].comment = Comment("Estimate: Sep total (191.39m) less the three private operators.", "model")
put(ms, "A6", "Total (sum)", BOLD)
for col in "BCD":
    put(ms, f"{col}6", f"=SUM({col}2:{col}5)", BOLD, BN)
put(ms, "A7", "Total reported by BTRC")
put(ms, "B7", 185.80, BLUE, BN)
put(ms, "C7", 189.83, BLUE, BN)
put(ms, "D7", 191.39, BLUE, BN)
put(ms, "A8", "Check: sum vs reported")
for col in "BCD":
    put(ms, f"{col}8", f'=IF(ABS({col}6-{col}7)<0.05,"OK","Mismatch")')
for r in range(2, 6):
    put(ms, f"E{r}", f"=B{r}/$B$6", BLACK, PCT)
    put(ms, f"F{r}", f"=D{r}/$D$6", BLACK, PCT)
    put(ms, f"G{r}", f"=F{r}-E{r}", BLACK, PCT)
    put(ms, f"H{r}", f"=D{r}-B{r}", BLACK, BN)
    put(ms, f"I{r}", f"=H{r}/$H$6", BLACK, PCT)
    put(ms, f"J{r}", f"=I{r}-E{r}", BLACK, PCT)
put(ms, "H6", "=SUM(H2:H5)", BOLD, BN)
put(ms, "A10", "Source: BTRC via S7 (Jan, Jun, Sep 2026 operator subscriber figures).", Font(name=F, italic=True))
ch = BarChart()
ch.type = "bar"
ch.title = "Share of base vs share of net additions, Jan-Sep 2026"
ch.add_data(Reference(ms, min_col=5, min_row=1, max_row=5), titles_from_data=True)
ch.add_data(Reference(ms, min_col=9, min_row=1, max_row=5), titles_from_data=True)
ch.set_categories(Reference(ms, min_col=1, min_row=2, max_row=5))
ch.y_axis.numFmt = "0%"
ch.roundedCorners = False
ch.legend.position = "b"
ch.legend.overlay = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.height, ch.width = 8, 16
ms.add_chart(ch, "A12")

# ---------------------------------------------------------------- Robi run rate
rr = wb.create_sheet("Robi_Run_Rate")
header(rr, 1, ["Quarter", "2025 revenue (BDT bn)", "2026 revenue (BDT bn)", "YoY growth", "Label"], [20, 20, 20, 12, 12])
q25 = [23.411, 25.55, 25.11]
q26 = [25.312, 27.12, 26.87]
for i in range(3):
    r = i + 2
    put(rr, f"A{r}", f"Q{i+1}")
    put(rr, f"B{r}", q25[i], BLUE, BN)
    put(rr, f"C{r}", q26[i], BLUE, BN)
    put(rr, f"D{r}", f"=C{r}/B{r}-1", BLACK, PCT)
    put(rr, f"E{r}", "Fact")
put(rr, "A5", "Q4")
put(rr, "B5", "=Inputs_FY2025!D2-SUM(B2:B4)", GREEN, BN)
rr["B5"].comment = Comment("Estimate: FY2025 revenue less Q1-Q3 2025.", "model")
put(rr, "E5", "Estimate")
put(rr, "A6", "9M total", BOLD)
put(rr, "B6", "=SUM(B2:B4)", BOLD, BN)
put(rr, "C6", "=SUM(C2:C4)", BOLD, BN)
put(rr, "D6", "=C6/B6-1", BOLD, PCT)
put(rr, "A7", "9M 2026 PAT (BDT bn)")
put(rr, "C7", 7.47, BLUE, BN)
put(rr, "A8", "9M 2026 PAT margin")
put(rr, "C8", "=C7/C6", BLACK, PCT)

put(rr, "A10", "FY2026 scenarios (Q4 2026 YoY growth is the lever)", BOLD)
header(rr, 11, ["Scenario", "Q4 YoY growth", "Q4 2026 revenue", "FY2026 revenue", "FY2026 growth"])
for i, (name, g) in enumerate([("Low", 0.03), ("Base", 0.06), ("High", 0.09)]):
    r = 12 + i
    put(rr, f"A{r}", name)
    put(rr, f"B{r}", g, BLUE, PCT, YEL)
    put(rr, f"C{r}", f"=$B$5*(1+B{r})", BLACK, BN)
    put(rr, f"D{r}", f"=$C$6+C{r}", BLACK, BN)
    put(rr, f"E{r}", f"=D{r}/Inputs_FY2025!$D$2-1", BLACK, PCT)
rr["B12"].comment = Comment("Hypothesis: low case = Q4 growth falls to half the 9M pace.", "model")
rr["B13"].comment = Comment("Hypothesis: base case = in line with Q2 (6.1%) and Q3 (7.0%).", "model")
rr["B14"].comment = Comment("Hypothesis: high case = Q1 pace (8.1%) sustained plus seasonality.", "model")
put(rr, "A16", "Source: Robi quarterly results (S3, S4). Q1 2025 from BRAC EPL research note (S9).", Font(name=F, italic=True))

# ---------------------------------------------------------------- Scenarios 2027
sc = wb.create_sheet("Scenarios_2027")
sc.column_dimensions["A"].width = 38
for c in "BCDE":
    sc.column_dimensions[c].width = 16
put(sc, "A1", "Robi FY2027 revenue: driver-based scenarios", H1)
put(sc, "A3", "Starting point: FY2026 base-case revenue (BDT bn)")
put(sc, "B3", "=Robi_Run_Rate!D13", GREEN, BN)
put(sc, "A4", "PAT margin assumption")
put(sc, "B4", "=Robi_Run_Rate!C8", GREEN, PCT)
sc["B4"].comment = Comment("Hypothesis: FY2027 PAT margin holds at the 9M 2026 level.", "model")
put(sc, "A5", "Formula", BOLD)
put(sc, "B5", "FY2027 revenue = FY2026 revenue x (1 + subscriber growth) x (1 + ARPU growth)")

put(sc, "A7", "Named scenarios", BOLD)
header_cells = ["Scenario", "Subscriber growth", "ARPU growth", "FY2027 revenue", "FY2027 PAT"]
for i, lab in enumerate(header_cells, 1):
    c = sc.cell(row=8, column=i, value=lab)
    c.font, c.fill = HDR, HFILL
named = [("Downside: price war, flat base", 0.00, -0.02), ("Base: 2025-26 trend", 0.03, 0.025),
         ("Upside: data monetisation", 0.04, 0.06)]
for i, (n, gs, ga) in enumerate(named):
    r = 9 + i
    put(sc, f"A{r}", n)
    put(sc, f"B{r}", gs, BLUE, PCT, YEL)
    put(sc, f"C{r}", ga, BLUE, PCT, YEL)
    put(sc, f"D{r}", f"=$B$3*(1+B{r})*(1+C{r})", BLACK, BN)
    put(sc, f"E{r}", f"=D{r}*$B$4", BLACK, BN)
sc["B10"].comment = Comment("Hypothesis: Jan-Sep 2026 BTRC base grew 3.5% (S7); base case assumes ~3%.", "model")
sc["C10"].comment = Comment("Hypothesis: reported ARPU grew 2.5% in 2025 (S5).", "model")

put(sc, "A13", "Sensitivity: FY2027 revenue (BDT bn)", BOLD)
put(sc, "A14", "Subscriber growth (down) x ARPU growth (across)")
arpu = [-0.02, 0.00, 0.02, 0.04, 0.06]
subg = [0.00, 0.02, 0.04]
put(sc, "A15", "Sub growth \\ ARPU growth", BOLD)
for j, a in enumerate(arpu):
    col = get_column_letter(2 + j)
    sc.column_dimensions[col].width = 16
    put(sc, f"{col}15", a, BLUE, PCT, YEL)
for i, g in enumerate(subg):
    r = 16 + i
    put(sc, f"A{r}", g, BLUE, PCT, YEL)
    for j in range(len(arpu)):
        col = get_column_letter(2 + j)
        put(sc, f"{col}{r}", f"=$B$3*(1+$A{r})*(1+{col}$15)", BLACK, BN)
put(sc, "A20", "Range across grid (BDT bn)")
put(sc, "B20", "=MIN(B16:F18)", BLACK, BN)
put(sc, "C20", "=MAX(B16:F18)", BLACK, BN)
put(sc, "A21", "Revenue swing per 1pp of ARPU growth (BDT bn)")
put(sc, "B21", "=$B$3*0.01", BLACK, BN)

# ---------------------------------------------------------------- Sources
so = wb.create_sheet("Sources")
header(so, 1, ["Ref", "Source", "Figures used"], [6, 70, 70])
srcs = [
    ("S1", "Grameenphone Q4 2025 results coverage: The Financial Express (5 Feb 2026); The Daily Star 'GP profit falls to 8-year low'",
     "GP revenue FY2025 158.06bn and FY2024 158.45bn; PAT; subscribers 83.9m (-0.4m); internet users 48.7m"),
    ("S2", "Quartr, Grameenphone Q4 2025 earnings summary (3 Feb 2026)", "GP capex FY2025 ~BDT 13bn"),
    ("S3", "Robi FY2025 results: The Daily Star, Financial Express, Daily Asian Age (19-22 Feb 2026)",
     "Robi revenue 9,992.2 crore (+0.4%), PAT 937.1 crore, capex 1,304.1 crore, 57.4m active subs (+0.70m), 44.5m data, 39.9m 4G; Q3 2025 revenue"),
    ("S4", "Robi 2026 quarterly results: TBS (Q1), Financial Express (Q2, Jan-Sep)", "Quarterly revenue 2025-26; 9M 2026 PAT 7.47bn; FY2024 PAT 7.028bn"),
    ("S5", "The Daily Star, 'Why GP profits dropped but Robi posted gain in 2025'", "ARPU GP 151 (155), Robi 145.8 (142); GP 4G users 44.6m"),
    ("S6", "VEON Integrated Annual Report 2025, Bangladesh section", "Banglalink revenue BDT 55.9bn"),
    ("S7", "BTRC subscriber statistics via AMTOB, Financial Express, BSS (Jan, Jun, Sep 2026)", "Operator subscribers and industry totals"),
    ("S8", "StockAnalysis.com income statements, DSE:GP and DSE:ROBI (FY2025 column)", "Standardised EBITDA margin GP 45.27%, Robi 43.84%"),
    ("S9", "BRAC EPL research note on Robi Axiata (May 2026)", "Robi Q1 2025 revenue 23,411 mn"),
]
for r, s in enumerate(srcs, 2):
    for c, v in enumerate(s, 1):
        cell = so.cell(row=r, column=c, value=v)
        cell.font = BLACK
        cell.alignment = Alignment(wrap_text=True, vertical="top")

for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != F:
                c.font = Font(name=F, bold=c.font.bold if c.font else False,
                              color=c.font.color if c.font else None,
                              italic=c.font.italic if c.font else False, size=c.font.size if c.font else 11)
wb.save(OUT)
print("saved", OUT)
