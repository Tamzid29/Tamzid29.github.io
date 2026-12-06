"""Priority deliverables tracker with automated RAG status and weekly exception report."""
import sys
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

OUT = sys.argv[1]
F = "Arial"
BLUE = Font(name=F, color="0000FF")
BLACK = Font(name=F)
BOLD = Font(name=F, bold=True)
GREEN = Font(name=F, color="008000")
HDR = Font(name=F, bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor="23395B")
YEL = PatternFill("solid", fgColor="FFFF00")
DATE = "dd-mmm-yy"
PCT = "0%"
D = dt.date

wb = Workbook()

# ---------------------------------------------------------------- Settings
st = wb.active
st.title = "Settings"
st.column_dimensions["A"].width = 46
st.column_dimensions["B"].width = 14
st.column_dimensions["C"].width = 70
rows = [
    ("Report date", D(2026, 12, 6), DATE, "Change each week; every status recalculates from this date"),
    ("At-risk threshold (progress behind plan)", 0.15, PCT, "At risk if % complete trails time-elapsed % by more than this"),
    ("Due-soon window (days)", 7, "0", "At risk if due within this window and less than 80% complete"),
    ("Due-soon minimum completion", 0.8, PCT, "Completion needed to stay On track inside the due-soon window"),
    ("Stale update limit (days)", 7, "0", "Flag if the owner's last evidence-based update is older than this"),
]
st["A1"].value = "Settings (yellow cells are the inputs to edit)"
st["A1"].font = Font(name=F, bold=True, size=13)
for i, (lab, val, fmt, note) in enumerate(rows, 3):
    st[f"A{i}"] = lab
    st[f"A{i}"].font = BLACK
    c = st[f"B{i}"]
    c.value, c.font, c.fill, c.number_format = val, BLUE, YEL, fmt
    st[f"C{i}"] = note
    st[f"C{i}"].font = BLACK
st["A10"] = "How to use"
st["A10"].font = BOLD
howto = [
    "1. Tracker: add one row per deliverable assigned by the CEO or Chief of Staff. Blue columns are inputs; black columns are formulas.",
    "2. After each follow-up, update % complete, Last update date and Evidence (what you saw: a draft, a sign-off, a dataset).",
    "3. Set the Report date above. Exception_Report then lists every Overdue, At-risk or stale item for the weekly note.",
    "4. Action_Log keeps agreed actions from reviews until they are closed.",
    "Sample data: the deliverables in this file are illustrative, not real company work.",
]
for i, t in enumerate(howto, 11):
    st[f"A{i}"] = t
    st[f"A{i}"].font = BLACK

S_DATE, S_RISK, S_SOON, S_SOONPCT, S_STALE = ("Settings!$B$3", "Settings!$B$4", "Settings!$B$5",
                                              "Settings!$B$6", "Settings!$B$7")

# ---------------------------------------------------------------- Tracker
tr = wb.create_sheet("Tracker")
cols = [("ID", 7), ("Deliverable", 44), ("Requested by", 13), ("Owner (function)", 15), ("Priority", 9),
        ("Start date", 11), ("Due date", 11), ("% complete", 10), ("Last update", 11),
        ("Evidence of status", 34), ("Intervention needed", 34),
        ("Time elapsed %", 10), ("Days to due", 9), ("Status", 11), ("Update stale?", 9),
        ("Exception?", 10), ("Exception #", 10), ("Issue summary", 46)]
for i, (lab, w) in enumerate(cols, 1):
    c = tr.cell(row=1, column=i, value=lab)
    c.font, c.fill = HDR, HFILL
    c.alignment = Alignment(wrap_text=True, vertical="center")
    tr.column_dimensions[get_column_letter(i)].width = w
tr.row_dimensions[1].height = 32

data = [
    # id, deliverable, by, owner, prio, start, due, pct, last, evidence, intervention
    ("D01", "Q4 performance pack for Board pre-read", "CEO", "Finance", "High", D(2026, 11, 15), D(2026, 12, 18), 0.55, D(2026, 12, 4), "Draft v2 received; segment numbers pending", ""),
    ("D02", "5G site rollout progress update", "CoS", "Technology", "High", D(2026, 11, 1), D(2026, 12, 3), 0.85, D(2026, 11, 28), "Site list shared; acceptance tests open", "Decide whether to report 5G count with or without pending acceptance"),
    ("D03", "Cost optimisation programme: savings tracker refresh", "CEO", "Finance", "High", D(2026, 11, 10), D(2026, 12, 12), 0.40, D(2026, 12, 1), "Template agreed; 3 of 7 cost lines populated", "Ask Procurement to release vendor savings data"),
    ("D04", "Regulatory QoS compliance action plan", "CEO", "Regulatory", "High", D(2026, 11, 5), D(2026, 12, 10), 0.70, D(2026, 12, 5), "Plan drafted; network inputs reviewed", ""),
    ("D05", "Digital channel adoption deep dive", "CoS", "Digital", "Medium", D(2026, 11, 20), D(2026, 12, 24), 0.30, D(2026, 12, 3), "Data extract received; analysis started", ""),
    ("D06", "Enterprise B2B growth plan for 2027", "CEO", "Enterprise", "Medium", D(2026, 11, 1), D(2026, 12, 20), 0.35, D(2026, 11, 22), "Market sizing done; plan outline only", "Confirm target segments with CEO before detailed plan"),
    ("D07", "Network capex reprioritisation memo", "CEO", "Technology", "High", D(2026, 11, 18), D(2026, 12, 8), 0.75, D(2026, 12, 5), "Options A/B costed; recommendation in draft", ""),
    ("D08", "Customer complaint root-cause analysis", "CoS", "Customer Care", "Medium", D(2026, 11, 10), D(2026, 12, 15), 0.45, D(2026, 12, 2), "Top 5 complaint drivers identified", ""),
    ("D09", "AI-personalised offers pilot: results readout", "CEO", "Commercial", "High", D(2026, 11, 3), D(2026, 12, 1), 1.00, D(2026, 11, 30), "Readout presented; signed off", ""),
    ("D10", "Talent review summary for SLT", "CEO", "HR", "Medium", D(2026, 11, 12), D(2026, 12, 19), 0.50, D(2026, 12, 4), "Ratings collected for 4 of 6 functions", ""),
    ("D11", "Dealer and retail channel productivity review", "CoS", "Sales", "Medium", D(2026, 11, 8), D(2026, 12, 5), 0.60, D(2026, 11, 25), "Region data partial; Chattogram missing", "Escalate missing regional data to Sales Director"),
    ("D12", "Spectrum utilisation briefing note", "CEO", "Technology", "Low", D(2026, 11, 25), D(2026, 12, 30), 0.15, D(2026, 12, 2), "Scope agreed", ""),
    ("D13", "Competitor pricing scan (monthly)", "CoS", "Strategy", "Medium", D(2026, 12, 1), D(2026, 12, 7), 0.90, D(2026, 12, 5), "Scan complete; summary in review", ""),
    ("D14", "ESG disclosure data pack", "CEO", "Sustainability", "Low", D(2026, 11, 1), D(2026, 12, 31), 0.20, D(2026, 11, 20), "Data request sent to 5 functions", "Agree data owners for Scope 2 energy figures"),
    ("D15", "MFS partnership term sheet review", "CEO", "Legal", "High", D(2026, 11, 20), D(2026, 12, 11), 0.80, D(2026, 12, 5), "Redline returned by partner", ""),
    ("D16", "SLT offsite agenda and pre-reads", "CoS", "CEO Office", "Medium", D(2026, 11, 28), D(2026, 12, 16), 0.50, D(2026, 12, 6), "Agenda approved; 2 of 4 pre-reads drafted", ""),
    ("D17", "Data revenue leakage investigation", "CEO", "Finance", "High", D(2026, 11, 15), D(2026, 12, 4), 1.00, D(2026, 12, 4), "Findings memo signed off", ""),
    ("D18", "Tower sharing cost benchmark", "CoS", "Technology", "Medium", D(2026, 11, 10), D(2026, 12, 14), 0.25, D(2026, 11, 26), "Two peer data points found", "Approve purchase of third-party benchmark data"),
]
N = len(data)
for r, row in enumerate(data, 2):
    for c, v in enumerate(row, 1):
        cell = tr.cell(row=r, column=c, value=v if v != "" else None)
        cell.font = BLUE
        if c in (6, 7, 9):
            cell.number_format = DATE
        if c == 8:
            cell.number_format = PCT
        if c in (2, 10, 11):
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    tr[f"L{r}"] = f"=MAX(0,MIN(1,({S_DATE}-F{r})/MAX(1,G{r}-F{r})))"
    tr[f"L{r}"].number_format = PCT
    tr[f"M{r}"] = f"=G{r}-{S_DATE}"
    tr[f"M{r}"].number_format = "0;-0;0"
    tr[f"N{r}"] = (f'=IF(H{r}>=1,"Complete",IF({S_DATE}>G{r},"Overdue",'
                   f'IF(OR(L{r}-H{r}>{S_RISK},AND(M{r}<={S_SOON},H{r}<{S_SOONPCT})),"At risk","On track")))')
    tr[f"O{r}"] = f'=IF(AND(H{r}<1,{S_DATE}-I{r}>{S_STALE}),"Yes","No")'
    tr[f"P{r}"] = f'=IF(OR(N{r}="Overdue",N{r}="At risk",O{r}="Yes"),"Yes","No")'
    tr[f"Q{r}"] = f'=IF(P{r}="Yes",COUNTIF($P$2:P{r},"Yes"),"")'
    tr[f"R{r}"] = (f'=IF(P{r}="No","",IF(N{r}="Overdue","Overdue by "&-M{r}&IF(-M{r}=1," day"," days")&" at "&TEXT(H{r},"0%")&" complete",'
                   f'IF(N{r}="At risk",TEXT(H{r},"0%")&" done vs "&TEXT(L{r},"0%")&" of time used; due in "&M{r}&" days","On track"))'
                   f'&IF(O{r}="Yes","; no update for "&({S_DATE}-I{r})&" days",""))')
    for col in "LMNOPQR":
        tr[f"{col}{r}"].font = BLACK
    tr[f"R{r}"].alignment = Alignment(wrap_text=True, vertical="top")
last = N + 1
tr.freeze_panes = "C2"
tr.auto_filter.ref = f"A1:R{last}"
dv = DataValidation(type="list", formula1='"High,Medium,Low"', allow_blank=False)
tr.add_data_validation(dv)
dv.add(f"E2:E{last + 30}")
dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="1")
tr.add_data_validation(dvp)
dvp.add(f"H2:H{last + 30}")
fills = {"Overdue": "F4C7C3", "At risk": "FCE8B2", "On track": "D9EAD3", "Complete": "D0E0F0"}
for k, v in fills.items():
    tr.conditional_formatting.add(f"N2:N{last + 30}",
                                  FormulaRule(formula=[f'$N2="{k}"'], fill=PatternFill("solid", fgColor=v)))
tr["L1"].comment = Comment("(Report date - start) / (due - start), capped 0-100%.", "model")
tr["N1"].comment = Comment("Complete > Overdue > At risk > On track. Thresholds on Settings.", "model")

# ---------------------------------------------------------------- Exception report
ex = wb.create_sheet("Exception_Report")
widths = [7, 42, 15, 11, 11, 46, 40]
for i, w in enumerate(widths, 1):
    ex.column_dimensions[get_column_letter(i)].width = w
ex["A1"] = "Weekly exception report: CEO priority deliverables"
ex["A1"].font = Font(name=F, bold=True, size=14)
ex["A2"] = '="Report date: "&TEXT(Settings!B3,"dd mmm yyyy")'
ex["A2"].font = GREEN
TR = f"Tracker!$N$2:$N${last}"
kpis = [
    ("Deliverables tracked", f"=COUNTA(Tracker!$A$2:$A${last})", "0"),
    ("Complete", f'=COUNTIF({TR},"Complete")', "0"),
    ("On track", f'=COUNTIF({TR},"On track")', "0"),
    ("At risk", f'=COUNTIF({TR},"At risk")', "0"),
    ("Overdue", f'=COUNTIF({TR},"Overdue")', "0"),
    ("Open items with stale updates", f'=COUNTIF(Tracker!$O$2:$O${last},"Yes")', "0"),
    ("Exceptions needing attention", f'=COUNTIF(Tracker!$P$2:$P${last},"Yes")', "0"),
    ("High-priority exceptions", f'=COUNTIFS(Tracker!$P$2:$P${last},"Yes",Tracker!$E$2:$E${last},"High")', "0"),
    ("Share of open items flagged", f"=IF(B4-B5=0,0,B10/(B4-B5))", PCT),
]
for i, (lab, f, fmt) in enumerate(kpis, 4):
    ex[f"A{i}"] = lab
    ex[f"A{i}"].font = BOLD
    ex[f"B{i}"] = f
    ex[f"B{i}"].font = BLACK
    ex[f"B{i}"].number_format = fmt
# Merge label across A:B? keep label in A, value in B; widen A by placing label text spanning
for i in range(4, 13):
    ex.merge_cells(f"A{i}:B{i}") if False else None
ex.column_dimensions["A"].width = 30
ex.column_dimensions["B"].width = 42

ex["A14"] = "Exceptions (Overdue, At risk or stale), in tracker order"
ex["A14"].font = BOLD
hdrs = ["ID", "Deliverable", "Owner", "Due date", "Status", "Issue", "Intervention needed"]
src = ["A", "B", "D", "G", "N", "R", "K"]
for i, h in enumerate(hdrs, 1):
    c = ex.cell(row=15, column=i, value=h)
    c.font, c.fill = HDR, HFILL
for k in range(1, N + 1):
    r = 15 + k
    for i, s in enumerate(src, 1):
        col = get_column_letter(i)
        f = (f'=IF(ROWS($A$16:A{r})>$B$10,"",IF(INDEX(Tracker!${s}$2:${s}${last},'
             f'MATCH(ROWS($A$16:A{r}),Tracker!$Q$2:$Q${last},0))="","-",'
             f'INDEX(Tracker!${s}$2:${s}${last},MATCH(ROWS($A$16:A{r}),Tracker!$Q$2:$Q${last},0))))')
        c = ex[f"{col}{r}"]
        c.value = f
        c.font = BLACK
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if s == "G":
            c.number_format = DATE
for k, v in fills.items():
    ex.conditional_formatting.add(f"E16:E{15 + N}",
                                  FormulaRule(formula=[f'$E16="{k}"'], fill=PatternFill("solid", fgColor=v)))

# ---------------------------------------------------------------- Action log
al = wb.create_sheet("Action_Log")
ah = [("Date agreed", 12), ("Forum", 16), ("Action", 50), ("Owner", 14), ("Due date", 11), ("Closed date", 11), ("Status", 11), ("Days open", 9)]
for i, (h, w) in enumerate(ah, 1):
    c = al.cell(row=1, column=i, value=h)
    c.font, c.fill = HDR, HFILL
    al.column_dimensions[get_column_letter(i)].width = w
actions = [
    (D(2026, 11, 24), "SLT weekly", "Share revised 5G acceptance criteria with Regulatory", "Technology", D(2026, 11, 28), D(2026, 11, 27)),
    (D(2026, 11, 24), "SLT weekly", "Circulate cost programme savings baseline", "Finance", D(2026, 12, 2), None),
    (D(2026, 12, 1), "CEO 1:1 review", "Confirm Q4 Board pack storyline and owners", "CEO Office", D(2026, 12, 3), D(2026, 12, 3)),
    (D(2026, 12, 1), "SLT weekly", "Provide Chattogram region dealer data", "Sales", D(2026, 12, 4), None),
    (D(2026, 12, 1), "SLT weekly", "Nominate Scope 2 energy data owner", "Technology", D(2026, 12, 9), None),
]
for r, a in enumerate(actions, 2):
    for c, v in enumerate(a, 1):
        cell = al.cell(row=r, column=c, value=v)
        cell.font = BLUE
        if c in (1, 5, 6):
            cell.number_format = DATE
    al[f"G{r}"] = f'=IF(F{r}<>"","Closed",IF({S_DATE}>E{r},"Overdue","Open"))'
    al[f"H{r}"] = f'=IF(F{r}<>"",F{r}-A{r},{S_DATE}-A{r})'
    al[f"G{r}"].font = BLACK
    al[f"H{r}"].font = BLACK
al["J1"] = "Open actions"
al["K1"] = f'=COUNTIF(G2:G{len(actions)+1},"Open")+COUNTIF(G2:G{len(actions)+1},"Overdue")'
al["J2"] = "Overdue actions"
al["K2"] = f'=COUNTIF(G2:G{len(actions)+1},"Overdue")'
for c in ("J1", "J2"):
    al[c].font = BOLD
al.column_dimensions["J"].width = 16

wb.move_sheet("Exception_Report", offset=-1)
wb.save(OUT)
print("saved")
