import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import apportion as a
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as CL
from docx import Document
from docx.shared import Pt, RGBColor
OUT = "/home/azureuser/geranium_tasks/task4_tax/input_files"
NAVY = "1F3552"
THIN = Side(style="thin", color="C9CFD6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def sheet(wb, title, headers, rows, w=None, f=None, note=None, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    r = 1
    if note:
        c = ws.cell(1, 1, note)
        c.font = Font(italic=True, size=9, color="4A5560")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=max(3, len(headers)))
        ws.row_dimensions[1].height = 26
        r = 4
    for i, h in enumerate(headers, 1):
        c = ws.cell(r, i, h)
        c.font = Font(bold=True, color="FFFFFF", size=9.5)
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[r].height = 30
    for j, row in enumerate(rows, r + 1):
        for i, v in enumerate(row, 1):
            c = ws.cell(j, i, v)
            c.border = BOX
            c.font = Font(size=9.5)
            if f and f.get(i):
                c.number_format = f[i]
            c.alignment = Alignment(vertical="top", wrap_text=(i == 2))
    for i, v in (w or {}).items():
        ws.column_dimensions[CL(i)].width = v
    ws.freeze_panes = ws.cell(r + 1, 1)
    return ws


# ------------------------------------------------- 1. engagement ledger ----
wb = Workbook()
rows = []
for eid, client, cs, perf, fee in a.ENGAGEMENTS:
    items = sorted(perf.items(), key=lambda x: -x[1])
    s1, sh1 = items[0]
    s2, sh2 = (items[1] if len(items) > 1 else ("", None))
    rows.append([eid, client, cs, s1, sh1, s2, sh2, fee])
sheet(wb, "Engagement Ledger",
      ["Engagement", "Client", "Client location (benefit received)",
       "Work performed in", "Share", "Also performed in", "Share", f"FY{a.FY} fee (USD)"],
      rows, w={1: 11, 2: 32, 3: 17, 4: 14, 5: 8, 6: 15, 7: 8, 8: 15},
      f={5: '0%', 7: '0%', 8: '#,##0'},
      note=("Closed engagements for the year. Client location is where the client receives the benefit "
            "of the service. Where an engagement was staffed out of more than one office the split is "
            "shown; shares are of fee, not of hours."), first=True)
sheet(wb, "Fee Reconciliation",
      ["Line", "Amount (USD)"],
      [["Fees billed on closed engagements", sum(e[4] for e in a.ENGAGEMENTS)],
       ["Engagements in the ledger", len(a.ENGAGEMENTS)],
       ["Tied to the federal return, line 1c", sum(e[4] for e in a.ENGAGEMENTS)]],
      w={1: 40, 2: 18}, f={2: '#,##0'},
      note="Agreed to the federal return by the tax department on 14 February.")
wb.save(f"{OUT}/EngagementLedger.xlsx")

# --------------------------------------------- 2. payroll and property -----
wb = Workbook()
sheet(wb, "Payroll by Employee",
      ["Employee", "Name", "Primary work state", f"FY{a.FY} wages (USD)"],
      [[i, n, s, p] for i, n, s, p in a.EMPLOYEES],
      w={1: 11, 2: 22, 3: 18, 4: 17}, f={4: '#,##0'},
      note=("Wages as reported on the state withholding returns. Primary work state is where the "
            "employee performed the majority of services during the year, which for the remote staff "
            "is their home state rather than the office they report to."), first=True)
sheet(wb, "Property by Location",
      ["State", "Location", "Average value (USD)"],
      [[s, d, v] for s, d, v in a.PROPERTY],
      w={1: 8, 2: 42, 3: 20}, f={3: '#,##0'},
      note=(f"Owned property at average net book value. Leased property is included at "
            f"{a.LEASE_CAPITALIZATION} times annual rent, which is the multiple the firm has used "
            f"consistently."))
wb.save(f"{OUT}/PayrollAndProperty.xlsx")
print("spreadsheets written")

# ------------------------------------------------ 3. state rule table -----
def newdoc(title, sub):
    d = Document()
    st = d.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5)
    h = d.add_paragraph(); r = h.add_run(title)
    r.bold = True; r.font.size = Pt(15); r.font.color.rgb = RGBColor(0x1F, 0x35, 0x52)
    s = d.add_paragraph(); r2 = s.add_run(sub)
    r2.italic = True; r2.font.size = Pt(9.5); r2.font.color.rgb = RGBColor(0x4A, 0x55, 0x60)
    return d


def head(d, t):
    p = d.add_paragraph(); r = p.add_run(t)
    r.bold = True; r.font.size = Pt(11); r.font.color.rgb = RGBColor(0x1F, 0x35, 0x52)


d = newdoc("State apportionment rules in force",
           f"{a.FIRM} — internal summary maintained by the tax department, FY{a.FY}")
d.add_paragraph(
    "This table is the firm's own summary of the rules we apply in each state where we file or may "
    "be required to file. It is the authority for this study. Where a state's treatment has changed "
    "during the year the position shown is the one in force at the close of the year.")
t = d.add_table(rows=1, cols=6); t.style = "Light Grid Accent 1"
for i, h in enumerate(["State", "Apportionment formula", "Receipts sourcing", "Throwback",
                       "Receipts threshold", "Rate"]):
    c = t.rows[0].cells[i]; c.text = h
    c.paragraphs[0].runs[0].bold = True
FORM = {"SS": "Single receipts factor", "3F": "Three factor, equally weighted",
        "3D": "Three factor, receipts double weighted"}
SRC = {"MKT": "Market, to the client location", "COP": "Cost of performance, to where the work was done"}
for code, (nm, fm, src, tb, th, _, rate) in a.STATES.items():
    row = t.add_row().cells
    row[0].text = f"{nm} ({code})"; row[1].text = FORM[fm]; row[2].text = SRC[src]
    row[3].text = "Yes" if tb else "No"; row[4].text = f"${th:,}"
    row[5].text = f"{rate:.2%}" if rate else "no income tax"
head(d, "How the receipts factor is built")
d.add_paragraph(
    "Each state decides for itself which receipts belong in its numerator, and the states do not agree "
    "with one another. A market state takes the receipts of clients located in that state, wherever the "
    "work was actually carried out. A cost of performance state takes the receipts for work carried out "
    "in that state, wherever the client happens to sit. The denominator is the same everywhere: total "
    "receipts of the firm from all sources. Because the numerators are drawn on different principles, "
    "the same fee can appear in two states' numerators or in none, and the apportionment percentages "
    "across the states will not sum to one hundred percent. That is a feature of the rules rather than "
    "an error in the arithmetic, and it should be reported rather than forced to balance.")
head(d, "Throwback")
d.add_paragraph(
    "A state with a throwback rule adds to its own numerator any receipts for work performed in that "
    "state where the client is located in a state in which the firm is not taxable. The test is whether "
    "the firm is taxable in the destination state, not whether it happens to file there. Receipts thrown "
    "back are additional to the receipts the state claims under its ordinary sourcing rule.")
head(d, "When a state may tax the firm")
d.add_paragraph(
    "The firm is taxable in a state if it has payroll in that state, or property in that state, or "
    "receipts sourced to that state under that state's own rule at or above the threshold shown. Any one "
    "of the three is sufficient. Payroll means wages paid to an employee whose primary work state is "
    "that state, including an employee working remotely from home. A state in which none of the three "
    "is met imposes no filing obligation and takes no share of income, and the receipts sourced to it "
    "are not reassigned to another state unless a throwback rule reaches them.")
head(d, "The three formulas")
d.add_paragraph(
    "A single receipts factor state apportions on the receipts factor alone. An equally weighted three "
    "factor state averages the receipts, payroll and property factors. A double weighted state counts "
    "the receipts factor twice and divides by four. Payroll and property factors are the state's share "
    "of firm wide wages and of firm wide average property value.")
head(d, "Ohio")
d.add_paragraph(a.OHIO_NOTE + " Its receipts factor is still needed because the firm reports it, and "
                "because Ohio is the origin state for work performed from the headquarters.")
d.save(f"{OUT}/StateRuleTable.docx")

# ---------------------------------------------------- 4. planning memo ----
d = newdoc("FY2026 state apportionment and nexus study",
           f"{a.FIRM} — note to the tax department")
d.add_paragraph(
    f"We need the FY{a.FY} apportionment worked up before the extended returns go out. Apportionable "
    f"income agreed with the audit team is ${a.APPORTIONABLE_INCOME:,}, and that figure is settled, so "
    f"the work is entirely in the factors and in deciding where we are taxable at all.")
d.add_paragraph(
    "Two things have changed this year and I do not think either is reflected in last year's schedule. "
    "We staffed several engagements out of offices other than the one that holds the client "
    "relationship, which matters because the states do not source receipts the same way. And we have "
    "people working remotely who are not sitting in any office we lease.")
d.add_paragraph(
    "Please work each state on its own terms rather than building one sourcing schedule and reusing it. "
    "I would rather see the percentages come out to something other than one hundred percent, with the "
    "reason set out, than see them forced to add up. Where we are picking up receipts twice, or where "
    "receipts are falling out of every numerator, I want the amount.")
d.add_paragraph(
    "Flag anything that suggests a filing obligation we are not currently meeting. The rule table covers "
    "the states we know about; it does not necessarily cover everywhere we now have people.")
d.save(f"{OUT}/PlanningMemo.docx")
print("documents written")
