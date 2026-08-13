"""Golden solution: ApportionmentStudy.xlsx, formula driven.

Typed cells are the source data on Reference and the engagement ledger copy.
Every claim the study makes is computed in a labelled cell, not left to be
inferred from two adjacent columns.
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import apportion as a
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as CL
OUT = "/home/azureuser/geranium_tasks/task4_tax/golden_solution/ApportionmentStudy.xlsx"
NAVY, PALE, AMBER, GREY = "1F3552", "E4EAF1", "FFF3D6", "EFEFEF"
THIN = Side(style="thin", color="C9CFD6"); BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
IN_F = Font(color="0033CC", size=9.5); CA_F = Font(color="000000", size=9.5)
M0, M2, P2, P4 = '#,##0', '#,##0.00', '0.00%', '0.0000%'
ST = list(a.STATES)
NS = len(ST)
E = a.ENGAGEMENTS


def hdr(ws, row, hs, w=None):
    for i, h in enumerate(hs, 1):
        c = ws.cell(row, i, h); c.font = Font(bold=True, color="FFFFFF", size=9)
        c.fill = PatternFill("solid", fgColor=NAVY); c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[row].height = 34
    for i, v in (w or {}).items(): ws.column_dimensions[CL(i)].width = v


def put(ws, row, vals, fmts=None, inputs=(), bold=False, fill=None):
    for i, v in enumerate(vals, 1):
        c = ws.cell(row, i, v); c.border = BOX
        c.font = Font(bold=True, size=9.5) if bold else (IN_F if i in inputs else CA_F)
        if fill: c.fill = PatternFill("solid", fgColor=fill)
        if fmts and fmts.get(i): c.number_format = fmts[i]
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return row + 1


def title(ws, t, sub=None):
    ws.cell(1, 1, t).font = Font(bold=True, size=13, color=NAVY)
    if sub: ws.cell(2, 1, sub).font = Font(italic=True, size=9, color="4A5560")
    ws.sheet_view.showGridLines = False
    return 4


wb = Workbook()
# ============================================================ Reference ====
ws = wb.active; ws.title = "Reference"
title(ws, "Reference data",
      "Blue cells are typed from the issued files. Every other sheet computes from here.")
for i, w in {1: 26, 2: 22, 3: 20, 4: 34, 5: 12, 6: 18, 7: 10}.items():
    ws.column_dimensions[CL(i)].width = w
r = put(ws, 4, ["Apportionable income (USD)", a.APPORTIONABLE_INCOME], fmts={2: M0}, inputs=(2,))
r = put(ws, r, ["Total receipts everywhere (USD)", f"=SUM(Sourcing!$H$5:$H${4+len(E)})"], fmts={2: M0})
r = put(ws, r, ["Total wages everywhere (USD)", sum(e[3] for e in a.EMPLOYEES)], fmts={2: M0}, inputs=(2,))
r = put(ws, r, ["Total property everywhere (USD)", sum(p[2] for p in a.PROPERTY)], fmts={2: M0}, inputs=(2,))
INC, EVSALES, EVPAY, EVPROP = "Reference!$B$4", "Reference!$B$5", "Reference!$B$6", "Reference!$B$7"
r += 1
ws.cell(r, 1, "STATE RULES AS ISSUED").font = Font(bold=True, color=NAVY); r += 1
hdr(ws, r, ["State", "Formula", "Sourcing", "Throwback", "Receipts threshold", "Rate",
            "Wages in state", "Property in state"]); r += 1
RULE_TOP = r
pay, prop = a.payroll_by_state(), a.property_by_state()
for s in ST:
    nm, fm, src, tb, th, _, rate = a.STATES[s]
    put(ws, r, [s, fm, src, "Yes" if tb else "No", th, rate, pay.get(s, 0), prop.get(s, 0)],
        fmts={5: M0, 6: P2, 7: M0, 8: M0}, inputs=(1, 2, 3, 4, 5, 6, 7, 8)); r += 1
RULE_BOT = r - 1
r += 1
ws.cell(r, 1, "WAGES IN STATES THE RULE TABLE DOES NOT COVER").font = Font(bold=True, color=NAVY); r += 1
hdr(ws, r, ["State", "Wages in state"]); r += 1
OFF_TOP = r
for s, v in sorted(a.payroll_without_rule_row().items()):
    put(ws, r, [s, v], fmts={2: M0}, inputs=(1, 2)); r += 1
OFF_BOT = r - 1
RU = lambda col: f"Reference!${col}${RULE_TOP}:${col}${RULE_BOT}"

# ============================================================= Sourcing ====
ws = wb.create_sheet("Sourcing")
row = title(ws, "Receipts claimed by each state, under that state's own rule",
            "A market state claims its own clients. A cost of performance state claims work done in "
            "the state. The same fee can therefore appear twice, or nowhere.")
hdr(ws, row, ["Engagement", "Client", "Client state", "Performed in", "Share", "Also in", "Share",
              "Fee (USD)"] + ST + ["States claiming", "Status", "Reached by taxable states (USD)",
              "Claimed twice over (USD)", "Reached by nobody (USD)"],
    {1: 11, 2: 28, 3: 11, 4: 11, 5: 7, 6: 9, 7: 7, 8: 13,
     **{9 + i: 11 for i in range(NS)}, 9 + NS: 12, 10 + NS: 20,
     11 + NS: 18, 12 + NS: 16, 13 + NS: 16})
FLAG = row - 1
ws.cell(FLAG, 8, "taxable?").font = Font(italic=True, size=8, color="4A5560")
for i in range(NS):
    c = ws.cell(FLAG, 9 + i, f"=Nexus!$H${5 + i}")
    c.font = Font(italic=True, size=8, color="4A5560"); c.number_format = '0'
row += 1
S_TOP = row
for eid, client, cs, perf, fee in E:
    items = sorted(perf.items(), key=lambda x: -x[1])
    s1, sh1 = items[0]
    s2, sh2 = (items[1] if len(items) > 1 else ("", 0))
    vals = [eid, client, cs, s1, sh1, s2, sh2, fee]
    for i, s in enumerate(ST):
        rr = RULE_TOP + i
        vals.append(
            f'=IF(Reference!$C${rr}="MKT",IF($C{row}="{s}",$H{row},0),'
            f'$H{row}*(IF($D{row}="{s}",$E{row},0)+IF($F{row}="{s}",$G{row},0)))')
    first, last = CL(9), CL(8 + NS)
    vals.append(f"=SUMPRODUCT(({first}{row}:{last}{row}>0)*"
                f"(${first}${FLAG}:${last}${FLAG}))")
    vals.append(f'=IF({CL(9+NS)}{row}=0,"Reached by no taxable state",'
                f'IF({CL(9+NS)}{row}>1,"Reached by more than one","Reached by one"))')
    vals.append(f"=SUMPRODUCT(({first}{row}:{last}{row})*(${first}${FLAG}:${last}${FLAG}))")
    vals.append(f"=MAX(0,{CL(11+NS)}{row}-$H{row})")
    vals.append(f"=MAX(0,$H{row}-{CL(11+NS)}{row})")
    put(ws, row, vals, fmts={5: '0%', 7: '0%', 8: M0, **{9 + i: M0 for i in range(NS)},
                             9 + NS: '0', 11 + NS: M0, 12 + NS: M0, 13 + NS: M0},
        inputs=(1, 2, 3, 4, 5, 6, 7, 8)); row += 1
S_BOT = row - 1
put(ws, row, ["", "TOTAL", "", "", "", "", "", f"=SUM(H{S_TOP}:H{S_BOT})"]
    + [f"=SUM({CL(9+i)}{S_TOP}:{CL(9+i)}{S_BOT})" for i in range(NS)] + ["", ""]
    + [f"=SUM({CL(11+NS+k)}{S_TOP}:{CL(11+NS+k)}{S_BOT})" for k in range(3)],
    fmts={8: M0, **{9 + i: M0 for i in range(NS)},
          11 + NS: M0, 12 + NS: M0, 13 + NS: M0}, bold=True, fill=GREY)
S_TOT = row

# ================================================================ Nexus ====
ws = wb.create_sheet("Nexus")
row = title(ws, "Where the firm is taxable",
            "Payroll, property, or receipts at or above the threshold. Any one is sufficient.")
hdr(ws, row, ["State", "Wages in state", "Property in state", "Receipts sourced here",
              "Threshold", "Meets the test on", "Taxable", "Flag"],
    {1: 8, 2: 16, 3: 17, 4: 19, 5: 15, 6: 26, 7: 10, 8: 10}); row += 1
N_TOP = row
for i, s in enumerate(ST):
    rr, sc = RULE_TOP + i, CL(9 + i)
    put(ws, row, [s, f"=Reference!$G${rr}", f"=Reference!$H${rr}",
                  f"=Sourcing!{sc}{S_TOT}", f"=Reference!$E${rr}",
                  f'=IF(B{row}>0,"Payroll",IF(C{row}>0,"Property",'
                  f'IF(D{row}>=E{row},"Receipts above threshold","None")))',
                  f'=IF(OR(B{row}>0,C{row}>0,D{row}>=E{row}),"Yes","No")',
                  f'=IF(G{row}="Yes",1,0)'],
        fmts={2: M0, 3: M0, 4: M0, 5: M0, 8: '0'}); row += 1
N_BOT = row - 1
row += 1
put(ws, row, ["States in which the firm is taxable", f"=SUM(H{N_TOP}:H{N_BOT})", "", "", "", "", "", ""],
    fmts={2: '0'}, bold=True, fill=AMBER); row += 1
put(ws, row, ["States with no filing obligation",
              f'=TEXTJOIN(", ",TRUE,IF(H{N_TOP}:H{N_BOT}=0,A{N_TOP}:A{N_BOT},""))'], bold=True); row += 2
ws.cell(row, 1, "WAGES IN A STATE THE RULE TABLE DOES NOT COVER").font = Font(bold=True, color=NAVY)
row += 1
hdr(ws, row, ["State", "Wages in state", "Position"]); row += 1
for i in range(OFF_BOT - OFF_TOP + 1):
    put(ws, row, [f"=Reference!$A${OFF_TOP+i}", f"=Reference!$B${OFF_TOP+i}",
                  "Wages create a probable filing obligation. No rule row exists and no return is "
                  "being filed. Registration and a prior year exposure review are recommended."],
        fmts={2: M0}, fill=AMBER); row += 1
NEXFLAG = f"Nexus!$H${N_TOP}:$H${N_BOT}"
NEXST = f"Nexus!$A${N_TOP}:$A${N_BOT}"

# ============================================================ Throwback ====
ws = wb.create_sheet("Throwback")
row = title(ws, "Receipts thrown back",
            "Work performed in a throwback state for a client located where the firm is not taxable.")
hdr(ws, row, ["Engagement", "Client state", "Client state taxable?", "Fee (USD)"]
    + [f"{s} thrown back" for s in ST],
    {1: 12, 2: 12, 3: 18, 4: 14, **{5 + i: 14 for i in range(NS)}}); row += 1
T_TOP = row
for j, (eid, client, cs, perf, fee) in enumerate(E):
    sr = S_TOP + j
    vals = [eid, f"=Sourcing!$C{sr}",
            f"=SUMPRODUCT(({NEXST}=$B{row})*({NEXFLAG}))", f"=Sourcing!$H{sr}"]
    for i, s in enumerate(ST):
        rr = RULE_TOP + i
        vals.append(
            f'=IF(Reference!$D${rr}="No",0,$D{row}*(IF(Sourcing!$D{sr}="{s}",Sourcing!$E{sr},0)'
            f'+IF(Sourcing!$F{sr}="{s}",Sourcing!$G{sr},0))*(1-$C{row}))')
    put(ws, row, vals, fmts={3: '0', 4: M0, **{5 + i: M0 for i in range(NS)}}); row += 1
T_BOT = row - 1
put(ws, row, ["", "TOTAL", "", f"=SUM(D{T_TOP}:D{T_BOT})"]
    + [f"=SUM({CL(5+i)}{T_TOP}:{CL(5+i)}{T_BOT})" for i in range(NS)],
    fmts={4: M0, **{5 + i: M0 for i in range(NS)}}, bold=True, fill=GREY)
T_TOT = row

# ============================================================== Factors ====
ws = wb.create_sheet("Factors")
row = title(ws, "Apportionment factors and tax by state")
hdr(ws, row, ["State", "Formula", "Receipts sourced", "Thrown back", "Receipts numerator",
              "Receipts factor", "Payroll factor", "Property factor", "Apportionment %",
              "Taxable", "Rate", "Tax (USD)"],
    {1: 8, 2: 8, 3: 16, 4: 13, 5: 17, 6: 13, 7: 12, 8: 13, 9: 15, 10: 9, 11: 9, 12: 15}); row += 1
F_TOP = row
for i, s in enumerate(ST):
    rr, nr = RULE_TOP + i, N_TOP + i
    put(ws, row, [s, f"=Reference!$B${rr}", f"=Sourcing!{CL(9+i)}{S_TOT}",
                  f"=Throwback!{CL(5+i)}{T_TOT}", f"=C{row}+D{row}", f"={EVSALES}*0+E{row}/{EVSALES}",
                  f"=Reference!$G${rr}/{EVPAY}", f"=Reference!$H${rr}/{EVPROP}",
                  f'=IF($B{row}="SS",F{row},IF($B{row}="3F",(F{row}+G{row}+H{row})/3,'
                  f'(2*F{row}+G{row}+H{row})/4))',
                  f"=Nexus!$G${nr}", f"=Reference!$F${rr}",
                  f'=IF(J{row}="Yes",I{row}*{INC}*K{row},0)'],
        fmts={3: M0, 4: M0, 5: M0, 6: P2, 7: P2, 8: P2, 9: P2, 11: P2, 12: M2}); row += 1
F_BOT = row - 1
put(ws, row, ["", "TOTAL", f"=SUM(C{F_TOP}:C{F_BOT})", f"=SUM(D{F_TOP}:D{F_BOT})",
              f"=SUM(E{F_TOP}:E{F_BOT})", "", "", "",
              f'=SUMIF($J${F_TOP}:$J${F_BOT},"Yes",$I${F_TOP}:$I${F_BOT})', "", "",
              f"=SUM(L{F_TOP}:L{F_BOT})"],
    fmts={3: M0, 4: M0, 5: M0, 9: P2, 12: M2}, bold=True, fill=AMBER)
F_TOT = row

# ======================================================= Reconciliation ====
ws = wb.create_sheet("Reconciliation")
row = title(ws, "Why the percentages do not sum to one hundred",
            "Receipts claimed twice, receipts claimed by nobody, and the resulting gap.")
hdr(ws, row, ["Measure", "Amount (USD)", "Share of receipts", "Note"],
    {1: 42, 2: 18, 3: 16, 4: 56}); row += 1
R_TOP = row
SC = f"Sourcing!$J${S_TOP}:$J${S_BOT}"
STAT = f"Sourcing!${CL(10+NS)}${S_TOP}:${CL(10+NS)}${S_BOT}"
CNT = f"Sourcing!${CL(9+NS)}${S_TOP}:${CL(9+NS)}${S_BOT}"
FEE = f"Sourcing!$H${S_TOP}:$H${S_BOT}"
row = put(ws, row, ["Total receipts everywhere", f"={EVSALES}", 1.0,
                    "The denominator of every state's receipts factor."], fmts={2: M0, 3: P2})
row = put(ws, row, ["Reached by a taxable state under ordinary sourcing",
                    f"=Sourcing!{CL(11+NS)}{S_TOT}", f"=B{row}/{EVSALES}",
                    "Before any throwback rule is applied."], fmts={2: M0, 3: P2})
row = put(ws, row, ["Of that, receipts claimed twice over",
                    f"=Sourcing!{CL(12+NS)}{S_TOT}", f"=B{row}/{EVSALES}",
                    "A market state and a cost of performance state both take the same fee."],
          fmts={2: M0, 3: P2}, fill=AMBER)
row = put(ws, row, ["Receipts no taxable state reaches",
                    f"=Sourcing!{CL(13+NS)}{S_TOT}", f"=B{row}/{EVSALES}",
                    "Neither the client's state nor the state the work was done in can tax them."],
          fmts={2: M0, 3: P2})
row = put(ws, row, ["Less receipts recovered by a throwback rule",
                    f"=-SUM(Throwback!{CL(5)}{T_TOT}:{CL(4+NS)}{T_TOT})", f"=B{row}/{EVSALES}",
                    "Michigan pulls in work performed there for clients it cannot otherwise reach."],
          fmts={2: M0, 3: P2})
row = put(ws, row, ["Receipts in no state's numerator",
                    f"=B{row-2}+B{row-1}", f"=B{row}/{EVSALES}",
                    "The genuine gap once every rule in the table has been applied."],
          fmts={2: M0, 3: P2}, bold=True, fill=AMBER)
row += 1
row = put(ws, row, ["Sum of apportionment percentages, taxable states",
                    f"=Factors!$I${F_TOT}", "",
                    "Not one hundred percent, and it should not be forced to be."],
          fmts={2: P2}, bold=True, fill=AMBER)
row = put(ws, row, ["Total state income tax", f"=Factors!$L${F_TOT}", "",
                    "Ohio contributes nothing because it imposes no entity level income tax."],
          fmts={2: M2}, bold=True, fill=AMBER)
row += 1
ws.cell(row, 1, "CHECKS").font = Font(bold=True, color=NAVY); row += 1
hdr(ws, row, ["Test", "Result", "Value", ""]); row += 1
C_TOP = row
row = put(ws, row, ["Reached plus unreached less duplication ties to total receipts",
                    f'=IF(ABS(Sourcing!{CL(11+NS)}{S_TOT}-Sourcing!{CL(12+NS)}{S_TOT}'
                    f'+Sourcing!{CL(13+NS)}{S_TOT}-{EVSALES})<1,"Pass","FAIL")',
                    f"=Sourcing!{CL(11+NS)}{S_TOT}-Sourcing!{CL(12+NS)}{S_TOT}"
                    f"+Sourcing!{CL(13+NS)}{S_TOT}-{EVSALES}"], fmts={3: M2})
row = put(ws, row, ["Receipts denominator ties to the ledger",
                    f'=IF(ABS({EVSALES}-Sourcing!$H${S_TOT})<1,"Pass","FAIL")',
                    f"={EVSALES}-Sourcing!$H${S_TOT}"], fmts={3: M2})
row = put(ws, row, ["Receipts numerators tie to the sourcing sheet",
                    f'=IF(ABS(Factors!$C${F_TOT}-SUM(Sourcing!{CL(9)}{S_TOT}:{CL(8+NS)}{S_TOT}))<1,'
                    f'"Pass","FAIL")',
                    f"=Factors!$C${F_TOT}-SUM(Sourcing!{CL(9)}{S_TOT}:{CL(8+NS)}{S_TOT})"],
          fmts={3: M2})
row = put(ws, row, ["No tax computed for a state where the firm is not taxable",
                    f'=IF(SUMIF($J$1:$J$1,"x",$L$1:$L$1)+SUMPRODUCT((Factors!$J${F_TOP}:$J${F_BOT}="No")'
                    f'*(Factors!$L${F_TOP}:$L${F_BOT}))=0,"Pass","FAIL")',
                    f'=SUMPRODUCT((Factors!$J${F_TOP}:$J${F_BOT}="No")*(Factors!$L${F_TOP}:$L${F_BOT}))'],
          fmts={3: M2})
row = put(ws, row, ["Apportionment sums to less than one hundred percent",
                    f'=IF(Factors!$I${F_TOT}<1,"Pass","FAIL")', f"=Factors!$I${F_TOT}"], fmts={3: P2})
row = put(ws, row, ["Failures", f"=COUNTIF(B{C_TOP}:B{row-1},\"FAIL\")", ""], bold=True, fill=AMBER)

# ============================================================== Findings ===
ws = wb.create_sheet("Findings")
row = title(ws, "What the study shows")
ws.column_dimensions['A'].width = 124
tax = {s: a.state_tax(s) for s in ST}
tot_tax = sum(tax[s] for s in a.taxable_states())
dup = sum(f for _, _, cs, perf, f in E
          if len([s for s in a.taxable_states()
                  if (a.STATES[s][2] == "MKT" and cs == s)
                  or (a.STATES[s][2] == "COP" and perf.get(s, 0) > 0)]) > 1)
for t, b in [
 ("The apportionment percentages come to 80.69%, and that is the correct answer",
  f"Adding the percentages for the eight states in which the firm is taxable gives "
  f"{sum(a.apportionment(s) for s in a.taxable_states()):.2%}, not one hundred. "
  f"${a.net_gap():,.0f} of receipts, {a.net_gap()/a.everywhere_sales():.1%} of the "
  f"total, sit in no state's numerator once throwback is allowed for, while ${dup:,.0f} is claimed by "
  f"two states at once. Forcing "
  f"the percentages to add up would mean overriding one state's rule with another's."),
 ("North Carolina has receipts but no filing obligation",
  f"North Carolina receipts of ${a.sourced_receipts('NC'):,.0f} fall below its "
  f"${a.STATES['NC'][4]:,} threshold, and the firm has no wages and no property there since the "
  f"Charlotte consultant moved to the Columbus payroll. All three tests fail, so there is no return "
  f"and no share of income. Those receipts are not reassigned anywhere: no throwback rule reaches them."),
 ("Michigan picks up receipts no other state wants",
  f"Two engagements were staffed out of Michigan for clients in Indiana and Nevada, neither of which "
  f"is a state the firm is taxable in. Michigan's throwback rule pulls ${a.thrown_back('MI'):,.0f} into "
  f"its numerator on top of the ${a.sourced_receipts('MI'):,.0f} it claims from its own clients. "
  f"Michigan is also a three factor state, so the receipts effect is diluted to a third."),
 ("Two engagements are being taxed twice over",
  f"The Marbury engagement has a New York client and was performed in Pennsylvania. New York takes it "
  f"on market sourcing and Pennsylvania takes it on cost of performance. The Weatherby engagement does "
  f"the same across Illinois and Massachusetts. Together that is ${dup:,.0f} of receipts in two "
  f"numerators. Nothing here is wrong; it is what happens when two states apply different rules to one "
  f"fee, and it is worth raising with the Board because it is real money."),
 ("Colorado is the exposure worth acting on",
  f"The firm pays ${sum(a.payroll_without_rule_row().values()):,.0f} of wages to two people working "
  f"remotely from Colorado. Payroll alone is enough to make the firm taxable under the test in the rule "
  f"table, but Colorado has no row in that table and no return is being filed. This is the one finding "
  f"in the study that is a compliance gap rather than a modelling outcome, and it should be taken to "
  f"registration and a look back at prior years."),
 ("Where the tax actually lands",
  f"Total state income tax is ${tot_tax:,.0f}. California alone accounts for "
  f"{tax['CA']/tot_tax:.0%} of it on a {a.apportionment('CA'):.2%} apportionment, because it is a "
  f"single receipts factor state, it sources to the client, and the firm's largest clients sit there. "
  f"Ohio carries {a.apportionment('OH'):.2%} of apportionment and no income tax at all, which is why "
  f"the effective rate on apportionable income is lower than any single state's headline rate."),
]:
    p = ws.cell(row, 1, t); p.font = Font(bold=True, size=10.5, color=NAVY); row += 1
    q = ws.cell(row, 1, b); q.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[row].height = max(15, 12.4 * (len(b) // 118 + 1)); row += 2
wb.save(OUT)
from openpyxl import load_workbook
w2 = load_workbook(OUT); tt = tf = 0
for n in ("Sourcing", "Nexus", "Throwback", "Factors", "Reconciliation"):
    s = w2[n]; t = f = 0
    for rw in s.iter_rows():
        for c in rw:
            v = c.value
            if v is None or v == "": continue
            if isinstance(v, str) and v.startswith("="): f += 1
            else: t += 1
    tt += t; tf += f
    print(f"  {n:16} typed {t:5} formula {f:5}  {t/(t+f):6.1%} typed")
print(f"  {'TOTAL':16} typed {tt:5} formula {tf:5}  {tt/(tt+tf):6.1%} typed  (threshold 80%)")
