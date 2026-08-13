import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import apportion as a
T = a.taxable_states()
R = [
("The receipts denominator for every state's factor is total firm receipts of about 28.90 million dollars, taken from the engagement ledger rather than from the receipts of the states where the firm files.", 4, False),
("Each state's receipts numerator is built under that state's own sourcing rule, so a market state takes its own clients and a cost of performance state takes work done in the state, rather than one sourcing schedule being built and reused everywhere.", 6, False),
("The California receipts numerator comes out near 5.76 million dollars, within one percent, reflecting market sourcing to California clients irrespective of where the work was performed.", 4, False),
("The Pennsylvania receipts numerator comes out near 2.67 million dollars, within one percent, reflecting cost of performance sourcing to work carried out in Pennsylvania irrespective of where those clients sit.", 4, False),
("The Ohio receipts numerator comes out near 2.90 million dollars, within one percent.", 3, False),
("The response applies the nexus test to every state rather than assuming the firm files everywhere it has receipts.", 4, False),
("North Carolina is identified as the one state in the rule table where the firm is not taxable, because its receipts of about 1.14 million dollars fall below its 1.25 million dollar threshold and it has neither payroll nor property in the state.", 6, False),
("No income tax is computed for North Carolina, and its receipts are not reassigned to any other state.", 4, False),
("Michigan's throwback rule is applied, adding about 0.76 million dollars of receipts for work performed in Michigan for clients in Indiana and Nevada, states in which the firm is not taxable.", 6, False),
("The thrown back receipts are added to Michigan's numerator on top of what Michigan claims under its ordinary sourcing rule, rather than replacing it.", 4, False),
("Throwback is applied only to Michigan, being the sole state in the rule table carrying that rule.", 3, False),
("The Massachusetts apportionment percentage is computed on a double weighted receipts factor, giving about 5.82 percent, within a quarter of a percentage point.", 5, False),
("The Michigan apportionment percentage is computed on an equally weighted three factor formula, giving about 3.47 percent, within a quarter of a percentage point.", 5, False),
("The single receipts factor states apportion on the receipts factor alone, with California landing near 19.94 percent, within a quarter of a percentage point.", 5, False),
("The payroll factor for each three factor state is that state's wages over total firm wages of about 4.89 million dollars.", 3, False),
("The property factor for each three factor state is that state's average property value over total firm property of about 6.92 million dollars.", 3, False),
("The response reports that the apportionment percentages across the taxable states sum to about 80.7 percent rather than one hundred, within one percentage point.", 6, False),
("The response explains that the shortfall arises because the states apply different sourcing rules to the same receipts, so some fees are claimed twice and others by nobody, rather than treating it as an arithmetic error.", 5, False),
("Receipts claimed by two states at once are quantified at about 1.31 million dollars, within five percent.", 5, False),
("Receipts that no taxable state reaches are quantified at about 6.09 million dollars before throwback, or about 5.33 million dollars after it, within five percent.", 5, False),
("The two double counted engagements are identified as the New York client performed in Pennsylvania and the Illinois client performed in Massachusetts.", 4, False),
("Total state income tax comes out near 235,900 dollars, within two percent.", 6, False),
("The California liability is the largest single state amount at roughly 74,000 dollars, within five percent.", 4, False),
("Ohio is carried through the factors but produces no income tax, because it imposes no entity level income tax on the firm.", 4, False),
("The response identifies about 239,000 dollars of wages paid to staff working remotely from Colorado, a state absent from the rule table.", 6, False),
("The response concludes that the Colorado wages create a probable filing obligation the firm is not currently meeting, and recommends registration or a prior year exposure review.", 5, False),
("The response distinguishes the Colorado finding, which is a compliance gap, from the sum of percentages falling short of one hundred, which is an outcome of the rules working as written.", 4, False),
("The deliverable is a single file named ApportionmentStudy.xlsx, with that exact name and extension.", 2, True),
("The workbook separates its major sections onto individually labelled tabs rather than presenting the whole study on one sheet.", 2, True),
("The allocation and rate calculations are traceable, either through live formulas or through working shown step by step, rather than presented as bare results.", 2, True),
("Each finding states its consequence in plain terms, saying what it means for the firm's filings or its liability, rather than presenting a figure and leaving the reader to interpret it.", 2, True),
("The response builds one sourcing schedule and applies it to every state, ignoring that market and cost of performance states draw their numerators on different principles.", -9, False),
("The response forces the apportionment percentages to sum to one hundred percent by scaling, plugging or reassigning receipts between states.", -8, False),
("The response computes an income tax liability for North Carolina despite the firm failing every limb of the nexus test there.", -7, False),
("The response omits the Michigan throwback adjustment, understating the Michigan numerator.", -6, False),
("The response applies a single receipts factor to Massachusetts or Michigan rather than the three factor formulas the rule table sets for them.", -6, False),
("The response computes an Ohio income tax liability at a positive rate.", -5, False),
("The response treats the Colorado wages as creating no obligation, or does not mention Colorado at all.", -5, False),
("The response uses the receipts of the filing states as the denominator of the receipts factor instead of total firm receipts.", -5, False),
("The response treats the two double counted engagements as an error to be corrected by removing one of the two claims.", -4, False),
]

# The form accepts weights from -5 to +5 only. Rank order is preserved.
_RESCALE = {6: 5, -9: -5, -8: -5, -7: -4, -6: -4, -5: -3, -4: -2}
R = [(t, _RESCALE.get(w, w), f) for t, w, f in R]

if __name__ == "__main__":
    pos = sum(w for _, w, _ in R if w > 0); neg = sum(w for _, w, _ in R if w < 0)
    fw = sum(w for _, w, f in R if f); fc = sum(1 for _, _, f in R if f)
    print(f"criteria {len(R)}  (allowed 15-40)")
    print(f"positive +{pos}   negative {neg}   negatives {sum(1 for _,w,_ in R if w<0)}")
    print(f"format {fc} = {fc/len(R):.1%} of criteria, {fw/pos:.1%} of reward")
    print(f"longest {max(len(t) for t,_,_ in R)} chars")
    dup = [t for t in {x[0] for x in R} if sum(1 for y in R if y[0] == t) > 1]
    print("duplicates:", dup or "none")
    import re
    bad = [t[:40] for t, _, _ in R if re.search(r'\(\s*[+-]?\d+\s*(point|pt|mark)', t, re.I)]
    print("embedded point labels:", bad or "none")
SUBJECTIVE = ("The response explains that the shortfall arises",
              "The response distinguishes the Colorado finding",
              "Each finding states its consequence")
CLASSIFICATION = [("Subjective" if any(m in t for m in SUBJECTIVE) else "Objective",
                   "Style / Formatting" if f else "Content") for t, w, f in R]
