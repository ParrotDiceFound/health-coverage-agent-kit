"""Builds "coverage-comparison-template.xlsx": an anonymized household coverage comparison
for readers of "How I Used AI to Figure out My Family's Health Insurance". Laid out like the author's own
workbook, with a made-up household of four and example numbers only (no real people or conditions).

Tabs: Summary (front, with the vibe-coded disclaimer), Inputs, Care detail (expected care laid out by person, as in
Taylor's own workbook, then each person's top two major risks),
Household options (setups, then major risks by category with a household total, then hospitals by category).
Usage (from the repository root): uv run --with openpyxl --with pycel python build/build_coverage_template.py coverage-comparison-template.xlsx
After saving, store_answers() computes every formula with pycel and writes each answer into the file, so Mac
previews, email previews and agents that read the file without recalculating see numbers, not 0 or $0.
Excel, Numbers and Google Sheets still recalculate on open. The build stops with an error, rather than
saving a file without answers, if pycel is missing or any formula errors.
"""
import math
import sys
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
wb = Workbook()

BASE = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
BLUE = Font(name="Arial", size=10, color="0000FF")
TITLE = Font(name="Arial", size=12, bold=True)
NOTE = Font(name="Arial", size=9, color="404040")
HEAD = PatternFill("solid", fgColor="D9E1F2")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
RED_FONT = Font(name="Arial", size=10, color="9C0006", bold=True)
TOPLINE = Border(top=Side(style="thin", color="808080"))
CUR = '$#,##0;($#,##0);-'
PCT = '0.0%'
PCT2 = '0.00%'

ws = None


def put(cell, value, font=BASE, fmt=None, wrap=False):
    c = ws[cell]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def para(row, text, first="A", last="D"):
    c = put(f"{first}{row}", text, NOTE)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(f"{first}{row}:{last}{row}")
    chars = sum((ws.column_dimensions[chr(x)].width or 9) for x in range(ord(first), ord(last) + 1))
    ws.row_dimensions[row].height = 13 * max(1, math.ceil(len(text) * 1.1 / max(chars, 10))) + 3


def head_row(row, cols, height=None):
    for col in cols:
        c = ws[f"{col}{row}"]
        c.fill = HEAD
        c.font = BOLD
        c.alignment = Alignment(wrap_text=True, vertical="center")
    if height:
        ws.row_dimensions[row].height = height


# =====================================================================================
# Inputs
# =====================================================================================
ws = wb.active
ws.title = "Inputs"
for col, w in zip("ABCDEFGHIJ", [44, 9, 13, 13, 13, 15, 15, 13, 13, 13]):
    ws.column_dimensions[col].width = w
put("A1", "INPUTS - household coverage comparison (example)", TITLE)
para(2, "Blue = editable inputs; black = formulas. Every other tab reads from here, and each person's expected care is on the Care detail tab. "
        "Every number here is an example. Replace premiums with your own quotes (HealthSherpa or a broker), plan rules with each plan's "
        "Summary of Benefits and Coverage (SBC), health-sharing fees with the ministry's published prices, and the odds with your own judgment.",
     last="J")

PEOPLE = [6, 7, 8, 9]
put("A4", "PEOPLE")
heads = ["Person", "Age", "Plan A premium per month", "Plan B premium per month", "Health-sharing fee per month",
         "Has a condition health sharing would exclude (1/0)", "Odds per year: big bill tied to that condition",
         "Size of that bill", "Odds per year: new big bill", "Size of a new big bill"]
for col, h in zip("ABCDEFGHIJ", heads):
    put(f"{col}5", h)
head_row(5, "ABCDEFGHIJ", 54)
people = [
    ("Adult 1", 40, 560, 580, 250, 0, 0, 0, 0.005, 50000),
    ("Adult 2", 41, 575, 595, 250, 1, 0.01, 35000, 0.005, 50000),
    ("Child 1", 3, 340, 350, 125, 0, 0, 0, 0.004, 50000),
    ("Child 2", 1, 340, 350, 125, 0, 0, 0, 0.004, 50000),
]
assert len(people) == len(PEOPLE) == 4, ("The template prices a household of four. For another size, generalize PEOPLE, "
                                          "the range(4) loops, Care detail and the Household options path rows first.")
for r, (who, age, pa, pb, fee, flag, oc, sc, on, sn) in zip(PEOPLE, people):
    put(f"A{r}", who, BLUE)
    put(f"B{r}", age, BLUE, "0")
    for col, v in zip("CDE", (pa, pb, fee)):
        put(f"{col}{r}", v, BLUE, CUR)
    put(f"F{r}", flag, BLUE, "0")
    put(f"G{r}", oc, BLUE, PCT)
    put(f"H{r}", sc, BLUE, CUR)
    put(f"I{r}", on, BLUE, PCT)   # adults' odds are replaced below by a formula from their category odds
    put(f"J{r}", sn, BLUE, CUR)
para(10, "A condition health sharing would exclude: anything with signs, symptoms, testing or treatment before joining, under that ministry's "
         "pre-existing rules. Adults' odds of a new big bill combine their odds by category on Household options (Major risks by category), so "
         "enter those there; enter kids' odds here. The odds are judgment; registry rates (SEER cancer incidence by age and sex) beat a guess.",
     last="J")

put("A12", "TAX AND TIME"); put("B12", "Value"); put("C12", "Notes")
head_row(12, "ABC")
tax = [
    (13, "Marginal tax rate (federal plus state)", 0.22, PCT, "The rate your next dollar of income is taxed at."),
    (14, "Premium deduction applies (1/0)", 1, "0", "Self-employed health insurance deduction (Form 7206). Health-sharing fees don't qualify."),
    (15, "Premium deduction cap: self-employment profit available", 30000, CUR,
     "Each policy is capped by the net profit of the business it sits under. Check with your CPA."),
    (16, "Fund the HSA to the limit (1/0)", 1, "0", "Contributions are deductible whether or not you itemize."),
    (17, "HSA limit, family (2027)", 9000, CUR, "Rev. Proc. 2026-24. Two or more people on one HSA-eligible plan."),
    (18, "HSA limit, self-only (2027)", 4500, CUR, "One person on the plan."),
    (19, "Value of your time ($/hour)", 50, CUR, "Applied to admin hours: claims, prior authorizations, reimbursements."),
]
for row, label, v, fmt, note in tax:
    put(f"A{row}", label, wrap=True); put(f"B{row}", v, BLUE, fmt); put(f"C{row}", note, NOTE)

put("A21", "PLAN RULES (per person, in network)"); put("B21", "Plan A"); put("C21", "Plan B"); put("D21", "Notes")
head_row(21, "ABCD")
ws.merge_cells("D21:J21")
plans = [
    (22, "Plan name", "Bronze EPO with copays", "Bronze HSA, no copays", "From each plan's SBC.", None),
    (23, "Deductible", 7500, 7950, "", CUR),
    (24, "Out-of-pocket max per person", 12000, 7950, "Most family plans embed a per-person cap inside a family cap.", CUR),
    (25, "HSA-eligible (1/0)", 1, 1, "Every exchange bronze plan counts from 2026 (IRS Notice 2026-5).", "0"),
    (26, "Primary care visit before the deductible (blank = full price)", 50, None, "", CUR),
    (27, "Specialist visit before the deductible", 100, None, "", CUR),
    (28, "Urgent care before the deductible", 75, None, "", CUR),
    (29, "Generic drug copay", 25, None, "Pay cash when it's cheaper.", CUR),
    (30, "Admin hours per insured person per year", 3, 3, "Judgment. Prior authorizations and denials add up.", "0"),
    (31, "Coinsurance after the deductible (your share)", 0.4, 0, "From the SBC. 0 if the deductible equals the out-of-pocket max.", PCT),
]
for row, label, a, b, note, fmt in plans:
    put(f"A{row}", label, wrap=True)
    if a is not None:
        put(f"B{row}", a, BLUE, fmt)
    if b is not None:
        put(f"C{row}", b, BLUE, fmt)
    put(f"D{row}", note, NOTE); ws.merge_cells(f"D{row}:J{row}")
ws.row_dimensions[26].height = 27

put("A32", "HEALTH-SHARING RULES"); put("B32", "Value"); put("C32", "Notes")
head_row(32, "ABC")
share = [
    (33, "Ministry name", "Health-sharing ministry", None, "Use the ministry's current guidelines, not marketing pages."),
    (34, "Your share of each new event", 1250, CUR, "The amount you pay before sharing starts. Some ministries charge it per event, some per year."),
    (35, "Household maximum fee per month", 1000, CUR, "Some ministries cap the household (for example, a fixed number of units)."),
    (36, "Admin hours per member per year", 4, "0", "Judgment. Itemized bills and reimbursement paperwork."),
    (37, "Share of a pre-existing condition's bills it pays", 0, PCT, "Often nothing for the first year or two, then a capped amount."),
]
for row, label, v, fmt, note in share:
    put(f"A{row}", label, wrap=True); put(f"B{row}", v, BLUE, fmt); put(f"C{row}", note, NOTE)

put("A39", "Flag a big-bill year above", BOLD); put("B39", 50000, BLUE, CUR)
put("C39", "Big-bill cells on Household options and the Summary turn red above this, or at double that setup's routine year.", NOTE)
put("A40", "Low odds multiplier", BOLD); put("B40", 0.5, BLUE, "0.0")
put("C40", "The Summary shows expected big bills at your odds times these two, for a range. Or use the ends of your own ranges.", NOTE)
put("A41", "High odds multiplier", BOLD); put("B41", 2, BLUE, "0.0")

# Named references used below
RATE, DED_ON, DED_CAP, HSA_ON, HSA_FAM, HSA_SELF, TIME = (f"Inputs!$B${r}" for r in (13, 14, 15, 16, 17, 18, 19))
OOP = {"A": "Inputs!$B$24", "B": "Inputs!$C$24"}
DED = {"A": "Inputs!$B$23", "B": "Inputs!$C$23"}
COINS = {"A": "Inputs!$B$31", "B": "Inputs!$C$31"}
LOW_X, HIGH_X = "Inputs!$B$40", "Inputs!$B$41"
HSA_ELIG = {"A": "Inputs!$B$25", "B": "Inputs!$C$25"}
ADMIN_PLAN = {"A": "Inputs!$B$30", "B": "Inputs!$C$30"}
SHARE, HH_MAX, ADMIN_SHARE, PRE_SHARE, FLAG_AT = (f"Inputs!$B${r}" for r in (34, 35, 36, 37, 39))
# Conditional formatting can't point at another sheet in Google Sheets, so the rules read the flag through INDIRECT.
FLAG_CF = 'INDIRECT("Inputs!B39")'
ws.freeze_panes = "B6"


# =====================================================================================
# Care detail: each person's expected care, priced on each path. Laid out by person, like Taylor's own workbook:
# a header row per person, their items, an "expected care" subtotal, and what counts toward each plan's cap.
# =====================================================================================
ws = wb.create_sheet("Care detail")
for col, w in zip("ABCDEFGHIJ", [10, 44, 8, 11, 12, 13, 13, 13, 13, 50]):
    ws.column_dimensions[col].width = w
put("A1", "CARE DETAIL - each person's expected care in a normal year, priced on each path", TITLE)
para(2, "Build each person's list with that person, not from old notes. Each line shows what you'd pay for it on each path. On health sharing, "
        "routine care is paid cash, since it sits below the per-event amount (a line can override that, like the ER visits). Plan A and Plan B use "
        "the copays, deductible and coinsurance on Inputs, and each person's covered spending stops at that plan's out-of-pocket max. Each person "
        "has two blank lines for adding items. Big bills are on Household options.",
     last="J")
heads = ["Person", "Item", "Units per year", "Cash price", "Plan's allowed price", "Type", "Health sharing / cash",
         '="Plan A: "&Inputs!$B$22', '="Plan B: "&Inputs!$C$22', "Notes"]
for col, h in zip("ABCDEFGHIJ", heads):
    put(f"{col}4", h)
head_row(4, "ABCDEFGHIJ", 42)
items = {   # person index -> (item, units per year, cash price, plan's allowed price, type, note[, health-sharing cost per unit])
            # The optional last value overrides the cash price on health sharing: a number, or "share" for the lesser of the cash
            # price and your share of each new event (a sharable visit above that amount).
    0: [("Annual physical", 1, 250, 200, "Preventive", "$0 on a plan; cash on health sharing."),
        ("Sick visit", 1, 150, 120, "Primary care", "Copay on a plan that has one."),
        ("Labs ordered online", 2, 100, 0, "Cash anyway", "Paid cash by choice on every path, so it doesn't favor any of them."),
        ("Generic prescription (monthly fills)", 12, 15, 10, "Generic drug", "The copay or the plan's price, whichever is lower.")],
    1: [("Annual physical", 1, 250, 200, "Preventive", "$0 on a plan; cash on health sharing."),
        ("Specialist visits for an ongoing condition", 4, 300, 220, "Specialist", "Copay on Plan A; full price until the deductible on Plan B."),
        ("Imaging for that condition", 1, 600, 400, "Deductible", "Full allowed price, through the deductible."),
        ("Prescription for that condition (generic, monthly)", 12, 30, 20, "Generic drug",
         "Health sharing usually never shares long-term prescriptions, so it's cash there."),
        ("Test no plan covers", 1, 300, 0, "Not covered", "Cash on every path.")],
    2: [("Well-child visit", 1, 200, 150, "Preventive", "$0 on a plan; cash on health sharing."),
        ("Sick visits", 3, 150, 120, "Primary care", "Copay on a plan that has one."),
        ("Urgent care", 1, 200, 160, "Urgent care", ""),
        ("Expected ER visit (about a 1-in-5 chance)", 0.2, 2500, 1800, "Deductible",
         "Judgment. An expected share of one visit. On health sharing you pay your share of the event.", "share")],
    3: [("Well-child visits", 4, 200, 150, "Preventive", "$0 on a plan; cash on health sharing."),
        ("Vaccines", 1, 600, 0, "Preventive", "$0 on a plan; cash on health sharing."),
        ("Sick visits", 3, 150, 120, "Primary care", "Copay on a plan that has one."),
        ("Expected ER visit (about a 1-in-5 chance)", 0.2, 2500, 1800, "Deductible",
         "Judgment. An expected share of one visit. On health sharing you pay your share of the event.", "share")],
}
BLANK_LINES = 2
# Types that run through the deductible (full allowed price until it's met, then coinsurance).
DED_TYPES = ("Deductible", "Brand drug")
COPAY = {"A": {"Primary care": "Inputs!$B$26", "Specialist": "Inputs!$B$27", "Urgent care": "Inputs!$B$28", "Generic drug": "Inputs!$B$29"},
         "B": {"Primary care": "Inputs!$C$26", "Specialist": "Inputs!$C$27", "Urgent care": "Inputs!$C$28", "Generic drug": "Inputs!$C$29"}}
SECTION = PatternFill("solid", fgColor="EDEDED")


def covered(r, plan):
    """Plan cost of one line that counts toward the out-of-pocket cap (0 for Cash anyway and Not covered)."""
    def cp(kind):
        ref = COPAY[plan][kind]
        return f'IF({ref}="",E{r},MIN({ref},E{r}))'
    return (f'IF(F{r}="Preventive",0,IF(F{r}="Primary care",C{r}*{cp("Primary care")},'
            f'IF(F{r}="Specialist",C{r}*{cp("Specialist")},IF(F{r}="Urgent care",C{r}*{cp("Urgent care")},'
            f'IF(F{r}="Generic drug",C{r}*MIN(D{r},{cp("Generic drug")}),IF(F{r}="Deductible",C{r}*E{r},'
            f'IF(F{r}="Brand drug",C{r}*MIN(D{r},E{r}),0)))))))')


types = DataValidation(type="list", formula1='"Preventive,Primary care,Specialist,Urgent care,Generic drug,Brand drug,Deductible,Cash anyway,Not covered"',
                       allow_blank=True)
ws.add_data_validation(types)
CARE = {}   # person index -> subtotal cells on each path, plus what counts toward each plan's cap
r = 6
for i, pr in enumerate(PEOPLE):
    name = f"Inputs!$A${pr}"
    put(f"A{r}", f"=UPPER({name})", BOLD)
    for col in "ABCDEFGHIJ":
        ws[f"{col}{r}"].fill = SECTION
    r += 1
    first = r
    for k in range(len(items[i]) + BLANK_LINES):
        put(f"A{r}", f"={name}")
        if k < len(items[i]):
            item, units, cash, allowed, typ, note, *hs = items[i][k]
            put(f"B{r}", item, BLUE, wrap=True)
            put(f"C{r}", units, BLUE, "0.0")
            put(f"D{r}", cash, BLUE, CUR)
            put(f"E{r}", allowed, BLUE, CUR)
            put(f"F{r}", typ, BLUE)
            put(f"J{r}", note, NOTE, wrap=True)
        outside = f'IF(OR(F{r}="Cash anyway",F{r}="Not covered"),C{r}*D{r},0)'
        hs_unit = "D" + str(r)
        if k < len(items[i]) and hs:
            hs_unit = f"MIN(D{r},{SHARE})" if hs[0] == "share" else str(hs[0])
        put(f"G{r}", f"=C{r}*{hs_unit}", BASE, CUR)
        put(f"H{r}", f"={covered(r, 'A')}+{outside}", BASE, CUR)
        put(f"I{r}", f"={covered(r, 'B')}+{outside}", BASE, CUR)
        types.add(f"F{r}")
        r += 1
    last = r - 1
    rng = lambda col: f"{col}{first}:{col}{last}"
    out = f'SUMIF({rng("F")},"Cash anyway",{rng("G")})+SUMIF({rng("F")},"Not covered",{rng("G")})'
    tot, capr, dedr = r, r + 1, r + 2
    put(f"B{tot}", f'={name}&": expected care"', BOLD)
    put(f"G{tot}", f"=SUM({rng('G')})", BOLD, CUR)
    for col, plan in (("H", "A"), ("I", "B")):
        ded_sum = "+".join(f'SUMIF({rng("F")},"{t}",{rng(col)})' for t in DED_TYPES)
        put(f"{col}{tot}", f"={col}{capr}+{out}", BOLD, CUR)
        put(f"{col}{dedr}", f"=MIN({ded_sum},{DED[plan]})", BASE, CUR)
        put(f"{col}{capr}", f"=MIN(SUM({rng(col)})-({out})-({ded_sum})+{col}{dedr}+{COINS[plan]}*MAX(0,{ded_sum}-{DED[plan]}),{OOP[plan]})",
            BASE, CUR)
    for col in "BCDEFGHI":
        ws[f"{col}{tot}"].border = TOPLINE
    put(f"B{capr}", f'={name}&": plan cost-sharing so far (counts toward the out-of-pocket max)"', NOTE, wrap=True)
    put(f"B{dedr}", f'={name}&": deductible spent so far"', NOTE, wrap=True)
    ws.row_dimensions[capr].height = 27
    CARE[i] = {"S": f"'Care detail'!$G${tot}", "A": f"'Care detail'!$H${tot}", "B": f"'Care detail'!$I${tot}",
               "A_cap": f"'Care detail'!$H${capr}", "B_cap": f"'Care detail'!$I${capr}",
               "A_ded": f"'Care detail'!$H${dedr}", "B_ded": f"'Care detail'!$I${dedr}"}
    r = dedr + 2
para(r, "Types: Preventive is $0 on a plan. Primary care, Specialist, Urgent care and Generic drug use the copays on Inputs (a blank copay "
        "means full price until the deductible; a drug uses the cash price when that's cheaper). Deductible means the full allowed price until "
        "the deductible is met, then the coinsurance. Brand drug is the same, or cash when cheaper; if a plan has a brand copay before the "
        "deductible, add a copay row for it. Cash anyway is care you'd pay cash for whatever the coverage, so it doesn't count in a plan's favor. "
        "Not covered is care no plan pays for. If a provider is in network on only one plan, add a second line for the other plan as Not covered.",
     last="J")
TOT = r

# Major risk exposures (the article's Step 1): each person's top two big, unlikely events. A reference list, not
# priced here. Odds are referenced from Inputs and from the risk-by-category table on Household options, not retyped.
HO = "'Household options'"
T_CAT = dict(cancer=61, heart=62, accident=63, chronic=64, kids=65)   # rows of the category table on Household options
T_CAT_TOTAL = 66
rk = TOT + 3
put(f"A{rk}", "MAJOR RISK EXPOSURES - each person's top two (every category and the household total: Household options)", BOLD)
for col in "ABCDEFGHIJ":
    ws[f"{col}{rk}"].fill = SECTION
rk += 1
for col, h in zip("ABCEGI", ["Person", "Risk", "Odds per year", "Typical bill", "On health sharing", "Where you'd want care"]):
    put(f"{col}{rk}", h)
for a, b in (("C", "D"), ("E", "F"), ("G", "H"), ("I", "J")):
    ws.merge_cells(f"{a}{rk}:{b}{rk}")
head_row(rk, "ABCDEFGHIJ", 28)
pct = lambda ref: f'TEXT({ref},"0.00%")'
NEW = f'="New illness: you pay "&TEXT({SHARE},"$#,##0")&" per event"'
A1, A2, C1, C2 = (f"Inputs!$A${p}" for p in PEOPLE)
A2_ROW, C1_ROW, C2_ROW = PEOPLE[1], PEOPLE[2], PEOPLE[3]
cancer_a1, cancer_a2 = f"{HO}!C{T_CAT['cancer']}", f"{HO}!D{T_CAT['cancer']}"
heart_a1 = f"{HO}!C{T_CAT['heart']}"
risk_rows = [
    (A1, "Cancer", f"={pct(cancer_a1)}", "$20k-$400k in year one; early breast cancer about $150k", NEW, "The cancer center from Step 2"),
    (A1, "Heart attack", f"={pct(heart_a1)}", "About $50k for a stent; $135k for bypass surgery", NEW, "The heart center from Step 2"),
    (A2, "The condition health sharing would exclude", f"={pct(f'Inputs!$G${A2_ROW}')}",
     f'="About "&TEXT(Inputs!$H${A2_ROW},"$#,##0")', f'="Pre-existing: it pays "&TEXT({PRE_SHARE},"0%")&" of the bills"',
     "Specialists for that condition"),
    (A2, "Cancer", f"={pct(cancer_a2)}", "$20k-$400k in year one; early breast cancer about $150k", NEW, "The cancer center from Step 2"),
    (C1, "Serious illness or injury", f"={pct(f'Inputs!$I${C1_ROW}')}", f'="About "&TEXT(Inputs!$J${C1_ROW},"$#,##0")', NEW,
     "The children's hospital from Step 2"),
    (C2, "Serious illness, injury or congenital condition", f"={pct(f'Inputs!$I${C2_ROW}')}", f'="About "&TEXT(Inputs!$J${C2_ROW},"$#,##0")',
     NEW, "The children's hospital from Step 2"),
]
for who, risk, odds, bill, share, where in risk_rows:
    rk += 1
    put(f"A{rk}", f"={who}")
    put(f"B{rk}", risk, BLUE, wrap=True)
    for col, last, val in (("C", "D", odds), ("E", "F", bill), ("G", "H", share), ("I", "J", where)):
        put(f"{col}{rk}", val, BASE if str(val).startswith("=") else BLUE, wrap=True)
        ws.merge_cells(f"{col}{rk}:{last}{rk}")
    ws.row_dimensions[rk].height = 27
para(rk + 1, "Example: Adult 1 is a man of 40 and Adult 2 a woman of 41. Pick each person's top two by odds, and use odds for their own "
             "age and sex: AI can pull them from public data such as cancer registries (SEER). Big bills are priced on Household options from "
             "the odds and sizes on Inputs. Add a pregnancy if one is possible in the next year or two (see the note under the risk table).", last="J")
ws.freeze_panes = "C5"


# =====================================================================================
# Household options: whole-household setups
# =====================================================================================
ws = wb.create_sheet("Household options")
SET = "CDEFGH"
ws.column_dimensions["A"].width = 46
ws.column_dimensions["B"].width = 4
for col in SET:
    ws.column_dimensions[col].width = 17
put("A1", "HOUSEHOLD OPTIONS - every setup covers everyone", TITLE)
para(2, "Change a setup by typing A (Plan A), B (Plan B) or S (health sharing) for each person in rows 8-11. Everyone needs coverage, so "
        "compare whole households, not one person at a time. Two people on one HSA-eligible plan unlock the family HSA limit; a third or "
        "fourth adds nothing. The HSA owner should be an adult on the plan, and kept off health sharing (the IRS hasn't said whether "
        "health-sharing membership counts as other coverage).", last="H")
# One entry per setup, so the text can't drift out of line with the setup it describes:
# (name, who's on what, path per person, hospitals it can reach, the case for it, what could go wrong)
setups = [
    ("All on Plan A", "Everyone on Plan A", "AAAA", "Plan A network only",
     "Contractual coverage and an out-of-pocket cap for everyone. Family HSA.",
     "Highest premiums. Everyone is limited to one network, and a good network this year may not be there next year."),
    ("Split (two insured)", "Adult 2 and Child 2 on Plan A; Adult 1 and Child 1 on health sharing", "SASA",
     "Insured pair: Plan A network. Others: any hospital, if the ministry shares it",
     "Insures the person whose condition health sharing would exclude. Two on the plan unlock the family HSA. The healthy members can use any hospital.",
     "Sharing is discretionary: no contract, no outside appeal. The insured pair is limited to the plan's network."),
    ("Split (one insured)", "Adult 2 on Plan A; everyone else on health sharing", "SASS",
     "Adult 2: Plan A network. Others: any hospital, if the ministry shares it",
     "Lower premiums than insuring two.",
     "The HSA drops to the self-only limit. The child on sharing carries their own big bills."),
    ("All health sharing", "Everyone on health sharing", "SSSS", "Any hospital, if the ministry shares it",
     "Lowest fees. Any hospital.",
     "Adult 2's condition gets little or nothing. No out-of-pocket cap and no tax breaks."),
    ("All on Plan B", "Everyone on Plan B", "BBBB", "Plan B network only",
     "The lowest per-person cap.",
     "Full price for every visit until the deductible, so it's usually worst in a normal year."),
    ("Split with Plan B", "Adult 2 and Child 2 on Plan B; Adult 1 and Child 1 on health sharing", "SBSB",
     "Insured pair: Plan B network. Others: any hospital, if the ministry shares it",
     "A lower cap for the insured pair.",
     "No copays before the deductible."),
]
assert len(setups) == len(SET), "The template has six setup columns; change SET and the Summary rows to add more."
put("A4", "#")
put("A5", "Setup", BOLD)
put("A6", "Who's on what", BOLD)
for j, (col, (name, who, paths, *_)) in enumerate(zip(SET, setups)):
    put(f"{col}4", j + 1, BOLD)
    put(f"{col}5", name, Font(name="Arial", size=10, bold=True, color="0000FF"), wrap=True)
    put(f"{col}6", who, BLUE, wrap=True)
ws.row_dimensions[5].height = 28
ws.row_dimensions[6].height = 66
head_row(4, "AB" + SET)

put("A7", "PATH FOR EACH PERSON (A, B or S)", BOLD)
codes = DataValidation(type="list", formula1='"A,B,S"', allow_blank=False)
ws.add_data_validation(codes)
PATH_ROWS = [8, 9, 10, 11]
for i, r in enumerate(PATH_ROWS):
    put(f"A{r}", f"=Inputs!$A${PEOPLE[i]}")
    for col, (_, _, paths, *_) in zip(SET, setups):
        put(f"{col}{r}", paths[i], BLUE)
        ws[f"{col}{r}"].alignment = Alignment(horizontal="center")
        codes.add(f"{col}{r}")
put("A12", "People on Plan A"); put("A13", "People on Plan B"); put("A14", "People on health sharing")
for col in SET:
    pr = f"{col}$8:{col}$11"
    put(f"{col}12", f'=COUNTIF({pr},"A")', BASE, "0")
    put(f"{col}13", f'=COUNTIF({pr},"B")', BASE, "0")
    put(f"{col}14", f'=COUNTIF({pr},"S")', BASE, "0")


def pick(col, i, a, b, s):
    """Formula piece choosing a value by person i's path in this setup."""
    p = f"{col}${PATH_ROWS[i]}"
    return f'IF({p}="A",{a},IF({p}="B",{b},{s}))'


put("A16", "YEARLY COSTS, BEFORE TAX", BOLD)
put("A17", "Insurance premiums")
put("A18", "Health-sharing fees")
for i in range(4):
    put(f"A{19 + i}", f'="Routine care: "&Inputs!$A${PEOPLE[i]}')
put("A23", "Admin time")
put("A24", "Total before tax", BOLD)
for col in SET:
    prem = "+".join(pick(col, i, f"Inputs!$C${PEOPLE[i]}", f"Inputs!$D${PEOPLE[i]}", "0") for i in range(4))
    put(f"{col}17", f"=12*({prem})", BASE, CUR)
    fees = "+".join(pick(col, i, "0", "0", f"Inputs!$E${PEOPLE[i]}") for i in range(4))
    put(f"{col}18", f"=12*MIN({fees},{HH_MAX})", BASE, CUR)
    for i in range(4):
        put(f"{col}{19 + i}", "=" + pick(col, i, CARE[i]["A"], CARE[i]["B"], CARE[i]["S"]), BASE, CUR)
    put(f"{col}23", f"={TIME}*({col}12*{ADMIN_PLAN['A']}+{col}13*{ADMIN_PLAN['B']}+{col}14*{ADMIN_SHARE})", BASE, CUR)
    put(f"{col}24", f"=SUM({col}17:{col}23)", BOLD, CUR)
    ws[f"{col}24"].border = TOPLINE

put("A25", "TAX BREAKS AND CREDITS", BOLD)
put("A26", "Premium tax credit for the year (enter yours; see the note below)")
put("A27", "Premium deduction (tax saved)")
put("A28", "HSA limit available")
put("A29", "HSA contribution (tax saved)")
put("A30", "ROUTINE YEAR AFTER TAX", BOLD)
for col in SET:
    put(f"{col}26", 0, BLUE, CUR)
    put(f"{col}27", f"={DED_ON}*MIN(MAX(0,{col}17-{col}26),{DED_CAP})*{RATE}", BASE, CUR)
    # An HSA needs an adult on the HSA-eligible plan to own it: self-only with one person, family with an adult plus anyone.
    adults = {pl: "(" + "+".join(f'IF(AND({col}${PATH_ROWS[i]}="{pl}",Inputs!$B${PEOPLE[i]}>=18),1,0)' for i in range(4)) + ")"
              for pl in "AB"}
    a_ad, b_ad = f"{HSA_ELIG['A']}*{adults['A']}", f"{HSA_ELIG['B']}*{adults['B']}"
    put(f"{col}28", f"=IF(OR(AND({a_ad}>=1,{col}12>=2),AND({b_ad}>=1,{col}13>=2)),{HSA_FAM},IF(OR({a_ad}>=1,{b_ad}>=1),{HSA_SELF},0))",
        BASE, CUR)
    put(f"{col}29", f"={HSA_ON}*{col}28*{RATE}", BASE, CUR)
    put(f"{col}30", f"={col}24-{col}26-{col}27-{col}29", BOLD, CUR)
    ws[f"{col}30"].border = TOPLINE

put("A32", "UNPLANNED BIG BILLS: expected cost per year", BOLD)
for i in range(4):
    put(f"A{33 + i}", f'=Inputs!$A${PEOPLE[i]}')
put("A37", "Expected big bills, total")
put("A38", "ROUTINE YEAR PLUS EXPECTED BIG BILLS", BOLD)


def bill_cost(col, i, kind):
    """Your share of one big bill for person i on this setup's path.
    kind 'new': a new event. kind 'cond': a bill tied to a condition health sharing would exclude."""
    r = PEOPLE[i]
    size = f"Inputs!$J${r}" if kind == "new" else f"Inputs!$H${r}"
    # On a plan: the rest of the deductible, then coinsurance, capped at what's left of the person's out-of-pocket max
    # after their routine cost-sharing.
    def on_plan(pl):
        rem = f"MAX(0,{DED[pl]}-{CARE[i][pl + '_ded']})"
        return (f"MIN({OOP[pl]}-{CARE[i][pl + '_cap']},MIN({size},{rem})+{COINS[pl]}*MAX(0,{size}-{rem}))")
    on_plan_a, on_plan_b = on_plan("A"), on_plan("B")
    if kind == "new":
        on_share = f"MIN({size},{SHARE})"
    else:
        on_share = f"IF(Inputs!$F${r}=1,{size}*(1-{PRE_SHARE}),MIN({size},{SHARE}))"
    return pick(col, i, on_plan_a, on_plan_b, on_share)


for col in SET:
    for i in range(4):
        r = PEOPLE[i]
        put(f"{col}{33 + i}", f"=Inputs!$I${r}*{bill_cost(col, i, 'new')}+Inputs!$G${r}*{bill_cost(col, i, 'cond')}", BASE, CUR)
    put(f"{col}37", f"=SUM({col}33:{col}36)", BASE, CUR)
    put(f"{col}38", f"={col}30+{col}37", BOLD, CUR)
    ws[f"{col}38"].border = TOPLINE

put("A40", "IF ONE BIG BILL HITS: routine year after tax plus your share of one bill", BOLD)
for i in range(4):
    put(f"A{41 + i}", f'="New big bill: "&Inputs!$A${PEOPLE[i]}')
    put(f"A{45 + i}", f'="Bill tied to an existing condition: "&Inputs!$A${PEOPLE[i]}')
put("A49", "Worst single-bill year", BOLD)
for col in SET:
    for i in range(4):
        put(f"{col}{41 + i}", f"={col}$30+{bill_cost(col, i, 'new')}", BASE, CUR)
        put(f"{col}{45 + i}", f'=IF(Inputs!$F${PEOPLE[i]}=1,{col}$30+{bill_cost(col, i, "cond")},"n/a")', BASE, CUR)
        ws[f"{col}{45 + i}"].alignment = Alignment(horizontal="right")
    put(f"{col}49", f"=MAX({col}41:{col}48)", BOLD, CUR)
    ws[f"{col}49"].border = TOPLINE
ws.conditional_formatting.add(
    "C41:H48",
    FormulaRule(formula=[f'AND(ISNUMBER(C41),OR(C41>{FLAG_CF},C41>2*C$30))'], fill=RED_FILL, font=RED_FONT))

put("A51", "Hospitals each setup can reach (from your network check)", BOLD)
for col, st in zip(SET, setups):
    put(f"{col}51", st[3], BLUE, wrap=True)
ws.row_dimensions[51].height = 66

notes = [
    "Routine years leave out unplanned events, which overstates the setup with the lowest premiums. Rows 33-38 add them back at the odds on Inputs.",
    "On health sharing a new event costs your share per event; a bill tied to a condition the ministry calls pre-existing costs the whole bill, less whatever share of it the ministry pays (Inputs B37).",
    "On a plan, each bill costs the rest of that person's deductible, then the coinsurance, capped at what's left of their out-of-pocket max after routine cost-sharing (Care detail), in network. Out of network, an EPO pays nothing except emergencies.",
    "Premium tax credit (row 26): the template doesn't calculate it. Work it out for each setup (it covers only the people on a marketplace plan) and enter it, whether you take it in advance or at filing. Not modeled: the family out-of-pocket cap, out-of-network care and maternity.",
]
for k, n in enumerate(notes):
    para(53 + k, n, last="H")

# Major risks by category and hospitals by category (the article's Steps 1 and 2). The hospital rows are laid out
# first so each category's "good option in network?" verdict can count them.
for col in "IJ":
    ws.column_dimensions[col].width = 17
GROUPS = [   # (category key or None, group title, example rows: hospital, what it's for, Plan A, Plan B, notes)
    ("cancer", "Cancer", [("Your state's top cancer center (example)", "NCI comprehensive cancer center", "Out of network", "Out of network", ""),
                          ("A second cancer center (example)", "NCI comprehensive cancer center", "In network", "Out of network", "")]),
    ("heart", "Heart attack or stroke", [("Top heart hospital in your state (example)", "Heart attack, heart surgery, stroke", "In network",
                                          "Out of network", "")]),
    ("accident", "Serious accident or injury", [("Nearest Level I trauma center (example)", "Severe accident", "In network", "In network", "")]),
    ("chronic", "Chronic or complex disease", [("Academic medical center (example)", "Complex and rare disease", "Out of network", "In network", "")]),
    ("kids", "Kids: illness, injury, congenital, NICU",
     [("Children's hospital near you (example)", "Kids' trauma and illness; NICU", "In network", "In network", ""),
      ("Top children's hospital in your state (example)", "Kids' complex care; NICU", "Out of network", "Out of network", "")]),
    (None, "Everyday hospital and ER", [("Your usual hospital and ER (example)", "Routine hospital care", "In network", "In network", "")]),
]
H_TITLE = T_CAT_TOTAL + 4
SPAN = {}
hrow = H_TITLE + 1
for key, title, rows in GROUPS:
    assert len(rows) <= 2, f"{title}: the template holds the two best hospitals per category; keep the top two."
    hrow += 1                       # group header
    SPAN[key] = (hrow + 1, hrow + 2)
    hrow += 2                       # two hospital rows per group: the two best for that risk

put(f"A{T_CAT['cancer'] - 2}", "MAJOR RISKS BY CATEGORY - odds per year, and whether each plan's network has a good option", BOLD)
for col in "AB" + SET + "IJ":
    ws[f"{col}{T_CAT['cancer'] - 2}"].fill = SECTION
hdr = T_CAT["cancer"] - 1
put(f"A{hdr}", "Category")
for col, p in zip("CDEF", PEOPLE):
    put(f"{col}{hdr}", f"=Inputs!$A${p}")
put(f"G{hdr}", "Anyone in the household"); put(f"H{hdr}", "Good option in network? (from the hospitals below)")
ws.merge_cells(f"H{hdr}:J{hdr}")
head_row(hdr, "AB" + SET + "IJ", 28)
cats = [   # example central odds per year; "n/a" doesn't apply; blank = fill in
    ("cancer", "Cancer", 0.00153, 0.00331, "n/a", "n/a"),
    ("heart", "Heart attack", 0.00125, None, "n/a", "n/a"),
    ("accident", "Serious accident or injury (adults)", 0.00039, 0.0002, "n/a", "n/a"),
    ("chronic", "Chronic or complex disease (new)", 0.00055, 0.00108, "n/a", "n/a"),
    ("kids", "Kids: serious illness, injury or congenital condition", "n/a", "n/a", f"=Inputs!$I${C1_ROW}", f"=Inputs!$I${C2_ROW}"),
]
for key, label, *odds in cats:
    row = T_CAT[key]
    put(f"A{row}", label, wrap=True)
    for col, v in zip("CDEF", odds):
        c = put(f"{col}{row}", v, BASE if str(v).startswith("=") else BLUE, PCT2)
        c.alignment = Alignment(horizontal="right", vertical="top")
    num = lambda col: f"IF(ISNUMBER({col}{row}),{col}{row},0)"
    put(f"G{row}", f'=IF(COUNT(C{row}:F{row})=0,"",1-' + "*".join(f"(1-{num(c)})" for c in "CDEF") + ")", BOLD, PCT2)
    a, b = SPAN[key]
    put(f"H{row}", f'=IF(COUNTIF(E{a}:E{b},"In network")>0,"Plan A: yes","Plan A: no")&"   "&'
                   f'IF(COUNTIF(F{a}:F{b},"In network")>0,"Plan B: yes","Plan B: no")')
    ws.merge_cells(f"H{row}:J{row}")
    ws.row_dimensions[row].height = 27
# Adults' odds of a new big bill (Inputs, column I) combine their odds by category above, so the two can't disagree.
inp = wb["Inputs"]
for col, p in zip("CD", PEOPLE[:2]):
    cell = f"{HO}!{col}"
    inp[f"I{p}"] = "=1-" + "*".join(f"(1-IF(ISNUMBER({cell}{T_CAT[k]}),{cell}{T_CAT[k]},0))"
                                    for k in ("cancer", "heart", "accident", "chronic"))
    inp[f"I{p}"].font = BASE
    inp[f"I{p}"].number_format = PCT2
gnum = lambda row: f"IF(ISNUMBER(G{row}),G{row},0)"
put(f"A{T_CAT_TOTAL}", "Any of these, anyone in the household", BOLD)
put(f"G{T_CAT_TOTAL}", "=1-" + "*".join(f"(1-{gnum(r)})" for r in T_CAT.values())
    + "".join(f"*(1-Inputs!$F${p}*Inputs!$G${p})" for p in PEOPLE), BOLD, PCT2)
for col in "AB" + SET + "IJ":
    ws[f"{col}{T_CAT_TOTAL}"].border = TOPLINE
para(T_CAT_TOTAL + 1, "Example odds per year of a serious event. Cancer: SEER 2019-2023 incidence at ages 40-44 (153.3 per 100,000 for men, 331.2 for women). "
                      "Heart attack: Adult 1's is from ARIC (1.25 per 1,000 for white men 40-44); Adult 2's is left blank as too small to matter at 41. "
                      "Accidents: severe trauma admissions. Chronic: severe new autoimmune disease. The household total also counts any condition "
                      "health sharing would exclude, at its odds on Inputs. Adults' odds here feed their new-big-bill odds on Inputs; kids' come "
                      "from Inputs. Replace them all with odds for your household's ages and sex.", last="J")
para(T_CAT_TOTAL + 2, "Pregnancy is per delivery, not per year, so it isn't in the total. The odds of a $100,000+ mother-or-baby bill run about 2.3% "
                      "at ages 25-34, 2.7% at 35-39 and 3.2% at 40-44, mostly from very preterm birth (population rates, partly judgment). "
                      "Most health sharing organizations need you to be a member well before you conceive.", last="J")

put(f"A{H_TITLE}", "HOSPITALS BY CATEGORY - the best places for each risk, and which plans have them (Step 2)", BOLD)
for col in "AB" + SET + "IJ":
    ws[f"{col}{H_TITLE}"].fill = SECTION
for col, h in (("A", "Hospital"), ("C", "What it's for"), ("E", "Plan A network"), ("F", "Plan B network"), ("G", "Health sharing"), ("H", "Notes")):
    put(f"{col}{H_TITLE + 1}", h)
ws.merge_cells(f"C{H_TITLE + 1}:D{H_TITLE + 1}"); ws.merge_cells(f"H{H_TITLE + 1}:J{H_TITLE + 1}")
head_row(H_TITLE + 1, "AB" + SET + "IJ")
net = DataValidation(type="list", formula1='"In network,Likely in network,Out of network,Not checked"', allow_blank=True)
ws.add_data_validation(net)
for key, title, rows in GROUPS:
    a, b = SPAN[key]
    put(f"A{a - 1}", title.upper(), BOLD)
    for col in "AB" + SET + "IJ":
        ws[f"{col}{a - 1}"].fill = HEAD
    for k, r in enumerate(range(a, b + 1)):
        name, role, pa, pb, note = rows[k] if k < len(rows) else ("", "", "", "", "")
        assert k < len(rows) or not name
        put(f"A{r}", name, BLUE)
        put(f"C{r}", role, BLUE, wrap=True); ws.merge_cells(f"C{r}:D{r}")
        put(f"E{r}", pa, BLUE); put(f"F{r}", pb, BLUE)
        put(f"G{r}", "Any hospital, under its rules" if name else "", BASE)
        put(f"H{r}", note, BLUE, wrap=True); ws.merge_cells(f"H{r}:J{r}")
        net.add(f"E{r}"); net.add(f"F{r}")
para(hrow + 1, "Check each hospital in each plan's own provider directory for the coming plan year, and watch for look-alikes (a pharmacy "
               "or a single doctor listed under the hospital's name isn't the hospital). Out of network on an HMO or EPO means no coverage "
               "except emergencies. Health sharing has no network. Keep the two best for each risk; the verdicts above count both rows.",
     last="J")
ws.freeze_panes = "C7"


# =====================================================================================
# Summary (front tab)
# =====================================================================================
ws = wb.create_sheet("Summary", 0)
for col, w in zip("ABCDEFGHIJ", [4, 20, 34, 14, 14, 16, 14, 34, 34, 30]):
    ws.column_dimensions[col].width = w
put("A1", "SUMMARY - household coverage setups compared (example numbers)", TITLE)
DISCLAIMER = ("A note before you use this: I vibe coded this spreadsheet with AI and haven't rigorously checked it. "
              "Treat it as a starting point for thinking through your own situation, not as an answer.")
c = put("A2", DISCLAIMER, BOLD)
c.alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A2:J2")
ws.row_dimensions[2].height = 30
para(3, "Numbers come from Household options. The text columns are yours to write. When setups land within about 5-10% of each other, "
        "treat the money as a wash and decide on risk: who's exposed to what, which hospitals each setup reaches, and which choices you can undo next year.",
     last="J")
heads = ["#", "Setup", "Who's on what", "Routine year after tax", "Plus expected big bills", "At low and high odds",
         "Worst single-bill year", "The case for it", "What could go wrong", "Hospitals you can reach"]
for col, h in zip("ABCDEFGHIJ", heads):
    put(f"{col}4", h)
head_row(4, "ABCDEFGHIJ", 30)
for j, col in enumerate(SET):
    r = 5 + j
    put(f"A{r}", j + 1, BOLD)
    put(f"B{r}", f"='Household options'!{col}5", BOLD, wrap=True)
    put(f"C{r}", f"='Household options'!{col}6", BASE, wrap=True)
    put(f"D{r}", f"='Household options'!{col}30", BOLD, CUR)
    put(f"E{r}", f"='Household options'!{col}38", BASE, CUR)
    ho = lambda row: f"'Household options'!{col}{row}"
    rng_at = lambda x: f'TEXT({ho(30)}+{x}*({ho(38)}-{ho(30)}),"$#,##0")'
    put(f"F{r}", f'={rng_at(LOW_X)}&" to "&{rng_at(HIGH_X)}', BASE)
    put(f"G{r}", f"='Household options'!{col}49", BASE, CUR)
    put(f"H{r}", setups[j][4], BLUE, wrap=True)
    put(f"I{r}", setups[j][5], BLUE, wrap=True)
    put(f"J{r}", f"='Household options'!{col}51", BASE, wrap=True)
    for c in "ADEFG":
        ws[f"{c}{r}"].alignment = Alignment(vertical="top")
    ws.row_dimensions[r].height = 80
ws.conditional_formatting.add(
    "G5:G10", FormulaRule(formula=[f"OR(G5>{FLAG_CF},G5>2*D5)"], fill=RED_FILL, font=RED_FONT))
how = [
    "How to use it: 1) Inputs: your household, your quotes, each plan's SBC numbers, the ministry's prices. 2) Care detail: each person's "
    "expected care, built with that person, and their top two major risks. 3) Household options: the setups you want to compare, as A, B or S "
    "per person; then the major risks by category and the hospitals for each, from your network check. 4) Write the case and the risks here.",
    "Example numbers only. Nothing here is advice; check tax treatment with your CPA and coverage rules with the plan and ministry documents.",
]
for k, n in enumerate(how):
    para(12 + k, n, last="J")
ws.freeze_panes = "C5"
ws.sheet_view.zoomScale = 110

wb._sheets = [wb[n] for n in ("Summary", "Inputs", "Care detail", "Household options")]
wb.save(OUT)
print("saved", OUT, wb.sheetnames)


def store_answers(path):
    """Write each formula's computed answer into the saved xlsx. openpyxl saves formulas with an
    empty answer (<f>...</f><v></v>), so anything that reads the file without recalculating it sees
    nothing. This fills in <v> from pycel and checks the result."""
    import html
    import os
    import re
    import tempfile
    import zipfile
    import openpyxl
    try:
        from pycel import ExcelCompiler
    except ImportError:
        sys.exit("pycel is missing, so the answers can't be stored. Rebuild with: uv run --with openpyxl "
                 "--with pycel python build_coverage_template.py OUT")

    book = openpyxl.load_workbook(path)
    xc = ExcelCompiler(filename=path)
    answers = {}  # (sheet title, cell) -> computed answer
    for sh in book.worksheets:
        for row in sh.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    answers[(sh.title, c.coordinate)] = xc.evaluate(f"'{sh.title}'!{c.coordinate}")
    errors = [(k, v) for k, v in answers.items() if isinstance(v, str) and v.startswith("#")]
    if errors:
        sys.exit(f"{len(errors)} formulas return errors, so the answers weren't stored: {errors[:5]}")

    with zipfile.ZipFile(path) as zin:
        # Map each sheet title to its XML file via workbook.xml and its relationships.
        wbxml = zin.read("xl/workbook.xml").decode("utf-8")
        rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        def attr(tag, name):  # attribute order varies, so read each one on its own
            m = re.search(rf'\s{name}="([^"]*)"', tag)
            return m.group(1) if m else None
        targets = {attr(t, "Id"): attr(t, "Target") for t in re.findall(r"<Relationship\b[^>]*>", rels)}
        xml_title = {}
        for tag in re.findall(r"<sheet\b[^>]*>", wbxml):
            t = targets[attr(tag, "r:id")].lstrip("/")
            xml_title[t if t.startswith("xl/") else "xl/" + t] = html.unescape(attr(tag, "name"))

        def fill(title, xml):
            def one(m):
                ref, attrs, f = m.group(1), m.group(2), m.group(3)
                v = answers.get((title, ref))
                if v is None or v == "":
                    return m.group(0)
                if isinstance(v, bool):
                    return f'<c r="{ref}"{attrs} t="b"><f>{f}</f><v>{int(v)}</v></c>'
                if isinstance(v, (int, float)):
                    return f'<c r="{ref}"{attrs}><f>{f}</f><v>{v}</v></c>'
                return f'<c r="{ref}"{attrs} t="str"><f>{f}</f><v>{html.escape(str(v), quote=False)}</v></c>'
            return re.sub(r'<c r="([A-Z]+\d+)"((?: s="\d+")?)><f>(.*?)</f><v(?:\s*/>|>\s*</v>)</c>', one, xml)

        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(os.path.abspath(path)))
        os.close(fd)
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in xml_title:
                    data = fill(xml_title[item.filename], data.decode("utf-8")).encode("utf-8")
                zout.writestr(item, data)
    os.replace(tmp, path)

    check = openpyxl.load_workbook(path, data_only=True)
    missing = [k for k, v in answers.items() if v not in (None, "") and check[k[0]][k[1]].value is None]
    if missing:
        sys.exit(f"answers didn't get stored for {len(missing)} cells, for example {missing[:3]}")
    print(f"stored {len(answers)} formula answers")


store_answers(OUT)
