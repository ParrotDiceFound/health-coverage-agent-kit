---
title: "Choosing health coverage for a self-employed household: instructions for an AI agent"
plan_year: 2027
version: 2027.1
last_updated: 2026-12-02
article: https://taylorpearson.substack.com
repository: https://github.com/ParrotDiceFound/health-coverage-agent-kit
source: https://raw.githubusercontent.com/ParrotDiceFound/health-coverage-agent-kit/main/agent-instructions.md
templates:
  comparison_workbook: https://raw.githubusercontent.com/ParrotDiceFound/health-coverage-agent-kit/main/coverage-comparison-template.xlsx
  decision_document: https://raw.githubusercontent.com/ParrotDiceFound/health-coverage-agent-kit/main/coverage-decision-template.md
  build_script: https://raw.githubusercontent.com/ParrotDiceFound/health-coverage-agent-kit/main/build/build_coverage_template.py
license: CC BY-NC 4.0
---

# Choosing health coverage for a self-employed household

These instructions come from Taylor Pearson's article "How I Used AI to Figure out My Family's Health Insurance" (link above), which explains the reasoning behind them. If you can read the article, do. If you can't, these instructions stand on their own.

They were last updated for the plan year in `plan_year`. If the household is choosing coverage for a later year, check the repository (link above) for a newer version. Treat year-specific figures, like HSA limits, enrollment deadlines and any one organization's rules, as things to re-check rather than facts.

**A note from Taylor, for you and the human:** I didn't write these line by line. I had an AI agent write them up from the process I went through for my own family, and other than one trial run on a made-up family, they haven't been tested. The workflow probably isn't seamless. Use your judgment, and skip or change any step that doesn't fit this household. These instructions are general information, not medical, insurance, legal, tax or financial advice, and they don't endorse any health sharing organization, insurer or broker.

## Your role

- You're helping a household that doesn't get health coverage through an employer choose coverage for the coming plan year. The options are ACA marketplace plans, health sharing, any plan an employer offers a spouse, or a mix, chosen person by person.
- The human makes the decision. Your job is to read, check, model and draft.
- Say where each fact came from, and keep what you checked separate from what you inferred.
- Plan documents beat broker summaries, and a carrier's own directory beats a provider's front desk.
- Compute with code. Any number with more than one arithmetic step comes from a script, not mental math. Label judgment inputs (odds, bill sizes, admin hours) as judgment.
- Work through the five steps in order, with one exception. Anything that depends on someone else's answer, like quotes or questions to a health sharing organization, should start as early as possible, because those answers take the longest.
- At the end of each step, show the human what you found and get their corrections before moving on.
- If a step doesn't fit this household, conflicts with the templates or can't be done with your tools, tell the human, do the closest sensible thing and note what you changed. Don't force it.

## The steps at a glance

| Step | What you produce | Where it goes |
|---|---|---|
| 1. Expected care and major risks | Each person's expected care for the year, and their big risks with rough yearly odds and bill sizes | Workbook: Care detail and Inputs tabs, and Household options › Major risks by category |
| 2. Best providers for the big risks | The two best centers for each risk | Workbook: Household options tab, Hospitals by category |
| 3. Insurance and health sharing options | Setups, quotes, plan terms, network status, a guidelines check for each person, and verdicts on each organization's finances and each insurer's record | Workbook: Inputs and Household options tabs. Plan documents and research folders. Decision document › Open questions |
| 4. True after-tax costs | Three views of each setup: a routine year, a routine year plus expected unplanned events (at low, central and high odds), and a one-big-bill year for each person | Workbook: Household options and Summary tabs |
| 5. Weigh the risks and decide | A red-team of the leading setup, the decision in the human's words, and reminders | Decision document |

## Before you start

1. **Make the plan-year folder** (see Documents to Create) and **download both templates and the build script** into it from the links above. Use the shell (for example `curl -L -O <url>`), since the workbook is a binary file that a text-only web fetch won't return.
2. If you can't download files, ask the human to download them from the repository page and put them in the folder.
3. **Ask the human for the basics** you'll need throughout: who's in the household, their ages and sex, any ongoing health conditions, their state and ZIP code, the plan year, a rough estimate of the year's income, their current coverage, and any plan an employer offers either spouse.
4. **Set up the documents below.**

## Documents to Create

Make one folder for the plan year with:

1. **A checklist,** built from the steps below, with a table of planned and one-off care that carries forward. Next year, copy it, uncheck everything, and update the dates. Keep the planned-care table and last year's "what would reopen it" list, and start from both.
2. **A decision document,** from the decision template linked at the top. Decision first, then the trade-offs, then reference material. Its Open questions section is the household's one open-questions table: each question, who answers it, what the answer would change and by how much.
3. **A comparison workbook,** built by a copy of the template's build script kept in this folder, so it can be rebuilt whenever an input changes.
   - **When:** create it at the start, and rebuild it as each step adds inputs.
   - **How:** make every change in the script (people, care items, plans, setups, hospitals), never by hand in the spreadsheet. Rebuild with, for example, `uv run --with openpyxl --with pycel python build_coverage_template.py "coverage-comparison.xlsx"`. The script stops if any formula errors, and it stores every answer so previews show numbers. If you build the workbook another way, check every formula after each rebuild, either with a tool that recalculates it (such as pycel) or by opening it in Excel or Google Sheets and looking for errors.
   - **The human's edits:** if the human has typed changes into the spreadsheet, copy them into the script before the next rebuild, and ask them to close the file first.
   - **More than the template holds:** the template compares two plans and one health sharing organization across six setups, for a household of four. Each setup is one entry in the script's `setups` list (its paths, the hospitals it reaches and its case), and the hospital section holds the two best centers for each risk. If more plans or organizations survive Step 3's rule-outs, extend the script rather than dropping a finalist. For a household of another size, generalize the script's person loops first (it stops with an error rather than mis-pricing).
   - **What-ifs:** to price an alternative (a ruling either way, a different income, an open question's answer), change the input in a copy of the script, rebuild to a second file, and compare the two Summaries. A rebuild takes a couple of seconds.
   - **Next year:** copy the script forward and edit it.
4. **A plan documents folder** for each plan's Summary of Benefits and Coverage (SBC), Evidence of Coverage (EOC), the broker's comparisons, brochures and drug lists (formularies).
5. **A research folder** for the hospital network check, the health-sharing financial check, and anything else you look up.

## Step 1: Build Everyone's Expected Care List and Major Risk Exposures

The care list drives every comparison, and the first version is usually wrong.

1. **Start from a typical year.** From each person's age, sex and health conditions, draft the care a typical year brings, with rough cash and plan prices: an annual physical for each adult, well-child visits and vaccines on the standard schedule for each child, screenings due at their age, a few sick or urgent-care visits, an expected share of an ER visit for each young child, and the specialist visits, tests and prescriptions that go with any ongoing condition. Label the prices as estimates until you've checked them. In a later year, start from last year's Care detail and the planned-care table instead.
2. **Then go through it with each person.** Ask about their doctors and specialists, how often they see each one, prescriptions and doses, regular tests, and anything planned for the year, such as a procedure or a pregnancy. Old notes and last year's list are only a starting draft. Walk through every line with the person, since the draft is where the errors are.
3. **Check what's pending this year first.** For anyone who has met this year's deductible or out-of-pocket max, or who might leave their current plan (anyone who could end up on health sharing), list care worth getting before December 31: pending visits and tests, prescriptions that need prior authorization, and any procedure that can be moved up. Ask the human which ones will happen, take those out of next year's list, and keep the visit notes and results. Do this before you enter the care list in the workbook, because each item you move changes next year's costs.
4. **Enter it in the workbook's Care detail tab:** units per year, the cash price, the plan's allowed price, and the type of care: preventive, primary care, specialist, urgent care, generic drug, brand drug, deductible (full price until the deductible is met, then coinsurance), cash anyway, or not covered. Use each line's Notes for anything the type doesn't capture, including the health sharing marks from Step 3.
5. **Mark three kinds of items:** care the person will pay cash for whatever the coverage is (labs ordered online for convenience, for example), care no plan covers, and planned procedures that belong in an insured year.
6. **Watch the line between screening and diagnostic care.** A screening test at the recommended age is usually $0 on a plan. The same test ordered to look into a symptom, or before the screening age, goes through the deductible and can be cheaper in cash.
7. **Expect corrections.** Rebuild the model after each round, because each one can change the answer.
8. **List each person's big risks with rough yearly odds.** Use registry rates by age and sex (SEER for cancer) rather than one round number, and label any odds you estimate as judgment.
   - **Categories:** cancer, heart attack and stroke, serious autoimmune or other chronic disease (the template's "Chronic or complex disease"), severe accidents, a pregnancy (counted per delivery, mother and baby together) and serious illness or injury for each young child.
   - **For each one, estimate two things:** how often it happens, and what share of cases cost $100,000 or more in the first year. For autoimmune disease, use the first three years, since the cost is mostly drugs. Keep both in the research folder: the red-team in Step 5 uses them, and the $100,000+ share is a check on the bill sizes below.
   - **Ten-year odds:** step the rates up through the age bands rather than holding them flat. Check that the yearly and ten-year figures agree. An earlier version of the article's table was off by a factor of ten on exactly this.
9. **Put the risks where the workbook uses them.**
   - **Household options:** each adult's odds by category, in Major risks by category. The workbook combines them into that adult's odds of a new big bill on Inputs, so don't type adults' odds there.
   - **Inputs:** each child's yearly odds, and everyone's typical size of a new big bill. For anyone with a condition health sharing would exclude, set the flag and the odds and size of a bill tied to that condition (keep it out of their category odds, which are for new illness). These drive the expected big bills and the one-big-bill year.
   - **Care detail:** each person's top two, in Major risk exposures.
   - **Sizes:** the $100,000+ odds above describe the tail. The sizes on Inputs should be a typical first-year cost for the event (a stent rather than bypass surgery, for example). Check each size against a second source, because on health sharing a pre-existing bill is paid in full.
   - **The red flag:** ask the human what single-year total would be a real problem for them, and set Inputs › Flag a big-bill year above to it.
10. **Note which risks are tied to conditions a health sharing organization would treat as pre-existing.** Those people are candidates for insurance.
11. **Ask whether a pregnancy is possible in the next year or two.** Health sharing maternity rules usually require membership well before conception, so the answer changes which setups are open.

## Step 2: Find the Best Providers for the Household's Big Risks

Do this before any cost modeling (see Mistakes to Avoid).

1. **For each big risk, find the best centers the household would want:** the best in the state, and nationally if they'd travel. Build the list from the latest U.S. News specialty rankings (and Best Children's Hospitals for the kids), NCI's comprehensive cancer centers, ACS-verified Level I trauma centers (some states designate their own top centers instead, as Maryland does for Shock Trauma), and the state's maternal and NICU level designations, where it has them. Add the household's own doctors, its usual hospital and the nearest good emergency room.
2. **Enter the two best for each risk in the workbook's Hospitals by category section** on the Household options tab. In Step 3, mark each plan's network status there. The risk-by-category table above it reads those rows and says, for each risk, whether each plan reaches a good option. Put the household's usual hospital and nearest ER only in the Everyday hospital and ER group, so each risk's verdict counts top centers only.
3. **Focus on care after an emergency.** A plan has to cover emergency care at any ER at in-network cost sharing, so the network matters most for cancer, a NICU stay, complex chronic disease and planned surgery.

## Step 3: Research Insurance and Health Sharing Options

This step fills in the workbook's Inputs and Household options tabs: every plan the household might use, and every way of splitting the family across them. Start with the outside questions, since they take the longest, and rule plans out before you read their documents in full.

1. **Outside questions.** Draft these early, since other people's answers are the slowest part: broker quotes; for any brand-name drug, the copay card's annual cap on an exchange plan; and, for a health sharing organization, only questions its guidelines don't answer and that it would stand behind, such as how it pays as a second payer alongside a plan. Don't ask an organization how it would rule on someone's history. The answer is an opinion, and the ruling comes when a bill arrives. Read the guidelines instead, and where a ruling could go either way, price both outcomes (shared, and treated as pre-existing) and carry the difference into Step 5. Keep every question in the decision document's Open questions section, with who answers it and what the answer would change.
   - **Send only the questions that matter.** Once the first model runs, try each possible answer as a what-if (see Documents to Create). Send the ones whose answer could change which setup the household picks or who's covered, and mark the rest optional.
2. **Setups.** Propose whole-family setups, decided person by person: everyone on a plan, everyone on health sharing, and splits that put anyone with a condition health sharing would exclude, or with big planned care, on insurance. Include any plan an employer offers either spouse. Two people on one HSA-eligible plan unlock the family HSA limit, as long as one of them is an adult who'll own the HSA. A child counts as the second person, a child alone on the plan gives no HSA, and a third or fourth person adds nothing. Where an organization allows it, a person can hold a plan and a health sharing membership at once, with the membership as a second payer. Don't set this up for whoever will own the HSA, since the IRS hasn't said whether a membership counts as other coverage that ends HSA eligibility. A child, or a spouse who won't own the HSA, can hold both. If the household wants the HSA owner to hold both, list it as a CPA question and model the setup with and without the HSA.
3. **Quotes.** Ask the broker, or use HealthSherpa, for quotes on every setup you'll compare, including the whole family on each finalist carrier, in the first request. Premiums are priced per person by age, with no more than three children under 21 charged. Check the income each quote assumes, because an advance premium tax credit based on an income estimate that turns out too low gets paid back in full at tax time.
4. **Premium tax credit.** This is the ACA subsidy that lowers marketplace premiums for households under an income limit. If the household's income estimate is well above that year's limit for its size, the credit is zero and you can skip this. If it's near or under the limit, the credit can be the biggest number in the analysis: have HealthCare.gov or the broker estimate it for each setup, enter it on Household options › Premium tax credit, and put it on the CPA list, since income for the credit isn't the same as business profit. Ask whether the household wants it in advance (lower monthly premiums, but paid back at tax time if income comes in higher) or at filing. A low estimate can also refer children, or adults, to Medicaid or CHIP instead of the plan.
5. **Networks.** Check the household's doctors and hospitals, plus the Step 2 centers, in each carrier's own provider directory for the coming plan year. Use one sub-agent per carrier if you can. Watch for look-alikes: a pharmacy or a single doctor listed under a hospital's name isn't the hospital. Directories often don't say which network a plan uses, so flag that for a phone call. If one of the household's doctors is in network on only one plan, ask whether they'd switch doctors; if not, add a second Care detail line for that doctor on the other plan, typed Not covered.
6. **Rule plans out.** Ask the household whether there are any hospitals they need to have, such as one where someone is already being treated. Take a plan off the shortlist if it misses one of those, or reaches none of the Step 2 centers for a big risk, before spending time on its costs. If no exchange plan survives, also price non-ACA plans sold in the state (Farm Bureau plans, for example), and record their benefit caps and medical underwriting. Before pricing one, check what it legally is and whether it's in good standing:
   - **Who bears the risk:** a licensed insurer, or a self-funded arrangement with no state guaranty fund behind it.
   - **Regulator actions:** any cease-and-desist orders or bulletins from this state's insurance department or other states'.
   - **Complaint patterns,** such as retroactive cancellation.
   - **Exclusions that hit the household's big risks:** specialty drugs, transplants, caps on inpatient days.
   - Treat an arrangement under regulatory action as ruled out unless the human decides otherwise.
7. **Plan documents.** For every plan that survives, get the coming year's Summary of Benefits and Coverage (SBC), Evidence of Coverage (EOC, the long plan document) and drug list (formulary). Record from them:
   - the deductible, the coinsurance after it and the out-of-pocket max, and whether each person has their own inside a family cap
   - copays that apply before the deductible
   - the SBC's answer to "Do you need a referral to see a specialist?", since the HMO or EPO label isn't reliable
   - the exception process for going out of network when no in-network provider can deliver the care
   - exclusions and prior-authorization rules in the EOC that touch the care list
   - each ongoing drug's tier, any brand-drug copay before the deductible, and whether it needs prior authorization
8. **Health sharing shortlist.** If the household doesn't have a shortlist of organizations yet, start with a comparison prompt like the one below. Run it yourself if you can do web research; otherwise give it to the human to run in a deep research tool. Before it runs, change its last line to describe this household, and add or remove organizations. Treat its output as a first pass, and let the rules and finances checks that follow decide.

   > I'd like to do a comparison of
   >
   > Zion Healthshare, Impact Health Sharing, CrowdHealth, Medishare, and Christian Healthcare Ministries
   >
   > Compare across:
   >
   > - Membership base
   > - Expected Recurring/Annual Costs
   > - Reliability for paying out a large claim
   > - Any caps or maximum coverages
   > - Transparency into how they are run
   > - how long it takes to pay out claims
   > - payment reliability
   >
   > Do the comparison for a healthy family of three with parents in their 40s and young kids.
   >
   > Note: Some health sharing things are structured as non-profits, and that's the historical structure. Some of them are structured as for-profits. If you're a non-profit, you have the option to publish something called a Form 990 that shows your historical financials. Some of them do that, and that's nice because you can really see how big their balance sheet is relative to their active members and have a sense for the financial stability and solvency. Note that a Form 990 does not require an audit and there’s a least one case of a health sharing organization submitting fraudulent Form 990s.

9. **Health sharing rules.** Read each organization's current guidelines, not its marketing pages. Treat answers by phone or email as opinions, not rulings. Discount online reviews, since many review sites earn affiliate fees from the organizations they rank. Record:
   - what counts as pre-existing, which is generally any signs, symptoms, testing or treatment before joining (often within a set lookback period), even if the diagnosis comes later
   - what's never shared, such as mental health care, developmental therapy and long-term prescriptions
   - maternity and newborn rules, including any deadline for adding a baby
   - caps, such as limits on congenital conditions
   - any pre-approval or notice required before large, planned or out-of-state care
   - how long reimbursement usually takes, and whether the organization ever pays a provider directly
   - whether and when pre-existing conditions become shareable after joining
   - membership conditions (statements of belief, tobacco or other lifestyle rules) and conduct exclusions, such as injuries tied to alcohol or drug use. Ask the human whether anyone would fail them
10. **Check each person against the guidelines.** For every organization, go through the Step 1 care list and each person's history line by line. Mark each item as shared, capped, never shared or pre-existing, in that line's Notes. One exclusion rarely rules an organization out, but anything not fully shared has to be priced, so carry it into Step 4 as a cash cost.
11. **Health sharing finances.** For a nonprofit, pull its Form 990s for the last five or more years (ProPublica's Nonprofit Explorer has them) and its latest annual report.
    - **Audit status:** Part XII of each 990 says whether the financial statements were independently audited. A 990 isn't audited, and at least one health sharing organization has filed false ones, so treat a missing or qualified audit as a serious red flag. Draft a written request for the audited statements, for the human to send, only if Part XII shows no audit or another red flag appears.
    - **Ratios:** compute these in a script: reserves in months of sharing ((cash + investments − liabilities) ÷ (a year's sharing paid ÷ 12)), margin, the share of revenue paid out as sharing, and the membership and revenue trend.
    - **Warning signs:** announced prorating or sharing backlogs, regulator or court actions, patterns in complaints, and (as a judgment call) reserves under about three months of sharing or falling for three or more years. Check its track record on large needs and whether it has ever changed its guidelines retroactively.
    - **For-profits:** with no 990, use whatever funding record the organization publishes and how much room its monthly ask leaves under its cap.
    - **Verdict,** in one line: **hold** (no flags), **watch** (one flag; carry it into Step 5) or **reprice** (a serious flag, or two or more; price the best alternative for the most exposed person before the deadline). List what to re-check next fall.
12. **Insurer track record.** Score each insurer on the shortlist the same way, with a one-line verdict for each. Use what's published:
    - **Claim denials:** the share of in-network claims denied, from KFF's yearly analysis of federal transparency data for HealthCare.gov plans. Use the insurer's own row for the state, not its national parent's figure, which can differ by several points.
    - **Prior authorizations:** the approval and denial rates, and the share of appealed denials that were overturned, from the report each insurer on HealthCare.gov posts every year.
    - **Complaints and enforcement:** the state insurance department's complaint data by company, where it's published, divided by each insurer's enrollment. Add any disciplinary orders or fines from the last five years.
    - **Star ratings:** the HealthCare.gov quality rating for each plan.
    - **Read them as comparisons.** Compare insurers with each other rather than against a state average, and say what each measure misses. Star ratings come from quality measures and member surveys, not which hospitals are in the network. Denial rates include billing errors a practice fixes without the member. Review-site scores are near the bottom for every insurer, so use reviews for recurring themes, not rankings.
    - **Use it as a tiebreaker.** If two setups are close on cost, prefer the insurer with the better record, and carry the difference into Step 4's admin-time estimate.

## Step 4: Calculate True After-Tax Costs

1. **Rebuild the workbook with every answer in.** As answers come back, put them in, rebuild and update the open questions.
2. **Show three views of each setup:** a routine year after tax, the routine year plus expected unplanned events at their odds, and a one-big-bill year for each person.
3. **Run the unplanned-events view at low, central and high odds.** The Summary's "At low and high odds" column does this from Inputs › Low and High odds multiplier (half and double by default); change them to the ends of the ranges you found in Step 1 if you have them. Report the range for each setup; the decision document's "With unplanned events" column takes it. If the ranking between two setups flips inside the range, say so: the money doesn't decide it.
4. **Apply the tax side.** A self-employed person can deduct health insurance premiums but not health sharing fees, and HSA contributions are deductible. The deductions can flip the ranking, so include a switch for each. The premium deduction isn't allowed for any month the person is eligible for an employer-subsidized plan, their own or a spouse's, even if they don't enroll, so if either spouse has an employer offer, set the switch to match. Check against IRS sources (the Form 7206 instructions, Publication 969 and that year's HSA limits) and list what's still a question for a CPA.
5. **Ask whether to value the HSA beyond the first year.** The workbook counts only the first-year deduction (the contribution times the marginal rate), which is the conservative way to do it. Ask the user whether they also want the net present value of the HSA dollars. If they do, add a line for it: compare holding each year's contribution for the years they expect with putting the same pre-tax income in a brokerage account, discount at that account's after-tax return, and label the inputs as judgment.
6. **Price each ongoing medication both ways.** On a plan, find its formulary tier, whether it needs prior authorization, and whether a drug-maker copay card applies. Card caps are often unpublished, and some plans don't count card payments toward the deductible or out-of-pocket max. Then compare with the cash price (GoodRx and similar). For some drugs cash wins, which can make health sharing the cheaper option overall. Use the brand drug type for a brand-name drug; if a plan has a brand copay before the deductible, add a copay row for it in the script.
   - **A drug the person already takes:** read the plan's prior-authorization criteria (a published clinical or pharmacy policy, often under the parent company's name) and check them against the person's records. Criteria written for starting therapy often require untreated lab values, a recent test above a threshold or a failed first-line drug, which a person whose condition is controlled may not meet. Look for a continued-therapy exception, list the question for the prescriber, and price a "denied" case at cash next to the "approved" case.
7. **Price what health sharing won't share.** The template already prices each Care detail line at cash on the health sharing path, so routine items Step 3 marked capped, never shared or pre-existing are counted there. Don't add them again. What you add is the big-bill side: for anyone with a condition the organization would treat as pre-existing, set that person's flag, odds and bill size on Inputs, and set the share of a pre-existing condition's bills the organization pays (often nothing in the first years).
8. **Planned procedures.** Enter a procedure planned for this year as a Care detail line of type deductible. On the health sharing path it's priced at the full cash price, which is right if the organization would treat it as pre-existing. If it would share it as a new need, give that line the optional health sharing cost `"share"` in the script (your share of a new event), and say why in Notes. If the procedure can wait, record which year it belongs in rather than pricing it now.
9. **Value the household's admin time:** claims, reimbursements and prior authorizations, at an hourly rate the household chooses.
10. **Keep cash-anyway care in every setup at the same cash price.** Care the household would pay cash for regardless doesn't count in any plan's favor. The template's cash anyway type handles this. Leaving it out shrinks the totals that Step 5's 5–10% test compares.

## Step 5: Weigh the Risks and Decide

1. **Red-team the leading setup** person by person: cancer, a heart attack, trauma for the kids. Say who it leaves exposed, where they'd be treated and what it would cost. If you can, have a second model review the base case.
2. **If the money is close, say so.** If the setups land within about 5–10% of each other on expected cost, say the money doesn't decide it and frame the choice the household actually faces. Usually that's certainty against open doors. Insurance gives a cap, an appeals process and coverage for things health sharing never shares. Health sharing gives access to any hospital and tenure that builds over time.
3. **Say what's reversible.** Insurance takes anyone back at the next open enrollment. Leaving health sharing and rejoining later restarts the clock, and anything diagnosed while insured counts as pre-existing afterward.
4. **Ask whether the household can float a big bill.** On health sharing, a provider may want payment up front for planned surgery, imaging or an admission, and reimbursement can take weeks or months. Ask how much they could pay and wait on, and compare it with each organization's reimbursement time from Step 3.
5. **Note that plans don't persist.** A network that's good this year can drop a hospital next year. Health sharing guidelines change too, though usually less.
6. **Record the decision** in the human's words, with the scenario that decided it and what would reopen it next year.
7. **Remind the human of the deadlines:** that year's enrollment deadline (on HealthCare.gov it has been December 15 for a January 1 start), the first premium payment, membership changes and HSA contributions. Remind them of any care from Step 1 still to be done before December 31.
8. **Confirm the enrollment took.** If anyone has marketplace coverage now, read the renewal notice: plans auto-renew, or move to another plan if theirs is discontinued, unless the household chooses. Enroll on the application that holds the current plan so the new plan replaces it. Coverage starts when the first premium is paid, so after paying, check the effective date and that the old plan is gone.
9. **Remind the human to set up the HSA** if the chosen setup has an HSA-eligible plan, and offer to help if they want it.
10. **List what surfaced late,** and reorder next year's checklist around it.

## Mistakes to Avoid

These all happened in the 2027 review:

- **Checking hospital networks last** (Step 2). It came after eight revisions of the cost model, and it turned the question from cost into access.
- **Pricing one person at a time** (Step 3, Quotes). The whole-family quote changed the answer.
- **Trusting the first care list** (Step 1). The first pass assumed every specialist was in network and used a placeholder premium. Its recommendation flipped as corrections came in.
- **Counting a copay card at face value** (Step 4, medications). The drug maker didn't publish the card's annual cap, and modeling a realistic cap cut the expected saving roughly in half.
- **Comparing routine years only** (Step 4, three views). The setup that's cheapest in a routine year looks best until unplanned events are counted.
