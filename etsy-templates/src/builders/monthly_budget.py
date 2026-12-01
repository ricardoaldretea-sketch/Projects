"""#13 Monthly Budget with Rollover: categories, 12-month plan, transactions,
envelope-style rollover and a month dashboard."""
from __future__ import annotations

import random
from datetime import date

from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import DataBarRule, FormulaRule

import style as S
from builders.common import BuildContext, TemplateSpec

CATS = 40        # category slots
TX = 1000        # transaction rows
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
FULL = ["January", "February", "March", "April", "May", "June", "July", "August",
        "September", "October", "November", "December"]
TYPES = "Income,Fixed,Flexible,Savings"

SPEC = TemplateSpec(
    slug="monthly-budget",
    name="Monthly Budget with Rollover",
    tagline="Plan every month, track spending and roll leftover money into next month",
    what_it_does=[
        "Plan income and spending by category for all 12 months.",
        "Log transactions; actual spending is totaled by category and month automatically.",
        "Rollover (envelope method): unspent money, or overspending, carries into next month "
        "for the categories you choose.",
        "Month View dashboard: available vs. spent per category, income, savings rate, charts.",
    ],
    steps=[
        "Setup: enter the year and your categories. Choose a type and whether each rolls over.",
        "Monthly Plan: type how much you expect to earn and spend per category each month.",
        "Transactions: log every income and expense (positive amounts; the category decides "
        "whether it is income or spending).",
        "Month View: pick a month to see what is left in each category.",
        "Budget Tracker: the full-year grid of actuals, available amounts and remaining balances.",
    ],
    macros=[
        ("Add Transaction", "adds the entry from the quick-entry panel to the list and clears "
                            "the panel."),
        ("Start New Month", "moves Month View to the next month and copies this month's plan "
                            "if next month's plan is empty."),
        ("Start New Year", "saves an archive copy of this file, carries December balances into "
                           "the new year and clears the transactions."),
        ("Clear Sample Data", "removes the example transactions, plan amounts and opening "
                              "balances (your categories stay)."),
    ],
    xlsx_notes=[
        "Transactions: type them directly in the table.",
        "New year: save a copy of the file, type December's remaining balances as Opening "
        "Balances in Setup, then delete last year's transactions.",
    ],
    faq=[
        ("How does rollover work?", "For a category with Rollover = Yes, Available = this "
         "month's plan + what was left last month. If you overspent, the shortfall is carried "
         "too. With Rollover = No, every month starts at the plan."),
        ("Do I enter expenses as negative numbers?", "No. Enter all amounts as positive. The "
         "category's type (Income vs. Fixed/Flexible/Savings) decides how it is counted."),
        ("Can I rename or add categories?", "Yes, in Setup (up to 40). Renaming a category "
         "does not rename it in past transactions: update those too."),
        ("What is 'Savings rate'?", "Money assigned to Savings categories divided by income "
         "received in the month."),
        ("A transaction shows '?' as type.", "Its category is not in Setup. Pick a category "
         "from the dropdown."),
    ],
    capacity=[f"{CATS} categories", f"{TX:,} transactions per year", "12 months (one year per file)"],
    vba_modules=["modBudget.bas"],
    nav=[("Month View", "Month View"), ("Transactions", "Transactions"),
         ("Monthly Plan", "Monthly Plan"), ("Budget Tracker", "Budget Tracker"),
         ("Setup", "Setup")],
)

# name, type, rollover, monthly plan, typical spend pattern (mean, sd, n per month)
SAMPLE = [
    ("Salary", "Income", "No", 4800, (2400, 0, 2)),
    ("Side Income", "Income", "No", 400, (210, 90, 2)),
    ("Rent", "Fixed", "No", 1650, (1650, 0, 1)),
    ("Utilities", "Fixed", "No", 180, (172, 25, 1)),
    ("Internet & Phone", "Fixed", "No", 120, (118, 0, 1)),
    ("Insurance", "Fixed", "No", 210, (210, 0, 1)),
    ("Car Payment", "Fixed", "No", 340, (340, 0, 1)),
    ("Subscriptions", "Fixed", "No", 45, (15, 3, 3)),
    ("Groceries", "Flexible", "Yes", 600, (99, 25, 6)),
    ("Dining Out", "Flexible", "Yes", 200, (38, 15, 5)),
    ("Gas & Transport", "Flexible", "Yes", 180, (45, 10, 4)),
    ("Shopping", "Flexible", "Yes", 150, (72, 30, 2)),
    ("Entertainment", "Flexible", "Yes", 100, (48, 15, 2)),
    ("Health", "Flexible", "Yes", 80, (78, 35, 1)),
    ("Gifts", "Flexible", "Yes", 50, (70, 40, 0.5)),
    ("Home & Repairs", "Flexible", "Yes", 100, (160, 60, 0.6)),
    ("Emergency Fund", "Savings", "Yes", 500, (500, 0, 1)),
    ("Vacation Fund", "Savings", "Yes", 250, (250, 0, 1)),
]
OPENING = {"Groceries": 35, "Vacation Fund": 400, "Home & Repairs": 150}
DESCS = {
    "Salary": ["Paycheck"], "Side Income": ["Freelance job", "Sold item online"],
    "Rent": ["Monthly rent"], "Utilities": ["Electric + water"], "Internet & Phone": ["Internet & mobile"],
    "Insurance": ["Car + renters insurance"], "Car Payment": ["Car loan payment"],
    "Subscriptions": ["Streaming", "Music app", "Cloud storage"],
    "Groceries": ["Supermarket", "Farmers market", "Grocery delivery"],
    "Dining Out": ["Pizza night", "Coffee shop", "Lunch out", "Takeout"],
    "Gas & Transport": ["Gas", "Parking", "Bus pass"], "Shopping": ["Clothes", "Household items"],
    "Entertainment": ["Movies", "Concert tickets", "Books"], "Health": ["Pharmacy", "Doctor copay"],
    "Gifts": ["Birthday gift"], "Home & Repairs": ["Hardware store", "Plumber"],
    "Emergency Fund": ["Transfer to savings"], "Vacation Fund": ["Transfer to vacation fund"],
}


def build(ctx: BuildContext):
    wb = ctx.wb
    random.seed(13)
    today = date.today()
    year, cur_month = today.year, today.month
    if cur_month == 1 and today.day < 10:      # show a full sample year in early January
        year, cur_month, today = year - 1, 12, date(year - 1, 12, 31)
    # open the dashboard on a month that has data (last month during the first days)
    view_month = cur_month if today.day >= 10 or cur_month == 1 else cur_month - 1

    # ------------------------------------------------------------ Setup
    su = wb.create_sheet("Setup")
    S.setup_sheet(su, "Setup", "Year and categories", {"B": 26, "C": 13, "D": 11, "E": 16,
                                                       "F": 4, "G": 50}, tab_color=S.MUTED,
                  band_to_col=7)
    S.nav_links(su, 5, 2, [("< Start Here", "Start Here"), ("Monthly Plan", "Monthly Plan")])
    S.style_label(su.cell(6, 2, "Budget year"), bold=True)
    S.style_input(su.cell(6, 3, year), "0", S.CENTER)
    S.number_validation(su, "C6", "whole", 2000, 2100, "Enter a year, e.g. 2027.")
    ctx.name(su, "bud_Year", "C6")
    S.header_row(su, 8, 2, ["Category", "Type", "Rollover", "Opening Balance"], height=30)
    c0, c1 = 9, 8 + CATS
    S.input_range(su, f"B{c0}:B{c1}")
    S.input_range(su, f"C{c0}:D{c1}", align=S.CENTER)
    S.input_range(su, f"E{c0}:E{c1}", S.FMT_MONEY, S.RIGHT)
    S.list_validation(su, f"C{c0}:C{c1}", f'"{TYPES}"')
    S.list_validation(su, f"D{c0}:D{c1}", '"Yes,No"')
    for i, (name, typ, roll, *_ ) in enumerate(SAMPLE):
        su.cell(c0 + i, 2, name)
        su.cell(c0 + i, 3, typ)
        su.cell(c0 + i, 4, roll)
        if name in OPENING:
            su.cell(c0 + i, 5, OPENING[name])
    ctx.name(su, "cat_Names", f"B{c0}:B{c1}")
    ctx.name(su, "cat_Types", f"C{c0}:C{c1}")
    ctx.name(su, "cat_Roll", f"D{c0}:D{c1}")
    ctx.name(su, "cat_Open", f"E{c0}:E{c1}")
    ctx.sample(su, "Opening", f"E{c0}:E{c1}")
    tips = ["Types:", "Income: money coming in (salary, side income).",
            "Fixed: same amount every month (rent, insurance).",
            "Flexible: varies (groceries, dining out).",
            "Savings: money you set aside (emergency fund).", "",
            "Rollover = Yes: leftover (or overspent) money carries to next month.",
            "Opening Balance: money already in a category on January 1",
            "(for example, last year's leftover). Only used with Rollover = Yes."]
    for i, t in enumerate(tips):
        S.note(su, 8 + i, 7, t, color=S.INK if i == 0 else S.MUTED)
    su.freeze_panes = "B9"
    S.protect(su)

    # helper: category rows on other sheets map 1:1 to Setup rows 9..48
    def cat_ref(r, first):  # row r on a sheet whose first category row is `first`
        return c0 + (r - first)

    # ------------------------------------------------------------ Monthly Plan
    pl = wb.create_sheet("Monthly Plan")
    widths = {"B": 22, "C": 10, "P": 13}
    widths.update({S.col(4 + i): 10 for i in range(12)})
    S.setup_sheet(pl, "Monthly Plan", "What you expect to earn and spend, by month", widths,
                  band_to_col=16)
    S.nav_links(pl, 5, 2, [("< Start Here", "Start Here"), ("Month View", "Month View")])
    S.header_row(pl, 6, 2, ["Category", "Type"] + MONTHS + ["Year Total"])
    for i in range(12):
        c = pl.cell(6, 4 + i, f"=DATE(bud_Year,{i + 1},1)")
        c.number_format = "mmm"
    p0, p1 = 7, 6 + CATS
    for r in range(p0, p1 + 1):
        sr = cat_ref(r, p0)
        pl.cell(r, 2, f'=IF(Setup!B{sr}="","",Setup!B{sr})')
        pl.cell(r, 3, f'=IF(Setup!B{sr}="","",Setup!C{sr}&"")')
        pl.cell(r, 16, f'=IF(B{r}="","",SUM(D{r}:O{r}))')
    S.calc_range(pl, f"B{p0}:C{p1}", shade=True)
    S.input_range(pl, f"D{p0}:O{p1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(pl, f"P{p0}:P{p1}", S.FMT_MONEY0, S.RIGHT, shade=True)
    S.number_validation(pl, f"D{p0}:O{p1}", "decimal", 0, None, "Enter 0 or a positive amount.")
    for i, (name, typ, roll, plan, _) in enumerate(SAMPLE):
        for m in range(12):
            v = plan
            if name == "Gifts" and m == 11:
                v = 400
            if name == "Utilities" and m in (0, 1, 6, 7):
                v = 220
            pl.cell(p0 + i, 4 + m, v)
    ctx.name(pl, "plan_Grid", f"D{p0}:O{p1}")
    ctx.sample(pl, "Plan", f"D{p0}:O{p1}")
    t = p1 + 2
    labels = [("Planned income", '=SUMIFS({c}{a}:{c}{b},$C${a}:$C${b},"Income")'),
              ("Planned spending + savings", '=SUM({c}{a}:{c}{b})-{c}{t0}'),
              ("Left to plan (income - plan)", '={c}{t0}-{c}{t1}')]
    for k, (label, f) in enumerate(labels):
        r = t + k
        pl.cell(r, 2, label)
        S.style_calc(pl.cell(r, 2), bold=True, shade=True)
        pl.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        for m in range(13):
            L = S.col(4 + m)
            pl.cell(r, 4 + m, "=" + f.format(c=L, a=p0, b=p1, t0=t, t1=t + 1)[1:])
            S.style_calc(pl.cell(r, 4 + m), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    pl.conditional_formatting.add(f"D{t + 2}:P{t + 2}", FormulaRule(
        formula=[f"D{t + 2}<0"], font=S.font(10, True, S.BAD)))
    pl.freeze_panes = "D7"
    S.print_setup(pl, f"A1:P{t + 2}", landscape=True)
    S.protect(pl)

    # ------------------------------------------------------------ Transactions
    tx = wb.create_sheet("Transactions")
    S.setup_sheet(tx, "Transactions", "Every income and expense (positive amounts)",
                  {"B": 13, "C": 32, "D": 22, "E": 13, "F": 30, "G": 11, "H": 3, "I": 14,
                   "J": 14}, band_to_col=10)
    S.nav_links(tx, 5, 2, [("< Start Here", "Start Here"), ("Month View", "Month View")])
    if ctx.macro:
        S.section(tx, 6, 2, "Quick entry", span=5)
        S.header_row(tx, 7, 2, ["Date", "Description", "Category", "Amount", "Notes"])
        S.style_input(tx.cell(8, 2, today), S.FMT_DATE_SHORT, S.CENTER)
        for cidx in (3, 4, 6):
            S.style_input(tx.cell(8, cidx))
        S.style_input(tx.cell(8, 5), S.FMT_MONEY, S.RIGHT)
        S.list_validation(tx, "D8", "=cat_Names")
        S.date_validation(tx, "B8")
        S.number_validation(tx, "E8", "decimal", 0.01, None, "Enter a positive amount.")
        for nm, cell in (("tx_inDate", "B8"), ("tx_inDesc", "C8"), ("tx_inCat", "D8"),
                         ("tx_inAmt", "E8"), ("tx_inNotes", "F8")):
            ctx.name(tx, nm, cell)
        ctx.button(tx, "I7:J8", "AddTransaction", "Add Transaction")
    else:
        S.note(tx, 7, 2, "Type each transaction in the next empty row of the table below. "
                         "Amounts are always positive.", size=10)
    h = 10
    S.section(tx, h - 1, 2, "All transactions", span=6)
    S.header_row(tx, h, 2, ["Date", "Description", "Category", "Amount", "Notes", "Type"])
    t0, t1 = h + 1, h + TX
    S.input_range(tx, f"B{t0}:B{t1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(tx, f"C{t0}:D{t1}")
    S.input_range(tx, f"E{t0}:E{t1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(tx, f"F{t0}:F{t1}")
    for r in range(t0, t1 + 1):
        tx.cell(r, 7, f'=IF(D{r}="","",IFERROR(INDEX(cat_Types,MATCH(D{r},cat_Names,0))&"","?"))')
    S.calc_range(tx, f"G{t0}:G{t1}", align=S.CENTER, shade=True)
    tx.conditional_formatting.add(f"G{t0}:G{t1}", FormulaRule(
        formula=[f'G{t0}="?"'], fill=S.fill(S.BAD_LIGHT), font=S.font(10, True, S.BAD)))
    S.list_validation(tx, f"D{t0}:D{t1}", "=cat_Names")
    S.date_validation(tx, f"B{t0}:B{t1}")
    S.number_validation(tx, f"E{t0}:E{t1}", "decimal", 0, None, "Enter a positive amount.")
    ctx.name(tx, "tx_Date", f"B{t0}:B{t1}")
    ctx.name(tx, "tx_Cat", f"D{t0}:D{t1}")
    ctx.name(tx, "tx_Amt", f"E{t0}:E{t1}")
    ctx.name(tx, "tx_Data", f"B{t0}:F{t1}")
    ctx.sample(tx, "Tx", f"B{t0}:F{t1}")
    tx.freeze_panes = f"B{t0}"
    tx.auto_filter.ref = f"B{h}:G{t1}"

    # sample transactions Jan..current month
    rows = []
    for m in range(1, cur_month + 1):
        last_day = min(today.day, 28) if m == cur_month else 28
        for name, typ, roll, plan, (mean, sd, per) in SAMPLE:
            k = int(per) + (1 if random.random() < per - int(per) else 0)
            for _ in range(k):
                if m == cur_month and random.random() < 0.45:
                    continue
                amt = round(max(3, random.gauss(mean, sd)), 2)
                d = date(year, m, random.randint(1, max(1, last_day)))
                rows.append((d, random.choice(DESCS[name]), name, amt))
    rows.sort()
    for i, (d, desc, cat, amt) in enumerate(rows[:TX]):
        r = t0 + i
        tx.cell(r, 2, d)
        tx.cell(r, 3, desc)
        tx.cell(r, 4, cat)
        tx.cell(r, 5, amt)
    S.print_setup(tx, f"A1:G{t0 + max(len(rows), 40)}", repeat_rows=f"{h}:{h}")
    S.protect(tx)

    # ------------------------------------------------------------ Budget Tracker
    bt = wb.create_sheet("Budget Tracker")
    widths = {"B": 22, "C": 10}
    widths.update({S.col(4 + i): 10 for i in range(12)})
    S.setup_sheet(bt, "Budget Tracker", "Full-year view: actual, available (with rollover) "
                  "and remaining", widths, band_to_col=15)
    S.nav_links(bt, 5, 2, [("< Start Here", "Start Here"), ("Month View", "Month View")])
    blocks = {}
    top = 7
    titles = [("act", "Actual: spent (or received) per month"),
              ("avl", "Available: plan + carried in from last month"),
              ("rem", "Remaining: available - actual  (income rows: received - planned)")]
    for key, title in titles:
        S.section(bt, top, 2, title, span=14)
        hr = top + 1
        S.header_row(bt, hr, 2, ["Category", "Type"] + MONTHS)
        for i in range(12):
            bt.cell(hr, 4 + i, f"=DATE(bud_Year,{i + 1},1)").number_format = "mmm"
        f0, f1 = hr + 1, hr + CATS
        blocks[key] = (hr, f0, f1)
        for r in range(f0, f1 + 1):
            sr = cat_ref(r, f0)
            bt.cell(r, 2, f'=IF(Setup!B{sr}="","",Setup!B{sr})')
            bt.cell(r, 3, f'=IF(Setup!B{sr}="","",Setup!C{sr}&"")')
        S.calc_range(bt, f"B{f0}:C{f1}", shade=True)
        S.calc_range(bt, f"D{f0}:O{f1}", S.FMT_MONEY0, S.RIGHT)
        top = f1 + 3

    ahr, a0, a1 = blocks["act"]
    vhr, v0, v1 = blocks["avl"]
    rhr, r0, r1 = blocks["rem"]
    for i in range(CATS):
        ra, rv, rr, rp = a0 + i, v0 + i, r0 + i, p0 + i
        sr = c0 + i
        for m in range(12):
            L = S.col(4 + m)
            P = S.col(3 + m)  # previous month column
            bt[f"{L}{ra}"] = (f'=IF($B{ra}="","",SUMIFS(tx_Amt,tx_Cat,$B{ra},tx_Date,">="&{L}${ahr},'
                              f'tx_Date,"<"&DATE(bud_Year,{m + 2},1)))')
            plan = f"'Monthly Plan'!{L}{rp}"
            if m == 0:
                carry = f'IF(AND(Setup!$D{sr}="Yes",$C{rv}<>"Income"),N(Setup!$E{sr}),0)'
            else:
                carry = f'IF(AND(Setup!$D{sr}="Yes",$C{rv}<>"Income"),N({P}{rr}),0)'
            bt[f"{L}{rv}"] = f'=IF($B{rv}="","",N({plan})+{carry})'
            bt[f"{L}{rr}"] = (f'=IF($B{rr}="","",IF($C{rr}="Income",{L}{ra}-N({plan}),'
                              f'{L}{rv}-{L}{ra}))')
    bt.conditional_formatting.add(f"D{r0}:O{r1}", FormulaRule(
        formula=[f'AND(ISNUMBER(D{r0}),D{r0}<0)'], font=S.font(10, True, S.BAD),
        fill=S.fill(S.BAD_LIGHT)))
    ctx.name(bt, "bt_RemDec", f"O{r0}:O{r1}")
    bt.freeze_panes = "D7"
    S.print_setup(bt, f"A1:O{r1}", landscape=True)
    S.protect(bt)

    # ------------------------------------------------------------ Month View
    mv = wb.create_sheet("Month View")
    S.setup_sheet(mv, "Month View", "Where your money stands this month",
                  {"B": 22, "C": 10, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 14,
                   "J": 3, "K": 14, "L": 14, "M": 14, "N": 14}, band_to_col=14)
    S.nav_links(mv, 5, 2, [("< Start Here", "Start Here"), ("Transactions", "Transactions"),
                           ("Monthly Plan", "Monthly Plan")])
    S.style_label(mv.cell(6, 2, "Month"), bold=True)
    S.style_input(mv.cell(6, 3, FULL[view_month - 1]), align=S.CENTER)
    mv.merge_cells("C6:D6")
    mv["D6"].border = S.BOX
    S.list_validation(mv, "C6", '"' + ",".join(FULL) + '"')
    ctx.name(mv, "dash_Month", "C6")
    mv["E6"] = '=IFERROR(MATCH(C6,{"January","February","March","April","May","June","July",' \
               '"August","September","October","November","December"},0),1)'
    mv["E6"].font = S.font(8, color=S.WHITE)
    ctx.name(mv, "dash_MonthNo", "E6")
    if ctx.macro:
        ctx.button(mv, "F6:G6", "StartNewMonth", "Start New Month")
        ctx.button(mv, "H6:I6", "StartNewYear", "Start New Year", secondary=True)

    hr = 14
    S.header_row(mv, hr, 2, ["Category", "Type", "Planned", "Carried In", "Available",
                             "Actual", "Remaining", "% Used"], height=26)
    m0, m1 = hr + 1, hr + CATS
    for i in range(CATS):
        r = m0 + i
        ra, rv, rr, rp = a0 + i, v0 + i, r0 + i, p0 + i
        mv.cell(r, 2, f"='Budget Tracker'!B{ra}")
        mv.cell(r, 3, f"='Budget Tracker'!C{ra}")
        mv.cell(r, 4, f'=IF(B{r}="","",N(INDEX(\'Monthly Plan\'!$D{rp}:$O{rp},dash_MonthNo)))')
        mv.cell(r, 6, f'=IF(B{r}="","",INDEX(\'Budget Tracker\'!$D{rv}:$O{rv},dash_MonthNo))')
        mv.cell(r, 5, f'=IF(B{r}="","",F{r}-D{r})')
        mv.cell(r, 7, f'=IF(B{r}="","",INDEX(\'Budget Tracker\'!$D{ra}:$O{ra},dash_MonthNo))')
        mv.cell(r, 8, f'=IF(B{r}="","",INDEX(\'Budget Tracker\'!$D{rr}:$O{rr},dash_MonthNo))')
        mv.cell(r, 9, f'=IF(OR(B{r}="",C{r}="Income"),"",IF(F{r}>0,G{r}/F{r},IF(G{r}>0,1,0)))')
    S.calc_range(mv, f"B{m0}:C{m1}")
    S.calc_range(mv, f"D{m0}:H{m1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(mv, f"I{m0}:I{m1}", S.FMT_PCT, S.RIGHT)
    for c in (6, 8):
        for r in range(m0, m1 + 1):
            mv.cell(r, c).font = S.font(10, True)
    mv.conditional_formatting.add(f"I{m0}:I{m1}", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1, color=S.ACCENT))
    mv.conditional_formatting.add(f"H{m0}:H{m1}", FormulaRule(
        formula=[f'AND(ISNUMBER(H{m0}),H{m0}<0)'], font=S.font(10, True, S.BAD),
        fill=S.fill(S.BAD_LIGHT)))
    S.zebra(mv, f"B{m0}:I{m1}", "B", m0)

    rows_ = f"$C${m0}:$C${m1}"
    S.kpi(mv, 8, 2, "INCOME RECEIVED", f'=SUMIFS(G{m0}:G{m1},{rows_},"Income")', S.FMT_MONEY0)
    S.kpi(mv, 8, 4, "SPENT", f'=SUMIFS(G{m0}:G{m1},{rows_},"Fixed")+SUMIFS(G{m0}:G{m1},{rows_},'
                             f'"Flexible")', S.FMT_MONEY0)
    S.kpi(mv, 8, 6, "SAVED", f'=SUMIFS(G{m0}:G{m1},{rows_},"Savings")', S.FMT_MONEY0)
    S.kpi(mv, 8, 8, "SAVINGS RATE", "=IF(B9>0,F9/B9,0)", S.FMT_PCT)
    S.kpi(mv, 11, 2, "LEFT TO SPEND", f'=SUMIFS(H{m0}:H{m1},{rows_},"Fixed")+SUMIFS(H{m0}:H{m1},'
                                      f'{rows_},"Flexible")', S.FMT_MONEY0)
    S.kpi(mv, 11, 4, "INCOME - SPENT - SAVED", "=B9-D9-F9", S.FMT_MONEY0)

    # chart data: by type for the month, and income vs spending by month
    bt0 = 23   # rows with normal height (KPI rows are taller)
    S.section(mv, bt0, 11, "By type (this month)", span=3)
    S.header_row(mv, bt0 + 1, 11, ["Type", "Available", "Actual"], height=18)
    for i, typ in enumerate(["Fixed", "Flexible", "Savings"]):
        r = bt0 + 2 + i
        S.style_calc(mv.cell(r, 11, typ), None, S.CENTER)
        mv.cell(r, 12, f'=SUMIFS(F{m0}:F{m1},{rows_},K{r})')
        mv.cell(r, 13, f'=SUMIFS(G{m0}:G{m1},{rows_},K{r})')
        S.style_calc(mv.cell(r, 12), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(mv.cell(r, 13), S.FMT_MONEY0, S.RIGHT)
    ch = BarChart()
    ch.type, ch.grouping = "col", "clustered"
    ch.add_data(Reference(mv, min_col=12, max_col=13, min_row=bt0 + 1, max_row=bt0 + 4),
                titles_from_data=True)
    ch.set_categories(Reference(mv, min_col=11, min_row=bt0 + 2, max_row=bt0 + 4))
    S.chart_defaults(ch, "Available vs. actual")
    S.axis_format(ch.y_axis, '"$"#,##0')
    ch.series[0].graphicalProperties.solidFill = S.ACCENT_LIGHT
    ch.series[0].graphicalProperties.line.solidFill = S.ACCENT
    ch.series[1].graphicalProperties.solidFill = S.ACCENT
    ch.height, ch.width = 7, 10.8
    ch.gapWidth = 60
    mv.add_chart(ch, "K7")

    yr = 30
    S.section(mv, yr, 11, "Year so far", span=4)
    S.header_row(mv, yr + 1, 11, ["Month", "Income", "Spent", "Saved"], height=18)
    for m in range(12):
        r = yr + 2 + m
        L = S.col(4 + m)
        S.style_calc(mv.cell(r, 11, f"=DATE(bud_Year,{m + 1},1)"), "mmm", S.CENTER)
        a = f"'Budget Tracker'!{L}${a0}:{L}${a1}"
        tcol = f"'Budget Tracker'!$C${a0}:$C${a1}"
        mv.cell(r, 12, f'=SUMIFS({a},{tcol},"Income")')
        mv.cell(r, 13, f'=SUMIFS({a},{tcol},"Fixed")+SUMIFS({a},{tcol},"Flexible")')
        mv.cell(r, 14, f'=SUMIFS({a},{tcol},"Savings")')
        for c in (12, 13, 14):
            S.style_calc(mv.cell(r, c), S.FMT_MONEY0, S.RIGHT)
    ch2 = BarChart()
    ch2.type, ch2.grouping = "col", "clustered"
    ch2.add_data(Reference(mv, min_col=12, max_col=14, min_row=yr + 1, max_row=yr + 13),
                 titles_from_data=True)
    ch2.set_categories(Reference(mv, min_col=11, min_row=yr + 2, max_row=yr + 13))
    S.chart_defaults(ch2, "Income, spending and savings by month")
    S.axis_format(ch2.y_axis, '"$"#,##0')
    for s, color in zip(ch2.series, (S.GOOD, S.ACCENT, S.INK)):
        s.graphicalProperties.solidFill = color
    ch2.height, ch2.width = 7.5, 10.8
    ch2.gapWidth = 60
    mv.add_chart(ch2, f"K{yr + 15}")
    for r in range(m0, m1 + 1):          # one row height so side tables never stretch rows
        mv.row_dimensions[r].height = 18
    mv.freeze_panes = "B7"
    S.print_setup(mv, f"A1:N{yr + 30}", landscape=True)
    S.protect(mv)

    order = ["Start Here", "Month View", "Transactions", "Monthly Plan", "Budget Tracker", "Setup"]
    wb._sheets = [wb[n] for n in order]
