"""#16 Expense Tracker with Quick Entry: fast logging, monthly view with optional
category budgets, biggest expenses and a year grid."""
from __future__ import annotations

import random
from datetime import date

from openpyxl.chart import Reference
from openpyxl.formatting.rule import DataBarRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row, rank_helper, top_list)

CATS = 20
EXP = 3000
HDR = 11
E0, E1 = HDR + 1, HDR + EXP
C0, C1 = 9, 8 + CATS
FULL = ["January", "February", "March", "April", "May", "June", "July", "August",
        "September", "October", "November", "December"]
MON = [m[:3] for m in FULL]

SPEC = TemplateSpec(
    slug="expense-tracker",
    name="Expense Tracker",
    tagline="Log a purchase in seconds and see exactly where your money goes each month",
    what_it_does=[
        "Quick-entry panel: date, what, category, amount, done.",
        "Month view: spending by category, against an optional budget per category.",
        "Daily average, biggest category and your five largest expenses of the month.",
        "Year grid of every category by month, with a 12-month trend chart.",
    ],
    steps=[
        "Settings: the year, your categories (optional monthly budget for each) and the ways "
        "you pay.",
        "Expenses: log each purchase as it happens (or once a day from your receipts).",
        "Month View: pick a month to see where the money went.",
        "Year: compare categories month by month.",
    ],
    macros=[
        ("Add Expense", "adds the expense from the quick-entry panel and keeps the date for the "
                        "next one."),
        ("Export Month", "saves the Month View as a PDF."),
        ("Clear Sample Data", "removes the example expenses (categories stay)."),
    ],
    xlsx_notes=["Expenses: type them in the next empty row of the table.",
                "PDF: select Month View, then File > Save As > PDF."],
    faq=[
        ("Do I need a budget?", "No. Leave the Budget column blank and you still get totals, "
         "shares and trends. Add budgets when you are ready."),
        ("How is this different from a monthly budget?", "It is built for fast, everyday "
         "logging and seeing patterns. For planning with rollover, see our Monthly Budget."),
        ("Can I track income too?", "This file is for spending. Use our Monthly Budget or "
         "Income and Expense Tracker for income."),
        ("A new year?", "Save a copy of the file, delete last year's expenses and change the "
         "year in Settings."),
    ],
    capacity=[f"{EXP:,} expenses per year", f"{CATS} categories", "8 payment methods"],
    vba_modules=["modExpenses.bas"],
    nav=[("Month View", "Month View"), ("Expenses", "Expenses"), ("Year", "Year"),
         ("Settings", "Settings")],
)

CATEGORIES = [("Groceries", 650, 6, 95, 30), ("Dining out", 220, 7, 31, 15),
              ("Coffee", 45, 10, 5.5, 1.5), ("Gas", 180, 4, 46, 8), ("Transit & parking", 40, 3, 12, 6),
              ("Shopping", 150, 2, 64, 40), ("Household", 90, 2, 38, 18), ("Personal care", 60, 2, 28, 12),
              ("Health", 80, 1, 55, 40), ("Entertainment", 90, 3, 26, 14), ("Kids", 120, 2, 48, 25),
              ("Pets", 70, 2, 34, 12), ("Gifts", 60, 0.6, 55, 30), ("Travel", 150, 0.3, 380, 200)]
DESCS = {"Groceries": ["Supermarket", "Farmers market", "Grocery delivery"],
         "Dining out": ["Tacos", "Pizza night", "Sushi", "Lunch with coworkers"],
         "Coffee": ["Coffee shop"], "Gas": ["Gas station"], "Transit & parking": ["Parking", "Bus fare"],
         "Shopping": ["Clothes", "Online order", "Shoes"], "Household": ["Cleaning supplies", "Hardware store"],
         "Personal care": ["Haircut", "Pharmacy"], "Health": ["Copay", "Vitamins"],
         "Entertainment": ["Movies", "Streaming rental", "Concert"], "Kids": ["School supplies", "Soccer fee"],
         "Pets": ["Pet food", "Vet visit"], "Gifts": ["Birthday gift"], "Travel": ["Hotel", "Flight"]}
METHODS = ["Debit card", "Credit card", "Cash", "Apple Pay", "PayPal"]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(16)
    today = date.today()
    year = today.year

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Year, categories and payment methods", {
        "B": 24, "C": 14, "D": 4, "E": 20, "F": 4, "G": 44}, tab_color=S.MUTED, band_to_col=7)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Expenses", "Expenses")])
    S.style_label(st.cell(6, 2, "Year"), bold=True)
    S.style_input(st.cell(6, 3, year), "0", S.CENTER)
    ctx.name(st, "ex_Year", "C6")
    S.header_row(st, 8, 2, ["Category", "Monthly budget"])
    S.header_row(st, 8, 5, ["Payment method"])
    S.input_range(st, f"B{C0}:B{C1}")
    S.input_range(st, f"C{C0}:C{C1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(st, f"E{C0}:E{C0 + 7}")
    for i, (n, bud, *_ ) in enumerate(CATEGORIES):
        st.cell(C0 + i, 2, n)
        st.cell(C0 + i, 3, bud)
    for i, m in enumerate(METHODS):
        st.cell(C0 + i, 5, m)
    ctx.name(st, "ex_Cats", f"B{C0}:B{C1}")
    ctx.name(st, "ex_Budget", f"C{C0}:C{C1}")
    ctx.name(st, "ex_Methods", f"E{C0}:E{C0 + 7}")
    S.note(st, C0, 7, "Budgets are optional: leave blank to just track.")
    S.protect(st)

    # ------------------------------------------------------------ Expenses
    ex = wb.create_sheet("Expenses")
    S.setup_sheet(ex, "Expenses", "Every purchase, as it happens", {
        "B": 12, "C": 30, "D": 20, "E": 12, "F": 16, "G": 26, "H": 4, "I": 14, "J": 14},
        band_to_col=10)
    S.nav_links(ex, 5, 2, [("< Start Here", "Start Here"), ("Month View", "Month View")])
    entry_panel(ctx, ex, 6, 2, [("Date", "ex_inDate", S.FMT_DATE_SHORT, today),
                                ("What", "ex_inDesc", None, None), ("Category", "ex_inCat", None, None),
                                ("Amount", "ex_inAmt", S.FMT_MONEY, None),
                                ("Paid with", "ex_inMethod", None, "Debit card"),
                                ("Note", "ex_inNote", None, None)], "AddExpense", "Add Expense")
    if ctx.macro:
        S.list_validation(ex, "D8", "=ex_Cats")
        S.list_validation(ex, "F8", "=ex_Methods")
    S.header_row(ex, HDR, 2, ["Date", "What", "Category", "Amount", "Paid with", "Note"], height=26)
    S.input_range(ex, f"B{E0}:B{E1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(ex, f"C{E0}:D{E1}")
    S.input_range(ex, f"E{E0}:E{E1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(ex, f"F{E0}:G{E1}")
    S.list_validation(ex, f"D{E0}:D{E1}", "=ex_Cats")
    S.list_validation(ex, f"F{E0}:F{E1}", "=ex_Methods")
    S.date_validation(ex, f"B{E0}:B{E1}")
    S.number_validation(ex, f"E{E0}:E{E1}", "decimal", 0, None, "Enter a positive amount.")
    for name, c in (("ex_Date", "B"), ("ex_Desc", "C"), ("ex_Cat", "D"), ("ex_Amt", "E")):
        ctx.name(ex, name, f"{c}{E0}:{c}{E1}")
    ctx.name(ex, "ex_Data", f"B{E0}:G{E1}")
    ctx.sample(ex, "Expenses", f"B{E0}:G{E1}")
    rows = []
    for m in range(1, today.month + 1):
        last = today.day if m == today.month else 28
        for name, bud, per, mean, sd in CATEGORIES:
            k = int(per) + (1 if rnd.random() < per - int(per) else 0)
            for _ in range(k):
                if m == today.month and rnd.random() > today.day / 30:
                    continue          # current month: only the days elapsed so far
                d = date(year, m, rnd.randint(1, max(1, last)))
                if d > today:
                    continue
                rows.append((d, rnd.choice(DESCS[name]), name, round(max(2, rnd.gauss(mean, sd)), 2),
                             rnd.choice(METHODS[:4])))
    rows.sort()
    for i, row in enumerate(rows[:EXP]):
        for j, v in enumerate(row):
            ex.cell(E0 + i, 2 + j, v)
    ex.freeze_panes = f"B{E0}"
    ex.auto_filter.ref = f"B{HDR}:G{E1}"
    S.print_setup(ex, f"A1:G{E0 + 40}", repeat_rows=f"{HDR}:{HDR}")
    S.protect(ex)

    # ------------------------------------------------------------ Year
    yr = wb.create_sheet("Year")
    widths = {"B": 20, "O": 12}
    widths.update({S.col(3 + i): 9.5 for i in range(12)})
    S.setup_sheet(yr, "Year at a Glance", "", widths, band_to_col=15)
    yr["B3"] = '="Spending by category and month, "&ex_Year'
    S.nav_links(yr, 5, 2, [("< Start Here", "Start Here"), ("Month View", "Month View")])
    S.header_row(yr, 7, 2, ["Category"] + MON + ["Total"])
    for i in range(12):
        yr.cell(7, 3 + i, f"=DATE(ex_Year,{i + 1},1)").number_format = "mmm"
    for k in range(CATS):
        r = 8 + k
        yr.cell(r, 2, f'=IF(Settings!B{C0 + k}="","",Settings!B{C0 + k})')
        for i in range(12):
            L = S.col(3 + i)
            yr.cell(r, 3 + i, f'=IF($B{r}="","",SUMIFS(ex_Amt,ex_Cat,$B{r},ex_Date,">="&{L}$7,'
                              f'ex_Date,"<"&DATE(ex_Year,{i + 2},1)))')
        yr.cell(r, 15, f'=IF($B{r}="","",SUM(C{r}:N{r}))')
        yr.row_dimensions[r].height = 17
    S.calc_range(yr, f"B8:B{7 + CATS}")
    S.calc_range(yr, f"C8:O{7 + CATS}", S.FMT_MONEY0, S.RIGHT)
    tr = 8 + CATS
    yr.cell(tr, 2, "Total")
    S.style_calc(yr.cell(tr, 2), bold=True, shade=True)
    for c in range(3, 16):
        L = S.col(c)
        yr.cell(tr, c, f"=SUM({L}8:{L}{tr - 1})")
        S.style_calc(yr.cell(tr, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    ctx.name(yr, "yr_Grid", f"C8:N{7 + CATS}")
    ctx.name(yr, "yr_Totals", f"C{tr}:N{tr}")
    from openpyxl.formatting.rule import ColorScaleRule
    yr.conditional_formatting.add(f"C8:N{7 + CATS}", ColorScaleRule(
        start_type="num", start_value=0, start_color=S.WHITE, end_type="max",
        end_color=S.ACCENT_MID))
    bar_chart(yr, f"B{tr + 2}", "Total spending by month",
              Reference(yr, min_col=3, max_col=14, min_row=tr, max_row=tr),
              Reference(yr, min_col=3, max_col=14, min_row=7), [S.ACCENT], money=True,
              legend=False, width=29, height=6.5)
    ch = yr._charts[-1]
    from openpyxl.chart import BarChart
    ch2 = BarChart()
    ch2.add_data(Reference(yr, min_col=3, max_col=14, min_row=tr, max_row=tr), from_rows=True)
    ch.series = ch2.series
    ch.set_categories(Reference(yr, min_col=3, max_col=14, min_row=7))
    ch.series[0].graphicalProperties.solidFill = S.ACCENT
    S.print_setup(yr, f"A1:O{tr + 16}", landscape=True, fit_tall=1)
    S.protect(yr)

    # ------------------------------------------------------------ Month View
    mv = dashboard_sheet(ctx, "Month View", "Where the money went", [
        ("< Start Here", "Start Here"), ("Expenses", "Expenses"), ("Year", "Year")], index=1,
        sheet_name="Month View")
    S.style_label(mv.cell(5, 9, "Month"), bold=True, align=S.RIGHT)
    mv.merge_cells("J5:K5")
    S.style_input(mv["J5"], align=S.CENTER)
    view = today.month if today.day >= 10 or today.month == 1 else today.month - 1
    mv["J5"] = FULL[view - 1]
    S.list_validation(mv, "J5", '"' + ",".join(FULL) + '"')
    ctx.name(mv, "mv_Month", "J5")
    if ctx.macro:
        ctx.button(mv, "L5:M5", "ExportMonth", "Export Month", secondary=True)
    mv["O5"] = ('=IFERROR(MATCH(J5,{"January","February","March","April","May","June","July",'
                '"August","September","October","November","December"},0),1)')
    mv["O5"].font = S.font(8, color=S.WHITE)
    ctx.name(mv, "mv_No", "O5")
    mv["O6"] = "=DATE(ex_Year,mv_No,1)"
    mv["O7"] = "=DATE(ex_Year,mv_No+1,1)"
    for ref in ("O6", "O7"):
        mv[ref].font = S.font(8, color=S.WHITE)
    ctx.name(mv, "mv_Start", "O6")
    ctx.name(mv, "mv_End", "O7")
    rng = 'ex_Date,">="&mv_Start,ex_Date,"<"&mv_End'
    days = "IF(AND(YEAR(TODAY())=ex_Year,MONTH(TODAY())=mv_No),DAY(TODAY()),DAY(mv_End-1))"
    kpi_row(mv, 7, [("Spent this month", f"=SUMIFS(ex_Amt,{rng})", S.FMT_MONEY0),
                    ("Budget left", '=IF(SUM(ex_Budget)=0,"No budget",SUM(ex_Budget)-B8)', S.FMT_MONEY0),
                    ("Daily average", f"=B8/{days}", S.FMT_MONEY0),
                    ("Purchases", f"=COUNTIFS({rng})", S.FMT_INT)])
    mv.conditional_formatting.add("E8", FormulaRule(formula=["AND(ISNUMBER(E8),E8<0)"],
                                                    font=S.serif(20, False, S.BAD)))

    S.section(mv, 10, 2, "By category", span=6)
    S.header_row(mv, 11, 2, ["Category", "", "Spent", "Budget", "Used", "Share"])
    mv.merge_cells("B11:C11")
    for k in range(CATS):
        r = 12 + k
        mv.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        mv.cell(r, 2, f'=IF(Settings!B{C0 + k}="","",Settings!B{C0 + k})')
        mv.cell(r, 4, f'=IF(B{r}="","",SUMIFS(ex_Amt,ex_Cat,B{r},{rng}))')
        mv.cell(r, 5, f'=IF(OR(B{r}="",Settings!C{C0 + k}=""),"",Settings!C{C0 + k})')
        mv.cell(r, 6, f'=IF(OR(E{r}="",N(E{r})=0),"",D{r}/E{r})')
        mv.cell(r, 7, f'=IF(OR(B{r}="",$B$8=0),"",D{r}/$B$8)')
        S.style_calc(mv.cell(r, 2))
        S.style_calc(mv.cell(r, 3))
        S.style_calc(mv.cell(r, 4), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(mv.cell(r, 5), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(mv.cell(r, 6), S.FMT_PCT, S.CENTER)
        S.style_calc(mv.cell(r, 7), S.FMT_PCT, S.CENTER)
        mv.row_dimensions[r].height = 17
    mv.conditional_formatting.add(f"G12:G{11 + CATS}", DataBarRule(
        start_type="num", start_value=0, end_type="max", color=S.ACCENT_MID))
    mv.conditional_formatting.add(f"F12:F{11 + CATS}", FormulaRule(
        formula=["AND(ISNUMBER(F12),F12>1)"], font=S.font(10, True, S.BAD)))
    mv.conditional_formatting.add(f"F12:F{11 + CATS}", FormulaRule(
        formula=["AND(ISNUMBER(F12),F12>=0.9)"], font=S.font(10, True, S.WARN)))

    keys = [f'=IF(OR(B{r}="",B{r}<mv_Start,B{r}>=mv_End),0,N(E{r})+(100000-ROW())/10000000)'
            for r in range(E0, E1 + 1)]
    ex = wb["Expenses"]
    ex.protection.sheet = False
    rank_helper(ctx, ex, 9, E0, keys, "mv_Rank")
    S.protect(ex)
    top_list(mv, 10, 9, "Biggest expenses this month", ["Date", "What", "Amount"], 5, "mv_Rank",
             [(0, "ex_Date", "mmm d", S.CENTER, 1), (1, "ex_Desc", None, None, 2),
              (3, "ex_Amt", S.FMT_MONEY, S.RIGHT, 2)], span_title=5)
    bar_chart(mv, "I19", "Spending by category",
              Reference(mv, min_col=4, min_row=11, max_row=11 + len(CATEGORIES)),
              Reference(mv, min_col=2, min_row=12, max_row=11 + len(CATEGORIES)), [S.ACCENT],
              kind="bar", money=True, legend=False, width=11.5, height=9.5)
    mv._charts[-1].x_axis.scaling.orientation = "maxMin"
    S.print_setup(mv, "A1:N38", landscape=True, fit_tall=1)
    S.protect(mv)

    wb._sheets = [wb[n] for n in ["Start Here", "Month View", "Expenses", "Year", "Settings"]]
