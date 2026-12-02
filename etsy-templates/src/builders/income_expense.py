"""#12 Income & Expense Tracker (P&L): categorized transactions, monthly profit and
loss, receipts check, top expenses and a year-end summary."""
from __future__ import annotations

import random
from datetime import date

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row, rank_helper, top_list)

CATS = 40
TX = 2000
HDR = 11
T0, T1 = HDR + 1, HDR + TX
INC_ROWS, EXP_ROWS = 6, 24
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

SPEC = TemplateSpec(
    slug="income-expense-tracker",
    name="Income and Expense Tracker",
    tagline="Know if your small business makes money: monthly P&L, top expenses, receipts",
    what_it_does=[
        "Log income and expenses with categories, payment account and receipt status.",
        "Monthly profit and loss statement that builds itself from your transactions.",
        "Dashboard: income vs. expenses by month, profit margin and top expense categories.",
        "Missing-receipt check so tax time is not a scramble.",
    ],
    steps=[
        "Settings: the year, your categories (Income or Expense) and your payment accounts.",
        "Transactions: log every sale and every cost (amounts are always positive).",
        "Mark Receipt = Yes when you have the receipt saved.",
        "P&L: review your monthly profit and loss.",
        "At year end, export the P&L for your tax preparer and start a new year.",
    ],
    macros=[
        ("Add Transaction", "adds the entry from the quick-entry panel."),
        ("Export P&L", "saves the P&L statement as a PDF."),
        ("Start New Year", "saves an archive copy, clears the transactions and moves to the "
                           "next year."),
        ("Clear Sample Data", "removes the example transactions (your categories stay)."),
    ],
    xlsx_notes=[
        "Transactions: type them in the next empty row of the table.",
        "New year: save a copy of the file, delete the transactions and change the year.",
        "PDF: select the P&L, then File > Save As > PDF.",
    ],
    faq=[
        ("Do I enter expenses as negative numbers?", "No. All amounts are positive; the "
         "category's type (Income or Expense) decides how it counts."),
        ("Which categories should I use?", "Start with the examples and adjust. Many people "
         "mirror the categories their tax form uses so year-end is easy."),
        ("Is this accounting software?", "It is a simple cash-basis tracker for small "
         "businesses and side hustles. It is not tax advice."),
        ("A transaction shows '?' as type.", "Its category is not in Settings. Pick one from "
         "the dropdown."),
    ],
    capacity=[f"{TX:,} transactions per year", f"{CATS} categories ({INC_ROWS} income, "
              f"{EXP_ROWS} expense on the P&L)", "8 payment accounts"],
    vba_modules=["modIncomeExpense.bas"],
    nav=[("Dashboard", "Dashboard"), ("Transactions", "Transactions"), ("P&L", "P&L"),
         ("Settings", "Settings")],
)

INCOME = [("Client services", 5200, 1800), ("Product sales", 1400, 500), ("Other income", 60, 60)]
EXPENSES = [  # name, monthly mean, sd, receipt probability
    ("Advertising", 180, 80, .9), ("Bank and payment fees", 95, 20, 1.0),
    ("Contract labor", 600, 500, .95), ("Equipment", 120, 200, .8), ("Insurance", 140, 0, 1.0),
    ("Office supplies", 60, 30, .7), ("Phone and internet", 110, 5, 1.0),
    ("Professional services", 150, 150, 1.0), ("Rent", 900, 0, 1.0),
    ("Software and subscriptions", 210, 20, .95), ("Travel", 140, 160, .8),
    ("Meals", 70, 40, .6), ("Vehicle", 90, 40, .7), ("Education", 40, 60, .9),
    ("Other expenses", 30, 25, .5)]
ACCOUNTS = ["Business checking", "Business credit card", "PayPal", "Stripe", "Cash"]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(12)
    today = date.today()
    year = today.year

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Year, categories and accounts", {"B": 28, "C": 12, "D": 9,
                  "E": 9, "F": 4, "G": 24, "H": 4, "I": 44}, tab_color=S.MUTED, band_to_col=9)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Transactions", "Transactions")])
    S.style_label(st.cell(6, 2, "Year"), bold=True)
    S.style_input(st.cell(6, 3, year), "0", S.CENTER)
    ctx.name(st, "ie_Year", "C6")
    S.number_validation(st, "C6", "whole", 2000, 2100, "Enter a year.")
    c0, c1 = 9, 8 + CATS
    S.header_row(st, 8, 2, ["Category", "Type", "Income #", "Expense #"])
    S.header_row(st, 8, 7, ["Payment account"])
    S.input_range(st, f"B{c0}:B{c1}")
    S.input_range(st, f"C{c0}:C{c1}", None, S.CENTER)
    for r in range(c0, c1 + 1):
        st.cell(r, 4, f'=IF(AND(B{r}<>"",C{r}="Income"),COUNTIFS($B${c0}:B{r},"<>",$C${c0}:C{r},"Income"),"")')
        st.cell(r, 5, f'=IF(AND(B{r}<>"",C{r}="Expense"),COUNTIFS($B${c0}:B{r},"<>",$C${c0}:C{r},"Expense"),"")')
    S.calc_range(st, f"D{c0}:E{c1}", "0", S.CENTER)
    S.list_validation(st, f"C{c0}:C{c1}", '"Income,Expense"')
    cats = [(n, "Income") for n, *_ in INCOME] + [(n, "Expense") for n, *_ in EXPENSES]
    for i, (n, t) in enumerate(cats):
        st.cell(c0 + i, 2, n)
        st.cell(c0 + i, 3, t)
    S.input_range(st, f"G{c0}:G{c0 + 7}")
    for i, a in enumerate(ACCOUNTS):
        st.cell(c0 + i, 7, a)
    ctx.name(st, "cat_Names", f"B{c0}:B{c1}")
    ctx.name(st, "cat_Types", f"C{c0}:C{c1}")
    ctx.name(st, "cat_IncNo", f"D{c0}:D{c1}")
    ctx.name(st, "cat_ExpNo", f"E{c0}:E{c1}")
    ctx.name(st, "ie_Accounts", f"G{c0}:G{c0 + 7}")
    S.note(st, 9, 9, "The P&L lists income categories first, then expenses,")
    S.note(st, 10, 9, f"in this order (up to {INC_ROWS} income and {EXP_ROWS} expense).")
    S.protect(st)

    # ------------------------------------------------------------ Transactions
    tx = wb.create_sheet("Transactions")
    S.setup_sheet(tx, "Transactions", "Every sale and every cost (positive amounts)", {
        "B": 11, "C": 32, "D": 24, "E": 12, "F": 20, "G": 9, "H": 24, "I": 10, "J": 4,
        "K": 13, "L": 13}, band_to_col=12)
    S.nav_links(tx, 5, 2, [("< Start Here", "Start Here"), ("P&L", "P&L")])
    entry_panel(ctx, tx, 6, 2, [
        ("Date", "tx_inDate", S.FMT_DATE_SHORT, today), ("Description", "tx_inDesc", None, None),
        ("Category", "tx_inCat", None, None), ("Amount", "tx_inAmt", S.FMT_MONEY, None),
        ("Account", "tx_inAcct", None, None), ("Receipt", "tx_inRcpt", None, "No"),
        ("Notes", "tx_inNotes", None, None)], "AddTransaction", "Add Transaction")
    if ctx.macro:
        S.list_validation(tx, "D8", "=cat_Names")
        S.list_validation(tx, "F8", "=ie_Accounts")
        S.list_validation(tx, "G8", '"Yes,No"')
    S.header_row(tx, HDR, 2, ["Date", "Description", "Category", "Amount", "Account",
                              "Receipt", "Notes", "Type"], height=26)
    S.input_range(tx, f"B{T0}:B{T1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(tx, f"C{T0}:D{T1}")
    S.input_range(tx, f"E{T0}:E{T1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(tx, f"F{T0}:F{T1}")
    S.input_range(tx, f"G{T0}:G{T1}", None, S.CENTER)
    S.input_range(tx, f"H{T0}:H{T1}")
    for r in range(T0, T1 + 1):
        tx.cell(r, 9, f'=IF(D{r}="","",IFERROR(INDEX(cat_Types,MATCH(D{r},cat_Names,0))&"","?"))')
    S.calc_range(tx, f"I{T0}:I{T1}", None, S.CENTER, shade=True)
    tx.conditional_formatting.add(f"I{T0}:I{T1}", CellIsRule(
        operator="equal", formula=['"?"'], font=S.font(10, True, S.BAD), fill=S.fill(S.BAD_LIGHT)))
    tx.conditional_formatting.add(f"I{T0}:I{T1}", CellIsRule(
        operator="equal", formula=['"Income"'], font=S.font(10, True, S.GOOD)))
    tx.conditional_formatting.add(f"G{T0}:G{T1}", FormulaRule(
        formula=[f'AND($I{T0}="Expense",$G{T0}<>"Yes")'], font=S.font(10, True, S.WARN)))
    S.list_validation(tx, f"D{T0}:D{T1}", "=cat_Names")
    S.list_validation(tx, f"F{T0}:F{T1}", "=ie_Accounts")
    S.list_validation(tx, f"G{T0}:G{T1}", '"Yes,No"')
    S.date_validation(tx, f"B{T0}:B{T1}")
    S.number_validation(tx, f"E{T0}:E{T1}", "decimal", 0, None, "Enter a positive amount.")
    for name, c in (("tx_Date", "B"), ("tx_Cat", "D"), ("tx_Amt", "E"), ("tx_Rcpt", "G"),
                    ("tx_Type", "I")):
        ctx.name(tx, name, f"{c}{T0}:{c}{T1}")
    ctx.name(tx, "tx_Data", f"B{T0}:H{T1}")
    ctx.sample(tx, "Tx", f"B{T0}:H{T1}")
    rows = []
    for m in range(1, today.month + 1):
        last = min(today.day, 28) if m == today.month else 28
        part = (last / 28) if m == today.month else 1
        for name, mean, sd in INCOME:
            n = 4 if name == "Client services" else 3
            for _ in range(n):
                if rnd.random() > part:
                    continue
                amt = round(max(20, rnd.gauss(mean / n, sd / n)), 2)
                desc = {"Client services": rnd.choice(["Invoice payment - Bluebird Bakery",
                        "Invoice payment - Northwind Dental", "Retainer - Summit Law",
                        "Project milestone - Granite Peak"]),
                        "Product sales": "Etsy payout", "Other income": "Interest"}[name]
                acct = "Stripe" if name == "Client services" else ("PayPal" if name ==
                                                                    "Product sales" else
                                                                    "Business checking")
                rows.append((date(year, m, rnd.randint(1, last)), desc, name, amt, acct, "Yes"))
        for name, mean, sd, prc in EXPENSES:
            if rnd.random() > part:
                continue
            amt = round(max(5, rnd.gauss(mean, sd)), 2)
            acct = rnd.choice(["Business credit card", "Business checking"])
            rows.append((date(year, m, rnd.randint(1, last)), name.split(" and ")[0] + " expense",
                         name, amt, acct, "Yes" if rnd.random() < prc else "No"))
    rows.sort()
    for i, (d, desc, cat, amt, acct, rc) in enumerate(rows[:TX]):
        for j, v in enumerate([d, desc, cat, amt, acct, rc]):
            tx.cell(T0 + i, 2 + j, v)
    tx.freeze_panes = f"B{T0}"
    tx.auto_filter.ref = f"B{HDR}:I{T1}"
    S.print_setup(tx, f"A1:I{T0 + 40}", repeat_rows=f"{HDR}:{HDR}")
    S.protect(tx)

    # ------------------------------------------------------------ P&L
    pl = wb.create_sheet("P&L")
    widths = {"B": 28, "O": 13, "P": 10}
    widths.update({S.col(3 + i): 10 for i in range(12)})
    S.setup_sheet(pl, "Profit and Loss", "", widths, band_to_col=16)
    pl["B3"] = '="Cash basis, January - December "&ie_Year'
    S.nav_links(pl, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    if ctx.macro:
        ctx.button(pl, "N5:P5", "ExportPL", "Export P&L", secondary=True)

    def month_cols(row):
        S.header_row(pl, row, 2, [""] + MONTHS + ["Total", "% of income"], height=22)
        for i in range(12):
            c = pl.cell(row, 3 + i, f"=DATE(ie_Year,{i + 1},1)")
            c.number_format = "mmm"

    def block(start, n, no_name, title):
        S.section(pl, start, 2, title, span=15)
        month_cols(start + 1)
        f0 = start + 2
        for k in range(1, n + 1):
            r = f0 + k - 1
            pl.cell(r, 2, f'=IFERROR(INDEX(cat_Names,MATCH({k},{no_name},0)),"")')
            for i in range(12):
                L = S.col(3 + i)
                pl.cell(r, 3 + i, f'=IF($B{r}="","",SUMIFS(tx_Amt,tx_Cat,$B{r},tx_Date,">="&{L}${start + 1},'
                                  f'tx_Date,"<"&DATE(ie_Year,{i + 2},1)))')
            pl.cell(r, 15, f'=IF($B{r}="","",SUM(C{r}:N{r}))')
            pl.cell(r, 16, f'=IF(OR($B{r}="",inc_Total=0),"",O{r}/inc_Total)')
            pl.row_dimensions[r].height = 17
        S.calc_range(pl, f"B{f0}:B{f0 + n - 1}")
        S.calc_range(pl, f"C{f0}:O{f0 + n - 1}", S.FMT_MONEY0, S.RIGHT)
        S.calc_range(pl, f"P{f0}:P{f0 + n - 1}", S.FMT_PCT1, S.RIGHT)
        tr = f0 + n
        pl.cell(tr, 2, f"Total {title.lower()}")
        S.style_calc(pl.cell(tr, 2), bold=True, shade=True)
        for c in range(3, 16):
            L = S.col(c)
            pl.cell(tr, c, f"=SUM({L}{f0}:{L}{tr - 1})")
            S.style_calc(pl.cell(tr, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
        pl.cell(tr, 16, f'=IF(inc_Total=0,"",O{tr}/inc_Total)')
        S.style_calc(pl.cell(tr, 16), S.FMT_PCT1, S.RIGHT, bold=True, shade=True)
        return f0, tr

    i0, itr = block(7, INC_ROWS, "cat_IncNo", "Income")
    ctx.name(pl, "inc_Total", f"O{itr}")
    ctx.name(pl, "inc_Months", f"C{itr}:N{itr}")
    e0, etr = block(itr + 2, EXP_ROWS, "cat_ExpNo", "Expenses")
    ctx.name(pl, "exp_Total", f"O{etr}")
    ctx.name(pl, "exp_Months", f"C{etr}:N{etr}")
    ctx.name(pl, "exp_Names", f"B{e0}:B{etr - 1}")
    ctx.name(pl, "exp_Year", f"O{e0}:O{etr - 1}")
    np_ = etr + 2
    from openpyxl.styles import Border, Side
    for k, (label, f, fmt) in enumerate([("Net profit", "={L}{a}-{L}{b}", S.FMT_MONEY0),
                                         ("Profit margin", '=IF({L}{a}=0,"",({L}{a}-{L}{b})/{L}{a})',
                                          S.FMT_PCT1)]):
        r = np_ + k
        pl.cell(r, 2, label)
        S.style_calc(pl.cell(r, 2), bold=True)
        for c in range(3, 16):
            L = S.col(c)
            pl.cell(r, c, f.format(L=L, a=itr, b=etr))
            S.style_calc(pl.cell(r, c), fmt, S.RIGHT, bold=True)
            if k == 0:
                pl.cell(r, c).border = Border(top=Side(style="medium", color=S.INK),
                                              bottom=Side(style="thin", color=S.BORDER))
        pl.row_dimensions[r].height = 20
    pl.cell(np_, 2).font = S.serif(12, True, S.INK)
    pl.conditional_formatting.add(f"C{np_}:O{np_ + 1}", FormulaRule(
        formula=[f"AND(ISNUMBER(C{np_}),C{np_}<0)"], font=S.font(10, True, S.BAD)))
    ctx.name(pl, "np_Months", f"C{np_}:N{np_}")
    pl.freeze_panes = "C7"
    S.print_setup(pl, f"A1:P{np_ + 1}", landscape=True, fit_tall=1)
    S.protect(pl)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Business Dashboard", "", [("< Start Here", "Start Here"),
                         ("Transactions", "Transactions"), ("P&L", "P&L")], index=1)
    db["B3"] = '="Year "&ie_Year&" to date"'
    if ctx.macro:
        ctx.button(db, "K5:M5", "StartNewYear", "Start New Year", secondary=True)
    kpi_row(db, 7, [("Income", "=inc_Total", S.FMT_MONEY0), ("Expenses", "=exp_Total", S.FMT_MONEY0),
                    ("Net profit", "=inc_Total-exp_Total", S.FMT_MONEY0),
                    ("Profit margin", "=IF(inc_Total=0,0,(inc_Total-exp_Total)/inc_Total)", S.FMT_PCT)])
    db.conditional_formatting.add("H8", FormulaRule(formula=["H8<0"], font=S.serif(20, False, S.BAD)))
    this_m = 'IF(YEAR(TODAY())=ie_Year,MONTH(TODAY()),12)'
    kpi_row(db, 10, [("Income this month", f"=INDEX(inc_Months,{this_m})", S.FMT_MONEY0),
                     ("Expenses this month", f"=INDEX(exp_Months,{this_m})", S.FMT_MONEY0),
                     ("Average monthly expenses", f"=exp_Total/{this_m}", S.FMT_MONEY0),
                     ("Expenses missing a receipt", '=COUNTIFS(tx_Type,"Expense",tx_Rcpt,"<>Yes")',
                      S.FMT_INT)])
    db.cell(11, 11).font = S.serif(20, False, S.WARN)

    S.section(db, 13, 2, "By month", span=4)
    S.header_row(db, 14, 2, ["Month", "Income", "Expenses", "Net profit"])
    for m in range(12):
        r = 15 + m
        db.cell(r, 2, f"=DATE(ie_Year,{m + 1},1)")
        db.cell(r, 3, f"=INDEX(inc_Months,{m + 1})")
        db.cell(r, 4, f"=INDEX(exp_Months,{m + 1})")
        db.cell(r, 5, f"=C{r}-D{r}")
        S.style_calc(db.cell(r, 2), "mmm", S.CENTER)
        for c in (3, 4, 5):
            S.style_calc(db.cell(r, c), S.FMT_MONEY0, S.RIGHT)
        db.row_dimensions[r].height = 16
    db.conditional_formatting.add("E15:E26", FormulaRule(formula=["E15<0"], font=S.font(10, True, S.BAD)))

    keys = [f'=IF(OR(\'P&L\'!B{r}="",N(\'P&L\'!O{r})=0),0,\'P&L\'!O{r}+(1000-ROW())/1000000)'
            for r in range(e0, etr)]
    rank_helper(ctx, db, 16, 15, keys, "db_Exp")
    top_list(db, 13, 7, "Top expense categories", ["#", "Category", "This year", "% of income"],
             8, "db_Exp", [(0, None, "0", S.CENTER, 1), (1, "exp_Names", None, None, 3),
                           (4, "exp_Year", S.FMT_MONEY0, S.RIGHT, 1),
                           (5, None, None, None, 1)])
    for k in range(8):
        r = 15 + k
        db.cell(r, 12, f'=IF(OR(K{r}="",inc_Total=0),"",K{r}/inc_Total)')
        S.style_calc(db.cell(r, 12), S.FMT_PCT1, S.RIGHT)
    db.conditional_formatting.add("K15:K22", DataBarRule(start_type="num", start_value=0,
                                                         end_type="max", color=S.ACCENT_MID))
    bar_chart(db, "B29", "Income vs. expenses by month",
              Reference(db, min_col=3, max_col=4, min_row=14, max_row=26),
              Reference(db, min_col=2, min_row=15, max_row=26), [S.ACCENT, S.SAND], money=True,
              width=29.5, height=7)
    S.print_setup(db, "A1:N44", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Transactions", "P&L", "Settings"]]
