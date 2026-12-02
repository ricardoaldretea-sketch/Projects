"""#21 Freelance Income & Tax Set-Aside: income and expenses, a set-aside % chosen by the
user, quarterly targets vs. money actually set aside and paid, next due date."""
from __future__ import annotations

import random
from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row)

TX = 1500
HDR = 11
T0, T1 = HDR + 1, HDR + TX
ACC = 200

SPEC = TemplateSpec(
    slug="freelance-tax-setaside",
    name="Freelance Income and Tax Set-Aside",
    tagline="Know how much of every payment to put aside for taxes, quarter by quarter",
    what_it_does=[
        "Log client payments and business expenses in one list.",
        "You choose the set-aside percentage; the file calculates the target on your profit.",
        "Quarterly view: income, expenses, profit, target, money set aside and taxes paid.",
        "Next payment due date and how far you are from your target.",
    ],
    steps=[
        "Settings: the year, your set-aside % (ask your tax preparer what fits you) and your "
        "quarterly payment due dates.",
        "Transactions: log every client payment (Income) and every business cost (Expense).",
        "Tax Account: record each transfer to your tax savings and each tax payment.",
        "Dashboard: if there is a shortfall, move that amount to your tax savings.",
    ],
    macros=[
        ("Add Transaction", "adds the income or expense from the quick-entry panel."),
        ("Set Aside Now", "records a transfer for your current shortfall on the Tax Account "
                          "sheet (you still make the real bank transfer)."),
        ("Export Quarters", "saves the quarterly summary as a PDF."),
        ("Clear Sample Data", "removes the example transactions and tax entries."),
    ],
    xlsx_notes=["Transactions and tax entries: type them in the next empty row.",
                "PDF: select Quarters, then File > Save As > PDF."],
    faq=[
        ("What percentage should I use?", "It depends on your income, location and situation. "
         "Many freelancers set aside 25-30% of profit, but ask your tax preparer. This file is "
         "not tax advice."),
        ("Why is the target based on profit?", "Taxes are usually owed on profit (income minus "
         "business expenses), so expenses lower what you need to set aside."),
        ("Which quarters does it use?", "Calendar quarters (Jan-Mar, Apr-Jun, Jul-Sep, Oct-Dec). "
         "Your payment due dates are separate and you can edit them in Settings."),
        ("Where should the money go?", "A separate savings account just for taxes makes it easy "
         "to see and hard to spend."),
    ],
    capacity=[f"{TX:,} transactions per year", f"{ACC} tax account entries"],
    vba_modules=["modTax.bas"],
    nav=[("Dashboard", "Dashboard"), ("Transactions", "Transactions"), ("Tax Account", "Tax Account"),
         ("Quarters", "Quarters"), ("Settings", "Settings")],
)

EXPENSE_CATS = ["Software", "Equipment", "Home office", "Phone and internet", "Travel",
                "Marketing", "Professional fees", "Education", "Other"]
CLIENTS = ["Bluebird Bakery", "Northwind Dental", "Summit Law Group", "Harbor Coffee Co."]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(21)
    today = date.today()
    year = today.year

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Year, set-aside rate and due dates", {"B": 32, "C": 16, "D": 4,
                  "E": 24, "F": 4, "G": 50}, tab_color=S.MUTED, band_to_col=7)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Transactions", "Transactions")])
    for r, label, v, fmt, name in [(7, "Year", year, "0", "tx_Year"),
                                   (8, "Set aside this % of profit", 0.28, "0%", "tx_Rate")]:
        S.style_label(st.cell(r, 2, label), bold=True)
        S.style_input(st.cell(r, 3, v), fmt, S.CENTER)
        ctx.name(st, name, f"C{r}")
    S.number_validation(st, "C8", "decimal", 0, 0.9, "Enter a percentage, e.g. 28%.")
    S.note(st, 8, 7, "Your choice: ask your tax preparer. Not tax advice.", color=S.BAD)
    S.header_row(st, 10, 2, ["Payment", "Due date"])
    dues = [date(year, 4, 15), date(year, 6, 15), date(year, 9, 15), date(year + 1, 1, 15)]
    for i, d in enumerate(dues):
        S.style_calc(st.cell(11 + i, 2, f"Q{i + 1} estimated payment"), bold=True)
        S.style_input(st.cell(11 + i, 3, d), S.FMT_DATE, S.CENTER)
    ctx.name(st, "tx_Due", "C11:C14")
    S.note(st, 11, 7, "Example dates (US federal estimated taxes). Check and edit yours.")
    S.header_row(st, 10, 5, ["Expense categories"])
    S.input_range(st, "E11:E25")
    for i, c in enumerate(EXPENSE_CATS):
        st.cell(11 + i, 5, c)
    ctx.name(st, "tx_Cats", "E11:E25")
    S.protect(st)

    # ------------------------------------------------------------ Transactions
    tx = wb.create_sheet("Transactions")
    S.setup_sheet(tx, "Transactions", "Client payments and business costs", {
        "B": 11, "C": 11, "D": 22, "E": 30, "F": 12, "G": 9, "H": 9, "I": 12, "J": 4,
        "K": 13, "L": 13}, band_to_col=12)
    S.nav_links(tx, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    entry_panel(ctx, tx, 6, 2, [("Date", "tx_inDate", S.FMT_DATE_SHORT, today),
                                ("Type", "tx_inType", None, "Income"),
                                ("Client / category", "tx_inWho", None, None),
                                ("Description", "tx_inDesc", None, None),
                                ("Amount", "tx_inAmt", S.FMT_MONEY, None),
                                ("Receipt", "tx_inRcpt", None, None)], "AddTransaction", "Add Transaction")
    if ctx.macro:
        S.list_validation(tx, "C8", '"Income,Expense"')
    S.header_row(tx, HDR, 2, ["Date", "Type", "Client / category", "Description", "Amount",
                              "Receipt", "Quarter", "Set-aside"], height=28)
    S.input_range(tx, f"B{T0}:B{T1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(tx, f"C{T0}:C{T1}", None, S.CENTER)
    S.input_range(tx, f"D{T0}:E{T1}")
    S.input_range(tx, f"F{T0}:F{T1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(tx, f"G{T0}:G{T1}", None, S.CENTER)
    for r in range(T0, T1 + 1):
        tx.cell(r, 8, f'=IF(B{r}="","","Q"&ROUNDUP(MONTH(B{r})/3,0))')
        tx.cell(r, 9, f'=IF(OR(B{r}="",F{r}=""),"",IF(C{r}="Expense",-1,1)*F{r}*tx_Rate)')
    S.calc_range(tx, f"H{T0}:H{T1}", None, S.CENTER)
    S.calc_range(tx, f"I{T0}:I{T1}", S.FMT_MONEY, S.RIGHT)
    S.list_validation(tx, f"C{T0}:C{T1}", '"Income,Expense"')
    S.list_validation(tx, f"G{T0}:G{T1}", '"Yes,No"')
    S.date_validation(tx, f"B{T0}:B{T1}")
    tx.conditional_formatting.add(f"C{T0}:C{T1}", CellIsRule(operator="equal", formula=['"Income"'],
                                                            font=S.font(10, True, S.GOOD)))
    tx.conditional_formatting.add(f"G{T0}:G{T1}", FormulaRule(
        formula=[f'AND($C{T0}="Expense",$G{T0}<>"Yes")'], font=S.font(10, True, S.WARN)))
    for name, c in (("tr_Date", "B"), ("tr_Type", "C"), ("tr_Amt", "F"), ("tr_Rcpt", "G"),
                    ("tr_Q", "H")):
        ctx.name(tx, name, f"{c}{T0}:{c}{T1}")
    ctx.name(tx, "tr_Data", f"B{T0}:G{T1}")
    ctx.sample(tx, "Tx", f"B{T0}:G{T1}")
    rows = []
    for m in range(1, today.month + 1):
        last = today.day if m == today.month else 28
        for _ in range(rnd.choice([3, 4, 4, 5])):
            d = date(year, m, rnd.randint(1, last))
            rows.append((d, "Income", rnd.choice(CLIENTS), "Invoice payment",
                         round(rnd.choice([850, 1200, 1600, 2400, 3100]) * rnd.uniform(.9, 1.1), 2), None))
        for _ in range(rnd.choice([2, 3, 4])):
            d = date(year, m, rnd.randint(1, last))
            cat = rnd.choice(EXPENSE_CATS)
            rows.append((d, "Expense", cat, cat + " expense", round(rnd.uniform(25, 420), 2),
                         "Yes" if rnd.random() < .8 else "No"))
    rows.sort()
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            if v is not None:
                tx.cell(T0 + i, 2 + j, v)
    tx.freeze_panes = f"B{T0}"
    tx.auto_filter.ref = f"B{HDR}:I{T1}"
    S.print_setup(tx, f"A1:I{T0 + 40}", repeat_rows=f"{HDR}:{HDR}")
    S.protect(tx)

    # ------------------------------------------------------------ Tax Account
    ta = wb.create_sheet("Tax Account")
    S.setup_sheet(ta, "Tax Account", "Money moved to tax savings, and taxes paid", {
        "B": 12, "C": 26, "D": 14, "E": 36, "F": 9}, band_to_col=6)
    S.nav_links(ta, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(ta, 7, 2, ["Date", "Action", "Amount", "Note", "Quarter"])
    a0, a1 = 8, 7 + ACC
    S.input_range(ta, f"B{a0}:B{a1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(ta, f"C{a0}:C{a1}")
    S.input_range(ta, f"D{a0}:D{a1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(ta, f"E{a0}:E{a1}")
    for r in range(a0, a1 + 1):
        ta.cell(r, 6, f'=IF(B{r}="","","Q"&ROUNDUP(MONTH(B{r})/3,0))')
    S.calc_range(ta, f"F{a0}:F{a1}", None, S.CENTER)
    S.list_validation(ta, f"C{a0}:C{a1}", '"Set aside,Tax payment"')
    for name, c in (("ta_Date", "B"), ("ta_Action", "C"), ("ta_Amt", "D"), ("ta_Q", "F")):
        ctx.name(ta, name, f"{c}{a0}:{c}{a1}")
    ctx.name(ta, "ta_Data", f"B{a0}:E{a1}")
    ctx.sample(ta, "TaxAcct", f"B{a0}:E{a1}")
    k = 0
    for q in range(1, (today.month - 1) // 3 + 2):
        for mm in range(3 * q - 2, 3 * q + 1):
            if mm > today.month or (mm == today.month and today.day < 5):
                continue
            ta.cell(a0 + k, 2, date(year, mm, 5))
            ta.cell(a0 + k, 3, "Set aside")
            ta.cell(a0 + k, 4, rnd.choice([1000, 1100, 1200]))
            ta.cell(a0 + k, 5, "Monthly transfer")
            k += 1
        due = dues[q - 1]
        if due <= today:
            ta.cell(a0 + k, 2, due)
            ta.cell(a0 + k, 3, "Tax payment")
            ta.cell(a0 + k, 4, 2800)
            ta.cell(a0 + k, 5, f"Q{q} estimated payment")
            k += 1
    ta.freeze_panes = f"B{a0}"
    S.print_setup(ta, f"A1:F{a0 + 40}", repeat_rows="7:7")
    S.protect(ta)

    # ------------------------------------------------------------ Quarters
    qs = wb.create_sheet("Quarters")
    S.setup_sheet(qs, "Quarterly Summary", "", {c: 13 for c in "BCDEFGHIJ"}, band_to_col=10)
    qs["B3"] = '="Year "&tx_Year&"   |   set aside "&TEXT(tx_Rate,"0%")&" of profit"'
    S.nav_links(qs, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    if ctx.macro:
        ctx.button(qs, "I5:J5", "ExportQuarters", "Export Quarters", secondary=True)
    S.header_row(qs, 7, 2, ["Quarter", "Income", "Expenses", "Profit", "Set-aside target",
                            "Set aside", "Taxes paid in quarter", "Payment due", "Status"], height=30)
    for i in range(4):
        r = 8 + i
        q = f"Q{i + 1}"
        qs.cell(r, 2, q)
        qs.cell(r, 3, f'=SUMIFS(tr_Amt,tr_Q,B{r},tr_Type,"Income")')
        qs.cell(r, 4, f'=SUMIFS(tr_Amt,tr_Q,B{r},tr_Type,"Expense")')
        qs.cell(r, 5, f"=C{r}-D{r}")
        qs.cell(r, 6, f"=MAX(0,E{r}*tx_Rate)")
        qs.cell(r, 7, f'=SUMIFS(ta_Amt,ta_Q,B{r},ta_Action,"Set aside")')
        qs.cell(r, 8, f'=SUMIFS(ta_Amt,ta_Q,B{r},ta_Action,"Tax payment")')
        qs.cell(r, 9, f"=INDEX(tx_Due,{i + 1})")
        qs.cell(r, 10, f'=IF(C{r}=0,"",IF(G{r}>=F{r},"Covered","Short "&TEXT(F{r}-G{r},"$#,##0")))')
        S.style_calc(qs.cell(r, 2), None, S.CENTER, bold=True)
        for c in range(3, 9):
            S.style_calc(qs.cell(r, c), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(qs.cell(r, 9), S.FMT_DATE_SHORT, S.CENTER)
        S.style_calc(qs.cell(r, 10), None, S.CENTER)
        qs.row_dimensions[r].height = 22
    qs.cell(12, 2, "Year")
    S.style_calc(qs.cell(12, 2), None, S.CENTER, bold=True, shade=True)
    for c in range(3, 9):
        L = S.col(c)
        qs.cell(12, c, f"=SUM({L}8:{L}11)")
        S.style_calc(qs.cell(12, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    for c in (9, 10):
        S.style_calc(qs.cell(12, c), shade=True)
    qs.conditional_formatting.add("J8:J11", CellIsRule(operator="equal", formula=['"Covered"'],
                                                       font=S.font(10, True, S.GOOD)))
    qs.conditional_formatting.add("J8:J11", FormulaRule(formula=['LEFT(J8,5)="Short"'],
                                                        font=S.font(10, True, S.BAD)))
    for name, ref in (("q_Income", "C12"), ("q_Exp", "D12"), ("q_Profit", "E12"),
                      ("q_Target", "F12"), ("q_Aside", "G12"), ("q_Paid", "H12")):
        ctx.name(qs, name, ref)
    S.note(qs, 14, 2, "Not tax advice. The set-aside % is your own choice; confirm amounts "
                      "with your tax preparer.")
    bar_chart(qs, "B16", "Set-aside target vs. money set aside",
              Reference(qs, min_col=6, max_col=7, min_row=7, max_row=11),
              Reference(qs, min_col=2, min_row=8, max_row=11), [S.ACCENT_MID, S.ACCENT],
              money=True, width=20, height=6.5)
    S.print_setup(qs, "A1:J30", landscape=True, fit_tall=1)
    S.protect(qs)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Tax Set-Aside", "", [("< Start Here", "Start Here"),
                         ("Transactions", "Transactions"), ("Quarters", "Quarters")], index=1)
    db["B3"] = '="Year "&tx_Year&" to date   |   setting aside "&TEXT(tx_Rate,"0%")&" of profit"'
    if ctx.macro:
        ctx.button(db, "K5:M5", "SetAsideNow", "Set Aside Now")
    kpi_row(db, 7, [("Income", "=q_Income", S.FMT_MONEY0), ("Expenses", "=q_Exp", S.FMT_MONEY0),
                    ("Profit", "=q_Profit", S.FMT_MONEY0),
                    ("Set-aside target", "=q_Target", S.FMT_MONEY0)])
    nxt = ('SUMPRODUCT(MIN((tx_Due>=TODAY())*tx_Due+(tx_Due<TODAY())*1E9))')
    kpi_row(db, 10, [("Set aside so far", "=q_Aside", S.FMT_MONEY0),
                     ("Shortfall to move now", "=MAX(0,q_Target-q_Aside)", S.FMT_MONEY0),
                     ("Tax account balance", "=q_Aside-q_Paid", S.FMT_MONEY0),
                     ("Next payment due", f'=IF({nxt}>=1E9,"",{nxt})', S.FMT_DATE)])
    db.conditional_formatting.add("E11", FormulaRule(formula=["E11>0"], font=S.serif(20, False, S.BAD)))
    db.conditional_formatting.add("E11", FormulaRule(formula=["E11=0"], font=S.serif(20, False, S.GOOD)))
    db["K12"] = f'=IF({nxt}>=1E9,"",{nxt}-TODAY()&" days from today")'
    db["K12"].font = S.font(9, color=S.MUTED)
    S.section(db, 14, 2, "By quarter", span=12)
    q = wb["Quarters"]
    bar_chart(db, "B16", "Income and expenses by quarter",
              Reference(q, min_col=3, max_col=4, min_row=7, max_row=11),
              Reference(q, min_col=2, min_row=8, max_row=11), [S.ACCENT, S.SAND], money=True,
              width=14.5, height=7)
    bar_chart(db, "H16", "Set-aside target vs. set aside",
              Reference(q, min_col=6, max_col=7, min_row=7, max_row=11),
              Reference(q, min_col=2, min_row=8, max_row=11), [S.ACCENT_MID, S.ACCENT],
              money=True, width=14.5, height=7)
    S.note(db, 31, 2, "Not tax advice. Use the percentage your tax preparer recommends.")
    S.print_setup(db, "A1:N32", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Transactions", "Tax Account",
                                  "Quarters", "Settings"]]
