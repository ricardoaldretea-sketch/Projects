"""#18 Bill & Subscription Tracker: recurring bills with due dates, a monthly calendar,
upcoming payments, true monthly/annual cost and a cancel-review list."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Side

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet, kpi_row,
                             rank_helper, top_list)

BILLS = 60
B0, B1 = 8, 7 + BILLS
FREQS = ["Weekly", "Monthly", "Quarterly", "Yearly"]
CATS = ["Housing", "Utilities", "Insurance", "Phone & internet", "Subscriptions", "Loans",
        "Memberships", "Other"]
FULL = ["January", "February", "March", "April", "May", "June", "July", "August",
        "September", "October", "November", "December"]

SPEC = TemplateSpec(
    slug="bill-subscription-tracker",
    name="Bill and Subscription Tracker",
    tagline="Never miss a due date, and see what your subscriptions really cost per year",
    what_it_does=[
        "All recurring bills and subscriptions in one list: weekly, monthly, quarterly, yearly.",
        "Monthly calendar with the amount due each day.",
        "Upcoming payments, overdue flags and autopay tracking.",
        "True monthly and annual cost, and how much you save by cancelling what you mark.",
    ],
    steps=[
        "Bills: add each bill with amount, frequency and its next due date.",
        "Mark Autopay and the account it is paid from.",
        "Use 'Keep / Review / Cancel' to decide which subscriptions you still want.",
        "Calendar: pick a month to see what is due each day.",
        "When you pay a bill, move its next due date forward (the Mark Paid button does it).",
    ],
    macros=[
        ("Mark Paid", "moves the selected bill's next due date forward by its frequency."),
        ("Export Calendar", "saves the month calendar as a PDF to put on the fridge."),
        ("Clear Sample Data", "removes the example bills."),
    ],
    xlsx_notes=["Paid a bill: change its Next due date to the following one.",
                "PDF: select Calendar, then File > Save As > PDF."],
    faq=[
        ("Why does the calendar show a bill on a different day?", "Monthly bills appear on the "
         "day of their next due date every month. Bills due on the 29th-31st do not show in "
         "shorter months."),
        ("How is the monthly cost of a yearly bill calculated?", "Amount / 12 (quarterly / 3, "
         "weekly x 52 / 12). It is what it really costs you each month."),
        ("What does 'Cancel' do?", "Nothing is cancelled for you: it marks the subscription so "
         "the dashboard shows how much you would save. Cancel it with the provider."),
        ("Variable bills like electricity?", "Enter a typical amount and update it when the "
         "bill arrives."),
    ],
    capacity=[f"{BILLS} bills and subscriptions", f"{len(CATS)} categories"],
    vba_modules=["modBills.bas"],
    nav=[("Dashboard", "Dashboard"), ("Bills", "Bills"), ("Calendar", "Calendar")],
)

SAMPLE = [  # name, category, amount, freq, due offset days, autopay, account, decision
    ("Rent", "Housing", 1650, "Monthly", 29, "Yes", "Checking", "Keep"),
    ("Electricity", "Utilities", 96, "Monthly", 12, "Yes", "Checking", "Keep"),
    ("Water & sewer", "Utilities", 142, "Quarterly", 40, "No", "Checking", "Keep"),
    ("Internet", "Phone & internet", 65, "Monthly", 8, "Yes", "Credit card", "Keep"),
    ("Mobile phone", "Phone & internet", 85, "Monthly", 18, "Yes", "Credit card", "Keep"),
    ("Car insurance", "Insurance", 612, "Yearly", 75, "No", "Checking", "Review"),
    ("Renters insurance", "Insurance", 14, "Monthly", 4, "Yes", "Credit card", "Keep"),
    ("Car loan", "Loans", 310, "Monthly", 14, "Yes", "Checking", "Keep"),
    ("Student loan", "Loans", 205, "Monthly", 21, "Yes", "Checking", "Keep"),
    ("Video streaming", "Subscriptions", 15.49, "Monthly", 6, "Yes", "Credit card", "Keep"),
    ("Second streaming service", "Subscriptions", 11.99, "Monthly", 10, "Yes", "Credit card", "Cancel"),
    ("Music streaming", "Subscriptions", 10.99, "Monthly", 16, "Yes", "Credit card", "Keep"),
    ("Cloud storage", "Subscriptions", 99.99, "Yearly", 140, "Yes", "Credit card", "Review"),
    ("Meal kit", "Subscriptions", 59.94, "Weekly", 3, "Yes", "Credit card", "Cancel"),
    ("Gym membership", "Memberships", 39, "Monthly", 1, "Yes", "Credit card", "Review"),
    ("Warehouse club", "Memberships", 65, "Yearly", 210, "No", "Credit card", "Keep"),
    ("Pet insurance", "Insurance", 32, "Monthly", -2, "No", "Checking", "Keep"),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()

    # ------------------------------------------------------------ Bills
    bl = wb.create_sheet("Bills")
    widths = {"B": 24, "C": 16, "D": 11, "E": 11, "F": 12, "G": 9, "H": 13, "I": 10, "J": 12,
              "K": 12, "L": 10, "M": 11, "N": 4}
    S.setup_sheet(bl, "Bills and Subscriptions", "Everything that repeats", widths, band_to_col=13)
    S.nav_links(bl, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard"),
                           ("Calendar", "Calendar")])
    if ctx.macro:
        ctx.button(bl, "K5:L5", "MarkPaid", "Mark Paid")
    S.header_row(bl, B0 - 1, 2, ["Bill", "Category", "Amount", "Frequency", "Next due",
                                 "Autopay", "Paid from", "Keep?", "Per month", "Per year",
                                 "Days to due", "Status"], height=30)
    S.input_range(bl, f"B{B0}:C{B1}")
    S.input_range(bl, f"D{B0}:D{B1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(bl, f"E{B0}:E{B1}", None, S.CENTER)
    S.input_range(bl, f"F{B0}:F{B1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(bl, f"G{B0}:G{B1}", None, S.CENTER)
    S.input_range(bl, f"H{B0}:H{B1}")
    S.input_range(bl, f"I{B0}:I{B1}", None, S.CENTER)
    for r in range(B0, B1 + 1):
        bl.row_dimensions[r].height = 18
        b = f'B{r}=""'
        bl.cell(r, 10, f'=IF({b},"",N(D{r})*IF(E{r}="Weekly",52/12,IF(E{r}="Quarterly",1/3,'
                       f'IF(E{r}="Yearly",1/12,1))))')
        bl.cell(r, 11, f'=IF({b},"",J{r}*12)')
        bl.cell(r, 12, f'=IF(OR({b},F{r}=""),"",F{r}-TODAY())')
        bl.cell(r, 13, f'=IF(OR({b},F{r}=""),"",IF(F{r}<TODAY(),"Overdue",IF(F{r}-TODAY()<=7,'
                       f'"Due soon","")))')
        # calendar helpers (numeric, never text): frequency code, due day, due month, date
        bl.cell(r, 15, f'=IF(OR({b},F{r}=""),0,IFERROR(MATCH(E{r},{{"Weekly","Monthly","Quarterly",'
                       f'"Yearly"}},0),0))')
        bl.cell(r, 16, f'=IF(O{r}=0,0,DAY(F{r}))')
        bl.cell(r, 17, f'=IF(O{r}=0,0,MONTH(F{r}))')
        bl.cell(r, 18, f'=IF(O{r}=0,0,F{r})')
        bl.cell(r, 19, f'=IF(O{r}=0,0,N(D{r}))')
        for c in range(15, 20):
            bl.cell(r, c).font = S.font(7, color=S.WHITE)
    for c in "OPQRS":
        bl.column_dimensions[c].width = 0.6
    S.calc_range(bl, f"J{B0}:K{B1}", S.FMT_MONEY, S.RIGHT)
    S.calc_range(bl, f"L{B0}:L{B1}", '0;"-"0;"today"', S.CENTER)
    S.calc_range(bl, f"M{B0}:M{B1}", None, S.CENTER)
    S.list_validation(bl, f"C{B0}:C{B1}", '"' + ",".join(CATS) + '"')
    S.list_validation(bl, f"E{B0}:E{B1}", '"' + ",".join(FREQS) + '"')
    S.list_validation(bl, f"G{B0}:G{B1}", '"Yes,No"')
    S.list_validation(bl, f"I{B0}:I{B1}", '"Keep,Review,Cancel"')
    S.date_validation(bl, f"F{B0}:F{B1}")
    for stt, fc, bg in (("Overdue", S.BAD, S.BAD_LIGHT), ("Due soon", S.WARN, S.WARN_LIGHT)):
        bl.conditional_formatting.add(f"M{B0}:M{B1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    bl.conditional_formatting.add(f"I{B0}:I{B1}", CellIsRule(
        operator="equal", formula=['"Cancel"'], font=S.font(10, True, S.BAD)))
    bl.conditional_formatting.add(f"I{B0}:I{B1}", CellIsRule(
        operator="equal", formula=['"Review"'], font=S.font(10, True, S.WARN)))
    for name, c in (("bl_Name", "B"), ("bl_Cat", "C"), ("bl_Amt", "D"), ("bl_Freq", "E"),
                    ("bl_Next", "F"), ("bl_Auto", "G"), ("bl_Keep", "I"), ("bl_Month", "J"),
                    ("bl_Year", "K"), ("bl_Days", "L"), ("bl_Status", "M"), ("bl_F", "O"),
                    ("bl_Day", "P"), ("bl_Mon", "Q"), ("bl_NextN", "R"), ("bl_AmtN", "S")):
        ctx.name(bl, name, f"{c}{B0}:{c}{B1}")
    ctx.sample(bl, "Bills", f"B{B0}:I{B1}")
    for i, (n, cat, amt, fq, off, auto, acct, keep) in enumerate(SAMPLE):
        for j, v in enumerate([n, cat, amt, fq, today + timedelta(days=off), auto, acct, keep]):
            bl.cell(B0 + i, 2 + j, v)
    bl.freeze_panes = f"C{B0}"
    bl.auto_filter.ref = f"B{B0 - 1}:M{B1}"
    S.print_setup(bl, f"A1:M{B0 + 25}", landscape=True)
    S.protect(bl)

    # ------------------------------------------------------------ Calendar
    cal = wb.create_sheet("Calendar")
    S.setup_sheet(cal, "Bill Calendar", "", {c: 15 for c in "BCDEFGH"}, band_to_col=8)
    cal["B3"] = '="Amounts due each day   |   total this month: "&TEXT(SUM(B9:H9,B13:H13,B17:H17,B21:H21,B25:H25,B29:H29),"$#,##0")'
    S.nav_links(cal, 5, 2, [("< Start Here", "Start Here"), ("Bills", "Bills")])
    S.style_label(cal.cell(5, 5, "Month"), bold=True, align=S.RIGHT)
    S.style_input(cal.cell(5, 6, FULL[today.month - 1]), align=S.CENTER)
    S.style_input(cal.cell(5, 7, today.year), "0", S.CENTER)
    S.list_validation(cal, "F5", '"' + ",".join(FULL) + '"')
    S.number_validation(cal, "G5", "whole", 2000, 2100, "Enter a year.")
    if ctx.macro:
        ctx.button(cal, "H5:H5", "ExportCalendar", "Export", secondary=True)
    cal["J5"] = ('=DATE(G5,IFERROR(MATCH(F5,{"January","February","March","April","May","June",'
                 '"July","August","September","October","November","December"},0),1),1)')
    cal["J5"].font = S.font(8, color=S.WHITE)
    ctx.name(cal, "cal_Start", "J5")
    S.header_row(cal, 7, 2, ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"], height=22)
    thin = Side(style="thin", color=S.BORDER)
    for w in range(6):
        dr, ar = 8 + w * 4, 9 + w * 4      # day row, amount row (+2 spacer rows for names)
        for d in range(7):
            c = 2 + d
            off = w * 7 + d
            dc = cal.cell(dr, c, f"=cal_Start-WEEKDAY(cal_Start,1)+1+{off}")
            dc.number_format = "d"
            dc.font = S.serif(12, False, S.INK)
            dc.alignment = Alignment(horizontal="left", vertical="top", indent=1)
            dc.border = Border(left=thin, right=thin, top=thin)
            L = S.col(c)
            dd = f"{L}${dr}"
            occurs = (f"((bl_F=1)*(MOD({dd}-bl_NextN,7)=0)+(bl_F=2)*(bl_Day=DAY({dd}))"
                      f"+(bl_F=3)*(bl_Day=DAY({dd}))*(MOD(MONTH({dd})-bl_Mon,3)=0)"
                      f"+(bl_F=4)*(bl_Day=DAY({dd}))*(bl_Mon=MONTH({dd})))")
            ac = cal.cell(ar, c, f"=IF(MONTH({dd})<>MONTH(cal_Start),0,SUMPRODUCT(bl_AmtN,{occurs}))")
            ac.number_format = '"$"#,##0;;""'
            ac.font = S.font(11, True, S.ACCENT_DARK)
            ac.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            ac.border = Border(left=thin, right=thin)
            nc = cal.cell(ar + 1, c, f'=IF({L}{ar}=0,"",SUMPRODUCT({occurs.replace("(bl_F", "(bl_F", 1)}*1)&" bill"'
                                       f'&IF(SUMPRODUCT({occurs}*1)=1,"","s"))')
            nc.font = S.font(8, color=S.MUTED)
            nc.alignment = Alignment(horizontal="right", vertical="top", indent=1)
            nc.border = Border(left=thin, right=thin, bottom=thin)
            cal.cell(ar + 2, c).border = Border()
        cal.row_dimensions[dr].height = 20
        cal.row_dimensions[ar].height = 22
        cal.row_dimensions[ar + 1].height = 14
        cal.row_dimensions[ar + 2].height = 4
    for w in range(6):
        dr, ar = 8 + w * 4, 9 + w * 4
        cal.conditional_formatting.add(f"B{dr}:H{ar + 1}", FormulaRule(
            formula=[f"B${dr}=TODAY()"], fill=S.fill(S.WARN_LIGHT)))
        cal.conditional_formatting.add(f"B{dr}:H{ar + 1}", FormulaRule(
            formula=[f"AND(MONTH(B${dr})=MONTH(cal_Start),N(B${ar})>0)"], fill=S.fill(S.ACCENT_LIGHT)))
        cal.conditional_formatting.add(f"B{dr}:H{dr}", FormulaRule(
            formula=[f"MONTH(B{dr})<>MONTH(cal_Start)"], font=S.serif(12, False, S.RULE)))
    S.print_setup(cal, "A1:H32", landscape=True, fit_tall=1)
    S.protect(cal)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Bills Dashboard", "", [("< Start Here", "Start Here"),
                         ("Bills", "Bills"), ("Calendar", "Calendar")], index=1)
    db["B3"] = '="As of "&TEXT(TODAY(),"mmmm d, yyyy")'
    kpi_row(db, 7, [("Per month (all bills)", "=SUM(bl_Month)", S.FMT_MONEY0),
                    ("Per year", "=SUM(bl_Year)", S.FMT_MONEY0),
                    ("Due in the next 7 days", '=SUMIFS(bl_Amt,bl_Days,">=0",bl_Days,"<=7")', S.FMT_MONEY0),
                    ("Overdue", '=COUNTIF(bl_Status,"Overdue")', S.FMT_INT)])
    db.cell(8, 11).font = S.serif(20, False, S.BAD)
    kpi_row(db, 10, [("Subscriptions", '=COUNTIF(bl_Cat,"Subscriptions")', S.FMT_INT),
                     ("Subscriptions per year", '=SUMIF(bl_Cat,"Subscriptions",bl_Year)', S.FMT_MONEY0),
                     ("Saved per year if you cancel", '=SUMIF(bl_Keep,"Cancel",bl_Year)', S.FMT_MONEY0),
                     ("On autopay", '=COUNTIF(bl_Auto,"Yes")&" of "&COUNTIF(bl_Name,"?*")', "@")])
    db.cell(11, 8).font = S.serif(20, False, S.GOOD)
    keys = [f'=IF(OR(Bills!B{r}="",Bills!F{r}=""),1E9,Bills!F{r}+ROW()/1000000)'
            for r in range(B0, B1 + 1)]
    rank_helper(ctx, bl, 20, B0, keys, "bl_Rank")
    top_list(db, 13, 2, "Coming up", ["Due", "Bill", "Amount", "Autopay", "Status"], 8, "bl_Rank",
             [(0, "bl_Next", "ddd mmm d", S.CENTER, 1), (1, "bl_Name", None, None, 2),
              (3, "bl_Amt", S.FMT_MONEY, S.RIGHT, 1), (4, "bl_Auto", None, S.CENTER, 1),
              (5, "bl_Status", None, S.CENTER, 1)], largest=False)
    for stt, fc, bg in (("Overdue", S.BAD, S.BAD_LIGHT), ("Due soon", S.WARN, S.WARN_LIGHT)):
        db.conditional_formatting.add("G15:G22", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    S.section(db, 13, 9, "Cost per year by category", span=4)
    S.header_row(db, 14, 9, ["Category", "", "Per year", "Bills"])
    db.merge_cells("I14:J14")
    for i, c in enumerate(CATS):
        r = 15 + i
        db.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        S.style_calc(db.cell(r, 9, c))
        S.style_calc(db.cell(r, 10))
        db.cell(r, 11, f"=SUMIF(bl_Cat,I{r},bl_Year)")
        db.cell(r, 12, f"=COUNTIF(bl_Cat,I{r})")
        S.style_calc(db.cell(r, 11), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 12), "0", S.CENTER)
    bar_chart(db, "B26", "Cost per year by category",
              Reference(db, min_col=11, min_row=14, max_row=14 + len(CATS)),
              Reference(db, min_col=9, min_row=15, max_row=14 + len(CATS)), [S.ACCENT],
              money=True, legend=False, width=29.5, height=6.5)
    S.print_setup(db, "A1:N40", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Bills", "Calendar"]]
