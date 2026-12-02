"""#15 Savings Goals Tracker: goals with target dates, deposits log, progress,
required monthly saving, projected completion and status."""
from __future__ import annotations

import random
from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row)

GOALS = 12
DEP = 1500
G0, G1 = 8, 7 + GOALS
HDR = 11
P0, P1 = HDR + 1, HDR + DEP

SPEC = TemplateSpec(
    slug="savings-goals-tracker",
    name="Savings Goals Tracker",
    tagline="Every goal, how far along it is and exactly how much to save each month",
    what_it_does=[
        "Up to 12 goals with a target amount and date (emergency fund, vacation, car...).",
        "Deposits log: progress updates as you save (withdrawals too).",
        "Tells you how much to save per month to hit each date, and when you will finish "
        "at your planned pace.",
        "Dashboard with progress bars, status and monthly savings history.",
    ],
    steps=[
        "Goals: name each goal, its target amount and date, and any money already saved.",
        "Optional: type how much you plan to save per month for each goal.",
        "Deposits: log every transfer to a goal (negative amount for a withdrawal).",
        "Dashboard: check which goals are on track and which need more each month.",
    ],
    macros=[
        ("Add Deposit", "adds the deposit from the quick-entry panel."),
        ("Clear Sample Data", "removes the example goals and deposits."),
    ],
    xlsx_notes=["Deposits: type them in the next empty row of the Deposits table."],
    faq=[
        ("How is 'Needed per month' calculated?", "Remaining amount divided by the whole months "
         "left until the target date."),
        ("What does 'Behind' mean?", "At your planned monthly amount you would finish after "
         "the target date (or you have no plan and the date is close)."),
        ("Can I save for a goal with no date?", "Yes: leave the date blank. You will see "
         "progress and the projected finish at your planned pace."),
        ("Where is the money kept?", "Anywhere you like. This tracker only records it; many "
         "people use one savings account per goal or one account for all."),
    ],
    capacity=[f"{GOALS} goals", f"{DEP:,} deposits"],
    vba_modules=["modSavings.bas"],
    nav=[("Dashboard", "Dashboard"), ("Goals", "Goals"), ("Deposits", "Deposits")],
)

SAMPLE = [("Emergency fund", 10000, 14, 2500, 400), ("Summer vacation", 3200, 7, 400, 350),
          ("New laptop", 1800, 4, 600, 150), ("Car down payment", 6000, 20, 1200, 110),
          ("Holiday gifts", 900, 12, 0, 75), ("Home projects", 2500, None, 300, 100)]


def months_between(a: date, b: date) -> int:
    return (b.year - a.year) * 12 + b.month - a.month


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(15)
    today = date.today()

    # ------------------------------------------------------------ Goals
    gs = wb.create_sheet("Goals")
    S.setup_sheet(gs, "Goals", "What you are saving for", {
        "B": 22, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 11, "J": 9,
        "K": 12, "L": 12, "M": 11}, band_to_col=13)
    S.nav_links(gs, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard"),
                           ("Deposits", "Deposits")])
    S.section(gs, 6, 2, "Enter", span=5)
    S.section(gs, 6, 7, "Calculated", span=7)
    S.header_row(gs, G0 - 1, 2, ["Goal", "Target", "Target date", "Already saved",
                                 "Planned / month", "Deposits", "Saved", "Remaining", "Progress",
                                 "Needed / month", "Projected finish", "Status"], height=32)
    S.input_range(gs, f"B{G0}:B{G1}")
    S.input_range(gs, f"C{G0}:C{G1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(gs, f"D{G0}:D{G1}", "mmm yyyy", S.CENTER)
    S.input_range(gs, f"E{G0}:F{G1}", S.FMT_MONEY0, S.RIGHT)
    for r in range(G0, G1 + 1):
        gs.row_dimensions[r].height = 22
        b = f'B{r}=""'
        gs.cell(r, 7, f'=IF({b},"",SUMIF(dep_Goal,B{r},dep_Amt))')
        gs.cell(r, 8, f'=IF({b},"",N(E{r})+G{r})')
        gs.cell(r, 9, f'=IF({b},"",MAX(0,N(C{r})-H{r}))')
        gs.cell(r, 10, f'=IF(OR({b},N(C{r})=0),"",MIN(1,H{r}/C{r}))')
        ml = f"MAX(1,(YEAR(D{r})-YEAR(TODAY()))*12+MONTH(D{r})-MONTH(TODAY()))"
        gs.cell(r, 11, f'=IF(OR({b},I{r}=0),"",IF(D{r}="","",I{r}/{ml}))')
        gs.cell(r, 12, f'=IF(OR({b},I{r}=0),"",IF(N(F{r})<=0,"",EDATE(TODAY(),ROUNDUP(I{r}/F{r},0))))')
        gs.cell(r, 13, f'=IF({b},"",IF(I{r}=0,"Reached",IF(D{r}="",IF(N(F{r})>0,"In progress","No plan"),'
                       f'IF(D{r}<TODAY(),"Past date",IF(N(F{r})>=N(K{r}),"On track","Behind")))))')
    S.calc_range(gs, f"G{G0}:I{G1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(gs, f"J{G0}:J{G1}", S.FMT_PCT, S.CENTER)
    S.calc_range(gs, f"K{G0}:K{G1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(gs, f"L{G0}:L{G1}", "mmm yyyy", S.CENTER)
    S.calc_range(gs, f"M{G0}:M{G1}", None, S.CENTER)
    for r in range(G0, G1 + 1):
        gs.cell(r, 8).font = S.font(10, True)
    gs.conditional_formatting.add(f"J{G0}:J{G1}", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1, color=S.ACCENT_MID))
    status_colors = {"Reached": (S.GOOD, S.GOOD_LIGHT), "On track": (S.ACCENT_DARK, S.ACCENT_LIGHT),
                     "Behind": (S.WARN, S.WARN_LIGHT), "Past date": (S.BAD, S.BAD_LIGHT),
                     "No plan": (S.MUTED, S.STONE), "In progress": (S.ACCENT_DARK, S.PAPER)}
    for stt, (fc, bg) in status_colors.items():
        gs.conditional_formatting.add(f"M{G0}:M{G1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    S.date_validation(gs, f"D{G0}:D{G1}")
    for name, c in (("goal_Name", "B"), ("goal_Target", "C"), ("goal_Date", "D"),
                    ("goal_Plan", "F"), ("goal_Saved", "H"), ("goal_Left", "I"),
                    ("goal_Pct", "J"), ("goal_Need", "K"), ("goal_Status", "M")):
        ctx.name(gs, name, f"{c}{G0}:{c}{G1}")
    ctx.sample(gs, "Goals", f"B{G0}:F{G1}")
    for i, (n, tgt, mo, start, plan) in enumerate(SAMPLE):
        r = G0 + i
        gs.cell(r, 2, n)
        gs.cell(r, 3, tgt)
        if mo is not None:
            m = today.month + mo
            gs.cell(r, 4, date(today.year + (m - 1) // 12, (m - 1) % 12 + 1, 1))
        gs.cell(r, 5, start)
        gs.cell(r, 6, plan)
    S.print_setup(gs, f"A1:M{G1}", landscape=True, fit_tall=1)
    S.protect(gs)

    # ------------------------------------------------------------ Deposits
    dp = wb.create_sheet("Deposits")
    S.setup_sheet(dp, "Deposits", "Every transfer to (or from) a goal", {
        "B": 12, "C": 24, "D": 13, "E": 34, "F": 4, "G": 14, "H": 14}, band_to_col=8)
    S.nav_links(dp, 5, 2, [("< Start Here", "Start Here"), ("Goals", "Goals")])
    entry_panel(ctx, dp, 6, 2, [("Date", "dep_inDate", S.FMT_DATE_SHORT, today),
                                ("Goal", "dep_inGoal", None, None),
                                ("Amount", "dep_inAmt", S.FMT_MONEY, None),
                                ("Note", "dep_inNote", None, None)], "AddDeposit", "Add Deposit")
    if ctx.macro:
        S.list_validation(dp, "C8", "=goal_Name")
    S.header_row(dp, HDR, 2, ["Date", "Goal", "Amount", "Note"], height=26)
    S.input_range(dp, f"B{P0}:B{P1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(dp, f"C{P0}:C{P1}")
    S.input_range(dp, f"D{P0}:D{P1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(dp, f"E{P0}:E{P1}")
    S.list_validation(dp, f"C{P0}:C{P1}", "=goal_Name")
    S.date_validation(dp, f"B{P0}:B{P1}")
    dp.conditional_formatting.add(f"D{P0}:D{P1}", CellIsRule(
        operator="lessThan", formula=["0"], font=S.font(10, True, S.BAD)))
    for name, c in (("dep_Date", "B"), ("dep_Goal", "C"), ("dep_Amt", "D")):
        ctx.name(dp, name, f"{c}{P0}:{c}{P1}")
    ctx.name(dp, "dep_Data", f"B{P0}:E{P1}")
    ctx.sample(dp, "Deposits", f"B{P0}:E{P1}")
    rows = []
    for (n, tgt, mo, start, plan) in SAMPLE:
        for k in range(8, 0, -1):
            d = date(today.year, today.month, 1) - timedelta(days=30 * k - rnd.randint(0, 9))
            amt = round(plan * rnd.choice([1, 1, 1, 0.5, 1.5]), 0)
            rows.append((d, n, amt, "Monthly transfer"))
    rows.append((today - timedelta(days=40), "Emergency fund", -350, "Car repair"))
    rows.sort()
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            dp.cell(P0 + i, 2 + j, v)
    dp.freeze_panes = f"B{P0}"
    S.protect(dp)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Savings Dashboard", "", [("< Start Here", "Start Here"),
                         ("Goals", "Goals"), ("Deposits", "Deposits")], index=1)
    db["B3"] = '="As of "&TEXT(TODAY(),"mmmm d, yyyy")'
    kpi_row(db, 7, [("Total saved", "=SUM(goal_Saved)", S.FMT_MONEY0),
                    ("Total of targets", "=SUM(goal_Target)", S.FMT_MONEY0),
                    ("Overall progress", "=IF(SUM(goal_Target)=0,0,MIN(1,SUM(goal_Saved)/SUM(goal_Target)))",
                     S.FMT_PCT),
                    ("Goals reached", '=COUNTIF(goal_Status,"Reached")&" of "&COUNTIF(goal_Name,"?*")', "@")])
    mstart = "DATE(YEAR(TODAY()),MONTH(TODAY()),1)"
    kpi_row(db, 10, [("Needed per month (all goals)", "=SUM(goal_Need)", S.FMT_MONEY0),
                     ("Planned per month", "=SUM(goal_Plan)", S.FMT_MONEY0),
                     ("Saved this month", f'=SUMIFS(dep_Amt,dep_Date,">="&{mstart})', S.FMT_MONEY0),
                     ("Goals behind", '=COUNTIF(goal_Status,"Behind")+COUNTIF(goal_Status,"Past date")',
                      S.FMT_INT)])
    db.cell(11, 11).font = S.serif(20, False, S.WARN)

    S.section(db, 13, 2, "Your goals", span=12)
    S.header_row(db, 14, 2, ["Goal", "", "Saved", "Target", "Progress", "", "",
                             "Needed / mo", "Target date", "Status", "", ""])
    for a, b in (("B", "C"), ("F", "H"), ("K", "M")):
        db.merge_cells(f"{a}14:{b}14")
    for k in range(GOALS):
        r = 15 + k
        gr = G0 + k
        db.row_dimensions[r].height = 22
        for c0, c1, f, fmt, al in ((2, 3, f'=IF(Goals!B{gr}="","",Goals!B{gr})', None, None),
                                   (4, 4, f'=IF(B{r}="","",Goals!H{gr})', S.FMT_MONEY0, S.RIGHT),
                                   (5, 5, f'=IF(B{r}="","",Goals!C{gr})', S.FMT_MONEY0, S.RIGHT),
                                   (6, 8, f'=IF(B{r}="","",Goals!J{gr})', S.FMT_PCT, S.CENTER),
                                   (9, 9, f'=IF(B{r}="","",Goals!K{gr})', S.FMT_MONEY0, S.RIGHT),
                                   (10, 10, f'=IF(OR(B{r}="",Goals!D{gr}=""),"",Goals!D{gr})',
                                    "mmm yyyy", S.CENTER),
                                   (11, 13, f'=IF(B{r}="","",Goals!M{gr})', None, S.CENTER)):
            if c1 > c0:
                db.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
            db.cell(r, c0, f)
            for c in range(c0, c1 + 1):
                S.style_calc(db.cell(r, c), fmt, al)
        db.cell(r, 2).font = S.font(10, True)
    db.conditional_formatting.add("F15:F26", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1, color=S.ACCENT))
    for stt, (fc, bg) in status_colors.items():
        db.conditional_formatting.add("K15:K26", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))

    S.section(db, 28, 2, "Saved per month", span=3)
    S.header_row(db, 29, 2, ["Month", "Saved", ""])
    for k in range(12):
        r = 30 + k
        db.cell(r, 2, f"=DATE(YEAR(TODAY()),MONTH(TODAY())-{11 - k},1)")
        db.cell(r, 3, f'=SUMIFS(dep_Amt,dep_Date,">="&B{r},dep_Date,"<"&EDATE(B{r},1))')
        S.style_calc(db.cell(r, 2), "mmm yy", S.CENTER)
        S.style_calc(db.cell(r, 3), S.FMT_MONEY0, S.RIGHT)
        db.row_dimensions[r].height = 16
    bar_chart(db, "E28", "Saved per month", Reference(db, min_col=3, min_row=29, max_row=41),
              Reference(db, min_col=2, min_row=30, max_row=41), [S.ACCENT], money=True,
              legend=False, width=23, height=6.6)
    S.print_setup(db, "A1:N42", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Goals", "Deposits"]]
