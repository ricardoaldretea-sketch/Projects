"""#4 Project Budget vs. Actual: monthly budget and actuals by category, variance to
date, forecast at completion, cumulative chart and month-close history."""
from __future__ import annotations

from datetime import date

from openpyxl.chart import Reference
from openpyxl.formatting.rule import DataBarRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             kpi_row, line_chart)

CATS = 25
MONTHS = 12
HIST = 36
C0 = 8
C1 = C0 + CATS - 1

SPEC = TemplateSpec(
    slug="project-budget-tracker",
    name="Project Budget vs Actual",
    tagline="Monthly budget and actuals by category, variance and forecast at completion",
    what_it_does=[
        "Budget by category and month, actual spending next to it.",
        "Variance to date, % spent and remaining budget per category.",
        "Forecast at completion: actuals so far plus the remaining budget, or your own "
        "estimate to complete.",
        "Dashboard: cumulative budget vs. actual, monthly bars and the biggest overruns.",
    ],
    steps=[
        "Settings: project name and the first month of the budget.",
        "Budget: list your categories (cost lines) and spread the budget across the months.",
        "Actuals: enter what was really spent in each month.",
        "Summary: optionally type an 'Estimate to complete' where the remaining budget is "
        "not realistic.",
        "Dashboard: the status month is the latest month with actuals.",
    ],
    macros=[
        ("Close Month", "saves the totals of the status month to the History sheet."),
        ("Export Report", "saves the Dashboard as a PDF."),
        ("Clear Sample Data", "removes the example budget and actuals (categories stay)."),
    ],
    xlsx_notes=[
        "History: copy the Dashboard figures into the next History row at month end.",
        "PDF: select the Dashboard, then File > Save As > PDF.",
    ],
    faq=[
        ("How is the forecast calculated?", "Forecast at completion = actual to date + "
         "estimate to complete. If you leave 'Estimate to complete' blank, the remaining "
         "budget (months after the status month) is used."),
        ("A negative variance?", "Variance = budget - actual. Negative (red) means you spent "
         "more than planned."),
        ("My project is longer than 12 months.", "Use one file per year, or ask us about the "
         "multi-year version."),
        ("Can I add categories?", f"Yes, up to {CATS}, on the Budget sheet. Actuals and "
         "Summary follow automatically."),
    ],
    capacity=[f"{CATS} cost categories", f"{MONTHS} months", f"{HIST} history snapshots"],
    vba_modules=["modProjectBudget.bas"],
    nav=[("Dashboard", "Dashboard"), ("Budget", "Budget"), ("Actuals", "Actuals"),
         ("Summary", "Summary"), ("History", "History"), ("Settings", "Settings")],
)

SAMPLE = [  # code, category, owner, monthly budget profile (12), actual factor
    ("1.0", "Project management", "Alex", [8] * 12, 1.03),
    ("2.0", "Design", "Jordan", [12, 14, 14, 10, 6, 2, 0, 0, 0, 0, 0, 0], 0.97),
    ("3.0", "Development", "Sam", [0, 6, 18, 24, 26, 26, 24, 18, 10, 4, 0, 0], 1.12),
    ("4.0", "Testing", "Priya", [0, 0, 0, 2, 6, 10, 12, 12, 10, 6, 2, 0], 1.05),
    ("5.0", "Hardware", "Chris", [0, 30, 0, 0, 25, 0, 0, 0, 0, 0, 0, 0], 0.94),
    ("6.0", "Software licenses", "Chris", [15, 0, 0, 0, 0, 0, 15, 0, 0, 0, 0, 0], 1.0),
    ("7.0", "Training", "Morgan", [0, 0, 0, 0, 0, 0, 0, 4, 8, 8, 4, 0], 1.0),
    ("8.0", "Travel", "Alex", [2, 2, 3, 2, 2, 3, 2, 2, 3, 2, 2, 3], 1.3),
    ("9.0", "Contingency", "Alex", [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 10, 10], 0.0),
]
UNIT = 1000


def month_header(ws, row, col0, wb_name="bva_Start"):
    for i in range(MONTHS):
        c = ws.cell(row, col0 + i, f"=DATE(YEAR({wb_name}),MONTH({wb_name})+{i},1)")
        c.number_format = "mmm yy"


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()
    m = today.month - 7
    start = date(today.year + (m - 1) // 12, (m - 1) % 12 + 1, 1)
    n_actual = 7

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Project details", {"B": 28, "C": 26, "D": 4, "E": 50},
                  tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Budget", "Budget")])
    for r, label, v, fmt, name in [(7, "Project name", "Office Expansion Project", None, "bva_Project"),
                                   (8, "Project manager", "Alex Morgan", None, "bva_PM"),
                                   (10, "First budget month", start, "mmmm yyyy", "bva_Start")]:
        S.style_label(st.cell(r, 2, label), bold=True)
        S.style_input(st.cell(r, 3, v), fmt)
        ctx.name(st, name, f"C{r}")
    S.date_validation(st, "C10")
    S.note(st, 10, 5, "Any date in the month works; months are counted from it.")
    S.protect(st)

    # ------------------------------------------------------------ Budget & Actuals grids
    widths = {"B": 7, "C": 26, "D": 11, "Q": 13}
    widths.update({S.col(5 + i): 10.5 for i in range(MONTHS)})
    grids = {}
    for title, sub, key in (("Budget", "Planned spending by category and month", "bud"),
                            ("Actuals", "What was really spent, by month", "act")):
        ws = wb.create_sheet(title)
        S.setup_sheet(ws, title, sub, widths, band_to_col=17)
        S.nav_links(ws, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
        S.header_row(ws, C0 - 1, 2, ["Code", "Category", "Owner"] + [""] * MONTHS + ["Total"],
                     height=26)
        month_header(ws, C0 - 1, 5)
        for r in range(C0, C1 + 1):
            ws.row_dimensions[r].height = 18
            ws.cell(r, 17, f'=IF(AND(C{r}="",COUNT(E{r}:P{r})=0),"",SUM(E{r}:P{r}))')
        if key == "bud":
            S.input_range(ws, f"B{C0}:D{C1}")
        else:
            for r in range(C0, C1 + 1):
                for c, L in ((2, "B"), (3, "C"), (4, "D")):
                    ws.cell(r, c, f'=IF(Budget!{L}{r}="","",Budget!{L}{r})')
            S.calc_range(ws, f"B{C0}:D{C1}", shade=True)
        S.input_range(ws, f"E{C0}:P{C1}", S.FMT_MONEY0, S.RIGHT)
        S.calc_range(ws, f"Q{C0}:Q{C1}", S.FMT_MONEY0, S.RIGHT, shade=True)
        S.number_validation(ws, f"E{C0}:P{C1}", "decimal", 0, None, "Enter 0 or a positive amount.")
        t = C1 + 1
        ws.cell(t, 3, "Total")
        S.style_calc(ws.cell(t, 3), bold=True, shade=True)
        for c in range(5, 18):
            L = S.col(c)
            ws.cell(t, c, f"=SUM({L}{C0}:{L}{C1})")
            S.style_calc(ws.cell(t, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
        ctx.name(ws, f"{key}_Grid", f"E{C0}:P{C1}")
        ctx.name(ws, f"{key}_MonthTotals", f"E{t}:P{t}")
        ws.freeze_panes = f"E{C0}"
        S.print_setup(ws, f"A1:Q{t}", landscape=True)
        grids[key] = ws
    bud, act = grids["bud"], grids["act"]
    ctx.name(bud, "bva_Cat", f"C{C0}:C{C1}")
    for i, (code, cat, owner, prof, fac) in enumerate(SAMPLE):
        r = C0 + i
        bud.cell(r, 2, code)
        bud.cell(r, 3, cat)
        bud.cell(r, 4, owner)
        for k, v in enumerate(prof):
            bud.cell(r, 5 + k, v * UNIT)
            if k < n_actual and v:
                wiggle = 1 + ((i * 7 + k * 3) % 9 - 4) / 100
                act.cell(r, 5 + k, round(v * UNIT * fac * wiggle, -1))
    ctx.sample(bud, "Budget", f"E{C0}:P{C1}")
    ctx.sample(act, "Actuals", f"E{C0}:P{C1}")
    for ws in (bud, act):
        S.protect(ws)

    # ------------------------------------------------------------ status month helper
    # last month (1..12) with any actual, 0 if none
    status = "bva_StatusNo"

    # ------------------------------------------------------------ Summary
    sm = wb.create_sheet("Summary")
    S.setup_sheet(sm, "Summary", "Variance to date and forecast at completion, by category",
                  {"B": 7, "C": 26, "D": 13, "E": 13, "F": 13, "G": 13, "H": 10, "I": 13,
                   "J": 14, "K": 14, "L": 13, "M": 4}, band_to_col=12)
    S.nav_links(sm, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(sm, C0 - 1, 2, ["Code", "Category", "Budget", "Budget to date",
                                 "Actual to date", "Variance to date", "% spent",
                                 "Remaining budget", "Estimate to complete (optional)",
                                 "Forecast at completion", "Variance at completion"], height=40)
    for r in range(C0, C1 + 1):
        sm.row_dimensions[r].height = 18
        sm.cell(r, 2, f"=Actuals!B{r}")
        sm.cell(r, 3, f"=Actuals!C{r}")
        blank = f'C{r}=""'
        sm.cell(r, 4, f'=IF({blank},"",N(Budget!Q{r}))')
        sm.cell(r, 5, f'=IF({blank},"",IF({status}=0,0,SUM(OFFSET(Budget!$E{r},0,0,1,{status}))))')
        sm.cell(r, 6, f'=IF({blank},"",IF({status}=0,0,SUM(OFFSET(Actuals!$E{r},0,0,1,{status}))))')
        sm.cell(r, 7, f'=IF({blank},"",E{r}-F{r})')
        sm.cell(r, 8, f'=IF(OR({blank},N(D{r})=0),"",F{r}/D{r})')
        sm.cell(r, 9, f'=IF({blank},"",D{r}-E{r})')
        sm.cell(r, 11, f'=IF({blank},"",F{r}+IF(J{r}="",I{r},J{r}))')
        sm.cell(r, 12, f'=IF({blank},"",D{r}-K{r})')
    S.calc_range(sm, f"B{C0}:C{C1}")
    S.calc_range(sm, f"D{C0}:G{C1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(sm, f"H{C0}:H{C1}", S.FMT_PCT, S.RIGHT)
    S.calc_range(sm, f"I{C0}:I{C1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(sm, f"J{C0}:J{C1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(sm, f"K{C0}:L{C1}", S.FMT_MONEY0, S.RIGHT)
    for c in (7, 9, 12):
        for r in range(C0, C1 + 1):
            sm.cell(r, c).font = S.font(10, True)
    sm.conditional_formatting.add(f"H{C0}:H{C1}", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1, color=S.ACCENT_MID))
    t = C1 + 1
    sm.cell(t, 3, "Total")
    S.style_calc(sm.cell(t, 3), bold=True, shade=True)
    for c in (4, 5, 6, 7, 9, 10, 11, 12):
        L = S.col(c)
        sm.cell(t, c, f"=SUM({L}{C0}:{L}{C1})")
        S.style_calc(sm.cell(t, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    sm.cell(t, 8, f'=IF(D{t}=0,"",F{t}/D{t})')
    S.style_calc(sm.cell(t, 8), S.FMT_PCT, S.RIGHT, bold=True, shade=True)
    for name, c in (("sum_Budget", "D"), ("sum_BTD", "E"), ("sum_ATD", "F"), ("sum_VTD", "G"),
                    ("sum_FAC", "K"), ("sum_VAC", "L")):
        ctx.name(sm, name, f"{c}{t}")
    ctx.name(sm, "sum_Cat", f"C{C0}:C{C1}")
    ctx.name(sm, "sum_VarCol", f"L{C0}:L{C1}")
    ctx.name(sm, "sum_VTDCol", f"G{C0}:G{C1}")
    ctx.name(sm, "sum_ATDCol", f"F{C0}:F{C1}")
    ctx.name(sm, "sum_FACCol", f"K{C0}:K{C1}")
    ctx.name(sm, "sum_BudCol", f"D{C0}:D{C1}")
    ctx.sample(sm, "ETC", f"J{C0}:J{C1}")
    sm[f"J{C0 + 8}"] = 0  # sample: contingency not expected to be used
    # helper rank for "biggest overruns": most negative variance at completion first
    for r in range(C0, C1 + 1):
        sm.cell(r, 14, f'=IF(AND(ISNUMBER(L{r}),N(L{r})<0),-L{r}+(1000-ROW())/1000000,0)')
        sm.cell(r, 14).font = S.font(8, color=S.WHITE)
    sm.column_dimensions["N"].hidden = True
    ctx.name(sm, "sum_Rank", f"N{C0}:N{C1}")
    for rng in (f"G{C0}:G{t}", f"L{C0}:L{t}"):
        first = rng.split(":")[0]
        sm.conditional_formatting.add(rng, FormulaRule(
            formula=[f"AND(ISNUMBER({first}),{first}<0)"], font=S.font(10, True, S.BAD)))
        sm.conditional_formatting.add(rng, FormulaRule(
            formula=[f"AND(ISNUMBER({first}),{first}>0)"], font=S.font(10, True, S.GOOD)))
    S.note(sm, t + 1, 3, "Estimate to complete: what you still expect to spend. Blank = "
                         "remaining budget.")
    sm.freeze_panes = f"D{C0}"
    S.print_setup(sm, f"A1:L{t + 1}", landscape=True)
    S.protect(sm)

    # ------------------------------------------------------------ History
    hs = wb.create_sheet("History")
    S.setup_sheet(hs, "History", "Month-end snapshots", {"B": 12, "C": 12, "D": 14, "E": 14,
                  "F": 14, "G": 14, "H": 14, "I": 14, "J": 40}, tab_color=S.MUTED, band_to_col=10)
    S.nav_links(hs, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(hs, 7, 2, ["Closed on", "Month", "Budget", "Budget to date", "Actual to date",
                            "Variance to date", "Forecast at completion",
                            "Variance at completion", "Note"], height=34)
    S.input_range(hs, f"B8:C{7 + HIST}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(8, 8 + HIST):
        hs.cell(r, 3).number_format = "mmm yy"
    S.input_range(hs, f"D8:I{7 + HIST}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(hs, f"J8:J{7 + HIST}")
    ctx.name(hs, "hist_Data", f"B8:J{7 + HIST}")
    ctx.sample(hs, "History", f"B8:J{7 + HIST}")
    S.protect(hs)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Budget Dashboard", "", [("< Start Here", "Start Here"),
                         ("Summary", "Summary"), ("Actuals", "Actuals")], index=1)
    db["B2"] = '=bva_Project&" - Budget vs Actual"'
    db["B3"] = ('=IF(bva_StatusNo=0,"No actuals yet","Status month: "&TEXT(DATE(YEAR(bva_Start),'
                'MONTH(bva_Start)+bva_StatusNo-1,1),"mmmm yyyy")&"   |   "&bva_PM)')
    if ctx.macro:
        ctx.button(db, "I5:J5", "CloseMonth", "Close Month")
        ctx.button(db, "K5:M5", "ExportBudgetReport", "Export Report", secondary=True)
    db["O6"] = ("=IF(SUM(act_MonthTotals)=0,0,SUMPRODUCT(MAX((act_MonthTotals>0)*"
                "(COLUMN(act_MonthTotals)-MIN(COLUMN(act_MonthTotals))+1))))")
    db["O6"].font = S.font(8, color=S.WHITE)
    ctx.name(db, "bva_StatusNo", "O6")
    kpi_row(db, 7, [("Total budget", "=sum_Budget", S.FMT_MONEY0),
                    ("Budget to date", "=sum_BTD", S.FMT_MONEY0),
                    ("Actual to date", "=sum_ATD", S.FMT_MONEY0),
                    ("Variance to date", "=sum_VTD", S.FMT_MONEY0)])
    kpi_row(db, 10, [("Forecast at completion", "=sum_FAC", S.FMT_MONEY0),
                     ("Variance at completion", "=sum_VAC", S.FMT_MONEY0),
                     ("% of budget spent", "=IF(sum_Budget=0,0,sum_ATD/sum_Budget)", S.FMT_PCT),
                     ("Months elapsed", '=bva_StatusNo&" of 12"', "@")])
    for ref in ("K8", "E11"):
        db.conditional_formatting.add(ref, FormulaRule(
            formula=[f"AND(ISNUMBER({ref}),{ref}<0)"], font=S.serif(20, False, S.BAD)))
        db.conditional_formatting.add(ref, FormulaRule(
            formula=[f"AND(ISNUMBER({ref}),{ref}>0)"], font=S.serif(20, False, S.GOOD)))

    # monthly + cumulative data (helper table, visible: it is useful)
    S.section(db, 13, 2, "By month", span=5)
    S.header_row(db, 14, 2, ["Month", "Budget", "Actual", "Cum. budget", "Cum. actual"])
    for i in range(MONTHS):
        r = 15 + i
        db.cell(r, 2, f"=DATE(YEAR(bva_Start),MONTH(bva_Start)+{i},1)")
        db.cell(r, 3, f"=INDEX(bud_MonthTotals,{i + 1})")
        db.cell(r, 4, f'=IF({i + 1}>bva_StatusNo,"",INDEX(act_MonthTotals,{i + 1}))')
        db.cell(r, 5, f"=SUM($C$15:C{r})")
        db.cell(r, 6, f'=IF(D{r}="","",SUM($D$15:D{r}))')
        db.cell(r, 15, f'=IF(F{r}="",NA(),F{r})')
        db.cell(r, 15).font = S.font(8, color=S.WHITE)
        S.style_calc(db.cell(r, 2), "mmm yy", S.CENTER)
        for c in range(3, 7):
            S.style_calc(db.cell(r, c), S.FMT_MONEY0, S.RIGHT)
        db.row_dimensions[r].height = 17
    db["O14"] = "Cumulative actual"
    db["O14"].font = S.font(8, color=S.WHITE)
    ctx.name(db, "chartna_Cum", "O15:O26")
    db.column_dimensions["O"].hidden = True
    S.zebra(db, "B15:F26", "B", 15)

    S.section(db, 13, 8, "Biggest forecast overruns", span=6)
    S.header_row(db, 14, 8, ["Category", "", "Budget", "Forecast", "Overrun", ""])
    db.merge_cells("H14:I14")
    for k in range(1, 6):
        r = 14 + k
        g = f"LARGE(sum_Rank,{k})=0"
        mt = f"MATCH(LARGE(sum_Rank,{k}),sum_Rank,0)"
        db.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        db.cell(r, 8, f'=IF({g},IF({k}=1,"No category is forecast over budget",""),INDEX(sum_Cat,{mt}))')
        db.cell(r, 10, f'=IF({g},"",INDEX(sum_BudCol,{mt}))')
        db.cell(r, 11, f'=IF({g},"",INDEX(sum_FACCol,{mt}))')
        db.cell(r, 12, f'=IF({g},"",-INDEX(sum_VarCol,{mt}))')
        S.style_calc(db.cell(r, 8))
        S.style_calc(db.cell(r, 9))
        for c in (10, 11, 12):
            S.style_calc(db.cell(r, c), S.FMT_MONEY0, S.RIGHT)
        db.cell(r, 12).font = S.font(10, True, S.BAD)
        db.row_dimensions[r].height = 17

    line_chart(db, "B29", "Cumulative budget vs. actual",
               Reference(db, min_col=5, max_col=5, min_row=14, max_row=26),
               Reference(db, min_col=2, min_row=15, max_row=26), [S.MUTED], money=True,
               dashed=(0,))
    ch = db._charts[-1]
    from openpyxl.chart import Series
    s2 = Series(Reference(db, min_col=15, min_row=15, max_row=26), title="Cumulative actual")
    s2.graphicalProperties.line.solidFill = S.ACCENT
    s2.graphicalProperties.line.width = 28575
    s2.smooth = False
    ch.series.append(s2)
    bar_chart(db, "H29", "Budget vs. actual by month",
              Reference(db, min_col=3, max_col=4, min_row=14, max_row=26),
              Reference(db, min_col=2, min_row=15, max_row=26), [S.ACCENT_MID, S.ACCENT],
              money=True)
    S.print_setup(db, "A1:N44", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Budget", "Actuals", "Summary",
                                  "History", "Settings"]]
