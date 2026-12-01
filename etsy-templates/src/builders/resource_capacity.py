"""#5 Resource Capacity Planner: team capacity, weekly assignments, utilization heat
map for 26 weeks and over-allocation alerts."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             kpi_row)

PEOPLE = 30
ASSIGN = 150
WEEKS = 26
W0 = 7          # first week column (G) on Assignments
T0, T1 = 8, 7 + PEOPLE
A0, A1 = 9, 8 + ASSIGN

SPEC = TemplateSpec(
    slug="resource-capacity-planner",
    name="Resource Capacity Planner",
    tagline="See who is over-allocated in the next 26 weeks before it becomes a problem",
    what_it_does=[
        "Team list with weekly capacity and availability (part-time, vacations).",
        "Assign hours per person, project and week.",
        "Utilization heat map: over 100% red, 85-100% amber, comfortable green.",
        "Dashboard: capacity vs. demand by week and the people most at risk of overload.",
    ],
    steps=[
        "Settings: the Monday of the first week and your utilization thresholds.",
        "Team: list each person with their weekly hours and availability %.",
        "Assignments: one row per person and project; type planned hours per week.",
        "Utilization: check the heat map. Red weeks need rebalancing.",
        "Each week, use Roll Forward (or edit Settings) so the plan starts at this week.",
    ],
    macros=[
        ("Roll Forward 1 Week", "moves the 26-week window one week ahead and shifts the "
                                "planned hours so they stay on their dates."),
        ("Export Report", "saves the Dashboard as a PDF."),
        ("Clear Sample Data", "removes the example team and assignments."),
    ],
    xlsx_notes=[
        "Roll forward: change 'First week' in Settings and move the hours one column left "
        "(cut and paste).",
        "PDF: select the Dashboard, then File > Save As > PDF.",
    ],
    faq=[
        ("How is utilization calculated?", "Assigned hours in the week divided by the "
         "person's capacity (weekly hours x availability %)."),
        ("Someone is on vacation for a week.", "Add an assignment row for that person with "
         "project 'Time off' and their hours in that week: they show as fully booked."),
        ("Can I plan in days instead of hours?", "Yes: use days for both capacity (e.g. 5) and "
         "assignments. The percentages work the same."),
        ("Can I see hours by project?", "Filter the Assignments sheet by project; the totals "
         "row shows the hours of the visible rows."),
    ],
    capacity=[f"{PEOPLE} people", f"{ASSIGN} assignment rows", f"{WEEKS} weeks"],
    vba_modules=["modCapacity.bas"],
    nav=[("Dashboard", "Dashboard"), ("Utilization", "Utilization"),
         ("Assignments", "Assignments"), ("Team", "Team"), ("Settings", "Settings")],
)

TEAM = [("Alex Rivera", "Project manager", 40, 1.0), ("Jordan Lee", "Business analyst", 40, 1.0),
        ("Sam Patel", "Developer", 40, 1.0), ("Priya Nair", "Developer", 40, 1.0),
        ("Chris Novak", "QA engineer", 32, 1.0), ("Morgan Diaz", "Designer", 40, 0.8),
        ("Riley Chen", "Developer", 40, 1.0), ("Taylor Brooks", "Data analyst", 20, 1.0)]
# person index, project, role, hours per week (list of (from_week, to_week, hours))
ASSIGNMENTS = [
    (0, "Portal Upgrade", "PM", [(0, 25, 20)]), (0, "CRM Rollout", "PM", [(0, 12, 16)]),
    (1, "Portal Upgrade", "Requirements", [(0, 8, 24)]), (1, "CRM Rollout", "Analysis", [(4, 18, 20)]),
    (2, "Portal Upgrade", "Backend", [(0, 16, 32)]), (2, "Support", "On call", [(0, 25, 8)]),
    (3, "Portal Upgrade", "Frontend", [(2, 18, 30)]), (3, "CRM Rollout", "Integration", [(6, 14, 16)]),
    (4, "Portal Upgrade", "Testing", [(6, 20, 24)]), (4, "CRM Rollout", "Testing", [(10, 22, 12)]),
    (5, "Portal Upgrade", "UX design", [(0, 6, 28)]), (5, "Brand Refresh", "Design", [(4, 15, 12)]),
    (6, "CRM Rollout", "Development", [(2, 20, 34)]), (6, "Support", "On call", [(0, 25, 4)]),
    (7, "CRM Rollout", "Data migration", [(8, 14, 18)]),
    (6, "Portal Upgrade", "Code review", [(0, 8, 6)]),
    (2, "CRM Rollout", "Integration support", [(1, 3, 6)]),
    (2, "Time off", "Vacation", [(9, 9, 40)]), (3, "Time off", "Vacation", [(13, 13, 40)]),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()
    monday = today - timedelta(days=today.weekday())

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Planning window and thresholds",
                  {"B": 30, "C": 16, "D": 4, "E": 50}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Team", "Team")])
    for r, label, v, fmt, name in [(7, "First week (Monday)", monday, S.FMT_DATE, "cap_Start"),
                                   (9, "Over-allocated above", 1.0, "0%", "cap_Over"),
                                   (10, "Busy (amber) from", 0.85, "0%", "cap_Busy"),
                                   (11, "Low use (light) below", 0.5, "0%", "cap_Low")]:
        S.style_label(st.cell(r, 2, label), bold=True)
        S.style_input(st.cell(r, 3, v), fmt, S.CENTER)
        ctx.name(st, name, f"C{r}")
    S.date_validation(st, "C7")
    S.number_validation(st, "C9:C11", "decimal", 0, 5, "Enter a percentage, e.g. 85%.")
    S.note(st, 7, 5, "Week columns are calculated from this date (7 days apart).")
    S.protect(st)

    # ------------------------------------------------------------ Team
    tm = wb.create_sheet("Team")
    S.setup_sheet(tm, "Team", "Who is available and how much", {"B": 24, "C": 22, "D": 13,
                  "E": 13, "F": 13, "G": 36}, band_to_col=7)
    S.nav_links(tm, 5, 2, [("< Start Here", "Start Here"), ("Assignments", "Assignments")])
    S.header_row(tm, 7, 2, ["Name", "Role", "Weekly hours", "Availability", "Capacity / week",
                            "Notes"], height=30)
    S.input_range(tm, f"B{T0}:C{T1}")
    S.input_range(tm, f"D{T0}:D{T1}", "0", S.CENTER)
    S.input_range(tm, f"E{T0}:E{T1}", "0%", S.CENTER)
    S.input_range(tm, f"G{T0}:G{T1}")
    for r in range(T0, T1 + 1):
        tm.row_dimensions[r].height = 18
        tm.cell(r, 6, f'=IF(B{r}="","",N(D{r})*IF(E{r}="",1,E{r}))')
    S.calc_range(tm, f"F{T0}:F{T1}", "0.0", S.CENTER)
    S.number_validation(tm, f"D{T0}:D{T1}", "decimal", 0, 168, "Hours per week (0-168).")
    S.number_validation(tm, f"E{T0}:E{T1}", "decimal", 0, 1, "Enter 0% to 100%.")
    for i, (n, role, h, a) in enumerate(TEAM):
        for j, v in enumerate([n, role, h, a]):
            tm.cell(T0 + i, 2 + j, v)
    ctx.name(tm, "team_Names", f"B{T0}:B{T1}")
    ctx.name(tm, "team_Cap", f"F{T0}:F{T1}")
    ctx.sample(tm, "Team", f"B{T0}:E{T1}")
    S.protect(tm)

    # ------------------------------------------------------------ Assignments
    asg = wb.create_sheet("Assignments")
    widths = {"B": 22, "C": 18, "D": 16, "E": 9, "F": 2}
    widths.update({S.col(W0 + k): 6.2 for k in range(WEEKS)})
    S.setup_sheet(asg, "Assignments", "Planned hours per person, project and week", widths,
                  band_to_col=W0 + WEEKS - 1)
    S.nav_links(asg, 5, 2, [("< Start Here", "Start Here"), ("Utilization", "Utilization")])
    if ctx.macro:
        ctx.button(asg, f"{S.col(W0 + 18)}5:{S.col(W0 + 25)}5", "RollForward", "Roll Forward 1 Week")
    S.header_row(asg, A0 - 1, 2, ["Person", "Project", "Role / task", "Total", ""] +
                 [""] * WEEKS, height=40)
    from openpyxl.styles import Alignment
    for k in range(WEEKS):
        c = asg.cell(A0 - 1, W0 + k, f"=cap_Start+{7 * k}")
        c.number_format = "mmm d"
        c.alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
    last_w = S.col(W0 + WEEKS - 1)
    for r in range(A0, A1 + 1):
        asg.row_dimensions[r].height = 17
        asg.cell(r, 5, f'=IF(COUNT({S.col(W0)}{r}:{last_w}{r})=0,"",SUM({S.col(W0)}{r}:{last_w}{r}))')
    S.input_range(asg, f"B{A0}:D{A1}")
    S.calc_range(asg, f"E{A0}:E{A1}", "0", S.CENTER, shade=True)
    S.input_range(asg, f"{S.col(W0)}{A0}:{last_w}{A1}", '0;-0;""', S.CENTER)
    S.list_validation(asg, f"B{A0}:B{A1}", "=team_Names")
    S.number_validation(asg, f"{S.col(W0)}{A0}:{last_w}{A1}", "decimal", 0, 168, "Hours (0-168).")
    tr = A1 + 1
    asg.cell(tr, 2, "Total visible rows")
    S.style_calc(asg.cell(tr, 2), bold=True, shade=True)
    for k in range(-1, WEEKS):
        L = S.col(W0 + k) if k >= 0 else "E"
        asg[f"{L}{tr}"] = f"=SUBTOTAL(109,{L}{A0}:{L}{A1})"
        S.style_calc(asg[f"{L}{tr}"], "0", S.CENTER, bold=True, shade=True)
    ctx.name(asg, "asg_Person", f"B{A0}:B{A1}")
    ctx.name(asg, "asg_Hours", f"{S.col(W0)}{A0}:{last_w}{A1}")
    ctx.name(asg, "asg_Header", f"{S.col(W0)}{A0 - 1}:{last_w}{A0 - 1}")
    ctx.sample(asg, "Assign", f"B{A0}:{last_w}{A1}")
    for i, (p, proj, role, spans) in enumerate(ASSIGNMENTS):
        r = A0 + i
        asg.cell(r, 2, TEAM[p][0])
        asg.cell(r, 3, proj)
        asg.cell(r, 4, role)
        for a, b, h in spans:
            for k in range(a, b + 1):
                asg.cell(r, W0 + k, h)
    asg.conditional_formatting.add(f"B{A0}:D{A1}", FormulaRule(
        formula=[f'$C{A0}="Time off"'], font=S.font(10, color=S.MUTED, italic=True)))
    asg.freeze_panes = asg.cell(A0, W0)
    asg.auto_filter.ref = f"B{A0 - 1}:{last_w}{A1}"
    S.print_setup(asg, f"A1:{last_w}{A0 + 30}", landscape=True)
    S.protect(asg)

    # ------------------------------------------------------------ Utilization
    ut = wb.create_sheet("Utilization")
    widths = {"B": 22, "C": 10, "D": 2}
    widths.update({S.col(5 + k): 6.2 for k in range(WEEKS)})
    S.setup_sheet(ut, "Utilization", "Assigned hours / capacity, by person and week", widths,
                  band_to_col=4 + WEEKS)
    S.nav_links(ut, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard"),
                           ("Assignments", "Assignments")])
    legend = [("Over 100%", S.BAD_LIGHT, S.BAD), ("Busy", S.WARN_LIGHT, S.WARN),
              ("OK", S.GOOD_LIGHT, S.GOOD), ("Low", S.PAPER, S.MUTED)]
    for i, (t, bg, fc) in enumerate(legend):
        c = ut.cell(5, 10 + i * 3, t)
        ut.merge_cells(start_row=5, start_column=10 + i * 3, end_row=5, end_column=11 + i * 3)
        c.fill, c.font, c.alignment = S.fill(bg), S.font(8, True, fc), S.CENTER
    U0, U1 = 8, 7 + PEOPLE
    S.header_row(ut, U0 - 1, 2, ["Person", "Cap./wk", ""] + [""] * WEEKS, height=40)
    for k in range(WEEKS):
        c = ut.cell(U0 - 1, 5 + k, f"=cap_Start+{7 * k}")
        c.number_format = "mmm d"
        c.alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
    for i in range(PEOPLE):
        r = U0 + i
        ut.row_dimensions[r].height = 18
        ut.cell(r, 2, f'=IF(Team!B{T0 + i}="","",Team!B{T0 + i})')
        ut.cell(r, 3, f'=IF(B{r}="","",Team!F{T0 + i})')
        for k in range(WEEKS):
            L = S.col(W0 + k)
            ut.cell(r, 5 + k, f'=IF(OR($B{r}="",N($C{r})=0),"",SUMIFS(Assignments!{L}${A0}:'
                              f'{L}${A1},Assignments!$B${A0}:$B${A1},$B{r})/$C{r})')
    S.calc_range(ut, f"B{U0}:B{U1}")
    S.calc_range(ut, f"C{U0}:C{U1}", "0", S.CENTER)
    last_u = S.col(4 + WEEKS)
    grid = f"E{U0}:{last_u}{U1}"
    S.calc_range(ut, grid, '0%;-0%;""', S.CENTER)
    for r in range(U0, U1 + 1):
        for k in range(WEEKS):
            ut.cell(r, 5 + k).font = S.font(8)
            ut.cell(r, 5 + k).border = S.Border(*(S.Side(style="thin", color=S.WHITE),) * 4)
    rules = [(f"AND(ISNUMBER(E{U0}),E{U0}>cap_Over)", S.BAD_LIGHT, S.BAD),
             (f"AND(ISNUMBER(E{U0}),E{U0}>=cap_Busy)", S.WARN_LIGHT, S.WARN),
             (f"AND(ISNUMBER(E{U0}),E{U0}>=cap_Low)", S.GOOD_LIGHT, S.GOOD),
             (f"ISNUMBER(E{U0})", S.PAPER, S.MUTED)]
    for f, bg, fc in rules:
        ut.conditional_formatting.add(grid, FormulaRule(formula=[f], fill=S.fill(bg),
                                                        font=S.font(8, True, fc), stopIfTrue=True))
    tr = U1 + 1
    ut.cell(tr, 2, "Team")
    S.style_calc(ut.cell(tr, 2), bold=True, shade=True)
    ut.cell(tr, 3, f"=SUM(C{U0}:C{U1})")
    S.style_calc(ut.cell(tr, 3), "0", S.CENTER, bold=True, shade=True)
    for k in range(WEEKS):
        L = S.col(W0 + k)
        ut.cell(tr, 5 + k, f'=IF($C{tr}=0,"",SUMIFS(Assignments!{L}${A0}:{L}${A1},'
                           f'Assignments!$B${A0}:$B${A1},"<>")/$C{tr})')
        S.style_calc(ut.cell(tr, 5 + k), '0%;-0%;""', S.CENTER, bold=True, shade=True)
        ut.cell(tr, 5 + k).font = S.font(8, True)
    ctx.name(ut, "ut_Grid", grid)
    ctx.name(ut, "ut_Names", f"B{U0}:B{U1}")
    ut.freeze_panes = f"E{U0}"
    S.print_setup(ut, f"A1:{last_u}{tr}", landscape=True)
    S.protect(ut)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Capacity Dashboard", "", [("< Start Here", "Start Here"),
                         ("Utilization", "Utilization"), ("Assignments", "Assignments")], index=1)
    db["B3"] = '="26 weeks from "&TEXT(cap_Start,"mmm d, yyyy")'
    if ctx.macro:
        ctx.button(db, "K5:M5", "ExportCapacityReport", "Export Report", secondary=True)
    four = f"E{U0}:H{U1}"  # next 4 weeks
    kpi_row(db, 7, [
        ("Team members", '=COUNTIF(team_Names,"?*")', S.FMT_INT),
        ("Team utilization, next 4 wks",
         f"=IFERROR(SUM(Assignments!{S.col(W0)}{A0}:{S.col(W0 + 3)}{A1})/(4*SUM(team_Cap)),0)",
         S.FMT_PCT),
        ("Over-allocated this week", f'=COUNTIF(Utilization!E{U0}:E{U1},">"&cap_Over)', S.FMT_INT),
        ("Spare hours, next 4 wks",
         f"=MAX(0,4*SUM(team_Cap)-SUM(Assignments!{S.col(W0)}{A0}:{S.col(W0 + 3)}{A1}))", S.FMT_INT),
    ])
    db.cell(8, 8).font = S.serif(20, False, S.BAD)
    kpi_row(db, 10, [
        ("Busiest week", "=INDEX(B15:B40,MATCH(MAX(E15:E40),E15:E40,0))", "mmm d"),
        ("Peak team utilization", "=MAX(E15:E40)", S.FMT_PCT),
        ("People over 100%, next 4 wks", '=COUNTIF(cap_Rank,">"&cap_Over)', S.FMT_INT),
        ("Team capacity / week (h)", "=SUM(team_Cap)", S.FMT_INT),
    ])
    db.cell(11, 8).font = S.serif(20, False, S.BAD)

    S.section(db, 13, 2, "Capacity vs. demand by week", span=5)
    S.header_row(db, 14, 2, ["Week", "Capacity (h)", "Assigned (h)", "Utilization"])
    for k in range(WEEKS):
        r = 15 + k
        L = S.col(W0 + k)
        db.cell(r, 2, f"=cap_Start+{7 * k}")
        db.cell(r, 3, "=SUM(team_Cap)")
        db.cell(r, 4, f"=SUM(Assignments!{L}{A0}:{L}{A1})")
        db.cell(r, 5, f"=IF(C{r}=0,0,D{r}/C{r})")
        S.style_calc(db.cell(r, 2), "mmm d", S.CENTER)
        S.style_calc(db.cell(r, 3), "0", S.CENTER)
        S.style_calc(db.cell(r, 4), "0", S.CENTER)
        S.style_calc(db.cell(r, 5), S.FMT_PCT, S.CENTER)
        db.row_dimensions[r].height = 16
    db.conditional_formatting.add("E15:E40", FormulaRule(formula=["E15>cap_Over"],
                                                         font=S.font(10, True, S.BAD)))
    db.conditional_formatting.add("E15:E40", FormulaRule(formula=["E15>=cap_Busy"],
                                                         font=S.font(10, True, S.WARN)))

    S.section(db, 13, 7, "Peak utilization, next 4 weeks", span=7)
    S.header_row(db, 14, 7, ["Person", "", "Peak", "Weeks over", "Capacity", ""])
    db.merge_cells("G14:H14")
    # helper: peak per person (hidden column P)
    for i in range(PEOPLE):
        r = 15 + i
        pk = f"MAX(Utilization!E{U0 + i}:H{U0 + i})"
        db.cell(r, 16, f'=IF(OR(Utilization!B{U0 + i}="",{pk}=0),0,{pk}+(1000-ROW())/1000000)')
        db.cell(r, 16).font = S.font(8, color=S.WHITE)
    db.column_dimensions["P"].hidden = True
    ctx.name(db, "cap_Rank", f"P15:P{14 + PEOPLE}")
    for k in range(1, 9):
        r = 14 + k
        g = f"LARGE(cap_Rank,{k})<=0"
        mt = f"MATCH(LARGE(cap_Rank,{k}),cap_Rank,0)"
        db.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        db.cell(r, 7, f'=IF({g},"",INDEX(ut_Names,{mt}))')
        db.cell(r, 9, f'=IF({g},"",MAX(INDEX(Utilization!$E${U0}:$H${U1},{mt},0)))')
        db.cell(r, 10, f'=IF({g},"",COUNTIF(INDEX(Utilization!$E${U0}:$H${U1},{mt},0),">"&cap_Over))')
        db.cell(r, 11, f'=IF({g},"",INDEX(team_Cap,{mt}))')
        S.style_calc(db.cell(r, 7))
        S.style_calc(db.cell(r, 8))
        S.style_calc(db.cell(r, 9), S.FMT_PCT, S.CENTER)
        S.style_calc(db.cell(r, 10), "0", S.CENTER)
        S.style_calc(db.cell(r, 11), "0", S.CENTER)
    for f, color in ((f"AND(ISNUMBER(I15),I15>cap_Over)", S.BAD),
                     (f"AND(ISNUMBER(I15),I15>=cap_Busy)", S.WARN)):
        db.conditional_formatting.add("I15:I22", FormulaRule(formula=[f], font=S.font(10, True, color)))

    bar_chart(db, "G25", "Assigned hours vs. capacity",
              Reference(db, min_col=4, max_col=4, min_row=14, max_row=14 + WEEKS),
              Reference(db, min_col=2, min_row=15, max_row=14 + WEEKS), [S.ACCENT],
              width=17, height=7.5)
    from openpyxl.chart import LineChart, Reference as R_
    ch = db._charts[-1]
    lc = LineChart()
    lc.add_data(R_(db, min_col=3, min_row=14, max_row=14 + WEEKS), titles_from_data=True)
    lc.series[0].graphicalProperties.line.solidFill = S.BAD
    lc.series[0].graphicalProperties.line.dashStyle = "dash"
    lc.series[0].smooth = False
    ch += lc
    S.print_setup(db, "A1:N42", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Utilization", "Assignments",
                                  "Team", "Settings"]]
