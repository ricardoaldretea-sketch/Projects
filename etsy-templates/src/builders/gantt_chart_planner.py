"""#1 Gantt Chart Project Planner: tasks with dependencies, workdays & holidays,
auto-drawn bars with % complete, milestones, today line, phase dashboard."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Side

import style as S
from builders.common import BuildContext, TemplateSpec

TASKS = 100
PERIODS = 60
T0 = 10                    # first task row
T1 = T0 + TASKS - 1
TL0 = 14                   # first timeline column (N)
TL1 = TL0 + PERIODS - 1
MID = S.ACCENT_MID         # planned bar (lighter accent)

SPEC = TemplateSpec(
    slug="gantt-chart-planner",
    name="Gantt Chart Project Planner",
    tagline="Schedule tasks with dependencies and watch the Gantt chart draw itself",
    what_it_does=[
        "Bars draw automatically from start dates and durations: no shapes to drag.",
        "Dependencies: a task can start after another one finishes (finish-to-start).",
        "Counts workdays only and skips the holidays you list.",
        "% complete shading, milestones, a today marker and late-task highlighting.",
        "Dashboard: progress by phase, task status counts, project start and finish.",
    ],
    steps=[
        "Settings: project name, phases, holidays and the timeline scale (Days or Weeks).",
        "Gantt: for each task enter phase, name, owner and duration in workdays "
        "(0 = milestone).",
        "Give the first task an Earliest Start date. For the others, type the ID of the task "
        "they follow in 'After ID'; their dates are calculated.",
        "Update % Done as work progresses. Late tasks turn red.",
        "Dashboard: share progress by phase and status.",
    ],
    macros=[
        ("Add Task Below", "inserts a new task row under the selected one, with a new ID and "
                           "all formulas."),
        ("Indent / Outdent", "indents the selected task names to show sub-tasks."),
        ("Days / Weeks", "switches the timeline between daily and weekly columns."),
        ("Go to Today", "scrolls the timeline so it starts just before today."),
        ("Export PDF", "saves the Gantt chart as a landscape PDF."),
        ("Clear Sample Data", "removes the example project (Settings are kept)."),
    ],
    xlsx_notes=[
        "New task: type it in the next empty row (IDs are pre-numbered).",
        "Days/Weeks and the timeline start: change them in Settings.",
        "PDF: File > Save As > PDF with the Gantt sheet selected (it fits one page wide).",
    ],
    faq=[
        ("What does 'After ID' mean?", "It is the predecessor: the task starts the next workday "
         "after that task finishes. If you also enter an Earliest Start, the later date wins."),
        ("How do I make a milestone?", "Enter 0 in Work Days. It shows as a diamond."),
        ("The chart does not show my whole project.", "The timeline shows 60 columns. Switch "
         "to Weeks in Settings (60 weeks) or set 'Timeline start' to scroll."),
        ("Weekends are counted?", "No. Durations are workdays (Mon-Fri) and the holidays you "
         "list in Settings are skipped."),
        ("Excel warns about a circular reference.", "Two tasks point to each other in "
         "'After ID' (A after B and B after A). Fix one of them."),
    ],
    capacity=[f"{TASKS} tasks (insert more rows with Add Task Below)",
              f"{PERIODS} timeline columns (days or weeks)", "10 phases, 25 holidays"],
    vba_modules=["modGantt.bas"],
    nav=[("Gantt", "Gantt"), ("Dashboard", "Dashboard"), ("Settings", "Settings")],
)

PHASES = ["Initiation", "Planning", "Design", "Build", "Test", "Launch"]
# id, phase, task, owner, days, predecessor
SAMPLE = [
    (1, "Initiation", "Project kickoff meeting", "Alex", 1, None),
    (2, "Initiation", "Define goals and success metrics", "Alex", 3, 1),
    (3, "Initiation", "Stakeholder sign-off", "Alex", 0, 2),
    (4, "Planning", "Market and competitor research", "Jordan", 5, 3),
    (5, "Planning", "Budget and resource plan", "Sam", 4, 3),
    (6, "Planning", "Detailed schedule", "Alex", 3, 5),
    (7, "Planning", "Plan approved", "Alex", 0, 6),
    (8, "Design", "Product requirements", "Jordan", 5, 7),
    (9, "Design", "Packaging and branding concepts", "Riley", 8, 7),
    (10, "Design", "Design review", "Alex", 0, 8),
    (11, "Build", "Prototype development", "Sam", 10, 10),
    (12, "Build", "Website and product page", "Riley", 8, 9),
    (13, "Build", "Supplier contracts", "Morgan", 6, 10),
    (14, "Test", "User testing", "Jordan", 5, 11),
    (15, "Test", "Fix issues from testing", "Sam", 4, 14),
    (16, "Test", "Quality check", "Morgan", 3, 15),
    (17, "Launch", "Marketing campaign prep", "Riley", 6, 12),
    (18, "Launch", "Train support team", "Morgan", 3, 16),
    (19, "Launch", "Launch day", "Alex", 0, 18),
    (20, "Launch", "Post-launch review", "Alex", 2, 19),
]


def us_holidays(y: int) -> list[date]:
    """US federal holidays (observed). Example data the buyer can edit."""
    def nth(month, weekday, n):
        d = date(y, month, 1)
        d += timedelta(days=(weekday - d.weekday()) % 7)
        return d + timedelta(weeks=n - 1)

    def last(month, weekday):
        d = date(y, month + 1, 1) - timedelta(days=1) if month < 12 else date(y, 12, 31)
        return d - timedelta(days=(d.weekday() - weekday) % 7)

    def observed(d):
        return d - timedelta(days=1) if d.weekday() == 5 else d + timedelta(days=1) if d.weekday() == 6 else d

    return sorted([observed(date(y, 1, 1)), nth(1, 0, 3), nth(2, 0, 3), last(5, 0),
                   observed(date(y, 6, 19)), observed(date(y, 7, 4)), nth(9, 0, 1),
                   observed(date(y, 11, 11)), nth(11, 3, 4), observed(date(y, 12, 25))])


def workday(d: date, n: int, hol: set) -> date:
    step = 1 if n >= 0 else -1
    while n:
        d += timedelta(days=step)
        if d.weekday() < 5 and d not in hol:
            n -= step
    return d


def schedule(start: date, hol: set):
    """Mirror of the sheet formulas, used to give the sample realistic % complete."""
    fin = {}
    out = {}
    for tid, ph, name, owner, days, pred in SAMPLE:
        if pred is None:
            s = workday(start - timedelta(days=1), 1, hol)
        else:
            s = workday(fin[pred], 0 if days == 0 else 1, hol)
        f = s if days == 0 else workday(s, days - 1, hol)
        fin[tid] = f
        out[tid] = (s, f)
    return out


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()
    hol = us_holidays(today.year) + us_holidays(today.year + 1)
    proj_start = today - timedelta(days=30)
    proj_start -= timedelta(days=proj_start.weekday())

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Project details, timeline, phases and holidays",
                  {"B": 30, "C": 18, "D": 4, "E": 16, "F": 46}, tab_color=S.MUTED, band_to_col=6)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Gantt", "Gantt")])
    items = [
        (6, "Project name", "New Product Launch", None, "gantt_Project", True),
        (7, "Project manager", "Alex Morgan", None, "gantt_PM", True),
        (9, "Timeline scale", "Days", None, "gantt_Scale", True),
        (10, "Timeline start (optional)", None, S.FMT_DATE, "gantt_TLStart", True),
        (11, "Earliest task start (auto)",
         "=IF(COUNT(gantt_Start)=0,TODAY(),MIN(gantt_Start))", S.FMT_DATE, None, False),
        (12, "First date shown",
         '=IF(C10<>"",C10,C11)-IF(C9="Weeks",WEEKDAY(IF(C10<>"",C10,C11),3),0)', S.FMT_DATE,
         "gantt_TLFirst", False),
        (13, "Days per column", '=IF(C9="Weeks",7,1)', "0", "gantt_Step", False),
    ]
    for r, label, val, fmt, name, is_input in items:
        S.style_label(st.cell(r, 2, label), bold=True)
        c = st.cell(r, 3, val)
        (S.style_input if is_input else S.style_calc)(c, fmt)
        if name:
            ctx.name(st, name, f"C{r}")
    S.list_validation(st, "C9", '"Days,Weeks"')
    S.date_validation(st, "C10")
    S.note(st, 9, 6, "Days: one column per day (about 12 weeks). Weeks: one per week.")
    S.note(st, 10, 6, "Leave blank to start at the first task. Set a date to scroll.")
    S.header_row(st, 15, 2, ["Phases"])
    S.header_row(st, 15, 5, ["Holidays"])
    S.input_range(st, "B16:B25")
    S.input_range(st, "E16:E40", S.FMT_DATE, S.CENTER)
    for i, p in enumerate(PHASES):
        st.cell(16 + i, 2, p)
    for i, h in enumerate([h for h in hol if h >= proj_start][:25]):
        st.cell(16 + i, 5, h)
    S.date_validation(st, "E16:E40")
    S.note(st, 16, 6, "Example: US federal holidays. Replace with your own days off.")
    ctx.name(st, "gantt_Phases", "B16:B25")
    ctx.name(st, "gantt_Holidays", "E16:E40")
    S.protect(st)

    # ------------------------------------------------------------ Gantt
    g = wb.create_sheet("Gantt")
    widths = {"B": 5, "C": 13, "D": 32, "E": 11, "F": 11, "G": 7, "H": 7, "I": 11, "J": 11,
              "K": 7, "L": 12, "M": 1.5}
    widths.update({S.col(c): 3.4 for c in range(TL0, TL1 + 1)})
    S.setup_sheet(g, "", "", widths, band_to_col=TL1)
    g["B2"] = "=gantt_Project"
    g["B2"].font = S.TITLE_FONT
    g["B3"] = '="Project manager: "&gantt_PM'
    g["B3"].font = S.SUBTITLE_FONT
    S.nav_links(g, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard"),
                          ("Settings", "Settings")])
    # legend
    legend = [(6, "Planned", MID, S.INK), (7, "Done", S.ACCENT, S.WHITE),
              (8, "Late", S.BAD, S.WHITE), (9, "Today", S.WARN_LIGHT, S.INK)]
    for c, text, color, fc in legend:
        cell = g.cell(5, c + 2, text)
        cell.fill, cell.font, cell.alignment = S.fill(color), S.font(8, True, fc), S.CENTER
    g.cell(5, 12, "◆ Milestone").font = S.font(8, True)
    # buttons over the timeline area (5 columns each)
    btns = [("AddTaskBelow", "Add Task Below", False), ("IndentTask", "Indent", True),
            ("OutdentTask", "Outdent", True), ("ToggleScale", "Days / Weeks", True),
            ("GoToToday", "Go to Today", True), ("ExportGanttPdf", "Export PDF", False)]
    for i, (macro, cap, sec) in enumerate(btns):
        a, b = S.col(TL0 + i * 6), S.col(TL0 + i * 6 + 4)
        if ctx.macro:
            ctx.button(g, f"{a}5:{b}6", macro, cap, secondary=sec)
    if not ctx.macro:
        S.note(g, 6, TL0, "Buttons (Add Task, Export PDF...) are in the .xlsm version. "
                          "Change the scale and timeline start in Settings.")

    hdr = T0 - 1
    S.header_row(g, hdr, 2, ["ID", "Phase", "Task", "Owner", "Earliest Start", "Work Days",
                             "After ID", "Start", "Finish", "% Done", "Status"], height=58)
    # timeline header: rotated dates
    for c in range(TL0, TL1 + 1):
        L = S.col(c)
        cell = g.cell(hdr, c, "=gantt_TLFirst" if c == TL0 else f"={S.col(c - 1)}{hdr}+gantt_Step")
        cell.number_format = "mmm d"
        cell.font = S.font(7.5, False, S.MUTED)
        cell.fill = S.fill(S.STONE)
        cell.border = Border(bottom=Side(style="thin", color=S.INK))
        cell.alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
    ctx.name(g, "gantt_Header", f"{S.col(TL0)}{hdr}:{S.col(TL1)}{hdr}")

    hair = Side(style="hair", color=S.BORDER)
    tl_border = Border(left=hair, right=hair, top=hair, bottom=hair)
    TLa = S.col(TL0)
    for r in range(T0, T1 + 1):
        g.row_dimensions[r].height = 17
        g.cell(r, 2, r - T0 + 1)
        g.cell(r, 9, f'=IF(OR(D{r}="",AND(F{r}="",H{r}="")),"",IFERROR(MAX('
                     f'IF(F{r}="",0,WORKDAY(F{r}-1,1,gantt_Holidays)),'
                     f'IF(H{r}="",0,WORKDAY(INDEX(gantt_Finish,MATCH(H{r},gantt_ID,0)),'
                     f'IF(G{r}=0,0,1),gantt_Holidays))),""))')
        g.cell(r, 10, f'=IF(OR(I{r}="",G{r}=""),"",IF(G{r}=0,I{r},'
                      f'WORKDAY(I{r},G{r}-1,gantt_Holidays)))')
        g.cell(r, 12, f'=IF(D{r}="","",IF(J{r}="","Needs dates",IF(N(K{r})>=1,"Done",'
                      f'IF(J{r}<TODAY(),"Late",IF(N(K{r})>0,"In progress",'
                      f'IF(I{r}<=TODAY(),"Due to start","Not started"))))))')
        for c in range(TL0, TL1 + 1):
            L = S.col(c)
            cell = g.cell(r, c, f'=IF(AND($G{r}<>"",$I{r}<>""),IF(AND($G{r}=0,{L}${hdr}<=$I{r},'
                                f'{L}${hdr}+gantt_Step>$I{r}),"◆",""),"")')
            cell.border = tl_border
            cell.alignment = S.CENTER
            cell.font = S.font(9, True, S.INK)
    S.input_range(g, f"B{T0}:B{T1}", "0", S.CENTER)
    S.input_range(g, f"C{T0}:E{T1}")
    S.input_range(g, f"F{T0}:F{T1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(g, f"G{T0}:H{T1}", "0", S.CENTER)
    S.calc_range(g, f"I{T0}:J{T1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(g, f"K{T0}:K{T1}", "0%", S.CENTER)
    S.calc_range(g, f"L{T0}:L{T1}", None, S.CENTER)
    S.list_validation(g, f"C{T0}:C{T1}", "=gantt_Phases")
    S.date_validation(g, f"F{T0}:F{T1}")
    S.number_validation(g, f"G{T0}:G{T1}", "whole", 0, 2000, "Workdays: a whole number, 0 = milestone.")
    S.number_validation(g, f"H{T0}:H{T1}", "whole", 1, 100000, "Enter the ID of the task this one follows.")
    S.number_validation(g, f"K{T0}:K{T1}", "decimal", 0, 1, "Enter a percentage from 0% to 100%.")
    S.number_validation(g, f"B{T0}:B{T1}", "whole", 1, 100000, "IDs are whole numbers.")

    for name, c in (("gantt_ID", "B"), ("gantt_Phase", "C"), ("gantt_Task", "D"),
                    ("gantt_Owner", "E"), ("gantt_ES", "F"), ("gantt_Days", "G"),
                    ("gantt_Pred", "H"), ("gantt_Start", "I"), ("gantt_Finish", "J"),
                    ("gantt_Pct", "K"), ("gantt_Status", "L")):
        ctx.name(g, name, f"{c}{T0}:{c}{T1}")
    ctx.name(g, "gantt_Timeline", f"{TLa}{T0}:{S.col(TL1)}{T1}")
    ctx.sample(g, "Tasks", f"C{T0}:H{T1}")
    ctx.sample(g, "Pct", f"K{T0}:K{T1}")

    # conditional formatting: bars, weekends, today
    tl = f"{TLa}{T0}:{S.col(TL1)}{T1}"
    per_end = f"{TLa}${hdr}+gantt_Step-1"
    bar = (f"ISNUMBER($I{T0}),ISNUMBER($J{T0}),N($G{T0})>0,{TLa}${hdr}<=$J{T0},"
           f"{per_end}>=$I{T0}")
    rules = [
        (f"AND({bar},{TLa}${hdr}<=$I{T0}+($J{T0}-$I{T0}+1)*N($K{T0})-1)", S.ACCENT),
        (f'AND({bar},$L{T0}="Late")', S.BAD),
        (f"AND({bar})", MID),
        (f"AND(TODAY()>={TLa}${hdr},TODAY()<={per_end})", S.WARN_LIGHT),
        (f"AND(gantt_Step=1,WEEKDAY({TLa}${hdr},2)>5)", S.BAND),
    ]
    for formula, color in rules:
        g.conditional_formatting.add(tl, FormulaRule(formula=[formula], fill=S.fill(color),
                                                     stopIfTrue=True))
    g.conditional_formatting.add(
        f"{TLa}{hdr}:{S.col(TL1)}{hdr}",
        FormulaRule(formula=[f"AND(TODAY()>={TLa}{hdr},TODAY()<={TLa}{hdr}+gantt_Step-1)"],
                    fill=S.fill(S.SAND), font=S.font(7.5, True, S.WHITE), stopIfTrue=True))
    for status, color in (("Late", S.BAD), ("Done", S.GOOD), ("In progress", S.ACCENT_DARK),
                          ("Needs dates", S.WARN)):
        g.conditional_formatting.add(f"L{T0}:L{T1}", CellIsRule(
            operator="equal", formula=[f'"{status}"'], font=S.font(10, True, color)))

    # sample project
    sched = schedule(proj_start, set(hol))
    late_id = max((tid for tid, (s, f) in sched.items()
                   if today - timedelta(days=12) <= f < today - timedelta(days=1)
                   and dict((t[0], t[4]) for t in SAMPLE)[tid] > 0), default=None)
    for tid, ph, name, owner, days, pred in SAMPLE:
        r = T0 + tid - 1
        s, f = sched[tid]
        g.cell(r, 3, ph)
        g.cell(r, 4, name)
        g.cell(r, 5, owner)
        g.cell(r, 7, days)
        if pred is None:
            g.cell(r, 6, proj_start)
        else:
            g.cell(r, 8, pred)
        if tid == late_id:
            pct = 0.6
        elif f < today:
            pct = 1
        elif s <= today and days > 0:
            pct = round(min(0.9, (today - s).days / max(1, (f - s).days + 1)), 1)
        else:
            pct = 0
        g.cell(r, 11, pct)
    for tid in (2, 5, 6, 9, 12, 13, 15, 16, 17, 18):
        g.cell(T0 + tid - 1, 4).alignment = Alignment(horizontal="left", vertical="center",
                                                      indent=2)
    g.freeze_panes = g.cell(T0, TL0)
    S.print_setup(g, f"A1:{S.col(TL1)}{T0 + len(SAMPLE) + 1}", landscape=True,
                  repeat_rows=f"{hdr}:{hdr}")
    S.protect(g)

    # ------------------------------------------------------------ Dashboard
    db = wb.create_sheet("Dashboard")
    S.setup_sheet(db, "Project Dashboard", "Progress by phase and status",
                  {S.col(c): 12.5 for c in range(2, 14)}, band_to_col=14)
    db.column_dimensions["N"].width = 2.5
    db["B2"] = '=gantt_Project&" - Dashboard"'
    db["B3"] = '="Project manager: "&gantt_PM&"   |   Updated "&TEXT(TODAY(),"mmm d, yyyy")'
    S.nav_links(db, 5, 2, [("< Start Here", "Start Here"), ("Gantt", "Gantt")])
    tiles = [
        (7, 2, "TASKS", '=COUNTIF(gantt_Task,"?*")', S.FMT_INT),
        (7, 5, "DONE", '=COUNTIF(gantt_Status,"Done")', S.FMT_INT),
        (7, 8, "LATE", '=COUNTIF(gantt_Status,"Late")', S.FMT_INT),
        (7, 11, "% COMPLETE", "=IFERROR(SUMPRODUCT(gantt_Days,gantt_Pct)/SUM(gantt_Days),0)",
         S.FMT_PCT),
        (10, 2, "START", '=IF(COUNT(gantt_Start)=0,"",MIN(gantt_Start))', S.FMT_DATE),
        (10, 5, "FINISH", '=IF(COUNT(gantt_Finish)=0,"",MAX(gantt_Finish))', S.FMT_DATE),
        (10, 8, "WORKDAYS LEFT",
         '=IF(E11="","",MAX(0,NETWORKDAYS(TODAY(),E11,gantt_Holidays)))', S.FMT_INT),
        (10, 11, "MILESTONES DONE",
         '=COUNTIFS(gantt_Days,0,gantt_Status,"Done")&" of "&COUNTIFS(gantt_Days,0,gantt_Task,"?*")',
         "@"),
    ]
    for r, c, label, f, fmt in tiles:
        S.kpi(db, r, c, label, f, fmt, span=3)
    db.cell(8, 8).font = S.serif(20, False, S.BAD)
    db.row_dimensions[9].height = 8

    S.section(db, 13, 2, "By phase", span=5)
    S.header_row(db, 14, 2, ["Phase", "Tasks", "Start", "Finish", "% Done"])
    for i in range(10):
        r = 15 + i
        sr = 16 + i
        db.cell(r, 2, f'=IF(Settings!B{sr}="","",Settings!B{sr})')
        db.cell(r, 3, f'=IF(B{r}="","",COUNTIFS(gantt_Phase,B{r},gantt_Task,"?*"))')
        # SUMPRODUCT forces array evaluation in every Excel version (no Ctrl+Shift+Enter);
        # "0"&date turns blank text into 0 so the arithmetic never errors.
        mn = (f'SUMPRODUCT(MIN((gantt_Phase=B{r})*("0"&gantt_Start)'
              f'+((gantt_Phase<>B{r})+(gantt_Start="")>0)*1E9))')
        mx = f'SUMPRODUCT(MAX((gantt_Phase=B{r})*("0"&gantt_Finish)))'
        db.cell(r, 4, f'=IF(N(C{r})=0,"",IF({mn}>=1E9,"",{mn}))')
        db.cell(r, 5, f'=IF(N(C{r})=0,"",IF({mx}=0,"",{mx}))')
        db.cell(r, 6, f'=IF(N(C{r})=0,"",IFERROR(SUMPRODUCT(--(gantt_Phase=B{r}),gantt_Days,'
                      f'gantt_Pct)/SUMIFS(gantt_Days,gantt_Phase,B{r}),'
                      f'IF(COUNTIFS(gantt_Phase,B{r},gantt_Status,"Done")=C{r},1,0)))')
        S.style_calc(db.cell(r, 2))
        S.style_calc(db.cell(r, 3), S.FMT_INT, S.CENTER)
        S.style_calc(db.cell(r, 4), S.FMT_DATE_SHORT, S.CENTER)
        S.style_calc(db.cell(r, 5), S.FMT_DATE_SHORT, S.CENTER)
        S.style_calc(db.cell(r, 6), S.FMT_PCT, S.CENTER)
    S.zebra(db, "B15:F24", "B", 15)
    from openpyxl.formatting.rule import DataBarRule
    db.conditional_formatting.add("F15:F24", DataBarRule(start_type="num", start_value=0,
                                                         end_type="num", end_value=1,
                                                         color=S.ACCENT))

    S.section(db, 13, 8, "By status", span=3)
    S.header_row(db, 14, 8, ["Status", "Tasks", "Share"])
    statuses = ["Not started", "Due to start", "In progress", "Late", "Done", "Needs dates"]
    for i, stt in enumerate(statuses):
        r = 15 + i
        S.style_calc(db.cell(r, 8, stt), None, S.LEFT)
        db.cell(r, 9, f'=COUNTIF(gantt_Status,H{r})')
        db.cell(r, 10, f'=IF(SUM($I$15:$I$20)=0,0,I{r}/SUM($I$15:$I$20))')
        S.style_calc(db.cell(r, 9), S.FMT_INT, S.CENTER)
        S.style_calc(db.cell(r, 10), S.FMT_PCT, S.CENTER)
    for stt, color in (("Late", S.BAD), ("Done", S.GOOD), ("In progress", S.ACCENT_DARK)):
        db.conditional_formatting.add("H15:H20", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(10, True, color)))

    n_ph = len(PHASES)
    ch = BarChart()
    ch.type = "bar"
    ch.add_data(Reference(db, min_col=6, min_row=14, max_row=14 + n_ph), titles_from_data=True)
    ch.set_categories(Reference(db, min_col=2, min_row=15, max_row=14 + n_ph))
    S.chart_defaults(ch, "% done by phase")
    ch.legend = None
    S.axis_format(ch.y_axis, "0%")
    ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, 1
    ch.x_axis.scaling.orientation = "maxMin"
    ch.gapWidth = 60
    ch.series[0].graphicalProperties.solidFill = S.ACCENT
    ch.height, ch.width = 7.2, 14.5
    db.add_chart(ch, "B27")

    ch2 = BarChart()
    ch2.type = "col"
    ch2.add_data(Reference(db, min_col=9, min_row=14, max_row=20), titles_from_data=True)
    ch2.set_categories(Reference(db, min_col=8, min_row=15, max_row=20))
    S.chart_defaults(ch2, "Tasks by status")
    ch2.legend = None
    ch2.gapWidth = 60
    ch2.series[0].graphicalProperties.solidFill = S.SAND
    ch2.height, ch2.width = 7.2, 14.5
    db.add_chart(ch2, "H27")
    S.note(db, 25, 2, "The phase chart plots the first 6 phases; extend its data range if "
                      "you add more.")
    S.print_setup(db, "A1:N46", landscape=True, fit_tall=1)
    S.protect(db)

    order = ["Start Here", "Gantt", "Dashboard", "Settings"]
    wb._sheets = [wb[n] for n in order]
