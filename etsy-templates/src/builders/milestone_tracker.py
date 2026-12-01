"""#6 Milestone & Deliverables Tracker: baseline vs forecast vs actual, slip, status,
next milestones and a milestone trend analysis (MTA) chart."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment

import style as S
from builders.common import BuildContext, TemplateSpec, dashboard_sheet, kpi_row

ROWS = 60
SNAPS = 20
M0, M1 = 8, 7 + ROWS
STATUSES = ["Complete", "On track", "Slipping", "At risk", "Late", "No date"]

SPEC = TemplateSpec(
    slug="milestone-tracker",
    name="Milestone and Deliverables Tracker",
    tagline="Baseline vs. forecast dates, slippage and a milestone trend chart for status "
            "reports",
    what_it_does=[
        "Track milestones and deliverables with baseline, forecast and actual dates.",
        "Automatic status: Complete, On track, Slipping, At risk, Late.",
        "Dashboard: counts by status, average slip and the next five milestones.",
        "Milestone trend analysis: how each forecast date moved over time.",
    ],
    steps=[
        "Settings: project name and the number of slip days that counts as 'At risk'.",
        "Milestones: list each milestone with owner and baseline date (the approved plan).",
        "Keep the Forecast date current; enter the Actual date when it is done.",
        "Take a snapshot at every status meeting to build the trend chart.",
        "Dashboard: export it as a one-page status report.",
    ],
    macros=[
        ("Take Snapshot", "records today's forecast dates on the Trend sheet."),
        ("Set Baseline", "copies forecast dates into empty baseline cells."),
        ("Export Report", "saves the Dashboard as a PDF."),
        ("Clear Sample Data", "removes the example milestones and snapshots."),
    ],
    xlsx_notes=[
        "Snapshot: type today's date in the next Trend column and copy the forecast dates "
        "below it (Paste Special > Values).",
        "Baseline: type the approved dates in the Baseline column.",
    ],
    faq=[
        ("What is the difference between baseline and forecast?", "Baseline is the approved "
         "plan and normally does not change. Forecast is today's best estimate."),
        ("How is status decided?", "Complete if there is an actual date. Late if the forecast "
         "date has passed. At risk if it slipped more than the threshold in Settings, "
         "Slipping if it slipped less. Otherwise On track."),
        ("How do I read the trend chart?", "Each line is a milestone. Flat lines are stable; "
         "rising lines are slipping."),
        ("Can I track deliverables too?", "Yes: use the Type column to mark Milestone or "
         "Deliverable and filter by it."),
    ],
    capacity=[f"{ROWS} milestones or deliverables", f"{SNAPS} trend snapshots"],
    vba_modules=["modMilestones.bas"],
    nav=[("Dashboard", "Dashboard"), ("Milestones", "Milestones"), ("Trend", "Trend"),
         ("Settings", "Settings")],
)

SAMPLE = [  # name, type, workstream, owner, baseline offset, forecast slip, done
    ("Project charter approved", "Milestone", "Management", "Alex", -110, 0, True),
    ("Requirements signed off", "Deliverable", "Business", "Jordan", -80, 4, True),
    ("Solution design complete", "Deliverable", "Technology", "Sam", -50, 9, True),
    ("Vendor contract signed", "Milestone", "Procurement", "Chris", -35, 0, True),
    ("Prototype demo", "Milestone", "Technology", "Sam", -10, 12, False),
    ("Data migration plan", "Deliverable", "Technology", "Taylor", 5, 2, False),
    ("Build complete", "Milestone", "Technology", "Sam", 25, 14, False),
    ("Training materials", "Deliverable", "Business", "Morgan", 35, 0, False),
    ("User acceptance testing", "Milestone", "Business", "Jordan", 50, 10, False),
    ("Go-live", "Milestone", "Management", "Alex", 70, 7, False),
    ("Post-launch review", "Deliverable", "Management", "Alex", 95, 0, False),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Project details and status rules",
                  {"B": 32, "C": 22, "D": 4, "E": 50}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Milestones", "Milestones")])
    for r, label, v, fmt, name in [(7, "Project name", "Customer Portal Upgrade", None, "ms_Project"),
                                   (8, "Project manager", "Alex Morgan", None, "ms_PM"),
                                   (10, "'At risk' when slip exceeds (days)", 7, "0", "ms_Risk")]:
        S.style_label(st.cell(r, 2, label), bold=True)
        S.style_input(st.cell(r, 3, v), fmt)
        ctx.name(st, name, f"C{r}")
    S.number_validation(st, "C10", "whole", 0, 365, "Days, e.g. 7.")
    S.note(st, 10, 5, "Slip = forecast (or actual) date - baseline date, in calendar days.")
    S.protect(st)

    # ------------------------------------------------------------ Milestones
    ms = wb.create_sheet("Milestones")
    S.setup_sheet(ms, "Milestones", "Baseline, forecast and actual dates", {
        "B": 5, "C": 32, "D": 12, "E": 14, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12,
        "K": 9, "L": 40}, band_to_col=12)
    S.nav_links(ms, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard"),
                           ("Trend", "Trend")])
    if ctx.macro:
        ctx.button(ms, "J5:K5", "SetBaseline", "Set Baseline", secondary=True)
    S.header_row(ms, M0 - 1, 2, ["#", "Milestone / deliverable", "Type", "Workstream",
                                 "Owner", "Baseline", "Forecast", "Actual", "Status",
                                 "Slip (days)", "Notes"], height=30)
    for r in range(M0, M1 + 1):
        ms.row_dimensions[r].height = 18
        ms.cell(r, 2, f'=IF(C{r}="","",ROW()-{M0 - 1})')
        slip_date = f'IF(I{r}<>"",I{r},H{r})'
        ms.cell(r, 11, f'=IF(OR(C{r}="",G{r}="",AND(H{r}="",I{r}="")),"",{slip_date}-G{r})')
        ms.cell(r, 10, f'=IF(C{r}="","",IF(I{r}<>"","Complete",IF(AND(H{r}="",G{r}=""),'
                       f'"No date",IF({slip_date}<TODAY(),"Late",IF(N(K{r})>ms_Risk,"At risk",'
                       f'IF(N(K{r})>0,"Slipping","On track"))))))')
    S.calc_range(ms, f"B{M0}:B{M1}", "0", S.CENTER, shade=True)
    S.input_range(ms, f"C{M0}:F{M1}")
    S.input_range(ms, f"G{M0}:I{M1}", S.FMT_DATE_SHORT, S.CENTER)
    S.calc_range(ms, f"J{M0}:J{M1}", None, S.CENTER)
    S.calc_range(ms, f"K{M0}:K{M1}", '+0;-0;0', S.CENTER)
    S.input_range(ms, f"L{M0}:L{M1}")
    S.list_validation(ms, f"D{M0}:D{M1}", '"Milestone,Deliverable"')
    S.date_validation(ms, f"G{M0}:I{M1}")
    colors = {"Complete": (S.GOOD, S.GOOD_LIGHT), "On track": (S.ACCENT_DARK, S.ACCENT_LIGHT),
              "Slipping": (S.WARN, S.PAPER), "At risk": (S.WARN, S.WARN_LIGHT),
              "Late": (S.BAD, S.BAD_LIGHT), "No date": (S.MUTED, S.STONE)}
    for stt, (fc, bg) in colors.items():
        ms.conditional_formatting.add(f"J{M0}:J{M1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    ms.conditional_formatting.add(f"K{M0}:K{M1}", FormulaRule(
        formula=[f"AND(ISNUMBER(K{M0}),K{M0}>ms_Risk)"], font=S.font(10, True, S.BAD)))
    for name, c in (("ms_Name", "C"), ("ms_Owner", "F"), ("ms_Base", "G"), ("ms_Fcst", "H"),
                    ("ms_Act", "I"), ("ms_Status", "J"), ("ms_Slip", "K")):
        ctx.name(ms, name, f"{c}{M0}:{c}{M1}")
    ctx.sample(ms, "Milestones", f"C{M0}:L{M1}")
    for i, (name, typ, ws_, owner, off, slip, done) in enumerate(SAMPLE):
        r = M0 + i
        base = today + timedelta(days=off)
        fc = base + timedelta(days=slip)
        vals = [name, typ, ws_, owner, base, fc, fc if done else None]
        for j, v in enumerate(vals):
            ms.cell(r, 3 + j, v)
    ms.cell(M0 + 4, 12, "Waiting for vendor API access.")
    ms.cell(M0 + 6, 12, "Recovery plan: extra developer for 4 weeks.")
    ms.freeze_panes = f"D{M0}"
    ms.auto_filter.ref = f"B{M0 - 1}:L{M1}"
    S.print_setup(ms, f"A1:L{M0 + 25}", landscape=True)
    S.protect(ms)

    # ------------------------------------------------------------ Trend
    tr = wb.create_sheet("Trend")
    widths = {"B": 30}
    widths.update({S.col(3 + k): 9.5 for k in range(SNAPS)})
    S.setup_sheet(tr, "Milestone Trend", "Forecast date of each milestone at every snapshot",
                  widths, band_to_col=2 + SNAPS)
    S.nav_links(tr, 5, 2, [("< Start Here", "Start Here"), ("Milestones", "Milestones")])
    if ctx.macro:
        ctx.button(tr, "J5:L5", "TakeSnapshot", "Take Snapshot")
    S.header_row(tr, M0 - 1, 2, ["Snapshot date"] + [""] * SNAPS, height=24)
    last_s = S.col(2 + SNAPS)
    S.input_range(tr, f"C{M0 - 1}:{last_s}{M0 - 1}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(M0, M1 + 1):
        tr.cell(r, 2, f'=IF(Milestones!C{r}="","",Milestones!C{r})')
        tr.row_dimensions[r].height = 17
    S.calc_range(tr, f"B{M0}:B{M1}")
    S.input_range(tr, f"C{M0}:{last_s}{M1}", S.FMT_DATE_SHORT, S.CENTER)
    ctx.name(tr, "tr_Dates", f"C{M0 - 1}:{last_s}{M0 - 1}")
    ctx.name(tr, "tr_Grid", f"C{M0}:{last_s}{M1}")
    ctx.sample(tr, "Trend", f"C{M0 - 1}:{last_s}{M1}")
    # sample: 6 biweekly snapshots, forecasts drifting toward today's values
    n_snap = 6
    for k in range(n_snap):
        snap = today - timedelta(days=14 * (n_snap - 1 - k))
        tr.cell(M0 - 1, 3 + k, snap)
        frac = k / (n_snap - 1)
        for i, (name, typ, ws_, owner, off, slip, done) in enumerate(SAMPLE):
            base = today + timedelta(days=off)
            if base < snap - timedelta(days=30) and done:
                fc = base + timedelta(days=slip)
            else:
                fc = base + timedelta(days=round(slip * frac))
            tr.cell(M0 + i, 3 + k, fc)
    tr.freeze_panes = f"C{M0}"
    S.print_setup(tr, f"A1:{last_s}{M0 + 34}", landscape=True)
    S.protect(tr)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Milestone Dashboard", "", [("< Start Here", "Start Here"),
                         ("Milestones", "Milestones"), ("Trend", "Trend")], index=1)
    db["B2"] = '=ms_Project&" - Milestones"'
    db["B3"] = '="Status as of "&TEXT(TODAY(),"mmmm d, yyyy")&"   |   "&ms_PM'
    if ctx.macro:
        ctx.button(db, "K5:M5", "ExportMilestoneReport", "Export Report", secondary=True)
    kpi_row(db, 7, [("Milestones", '=COUNTIF(ms_Name,"?*")', S.FMT_INT),
                    ("Complete", '=COUNTIF(ms_Status,"Complete")', S.FMT_INT),
                    ("At risk", '=COUNTIF(ms_Status,"At risk")', S.FMT_INT),
                    ("Late", '=COUNTIF(ms_Status,"Late")', S.FMT_INT)])
    db.cell(8, 8).font = S.serif(20, False, S.WARN)
    db.cell(8, 11).font = S.serif(20, False, S.BAD)
    nxt = "SMALL(ms_Rank,1)"     # earliest open forecast (+ tiny row tie-break)
    kpi_row(db, 10, [("On track", '=COUNTIF(ms_Status,"On track")', S.FMT_INT),
                     ("Avg. slip (days)", '=IFERROR(AVERAGE(ms_Slip),0)', '+0.0;-0.0;0'),
                     ("Next milestone", f'=IF({nxt}>=1E9,"-",INDEX(ms_Name,MATCH({nxt},ms_Rank,0)))',
                      "@"),
                     ("Next date", f'=IF({nxt}>=1E9,"",INT({nxt}))', S.FMT_DATE)])
    db.cell(11, 8).font = S.serif(13, False, S.INK)
    db.cell(11, 8).alignment = Alignment(horizontal="left", vertical="center", indent=1,
                                         wrap_text=True)

    S.section(db, 13, 2, "Next 5 open milestones", span=7)
    S.header_row(db, 14, 2, ["Milestone", "", "", "Owner", "Forecast", "Slip", "Status"])
    db.merge_cells("B14:D14")
    for i in range(ROWS):  # helper rank: open milestones by forecast date (hidden col P)
        r = M0 + i
        db.cell(15 + i, 16, f'=IF(OR(Milestones!C{r}="",Milestones!J{r}="Complete",'
                            f'Milestones!H{r}=""),1E9,Milestones!H{r}+ROW()/1000000)')
        db.cell(15 + i, 16).font = S.font(8, color=S.WHITE)
    db.column_dimensions["P"].hidden = True
    ctx.name(db, "ms_Rank", f"P15:P{14 + ROWS}")
    for k in range(1, 6):
        r = 14 + k
        g = f"SMALL(ms_Rank,{k})>=1E9"
        mt = f"MATCH(SMALL(ms_Rank,{k}),ms_Rank,0)"
        db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        for c, name, fmt, al in ((2, "ms_Name", None, None), (5, "ms_Owner", None, S.CENTER),
                                 (6, "ms_Fcst", S.FMT_DATE_SHORT, S.CENTER),
                                 (7, "ms_Slip", "+0;-0;0", S.CENTER),
                                 (8, "ms_Status", None, S.CENTER)):
            db.cell(r, c, f'=IF({g},"",INDEX({name},{mt}))')
            S.style_calc(db.cell(r, c), fmt, al)
        for c in (3, 4):
            S.style_calc(db.cell(r, c))
        db.row_dimensions[r].height = 20
    for stt, (fc, bg) in colors.items():
        db.conditional_formatting.add("H15:H19", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))

    S.section(db, 13, 10, "By status", span=4)
    S.header_row(db, 14, 10, ["Status", "Count", "", ""])
    for i, stt in enumerate(STATUSES):
        r = 15 + i
        db.merge_cells(start_row=r, start_column=11, end_row=r, end_column=13)
        S.style_calc(db.cell(r, 10, stt))
        db.cell(r, 11, f'=COUNTIF(ms_Status,J{r})')
        S.style_calc(db.cell(r, 11), S.FMT_INT, S.CENTER)
    n_plot = 6
    ch = LineChart()
    ch.add_data(Reference(tr, min_col=2, max_col=2 + SNAPS, min_row=M0 + 4,
                          max_row=M0 + 3 + n_plot), from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(tr, min_col=3, max_col=2 + SNAPS, min_row=M0 - 1))
    S.chart_defaults(ch, "Milestone trend: forecast date by snapshot")
    S.axis_format(ch.y_axis, "mmm d")
    ch.y_axis.majorGridlines = None
    palette = [S.ACCENT, S.SAND, S.INK, S.BAD, S.ACCENT_MID, S.WARN]
    for s_, c in zip(ch.series, palette):
        s_.graphicalProperties.line.solidFill = c
        s_.graphicalProperties.line.width = 22225
        s_.smooth = False
        s_.marker.symbol = "circle"
        s_.marker.size = 5
        s_.marker.graphicalProperties.solidFill = c
        s_.marker.graphicalProperties.line.solidFill = c
    ch.display_blanks = "gap"
    ch.height, ch.width = 8.5, 29.5
    db.add_chart(ch, "B23")
    S.note(db, 40, 2, "The trend chart plots milestones 5 to 10 of the list (the upcoming "
                      "ones); change its data range to follow others.")
    S.print_setup(db, "A1:N41", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Milestones", "Trend", "Settings"]]
