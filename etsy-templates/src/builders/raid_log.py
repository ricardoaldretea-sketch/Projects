"""#3 RAID Log: risks, assumptions, issues and dependencies with scoring, heat map,
top-5 list, aging and an archive for closed items."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             kpi_row)
from openpyxl.chart import Reference

ROWS = 300
ARCH = 500
TYPES = ["Risk", "Assumption", "Issue", "Dependency"]
STATUSES = ["Open", "In progress", "Closed"]
HDR = 11
R0, R1 = HDR + 1, HDR + ROWS

SPEC = TemplateSpec(
    slug="raid-log",
    name="RAID Log",
    tagline="Risks, assumptions, issues and dependencies in one log, scored and prioritized",
    what_it_does=[
        "One log for Risks, Assumptions, Issues and Dependencies, with owners and due dates.",
        "Probability x impact scoring (1-5) with Low / Medium / High / Critical ratings.",
        "Dashboard: 5x5 risk heat map, top 5 open risks and issues, counts by type and status.",
        "Aging and overdue flags so nothing sits open unnoticed.",
    ],
    steps=[
        "Log: add one row per item. Type, title, owner and status are the essentials.",
        "For risks and issues, rate Probability and Impact from 1 (low) to 5 (high).",
        "Update Status and 'Next step' at every project meeting.",
        "Dashboard: review the heat map and the top 5 list with your team.",
        "Archive closed items to keep the log short (they stay on the Archive sheet).",
    ],
    macros=[
        ("Add Entry", "adds the item typed in the entry panel with the next ID and today's "
                      "date."),
        ("Archive Closed", "moves every Closed item to the Archive sheet."),
        ("Export Report", "saves the Dashboard as a PDF for your status meeting."),
        ("Clear Sample Data", "removes the example items."),
    ],
    xlsx_notes=[
        "New item: type it in the next empty row of the Log (give it the next ID).",
        "Archive: copy closed rows to the Archive sheet, then delete them from the Log.",
        "PDF: select the Dashboard, then File > Save As > PDF.",
    ],
    faq=[
        ("How is the score calculated?", "Score = Probability x Impact (1 to 25). 15+ is "
         "Critical, 10-14 High, 5-9 Medium, below 5 Low."),
        ("Do assumptions and dependencies need a score?", "Optional. The heat map counts open "
         "risks only; the top 5 list includes risks and issues."),
        ("Can I change the rating thresholds?", "Yes: unprotect the Log and edit the Rating "
         "formula in column O, or ask us and we will help."),
        ("What happens to archived items?", "They are moved, values only, to the Archive "
         "sheet. Nothing is deleted."),
    ],
    capacity=[f"{ROWS} active items in the Log", f"{ARCH} archived items"],
    vba_modules=["modRaid.bas"],
    nav=[("Log", "Log"), ("Dashboard", "Dashboard"), ("Archive", "Archive")],
)

SAMPLE = [  # type, title, detail, owner, raised(-days), due(+days), P, I, status, next step
    ("Risk", "Key developer may leave mid-project", "Only one person knows the payment "
     "module.", "Dana", 40, 20, 3, 5, "Open", "Pair a second developer on payments."),
    ("Risk", "Vendor API rate limits", "Peak traffic may exceed the vendor's limits.",
     "Sam", 35, 10, 4, 4, "In progress", "Request a higher quota; add caching."),
    ("Issue", "Test environment unstable", "Daily outages delay QA.", "Priya", 12, -3, 5, 3,
     "Open", "Escalate to IT operations."),
    ("Risk", "Scope creep from marketing requests", "New page requests every week.",
     "Alex", 30, 15, 4, 3, "Open", "Route requests through change control."),
    ("Assumption", "Content will be ready by week 6", "Copy and images from marketing.",
     "Morgan", 45, 5, None, None, "Open", "Confirm dates with marketing lead."),
    ("Dependency", "SSO integration from IT security", "Needed before user testing.",
     "Chris", 28, 12, None, None, "In progress", "Weekly check-in with IT security."),
    ("Risk", "Budget overrun on licenses", "Pricing tier may change at renewal.", "Alex",
     25, 30, 2, 4, "Open", "Lock pricing in the contract."),
    ("Issue", "Accessibility audit findings", "14 findings, 3 high severity.", "Priya", 9,
     7, 4, 4, "In progress", "Fix high-severity items first."),
    ("Risk", "Data migration errors", "Legacy records have inconsistent formats.", "Sam",
     20, 25, 3, 4, "Open", "Run a trial migration on a copy."),
    ("Assumption", "Hosting costs stay within plan", "Based on current traffic.", "Chris",
     50, 60, None, None, "Open", "Review after launch month."),
    ("Dependency", "Legal review of privacy policy", "Required before go-live.", "Morgan",
     18, 14, None, None, "Open", "Send draft to legal this week."),
    ("Risk", "Search ranking drop after relaunch", "URL changes could lose traffic.",
     "Dana", 15, 40, 3, 3, "Open", "Prepare redirect map."),
    ("Issue", "Design approvals slipping", "Two review rounds missed.", "Alex", 22, -8, 4, 2,
     "Open", "Set a fixed weekly approval slot."),
    ("Risk", "Holiday season staffing", "Team availability drops in December.", "Alex", 10,
     35, 4, 2, "Open", "Front-load critical tasks."),
    ("Issue", "Old analytics tag firing twice", "Inflates page views.", "Sam", 30, -20, 2, 2,
     "Closed", "Removed duplicate tag."),
    ("Risk", "Payment provider certification", "Certification can take 4 weeks.", "Dana", 33,
     18, 2, 5, "In progress", "Submit documents early."),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()

    # ------------------------------------------------------------ Log
    lg = wb.create_sheet("Log")
    widths = {"B": 6, "C": 13, "D": 36, "E": 36, "F": 11, "G": 11, "H": 11, "I": 8, "J": 8,
              "K": 12, "L": 38, "M": 11, "N": 8, "O": 10, "P": 8, "Q": 10, "R": 4}
    S.setup_sheet(lg, "RAID Log", "Risks, assumptions, issues and dependencies", widths,
                  band_to_col=17)
    S.nav_links(lg, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard"),
                           ("Archive", "Archive")])
    if ctx.macro:
        S.section(lg, 6, 2, "New entry", span=9)
        S.header_row(lg, 7, 3, ["Type", "Title", "Detail", "Owner", "Due", "", "Prob.",
                                "Impact"], height=20)
        lg.cell(7, 8).value = None
        lg.cell(7, 8).fill = S.fill(S.WHITE)
        panel = [("raid_inType", "C8", None), ("raid_inTitle", "D8", None),
                 ("raid_inDetail", "E8", None), ("raid_inOwner", "F8", None),
                 ("raid_inDue", "G8", S.FMT_DATE_SHORT), ("raid_inProb", "I8", "0"),
                 ("raid_inImpact", "J8", "0")]
        for name, ref, fmt in panel:
            S.style_input(lg[ref], fmt)
            ctx.name(lg, name, ref)
        lg.row_dimensions[8].height = 20
        S.list_validation(lg, "C8", f'"{",".join(TYPES)}"')
        S.number_validation(lg, "I8:J8", "whole", 1, 5, "Rate from 1 (low) to 5 (high).")
        S.date_validation(lg, "G8")
        ctx.button(lg, "L7:L8", "AddEntry", "Add Entry")
        ctx.button(lg, "N7:P8", "ArchiveClosed", "Archive Closed", secondary=True)
    else:
        S.note(lg, 7, 2, "Type each item in the next empty row. Yellow cells are inputs; the "
                         "columns on the right are calculated.", size=10)

    S.header_row(lg, HDR, 2, ["ID", "Type", "Title", "Detail", "Owner", "Raised", "Due",
                              "Prob. (1-5)", "Impact (1-5)", "Status", "Response / next step",
                              "Updated", "Score", "Rating", "Days open", "Flag", ""], height=32)
    S.input_range(lg, f"B{R0}:B{R1}", "0", S.CENTER)
    S.input_range(lg, f"C{R0}:F{R1}")
    S.input_range(lg, f"G{R0}:H{R1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(lg, f"I{R0}:J{R1}", "0", S.CENTER)
    S.input_range(lg, f"K{R0}:L{R1}")
    S.input_range(lg, f"M{R0}:M{R1}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(R0, R1 + 1):
        lg.cell(r, 14, f'=IF(OR(I{r}="",J{r}=""),"",I{r}*J{r})')
        lg.cell(r, 15, f'=IF(N{r}="","",IF(N{r}>=15,"Critical",IF(N{r}>=10,"High",'
                       f'IF(N{r}>=5,"Medium","Low"))))')
        lg.cell(r, 16, f'=IF(OR(B{r}="",G{r}="",K{r}="Closed"),"",TODAY()-G{r})')
        lg.cell(r, 17, f'=IF(OR(B{r}="",H{r}="",K{r}="Closed"),"",IF(H{r}<TODAY(),"Overdue",""))')
        lg.cell(r, 18, f'=IF(AND(ISNUMBER(N{r}),K{r}<>"Closed",OR(C{r}="Risk",C{r}="Issue")),'
                       f'N{r}+(100000-ROW())/1000000,0)')
        lg.row_dimensions[r].height = 18
    S.calc_range(lg, f"N{R0}:Q{R1}", None, S.CENTER)
    S.calc_range(lg, f"R{R0}:R{R1}", "0.000000", S.CENTER)
    lg.column_dimensions["R"].hidden = True
    S.list_validation(lg, f"C{R0}:C{R1}", f'"{",".join(TYPES)}"')
    S.list_validation(lg, f"K{R0}:K{R1}", f'"{",".join(STATUSES)}"')
    S.number_validation(lg, f"I{R0}:J{R1}", "whole", 1, 5, "Rate from 1 (low) to 5 (high).")
    S.date_validation(lg, f"G{R0}:H{R1}")
    for rating, color, bg in (("Critical", S.BAD, S.BAD_LIGHT), ("High", S.WARN, S.WARN_LIGHT),
                              ("Medium", S.INK, S.STONE), ("Low", S.GOOD, S.GOOD_LIGHT)):
        lg.conditional_formatting.add(f"O{R0}:O{R1}", CellIsRule(
            operator="equal", formula=[f'"{rating}"'], font=S.font(9, True, color),
            fill=S.fill(bg)))
    lg.conditional_formatting.add(f"Q{R0}:Q{R1}", CellIsRule(
        operator="equal", formula=['"Overdue"'], font=S.font(9, True, S.BAD)))
    lg.conditional_formatting.add(f"B{R0}:M{R1}", FormulaRule(
        formula=[f'$K{R0}="Closed"'], font=S.font(10, color=S.MUTED)))
    for name, c in (("raid_ID", "B"), ("raid_Type", "C"), ("raid_Title", "D"),
                    ("raid_Owner", "F"), ("raid_Due", "H"), ("raid_Prob", "I"),
                    ("raid_Impact", "J"), ("raid_Status", "K"), ("raid_Score", "N"),
                    ("raid_Rating", "O"), ("raid_Days", "P"), ("raid_Flag", "Q"),
                    ("raid_Rank", "R")):
        ctx.name(lg, name, f"{c}{R0}:{c}{R1}")
    ctx.name(lg, "raid_Data", f"B{R0}:M{R1}")
    ctx.sample(lg, "Log", f"B{R0}:M{R1}")
    for i, (typ, title, det, owner, raised, due, p, imp, status, nxt) in enumerate(SAMPLE):
        r = R0 + i
        vals = [i + 1, typ, title, det, owner, today - timedelta(days=raised),
                today + timedelta(days=due), p, imp, status, nxt,
                today - timedelta(days=min(raised, (i * 3) % 9 + 1))]
        for j, v in enumerate(vals):
            lg.cell(r, 2 + j, v)
    lg.freeze_panes = f"D{R0}"
    lg.auto_filter.ref = f"B{HDR}:Q{R1}"
    S.print_setup(lg, f"A1:Q{R0 + 40}", landscape=True, repeat_rows=f"{HDR}:{HDR}")
    S.protect(lg)

    # ------------------------------------------------------------ Archive
    ar = wb.create_sheet("Archive")
    S.setup_sheet(ar, "Archive", "Closed items moved out of the Log (values only)", widths,
                  tab_color=S.MUTED, band_to_col=13)
    S.nav_links(ar, 5, 2, [("< Start Here", "Start Here"), ("Log", "Log")])
    S.header_row(ar, 7, 2, ["ID", "Type", "Title", "Detail", "Owner", "Raised", "Due",
                            "Prob.", "Impact", "Status", "Response / next step", "Updated"],
                 height=30)
    S.input_range(ar, f"B8:M{7 + ARCH}")
    for c in "GHM":
        for r in range(8, 8 + ARCH):
            ar[f"{c}{r}"].number_format = S.FMT_DATE_SHORT
    ctx.name(ar, "arch_Data", f"B8:M{7 + ARCH}")
    ar.freeze_panes = "D8"
    S.protect(ar)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "RAID Dashboard", "Open items, heat map and priorities",
                         [("< Start Here", "Start Here"), ("Log", "Log")])
    if ctx.macro:
        ctx.button(db, "K5:M5", "ExportRaidReport", "Export Report")
    open_ = 'raid_Status,"<>Closed",raid_ID,"<>"'
    kpi_row(db, 7, [
        ("Open items", f"=COUNTIFS({open_})", S.FMT_INT),
        ("Open risks", f'=COUNTIFS({open_},raid_Type,"Risk")', S.FMT_INT),
        ("Open issues", f'=COUNTIFS({open_},raid_Type,"Issue")', S.FMT_INT),
        ("Overdue", '=COUNTIF(raid_Flag,"Overdue")', S.FMT_INT),
    ])
    db.cell(8, 11).font = S.serif(20, False, S.BAD)
    kpi_row(db, 10, [
        ("Critical / high (open)", f'=COUNTIFS({open_},raid_Rating,"Critical")+COUNTIFS('
                                   f'{open_},raid_Rating,"High")', S.FMT_INT),
        ("Avg. days open", f'=IFERROR(AVERAGEIFS(raid_Days,{open_}),0)', "0"),
        ("Assumptions + deps (open)", f'=COUNTIFS({open_},raid_Type,"Assumption")+COUNTIFS('
                                      f'{open_},raid_Type,"Dependency")', S.FMT_INT),
        ("Closed (in log)", '=COUNTIFS(raid_Status,"Closed",raid_ID,"<>")', S.FMT_INT),
    ])

    # heat map (open risks): rows = probability 5..1, cols = impact 1..5
    S.section(db, 13, 2, "Risk heat map (open risks)", span=6)
    db.cell(14, 2, "PROBABILITY").font = S.font(8, True, S.MUTED)
    for j in range(5):
        c = db.cell(20, 3 + j, j + 1)
        c.font, c.alignment = S.font(9, True, S.MUTED), S.CENTER
    db.cell(21, 3, "IMPACT").font = S.font(8, True, S.MUTED)
    for i, p in enumerate(range(5, 0, -1)):
        r = 15 + i
        db.row_dimensions[r].height = 30
        lab = db.cell(r, 2, p)
        lab.font, lab.alignment = S.font(9, True, S.MUTED), Alignment(horizontal="right",
                                                                       vertical="center",
                                                                       indent=1)
        for j, imp in enumerate(range(1, 6)):
            score = p * imp
            bg = (S.BAD_LIGHT if score >= 15 else S.WARN_LIGHT if score >= 10 else
                  S.STONE if score >= 5 else S.GOOD_LIGHT)
            c = db.cell(r, 3 + j, f'=COUNTIFS(raid_Type,"Risk",raid_Status,"<>Closed",'
                                  f'raid_Prob,{p},raid_Impact,{imp})')
            c.fill, c.number_format = S.fill(bg), '0;-0;""'
            c.font, c.alignment = S.serif(16, False, S.INK), S.CENTER
            c.border = S.Border(*(S.Side(style="thin", color=S.WHITE),) * 4)

    S.section(db, 13, 9, "By type", span=5)
    S.header_row(db, 14, 9, ["Type", "Open", "In progress", "Closed", "Total"])
    for i, t in enumerate(TYPES):
        r = 15 + i
        S.style_calc(db.cell(r, 9, t))
        for j, stt in enumerate(STATUSES):
            db.cell(r, 10 + j, f'=COUNTIFS(raid_Type,I{r},raid_Status,"{stt}")')
            S.style_calc(db.cell(r, 10 + j), S.FMT_INT, S.CENTER)
        db.cell(r, 13, f"=SUM(J{r}:L{r})")
        S.style_calc(db.cell(r, 13), S.FMT_INT, S.CENTER, bold=True)

    S.section(db, 23, 2, "Top 5 open risks and issues", span=12)
    S.header_row(db, 24, 2, ["#", "ID", "Type", "Title", "", "", "", "Owner", "Due",
                             "Score", "Rating", "Flag"])
    db.merge_cells("E24:H24")
    for k in range(1, 6):
        r = 24 + k
        m = f"MATCH(LARGE(raid_Rank,{k}),raid_Rank,0)"
        guard = f"LARGE(raid_Rank,{k})=0"

        def pick(name, r=r):
            return f'=IF({guard},"",INDEX({name},{m}))'
        db.cell(r, 2, k)
        S.style_calc(db.cell(r, 2), None, S.CENTER)
        cols = [(3, "raid_ID", "0", S.CENTER), (4, "raid_Type", None, S.CENTER),
                (5, "raid_Title", None, None), (9, "raid_Owner", None, S.CENTER),
                (10, "raid_Due", S.FMT_DATE_SHORT, S.CENTER), (11, "raid_Score", "0", S.CENTER),
                (12, "raid_Rating", None, S.CENTER), (13, "raid_Flag", None, S.CENTER)]
        for c, name, fmt, al in cols:
            db.cell(r, c, pick(name))
            S.style_calc(db.cell(r, c), fmt, al)
        db.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        db.row_dimensions[r].height = 20
    for rating, color in (("Critical", S.BAD), ("High", S.WARN)):
        db.conditional_formatting.add("L25:L29", CellIsRule(
            operator="equal", formula=[f'"{rating}"'], font=S.font(10, True, color)))
    db.conditional_formatting.add("M25:M29", CellIsRule(
        operator="equal", formula=['"Overdue"'], font=S.font(10, True, S.BAD)))

    bar_chart(db, "B32", "Items by type and status",
              Reference(db, min_col=10, max_col=12, min_row=14, max_row=18),
              Reference(db, min_col=9, min_row=15, max_row=18),
              [S.SAND, S.ACCENT, S.ACCENT_MID], kind="bar", stacked=True, width=29.5,
              height=6.5)
    S.print_setup(db, "A1:N46", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Log", "Dashboard", "Archive"]]
