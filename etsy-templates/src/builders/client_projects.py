"""#20 Client & Project Tracker: clients, projects with status, deadlines, fees and
payments, deadline alerts, revenue by client and an archive."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row, rank_helper, top_list)

CLIENTS = 100
PROJ = 200
ARCH = 400
HDR = 11
P0, P1 = HDR + 1, HDR + PROJ
STATUSES = ["Lead", "Active", "On hold", "Completed", "Cancelled"]

SPEC = TemplateSpec(
    slug="client-project-tracker",
    name="Client and Project Tracker",
    tagline="Every client and project, its deadline, its fee and what is still unpaid",
    what_it_does=[
        "Clients list and projects with status, start date, deadline and progress.",
        "Fee, amount paid and balance due on every project.",
        "Deadline alerts: Overdue and Due this week, plus the next deadlines on the dashboard.",
        "Revenue by client, pipeline of leads and an archive for finished work.",
    ],
    steps=[
        "Clients: add the people and companies you work with.",
        "Projects: one row per project with fee, deadline and status.",
        "Update progress, status and 'Paid to date' as work moves on.",
        "Dashboard: check deadlines and balances every Monday.",
        "Archive completed and cancelled projects to keep the list short.",
    ],
    macros=[
        ("Add Project", "adds the project from the quick-entry panel with the next ID."),
        ("Mark Complete", "sets the selected project to Completed and 100% done."),
        ("Archive Finished", "moves Completed and Cancelled projects to the Archive (still "
                             "counted in revenue)."),
        ("Clear Sample Data", "removes the example clients and projects."),
    ],
    xlsx_notes=["New project: type it in the next empty row of Projects (next ID).",
                "Archive: copy finished rows to the Archive sheet, then delete them."],
    faq=[
        ("What counts as revenue?", "The fee of Active and Completed projects (including "
         "archived ones). Leads are the pipeline; Cancelled is excluded."),
        ("Can I track hourly projects?", "Enter your estimate as the fee and update it when "
         "you invoice. For detailed hours, see our Freelance Time Tracker."),
        ("What does 'Balance' mean?", "Fee minus Paid to date: what the client still owes you "
         "for that project."),
    ],
    capacity=[f"{CLIENTS} clients", f"{PROJ} active projects", f"{ARCH} archived projects"],
    vba_modules=["modProjects.bas"],
    nav=[("Dashboard", "Dashboard"), ("Projects", "Projects"), ("Clients", "Clients"),
         ("Archive", "Archive")],
)

CLIENT_ROWS = [("Bluebird Bakery", "Dana Ortiz", "dana@bluebird.example", "Referral"),
               ("Northwind Dental", "Sam Patel", "sam@northwind.example", "Website"),
               ("Summit Law Group", "Taylor Reed", "taylor@summit.example", "LinkedIn"),
               ("Harbor Coffee Co.", "Jamie Fox", "jamie@harbor.example", "Referral"),
               ("Green Leaf Landscaping", "Pat Moreno", "pat@greenleaf.example", "Instagram"),
               ("Brightside Tutoring", "Casey Wu", "casey@brightside.example", "Website")]
PROJECTS = [  # project, client idx, type, status, start, deadline, fee, paid, progress, next
    ("Website refresh", 0, "Web design", "Active", -40, 12, 4800, 2400, 0.7, "Send menu page for review"),
    ("Booking system", 1, "Web app", "Active", -55, 5, 9500, 4750, 0.85, "User testing session"),
    ("Intranet setup", 2, "Web app", "Active", -20, 45, 7200, 2160, 0.3, "Document library structure"),
    ("Brand kit", 3, "Branding", "Active", -15, -2, 2600, 1300, 0.9, "Final logo files"),
    ("Seasonal flyers", 0, "Print", "Completed", -90, -60, 650, 650, 1.0, ""),
    ("Logo design", 4, "Branding", "Completed", -120, -85, 1800, 1800, 1.0, ""),
    ("Social media templates", 3, "Branding", "Completed", -70, -40, 950, 475, 1.0, "Send final invoice"),
    ("Online course site", 5, "Web design", "Lead", 20, 80, 6400, 0, 0.0, "Send proposal"),
    ("Annual report design", 2, "Print", "Lead", 30, 75, 3200, 0, 0.0, "Discovery call"),
    ("Newsletter template", 4, "Email", "On hold", -10, 30, 900, 0, 0.2, "Waiting for content"),
    ("Menu redesign", 0, "Print", "Cancelled", -100, -70, 700, 200, 0.3, ""),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()

    # ------------------------------------------------------------ Clients
    cl = wb.create_sheet("Clients")
    S.setup_sheet(cl, "Clients", "Who you work with", {"B": 26, "C": 18, "D": 28, "E": 14, "F": 14,
                  "G": 14, "H": 12}, band_to_col=8)
    S.nav_links(cl, 5, 2, [("< Start Here", "Start Here"), ("Projects", "Projects")])
    S.header_row(cl, 7, 2, ["Client", "Contact", "Email", "Source", "Projects", "Revenue",
                            "Balance due"], height=26)
    c0, c1 = 8, 7 + CLIENTS
    S.input_range(cl, f"B{c0}:E{c1}")
    for r in range(c0, c1 + 1):
        b = f'B{r}=""'
        cl.cell(r, 6, f'=IF({b},"",COUNTIF(pj_Client,B{r})+COUNTIF(ar_Client,B{r}))')
        rev = (f'SUMIFS(pj_Fee,pj_Client,B{r},pj_Status,"Active")+SUMIFS(pj_Fee,pj_Client,B{r},'
               f'pj_Status,"Completed")+SUMIFS(ar_Fee,ar_Client,B{r},ar_Status,"Completed")')
        cl.cell(r, 7, f'=IF({b},"",{rev})')
        cl.cell(r, 8, f'=IF({b},"",SUMIFS(pj_Balance,pj_Client,B{r}))')
    S.calc_range(cl, f"F{c0}:F{c1}", "0", S.CENTER)
    S.calc_range(cl, f"G{c0}:H{c1}", S.FMT_MONEY0, S.RIGHT)
    for i, row in enumerate(CLIENT_ROWS):
        for j, v in enumerate(row):
            cl.cell(c0 + i, 2 + j, v)
    ctx.name(cl, "cl_Names", f"B{c0}:B{c1}")
    ctx.name(cl, "cl_Revenue", f"G{c0}:G{c1}")
    ctx.sample(cl, "Clients", f"B{c0}:E{c1}")
    S.protect(cl)

    # ------------------------------------------------------------ Projects
    pj = wb.create_sheet("Projects")
    widths = {"B": 6, "C": 24, "D": 20, "E": 12, "F": 11, "G": 11, "H": 11, "I": 11, "J": 11,
              "K": 9, "L": 28, "M": 11, "N": 12, "O": 11}
    S.setup_sheet(pj, "Projects", "Status, deadlines and money", widths, band_to_col=15)
    S.nav_links(pj, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    entry_panel(ctx, pj, 6, 3, [("Project", "pj_inName", None, None), ("Client", "pj_inClient", None, None),
                                ("Type", "pj_inType", None, None), ("Status", "pj_inStatus", None, "Active"),
                                ("Start", "pj_inStart", S.FMT_DATE_SHORT, today),
                                ("Deadline", "pj_inDeadline", S.FMT_DATE_SHORT, None),
                                ("Fee", "pj_inFee", S.FMT_MONEY0, None)], "AddProject", "Add Project")
    if ctx.macro:
        S.list_validation(pj, "D8", "=cl_Names")
        S.list_validation(pj, "F8", '"' + ",".join(STATUSES) + '"')
        ctx.button(pj, "N5:N5", "MarkComplete", "Mark Complete", secondary=True)
        ctx.button(pj, "O5:O5", "ArchiveFinished", "Archive", secondary=True)
    S.header_row(pj, HDR, 2, ["ID", "Project", "Client", "Type", "Status", "Start", "Deadline",
                              "Fee", "Paid to date", "Progress", "Next action", "Balance",
                              "Deadline flag", "Days left"], height=32)
    S.input_range(pj, f"B{P0}:B{P1}", "0", S.CENTER)
    S.input_range(pj, f"C{P0}:E{P1}")
    S.input_range(pj, f"F{P0}:F{P1}", None, S.CENTER)
    S.input_range(pj, f"G{P0}:H{P1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(pj, f"I{P0}:J{P1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(pj, f"K{P0}:K{P1}", "0%", S.CENTER)
    S.input_range(pj, f"L{P0}:L{P1}")
    for r in range(P0, P1 + 1):
        pj.row_dimensions[r].height = 18
        b = f'B{r}=""'
        pj.cell(r, 13, f'=IF(OR({b},F{r}="Cancelled",F{r}="Lead"),"",N(I{r})-N(J{r}))')
        closed = f'OR(F{r}="Completed",F{r}="Cancelled",F{r}="Lead")'
        pj.cell(r, 14, f'=IF(OR({b},H{r}="",{closed}),"",IF(H{r}<TODAY(),"Overdue",'
                       f'IF(H{r}-TODAY()<=7,"This week","")))')
        pj.cell(r, 15, f'=IF(OR({b},H{r}="",{closed}),"",H{r}-TODAY())')
    S.calc_range(pj, f"M{P0}:M{P1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(pj, f"N{P0}:N{P1}", None, S.CENTER)
    S.calc_range(pj, f"O{P0}:O{P1}", '0;-0;0', S.CENTER)
    pj.conditional_formatting.add(f"K{P0}:K{P1}", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=1, color=S.ACCENT_MID))
    for flag, fc, bg in (("Overdue", S.BAD, S.BAD_LIGHT), ("This week", S.WARN, S.WARN_LIGHT)):
        pj.conditional_formatting.add(f"N{P0}:N{P1}", CellIsRule(
            operator="equal", formula=[f'"{flag}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    for stt, fc in (("Completed", S.GOOD), ("Lead", S.WARN), ("Cancelled", S.MUTED), ("On hold", S.MUTED)):
        pj.conditional_formatting.add(f"F{P0}:F{P1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(10, True, fc)))
    pj.conditional_formatting.add(f"M{P0}:M{P1}", FormulaRule(
        formula=[f"AND(ISNUMBER(M{P0}),M{P0}>0)"], font=S.font(10, True, S.INK)))
    S.list_validation(pj, f"D{P0}:D{P1}", "=cl_Names")
    S.list_validation(pj, f"F{P0}:F{P1}", '"' + ",".join(STATUSES) + '"')
    S.date_validation(pj, f"G{P0}:H{P1}")
    S.number_validation(pj, f"K{P0}:K{P1}", "decimal", 0, 1, "Enter 0% to 100%.")
    for name, c in (("pj_ID", "B"), ("pj_Name", "C"), ("pj_Client", "D"), ("pj_Status", "F"),
                    ("pj_Deadline", "H"), ("pj_Fee", "I"), ("pj_Paid", "J"), ("pj_Progress", "K"),
                    ("pj_Next", "L"), ("pj_Balance", "M"), ("pj_Flag", "N")):
        ctx.name(pj, name, f"{c}{P0}:{c}{P1}")
    ctx.name(pj, "pj_Data", f"B{P0}:L{P1}")
    ctx.sample(pj, "Projects", f"B{P0}:L{P1}")
    for i, (name, ci, typ, stt, s0, dl, fee, paid, prog, nxt) in enumerate(PROJECTS):
        vals = [i + 1, name, CLIENT_ROWS[ci][0], typ, stt, today + timedelta(days=s0),
                today + timedelta(days=dl), fee, paid, prog, nxt]
        for j, v in enumerate(vals):
            pj.cell(P0 + i, 2 + j, v)
    pj.freeze_panes = f"D{P0}"
    pj.auto_filter.ref = f"B{HDR}:O{P1}"
    S.print_setup(pj, f"A1:O{P0 + 30}", landscape=True, repeat_rows=f"{HDR}:{HDR}")

    # ------------------------------------------------------------ Archive
    ar = wb.create_sheet("Archive")
    S.setup_sheet(ar, "Archive", "Finished projects (values only)", widths, tab_color=S.MUTED,
                  band_to_col=12)
    S.nav_links(ar, 5, 2, [("< Start Here", "Start Here"), ("Projects", "Projects")])
    S.header_row(ar, 7, 2, ["ID", "Project", "Client", "Type", "Status", "Start", "Deadline",
                            "Fee", "Paid to date", "Progress", "Next action"], height=30)
    S.input_range(ar, f"B8:L{7 + ARCH}")
    for r in range(8, 8 + ARCH):
        for c in "GH":
            ar[f"{c}{r}"].number_format = S.FMT_DATE_SHORT
        for c in "IJ":
            ar[f"{c}{r}"].number_format = S.FMT_MONEY0
    for name, c in (("ar_ID", "B"), ("ar_Client", "D"), ("ar_Status", "F"), ("ar_Fee", "I")):
        ctx.name(ar, name, f"{c}8:{c}{7 + ARCH}")
    ctx.name(ar, "ar_Data", f"B8:L{7 + ARCH}")
    S.protect(ar)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Projects Dashboard", "", [("< Start Here", "Start Here"),
                         ("Projects", "Projects"), ("Clients", "Clients")], index=1)
    db["B3"] = '="As of "&TEXT(TODAY(),"mmmm d, yyyy")'
    kpi_row(db, 7, [("Active projects", '=COUNTIF(pj_Status,"Active")', S.FMT_INT),
                    ("Active project value", '=SUMIF(pj_Status,"Active",pj_Fee)', S.FMT_MONEY0),
                    ("Balance owed to you", "=SUM(pj_Balance)", S.FMT_MONEY0),
                    ("Deadlines overdue", '=COUNTIF(pj_Flag,"Overdue")', S.FMT_INT)])
    db.cell(8, 11).font = S.serif(20, False, S.BAD)
    kpi_row(db, 10, [("Leads (pipeline)", '=SUMIF(pj_Status,"Lead",pj_Fee)', S.FMT_MONEY0),
                     ("Due this week", '=COUNTIF(pj_Flag,"This week")', S.FMT_INT),
                     ("Completed (all time)", '=COUNTIF(pj_Status,"Completed")+COUNTIF(ar_Status,"Completed")',
                      S.FMT_INT),
                     ("Revenue (active + completed)", "=SUM(cl_Revenue)", S.FMT_MONEY0)])
    db.cell(11, 5).font = S.serif(20, False, S.WARN)
    pjs = wb["Projects"]
    keys = [f'=IF(OR(B{r}="",H{r}="",F{r}="Completed",F{r}="Cancelled",F{r}="Lead"),1E9,'
            f'H{r}+ROW()/1000000)' for r in range(P0, P1 + 1)]
    rank_helper(ctx, pjs, 17, P0, keys, "pj_Rank")
    S.protect(pjs)
    top_list(db, 13, 2, "Next deadlines", ["Deadline", "Project", "Client", "Progress", "Flag"], 8,
             "pj_Rank", [(0, "pj_Deadline", "mmm d", S.CENTER, 1), (1, "pj_Name", None, None, 2),
                         (3, "pj_Client", None, None, 2), (5, "pj_Progress", S.FMT_PCT, S.CENTER, 1),
                         (6, "pj_Flag", None, S.CENTER, 1)], largest=False)
    for flag, fc, bg in (("Overdue", S.BAD, S.BAD_LIGHT), ("This week", S.WARN, S.WARN_LIGHT)):
        db.conditional_formatting.add("H15:H22", CellIsRule(
            operator="equal", formula=[f'"{flag}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    db.conditional_formatting.add("G15:G22", DataBarRule(start_type="num", start_value=0,
                                                         end_type="num", end_value=1, color=S.ACCENT_MID))
    S.section(db, 13, 10, "Revenue by client", span=4)
    S.header_row(db, 14, 10, ["Client", "", "Revenue", "Balance"])
    db.merge_cells("J14:K14")
    for k in range(8):
        r = 15 + k
        db.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        db.cell(r, 10, f'=IF(Clients!B{8 + k}="","",Clients!B{8 + k})')
        db.cell(r, 12, f'=IF(J{r}="","",Clients!G{8 + k})')
        db.cell(r, 13, f'=IF(J{r}="","",Clients!H{8 + k})')
        S.style_calc(db.cell(r, 10))
        S.style_calc(db.cell(r, 11))
        S.style_calc(db.cell(r, 12), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 13), S.FMT_MONEY0, S.RIGHT)
    bar_chart(db, "B26", "Revenue by client",
              Reference(db, min_col=12, min_row=14, max_row=14 + len(CLIENT_ROWS)),
              Reference(db, min_col=10, min_row=15, max_row=14 + len(CLIENT_ROWS)), [S.ACCENT],
              money=True, legend=False, width=29.5, height=6.5)
    S.print_setup(db, "A1:N40", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Projects", "Clients", "Archive"]]
