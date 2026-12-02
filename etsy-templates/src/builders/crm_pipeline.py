"""#10 Simple CRM & Sales Pipeline: contacts, deals by stage, weighted pipeline,
follow-up reminders, win rate and won revenue by month."""
from __future__ import annotations

from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row, rank_helper, top_list)

CONTACTS = 300
DEALS = 300
ARCH = 500
HDR = 11
D0, D1 = HDR + 1, HDR + DEALS
STAGES = [("Lead", 0.10), ("Qualified", 0.25), ("Proposal", 0.50), ("Negotiation", 0.75),
          ("Won", 1.0), ("Lost", 0.0)]

SPEC = TemplateSpec(
    slug="crm-pipeline",
    name="Simple CRM and Sales Pipeline",
    tagline="Contacts, deals and follow-ups in one place, with a weighted sales pipeline",
    what_it_does=[
        "Contact list and a deal pipeline with stages you can rename.",
        "Weighted pipeline: each stage has a win probability.",
        "Follow-up reminders: Overdue, Today and This week flags, plus a to-do list.",
        "Dashboard: pipeline by stage, win rate, average deal size and revenue won by month.",
    ],
    steps=[
        "Settings: your sales stages with their probability, and your team members.",
        "Contacts: add the people you sell to.",
        "Deals: one row per opportunity with value, stage, expected close and next follow-up.",
        "Move deals through the stages; set the next follow-up date every time you talk.",
        "Dashboard: check the follow-up list every morning.",
    ],
    macros=[
        ("Add Deal", "adds the deal typed in the quick-entry panel with the next ID."),
        ("Mark Won / Mark Lost", "closes the selected deal with today's date."),
        ("Archive Closed", "moves won and lost deals to the Archive sheet (still counted in "
                           "win rate and revenue)."),
        ("Clear Sample Data", "removes the example contacts and deals."),
    ],
    xlsx_notes=[
        "New deal: type it in the next empty row of the Deals table (next ID).",
        "Close a deal: set Stage to Won or Lost and the close date to the day it closed.",
        "Archive: copy closed rows to the Archive sheet, then delete them from Deals.",
    ],
    faq=[
        ("What is the weighted pipeline?", "Deal value x stage probability, added up. It is a "
         "realistic forecast of what the open deals will bring in."),
        ("Can I change the stages?", "Yes, in Settings (up to 8). Keep the names 'Won' and "
         "'Lost' for closed deals: the dashboard counts them."),
        ("Which date is used for revenue by month?", "The Expected close date of Won deals. "
         "When you mark a deal Won, the macro sets it to today."),
        ("Does it send reminders?", "No emails are sent: the Follow-ups list and the flags "
         "show what is due when you open the file."),
    ],
    capacity=[f"{CONTACTS} contacts", f"{DEALS} active deals", f"{ARCH} archived deals",
              "8 stages"],
    vba_modules=["modCrm.bas"],
    nav=[("Dashboard", "Dashboard"), ("Deals", "Deals"), ("Contacts", "Contacts"),
         ("Archive", "Archive"), ("Settings", "Settings")],
)

CONTACT_ROWS = [
    ("Dana Ortiz", "Bluebird Bakery", "dana@bluebird.example", "(217) 555-0142", "Referral"),
    ("Sam Patel", "Northwind Dental", "sam@northwind.example", "(207) 555-0188", "Website"),
    ("Morgan Lee", "Cedar & Pine Realty", "morgan@cedarpine.example", "(208) 555-0119", "Event"),
    ("Priya Nair", "Lakeside Yoga", "priya@lakeside.example", "(608) 555-0165", "Instagram"),
    ("Chris Novak", "Granite Peak Builders", "chris@granite.example", "(303) 555-0177", "Referral"),
    ("Alex Kim", "Sunny Day Pet Care", "alex@sunnyday.example", "(512) 555-0131", "Website"),
    ("Jamie Fox", "Harbor Coffee Co.", "jamie@harbor.example", "(206) 555-0150", "Cold email"),
    ("Taylor Reed", "Summit Law Group", "taylor@summit.example", "(720) 555-0109", "LinkedIn"),
    ("Robin Hale", "Maple Street Clinic", "robin@maple.example", "(614) 555-0122", "Referral"),
    ("Casey Wu", "Brightside Tutoring", "casey@brightside.example", "(415) 555-0193", "Website"),
]
# deal, contact idx, owner, stage, value, close offset, next step, follow-up offset, created offset
DEAL_ROWS = [
    ("Website redesign", 0, "Alex", "Proposal", 6800, 20, "Send revised quote", -2, -30),
    ("Patient portal", 1, "Jordan", "Negotiation", 14500, 10, "Contract review call", 0, -45),
    ("Listing photo package", 2, "Alex", "Qualified", 3200, 35, "Schedule discovery call", 3, -12),
    ("Brand refresh", 3, "Jordan", "Lead", 4500, 60, "Intro email", 6, -4),
    ("Site + SEO retainer", 4, "Alex", "Proposal", 9600, 25, "Follow up on proposal", -5, -28),
    ("Booking system", 5, "Jordan", "Won", 5400, -20, "Kickoff", None, -70),
    ("Menu boards", 6, "Alex", "Lost", 2100, -35, "", None, -60),
    ("Intranet refresh", 7, "Jordan", "Negotiation", 18900, 14, "Send MSA", 1, -50),
    ("Online booking", 8, "Alex", "Qualified", 7200, 40, "Needs assessment", 9, -10),
    ("Course landing pages", 9, "Jordan", "Won", 3900, -55, "Delivered", None, -95),
    ("Loyalty app", 6, "Alex", "Lead", 22000, 90, "Research their app", 12, -2),
    ("Annual maintenance", 0, "Jordan", "Won", 2400, -110, "Renewal in 12 months", None, -130),
    ("Holiday campaign", 3, "Alex", "Lost", 1800, -80, "", None, -100),
    ("Logo and stationery", 2, "Jordan", "Won", 2900, -150, "", None, -175),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Sales stages and team", {"B": 22, "C": 14, "D": 4, "E": 22,
                  "F": 4, "G": 50}, tab_color=S.MUTED, band_to_col=7)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Deals", "Deals")])
    S.header_row(st, 7, 2, ["Stage", "Win probability"])
    S.header_row(st, 7, 5, ["Team member"])
    S.input_range(st, "B8:B15")
    S.input_range(st, "C8:C15", "0%", S.CENTER)
    S.input_range(st, "E8:E19")
    for i, (stg, p) in enumerate(STAGES):
        st.cell(8 + i, 2, stg)
        st.cell(8 + i, 3, p)
    for i, n in enumerate(["Alex", "Jordan"]):
        st.cell(8 + i, 5, n)
    S.number_validation(st, "C8:C15", "decimal", 0, 1, "Enter 0% to 100%.")
    ctx.name(st, "crm_Stages", "B8:B15")
    ctx.name(st, "crm_Prob", "C8:C15")
    ctx.name(st, "crm_Owners", "E8:E19")
    S.note(st, 8, 7, "Order the stages from first contact to closed.")
    S.note(st, 9, 7, "Keep 'Won' and 'Lost' for closed deals.")
    S.protect(st)

    # ------------------------------------------------------------ Contacts
    ct = wb.create_sheet("Contacts")
    S.setup_sheet(ct, "Contacts", "The people you sell to", {"B": 22, "C": 24, "D": 28,
                  "E": 16, "F": 14, "G": 40}, band_to_col=7)
    S.nav_links(ct, 5, 2, [("< Start Here", "Start Here"), ("Deals", "Deals")])
    S.header_row(ct, 7, 2, ["Name", "Company", "Email", "Phone", "Source", "Notes"])
    S.input_range(ct, f"B8:G{7 + CONTACTS}")
    for i, row in enumerate(CONTACT_ROWS):
        for j, v in enumerate(row):
            ct.cell(8 + i, 2 + j, v)
    ctx.name(ct, "ct_Names", f"B8:B{7 + CONTACTS}")
    ctx.name(ct, "ct_Company", f"C8:C{7 + CONTACTS}")
    ctx.sample(ct, "Contacts", f"B8:G{7 + CONTACTS}")
    S.list_validation(ct, f"F8:F{7 + CONTACTS}",
                      '"Referral,Website,Event,Instagram,LinkedIn,Cold email,Other"', strict=False)
    ct.freeze_panes = "C8"
    S.protect(ct)

    # ------------------------------------------------------------ Deals
    dl = wb.create_sheet("Deals")
    widths = {"B": 6, "C": 26, "D": 18, "E": 11, "F": 13, "G": 12, "H": 12, "I": 30, "J": 12,
              "K": 11, "L": 22, "M": 9, "N": 12, "O": 11, "P": 9}
    S.setup_sheet(dl, "Deals", "Your sales pipeline", widths, band_to_col=16)
    S.nav_links(dl, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    entry_panel(ctx, dl, 6, 3, [
        ("Deal", "dl_inDeal", None, None), ("Contact", "dl_inContact", None, None),
        ("Owner", "dl_inOwner", None, None), ("Stage", "dl_inStage", None, "Lead"),
        ("Value", "dl_inValue", S.FMT_MONEY0, None), ("Expected close", "dl_inClose", S.FMT_DATE_SHORT, None),
        ("Next step", "dl_inNext", None, None), ("Follow-up", "dl_inFollow", S.FMT_DATE_SHORT, None)],
        "AddDeal", "Add Deal")
    if ctx.macro:
        S.list_validation(dl, "D8", "=ct_Names")
        S.list_validation(dl, "E8", "=crm_Owners")
        S.list_validation(dl, "F8", "=crm_Stages")
        ctx.button(dl, "N5:N5", "MarkWon", "Mark Won")
        ctx.button(dl, "O5:O5", "MarkLost", "Mark Lost", secondary=True)
        ctx.button(dl, "P5:P5", "ArchiveClosed", "Archive", secondary=True)
    S.header_row(dl, HDR, 2, ["ID", "Deal", "Contact", "Owner", "Stage", "Value",
                              "Expected close", "Next step", "Follow-up", "Created", "Company",
                              "Prob.", "Weighted", "Follow-up flag", "Days open"], height=32)
    S.input_range(dl, f"B{D0}:B{D1}", "0", S.CENTER)
    S.input_range(dl, f"C{D0}:F{D1}")
    S.input_range(dl, f"G{D0}:G{D1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(dl, f"H{D0}:H{D1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(dl, f"I{D0}:I{D1}")
    S.input_range(dl, f"J{D0}:K{D1}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(D0, D1 + 1):
        dl.row_dimensions[r].height = 18
        dl.cell(r, 12, f'=IF(D{r}="","",IFERROR(INDEX(ct_Company,MATCH(D{r},ct_Names,0))&"",""))')
        dl.cell(r, 13, f'=IF(F{r}="","",IFERROR(INDEX(crm_Prob,MATCH(F{r},crm_Stages,0)),0))')
        dl.cell(r, 14, f'=IF(OR(F{r}="",G{r}=""),"",G{r}*M{r})')
        dl.cell(r, 15, f'=IF(OR(B{r}="",F{r}="Won",F{r}="Lost",J{r}=""),"",IF(J{r}<TODAY(),'
                       f'"Overdue",IF(J{r}=TODAY(),"Today",IF(J{r}<=TODAY()+7,"This week",""))))')
        dl.cell(r, 16, f'=IF(OR(B{r}="",K{r}=""),"",IF(OR(F{r}="Won",F{r}="Lost"),"",TODAY()-K{r}))')
    S.calc_range(dl, f"L{D0}:L{D1}")
    S.calc_range(dl, f"M{D0}:M{D1}", "0%", S.CENTER)
    S.calc_range(dl, f"N{D0}:N{D1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(dl, f"O{D0}:P{D1}", None, S.CENTER)
    S.list_validation(dl, f"D{D0}:D{D1}", "=ct_Names")
    S.list_validation(dl, f"E{D0}:E{D1}", "=crm_Owners")
    S.list_validation(dl, f"F{D0}:F{D1}", "=crm_Stages")
    S.date_validation(dl, f"H{D0}:H{D1}")
    for flag, fc, bg in (("Overdue", S.BAD, S.BAD_LIGHT), ("Today", S.WARN, S.WARN_LIGHT),
                         ("This week", S.ACCENT_DARK, S.ACCENT_LIGHT)):
        dl.conditional_formatting.add(f"O{D0}:O{D1}", CellIsRule(
            operator="equal", formula=[f'"{flag}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    dl.conditional_formatting.add(f"F{D0}:F{D1}", CellIsRule(
        operator="equal", formula=['"Won"'], font=S.font(10, True, S.GOOD)))
    dl.conditional_formatting.add(f"B{D0}:K{D1}", FormulaRule(
        formula=[f'$F{D0}="Lost"'], font=S.font(10, color=S.MUTED)))
    for name, c in (("dl_ID", "B"), ("dl_Deal", "C"), ("dl_Contact", "D"), ("dl_Owner", "E"),
                    ("dl_Stage", "F"), ("dl_Value", "G"), ("dl_Close", "H"), ("dl_Next", "I"),
                    ("dl_Follow", "J"), ("dl_Weighted", "N"), ("dl_Flag", "O")):
        ctx.name(dl, name, f"{c}{D0}:{c}{D1}")
    ctx.name(dl, "dl_Data", f"B{D0}:K{D1}")
    ctx.sample(dl, "Deals", f"B{D0}:K{D1}")
    for i, (deal, ci, owner, stage, val, close, nxt, fu, created) in enumerate(DEAL_ROWS):
        r = D0 + i
        vals = [i + 1, deal, CONTACT_ROWS[ci][0], owner, stage, val,
                today + timedelta(days=close), nxt,
                today + timedelta(days=fu) if fu is not None else None,
                today + timedelta(days=created)]
        for j, v in enumerate(vals):
            dl.cell(r, 2 + j, v)
    dl.freeze_panes = f"D{D0}"
    dl.auto_filter.ref = f"B{HDR}:P{D1}"
    S.print_setup(dl, f"A1:P{D0 + 30}", landscape=True, repeat_rows=f"{HDR}:{HDR}")
    S.protect(dl)

    # ------------------------------------------------------------ Archive
    ar = wb.create_sheet("Archive")
    S.setup_sheet(ar, "Archive", "Closed deals (won and lost), values only", widths,
                  tab_color=S.MUTED, band_to_col=11)
    S.nav_links(ar, 5, 2, [("< Start Here", "Start Here"), ("Deals", "Deals")])
    S.header_row(ar, 7, 2, ["ID", "Deal", "Contact", "Owner", "Stage", "Value",
                            "Close date", "Next step", "Follow-up", "Created"], height=30)
    S.input_range(ar, f"B8:K{7 + ARCH}")
    for c in "HJK":
        for r in range(8, 8 + ARCH):
            ar[f"{c}{r}"].number_format = S.FMT_DATE_SHORT
    for r in range(8, 8 + ARCH):
        ar[f"G{r}"].number_format = S.FMT_MONEY0
    ctx.name(ar, "ar_Data", f"B8:K{7 + ARCH}")
    ctx.name(ar, "ar_ID", f"B8:B{7 + ARCH}")
    ctx.name(ar, "ar_Stage", f"F8:F{7 + ARCH}")
    ctx.name(ar, "ar_Value", f"G8:G{7 + ARCH}")
    ctx.name(ar, "ar_Close", f"H8:H{7 + ARCH}")
    S.protect(ar)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Sales Dashboard", "", [("< Start Here", "Start Here"),
                         ("Deals", "Deals"), ("Contacts", "Contacts")], index=1)
    db["B3"] = '="Pipeline as of "&TEXT(TODAY(),"mmmm d, yyyy")'
    openf = 'dl_Stage,"<>Won",dl_Stage,"<>Lost",dl_ID,"<>"'
    y0 = 'DATE(YEAR(TODAY()),1,1)'
    won = (f'(SUMIFS(dl_Value,dl_Stage,"Won",dl_Close,">="&{y0})'
           f'+SUMIFS(ar_Value,ar_Stage,"Won",ar_Close,">="&{y0}))')
    nwon = (f'(COUNTIFS(dl_Stage,"Won",dl_Close,">="&{y0})'
            f'+COUNTIFS(ar_Stage,"Won",ar_Close,">="&{y0}))')
    nlost = (f'(COUNTIFS(dl_Stage,"Lost",dl_Close,">="&{y0})'
             f'+COUNTIFS(ar_Stage,"Lost",ar_Close,">="&{y0}))')
    kpi_row(db, 7, [("Open deals", f"=COUNTIFS({openf})", S.FMT_INT),
                    ("Pipeline value", f"=SUMIFS(dl_Value,{openf})", S.FMT_MONEY0),
                    ("Weighted pipeline", f"=SUMIFS(dl_Weighted,{openf})", S.FMT_MONEY0),
                    ("Follow-ups overdue", '=COUNTIF(dl_Flag,"Overdue")', S.FMT_INT)])
    db.cell(8, 11).font = S.serif(20, False, S.BAD)
    kpi_row(db, 10, [("Won this year", f"={won}", S.FMT_MONEY0),
                     ("Deals won this year", f"={nwon}", S.FMT_INT),
                     ("Win rate this year", f"=IF({nwon}+{nlost}=0,0,{nwon}/({nwon}+{nlost}))",
                      S.FMT_PCT),
                     ("Average won deal", f"=IF({nwon}=0,0,{won}/{nwon})", S.FMT_MONEY0)])

    S.section(db, 13, 2, "Pipeline by stage", span=5)
    S.header_row(db, 14, 2, ["Stage", "Deals", "Value", "Weighted", "Prob."])
    for i in range(8):
        r = 15 + i
        db.cell(r, 2, f'=IF(Settings!B{8 + i}="","",Settings!B{8 + i})')
        db.cell(r, 3, f'=IF(B{r}="","",COUNTIF(dl_Stage,B{r}))')
        db.cell(r, 4, f'=IF(B{r}="","",SUMIF(dl_Stage,B{r},dl_Value))')
        db.cell(r, 5, f'=IF(B{r}="","",SUMIF(dl_Stage,B{r},dl_Weighted))')
        db.cell(r, 6, f'=IF(B{r}="","",Settings!C{8 + i})')
        S.style_calc(db.cell(r, 2))
        S.style_calc(db.cell(r, 3), S.FMT_INT, S.CENTER)
        S.style_calc(db.cell(r, 4), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 5), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 6), "0%", S.CENTER)

    keys = [f'=IF(OR(Deals!B{r}="",Deals!J{r}="",Deals!F{r}="Won",Deals!F{r}="Lost"),1E9,'
            f'Deals!J{r}+ROW()/1000000)' for r in range(D0, D1 + 1)]
    rank_helper(ctx, db, 16, 15, keys, "db_Follow")
    top_list(db, 13, 8, "Follow-ups (earliest first)", ["Date", "Deal", "Contact", "Next step"],
             8, "db_Follow", [(0, "dl_Follow", "mmm d", S.CENTER, 1), (1, "dl_Deal", None, None, 2),
                              (3, "dl_Contact", None, None, 1), (4, "dl_Next", None, None, 2)],
             largest=False)
    db.conditional_formatting.add("H15:H22", FormulaRule(
        formula=["AND(ISNUMBER(H15),H15<TODAY())"], font=S.font(10, True, S.BAD)))
    db.conditional_formatting.add("H15:H22", FormulaRule(
        formula=["AND(ISNUMBER(H15),H15=TODAY())"], font=S.font(10, True, S.WARN)))

    S.section(db, 25, 2, "Won by month (this year)", span=3)
    S.header_row(db, 26, 2, ["Month", "Won", ""])
    for m in range(12):
        r = 27 + m
        db.cell(r, 2, f"=DATE(YEAR(TODAY()),{m + 1},1)")
        lo, hi = f"B{r}", f"DATE(YEAR(TODAY()),{m + 2},1)"
        db.cell(r, 3, f'=SUMIFS(dl_Value,dl_Stage,"Won",dl_Close,">="&{lo},dl_Close,"<"&{hi})'
                      f'+SUMIFS(ar_Value,ar_Stage,"Won",ar_Close,">="&{lo},ar_Close,"<"&{hi})')
        S.style_calc(db.cell(r, 2), "mmm", S.CENTER)
        S.style_calc(db.cell(r, 3), S.FMT_MONEY0, S.RIGHT)
        db.row_dimensions[r].height = 16
    bar_chart(db, "E25", "Revenue won by month",
              Reference(db, min_col=3, min_row=26, max_row=38),
              Reference(db, min_col=2, min_row=27, max_row=38), [S.ACCENT], money=True,
              legend=False, width=13.5, height=6.6)
    bar_chart(db, "J25", "Open pipeline by stage",
              Reference(db, min_col=4, max_col=5, min_row=14, max_row=18),
              Reference(db, min_col=2, min_row=15, max_row=18), [S.ACCENT_MID, S.ACCENT],
              kind="bar", money=True, width=10.5, height=6.6)
    db._charts[-1].x_axis.scaling.orientation = "maxMin"
    S.print_setup(db, "A1:N40", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Deals", "Contacts", "Archive",
                                  "Settings"]]
