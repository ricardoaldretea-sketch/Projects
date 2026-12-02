"""#19 Freelance Time Tracker & Invoicer: timer, time log with rounding and rates per
client, invoice built from unbilled hours, invoice register and dashboard."""
from __future__ import annotations

import random
from datetime import date, datetime, time, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Side

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row, rank_helper)

CLIENTS = 40
LOG = 2000
HDR = 11
L0, L1 = HDR + 1, HDR + LOG
LINES = 25
REG = 300

SPEC = TemplateSpec(
    slug="freelance-time-tracker",
    name="Freelance Time Tracker and Invoicer",
    tagline="Track your hours with a timer and turn unbilled time into an invoice in one click",
    what_it_does=[
        "Start/Stop timer, or type start and end times, or just the hours.",
        "Hourly rate per client, rounding to your billing increment, billable or not.",
        "Invoice that lists the client's unbilled hours for the period automatically.",
        "Invoice register with paid/unpaid status, and a dashboard with your effective rate.",
    ],
    steps=[
        "Settings: your details, default hourly rate, rounding and invoice numbering.",
        "Clients: add clients with their own hourly rate (blank = default rate).",
        "Time Log: use Start / Stop, or type entries in the table.",
        "Invoice: pick the client and the period; the unbilled hours appear.",
        "Save the invoice: hours are marked as billed and the invoice goes to the register.",
    ],
    macros=[
        ("Start Timer / Stop Timer", "records the start time, then adds the entry with the "
                                     "end time when you stop."),
        ("Save Invoice", "saves the invoice as PDF, marks those hours as billed, records the "
                         "invoice in the register and moves to the next number."),
        ("Mark Paid", "on the register, marks the selected invoice as paid today."),
        ("Clear Sample Data", "removes the example clients, hours and invoices."),
    ],
    xlsx_notes=[
        "Time: type start and end times (or hours) in the Time Log.",
        "After invoicing, type the invoice number in the 'Invoice #' column of those rows so "
        "they are not billed again.",
        "PDF: File > Save As > PDF with the Invoice sheet selected.",
    ],
    faq=[
        ("How does rounding work?", "Each entry is rounded up to your increment (e.g. 15 "
         "minutes). Set 0 for exact time."),
        ("Can I bill a fixed fee instead of hours?", "Add an entry with 1 in Hours and the fee "
         "in 'Rate override'."),
        ("An entry should not be billed.", "Set Billable = No. It still counts in your hours."),
        ("What is the effective hourly rate?", "The value of your billable work this year "
         "divided by all the hours you worked, billable or not. It shows the real value of "
         "your time."),
        ("The timer keeps running if I close Excel?", "Yes: the start time is saved in the "
         "file. Click Stop Timer when you come back."),
    ],
    capacity=[f"{LOG:,} time entries", f"{CLIENTS} clients", f"{LINES} lines per invoice",
              f"{REG} invoices in the register"],
    vba_modules=["modTime.bas"],
    nav=[("Dashboard", "Dashboard"), ("Time Log", "Time Log"), ("Invoice", "Invoice"),
         ("Invoices", "Invoices"), ("Clients", "Clients"), ("Settings", "Settings")],
)

CLIENT_ROWS = [("Bluebird Bakery", "Dana Ortiz", "dana@bluebird.example", "214 Maple Ave, Springfield, IL", 85),
               ("Northwind Dental", "Sam Patel", "sam@northwind.example", "88 Harbor Rd, Portland, ME", 95),
               ("Summit Law Group", "Taylor Reed", "taylor@summit.example", "400 Main St, Denver, CO", 110),
               ("Harbor Coffee Co.", "Jamie Fox", "jamie@harbor.example", "12 Pier St, Seattle, WA", None)]
WORK = {"Bluebird Bakery": [("Website refresh", "Homepage layout"), ("Website refresh", "Menu page build"),
                            ("Website refresh", "Client call")],
        "Northwind Dental": [("Booking system", "Calendar integration"), ("Booking system", "Testing"),
                             ("Booking system", "Status meeting")],
        "Summit Law Group": [("Intranet", "Document library setup"), ("Intranet", "Training session")],
        "Harbor Coffee Co.": [("Brand kit", "Logo revisions"), ("Brand kit", "Social templates")]}


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(19)
    today = date.today()

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Your details, rates and invoicing", {"B": 30, "C": 44,
                  "D": 4, "E": 46}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Time Log", "Time Log")])
    items = [("Your name / business", "Riley Chen Design", "ft_Biz", None),
             ("Email and phone", "riley@rileychen.example  ·  (503) 555-0147", "ft_Contact", None),
             ("Address", "1220 SE Ash St, Portland, OR 97214", "ft_Addr", None),
             (None, None, None, None),
             ("Default hourly rate", 90, "ft_Rate", S.FMT_MONEY),
             ("Round time up to (minutes)", 15, "ft_Round", "0"),
             ("Invoice number prefix", "RC-", "ft_Prefix", None),
             ("Next invoice number", 1, "ft_NextNo", "0"),
             ("Payment terms (days)", 14, "ft_Terms", "0"),
             ("Payment instructions", "Bank transfer to Riley Chen Design, account 000-998877, or "
              "card at rileychen.example/pay. Please include the invoice number.", "ft_Pay", None)]
    r = 7
    for label, v, name, fmt in items:
        if label:
            S.style_label(st.cell(r, 2, label), bold=True)
            c = st.cell(r, 3, v)
            S.style_input(c, fmt)
            if name == "ft_Pay":
                c.alignment = S.WRAP
                st.row_dimensions[r].height = 44
            ctx.name(st, name, f"C{r}")
        r += 1
    S.number_validation(st, "C12", "whole", 0, 60, "Minutes from 0 to 60.")
    S.note(st, 12, 5, "15 = bill in quarter hours. 0 = exact time.")
    S.protect(st)

    # ------------------------------------------------------------ Clients
    cl = wb.create_sheet("Clients")
    S.setup_sheet(cl, "Clients", "Who you work for", {"B": 24, "C": 18, "D": 28, "E": 36, "F": 13},
                  band_to_col=6)
    S.nav_links(cl, 5, 2, [("< Start Here", "Start Here"), ("Time Log", "Time Log")])
    S.header_row(cl, 6, 2, ["Client", "Contact", "Email", "Address", "Hourly rate"])
    S.input_range(cl, f"B7:E{6 + CLIENTS}")
    S.input_range(cl, f"F7:F{6 + CLIENTS}", S.FMT_MONEY, S.RIGHT)
    for i, row in enumerate(CLIENT_ROWS):
        for j, v in enumerate(row):
            if v is not None:
                cl.cell(7 + i, 2 + j, v)
    ctx.name(cl, "cl_Names", f"B7:B{6 + CLIENTS}")
    ctx.name(cl, "cl_Table", f"B7:F{6 + CLIENTS}")
    ctx.name(cl, "cl_Rate", f"F7:F{6 + CLIENTS}")
    ctx.sample(cl, "Clients", f"B7:F{6 + CLIENTS}")
    S.note(cl, 5, 5, "Blank hourly rate = default rate from Settings.")
    S.protect(cl)

    # ------------------------------------------------------------ Time Log
    tl = wb.create_sheet("Time Log")
    widths = {"B": 11, "C": 20, "D": 18, "E": 28, "F": 9, "G": 9, "H": 8, "I": 9, "J": 10,
              "K": 10, "L": 12, "M": 11, "N": 10}
    S.setup_sheet(tl, "Time Log", "Every hour you work", widths, band_to_col=14)
    S.nav_links(tl, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice")])
    entry_panel(ctx, tl, 6, 3, [("Client", "tl_inClient", None, None), ("Project", "tl_inProject", None, None),
                                ("Task", "tl_inTask", None, None), ("Started", "tl_inStart", "h:mm AM/PM", None)],
                "StartTimer", "Start Timer", title="Timer",
                hint="Type each entry in the next empty row: start and end times, or the hours.")
    if ctx.macro:
        S.list_validation(tl, "C8", "=cl_Names")
        ctx.button(tl, "I7:J8", "StopTimer", "Stop Timer", secondary=True)
    S.header_row(tl, HDR, 2, ["Date", "Client", "Project", "Task", "Start", "End", "Hours",
                              "Billable", "Rate override", "Billed hours", "Amount",
                              "Invoice #", "Status"], height=32)
    S.input_range(tl, f"B{L0}:B{L1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(tl, f"C{L0}:E{L1}")
    S.input_range(tl, f"F{L0}:G{L1}", "h:mm", S.CENTER)
    S.input_range(tl, f"H{L0}:H{L1}", "0.00", S.CENTER)
    S.input_range(tl, f"I{L0}:I{L1}", None, S.CENTER)
    S.input_range(tl, f"J{L0}:J{L1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(tl, f"M{L0}:M{L1}", None, S.CENTER)
    for r in range(L0, L1 + 1):
        raw = f'IF(AND(ISNUMBER(F{r}),ISNUMBER(G{r})),MOD(G{r}-F{r},1)*24,N(H{r}))'
        tl.cell(r, 11, f'=IF(B{r}="","",IF(ft_Round>0,CEILING({raw}*60,ft_Round)/60,{raw}))')
        rate = (f'IF(ISNUMBER(J{r}),J{r},IFERROR(IF(N(INDEX(cl_Rate,MATCH(C{r},cl_Names,0)))>0,'
                f'INDEX(cl_Rate,MATCH(C{r},cl_Names,0)),ft_Rate),ft_Rate))')
        tl.cell(r, 12, f'=IF(OR(B{r}="",I{r}="No"),"",ROUND(K{r}*{rate},2))')
        tl.cell(r, 14, f'=IF(B{r}="","",IF(I{r}="No","Not billable",IF(M{r}<>"","Billed","Unbilled")))')
    S.calc_range(tl, f"K{L0}:K{L1}", "0.00", S.CENTER)
    S.calc_range(tl, f"L{L0}:L{L1}", S.FMT_MONEY, S.RIGHT)
    S.calc_range(tl, f"N{L0}:N{L1}", None, S.CENTER)
    for stt, fc in (("Unbilled", S.WARN), ("Billed", S.GOOD), ("Not billable", S.MUTED)):
        tl.conditional_formatting.add(f"N{L0}:N{L1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc)))
    S.list_validation(tl, f"C{L0}:C{L1}", "=cl_Names")
    S.list_validation(tl, f"I{L0}:I{L1}", '"Yes,No"')
    S.date_validation(tl, f"B{L0}:B{L1}")
    for name, c in (("tl_Date", "B"), ("tl_Client", "C"), ("tl_Project", "D"), ("tl_Task", "E"),
                    ("tl_Hours", "K"), ("tl_Amount", "L"), ("tl_Inv", "M"), ("tl_Status", "N"),
                    ("tl_Billable", "I")):
        ctx.name(tl, name, f"{c}{L0}:{c}{L1}")
    ctx.name(tl, "tl_Data", f"B{L0}:J{L1}")
    ctx.sample(tl, "Log1", f"B{L0}:J{L1}")
    ctx.sample(tl, "Log2", f"M{L0}:M{L1}")
    # sample: weekdays of the last 10 weeks; older entries already billed
    rows = []
    d = today - timedelta(days=70)
    while d <= today:
        if d.weekday() < 5:
            for client in rnd.sample(list(WORK), k=rnd.choice([1, 2, 2, 3])):
                proj, task = rnd.choice(WORK[client])
                start_h = rnd.choice([8.5, 9, 10, 13, 14, 15.5])
                dur = rnd.choice([0.75, 1, 1.5, 2, 2.5, 3])
                st_t = time(int(start_h), int((start_h % 1) * 60))
                en = (datetime.combine(d, st_t) + timedelta(hours=dur)).time()
                billable = "No" if "meeting" in task.lower() and rnd.random() < 0.5 else "Yes"
                rows.append((d, client, proj, task, st_t, en, billable))
        d += timedelta(days=1)
    rows.sort()
    cutoff = today - timedelta(days=today.day + 0)
    month_start = date(today.year, today.month, 1)
    prev_start = (month_start - timedelta(days=1)).replace(day=1)
    inv_of = {}
    for i, (d, client, proj, task, st_t, en, billable) in enumerate(rows[:LOG]):
        r = L0 + i
        for j, v in enumerate([d, client, proj, task, st_t, en, None, billable]):
            if v is not None:
                tl.cell(r, 2 + j, v)
        if billable == "Yes" and d < prev_start:
            key = (client, d.month)
            inv_of.setdefault(key, None)
            tl.cell(r, 13, f"RC-{1000 + list(inv_of).index(key) + 1}")
    tl.freeze_panes = f"C{L0}"
    tl.auto_filter.ref = f"B{HDR}:N{L1}"
    S.print_setup(tl, f"A1:N{L0 + 40}", landscape=True, repeat_rows=f"{HDR}:{HDR}")

    # ------------------------------------------------------------ Invoice
    iv = wb.create_sheet("Invoice")
    S.setup_sheet(iv, "", "", {"B": 12, "C": 20, "D": 28, "E": 9, "F": 11, "G": 16, "H": 2.5,
                               "I": 14, "J": 14}, band_to_col=7)
    iv["B2"] = "=ft_Biz"
    iv["B2"].font = S.serif(22, False, S.INK)
    iv["B3"] = '=ft_Contact&"  ·  "&ft_Addr'
    iv["B3"].font = S.font(9, color=S.MUTED)
    iv["G2"] = "INVOICE"
    iv["G2"].font = S.serif(26, False, S.ACCENT)
    iv["G2"].alignment = Alignment(horizontal="right", vertical="bottom")
    S.nav_links(iv, 5, 9, [("Invoices", "Invoices")])
    ctx.button(iv, "I7:J8", "SaveInvoice", "Save Invoice")
    S.style_label(iv.cell(6, 2, "BILL TO"), bold=True, color=S.ACCENT_DARK)
    iv.merge_cells("B7:D7")
    S.style_input(iv["B7"])
    iv["B7"].font = S.font(11, True, S.INPUT_FONT)
    for c in "CD":
        iv[f"{c}7"].border = S.INPUT_BOX
    iv["B7"] = CLIENT_ROWS[0][0]
    S.list_validation(iv, "B7", "=cl_Names")
    ctx.name(iv, "iv_Client", "B7")
    for rr, k in ((8, 2), (9, 3), (10, 4)):
        iv.cell(rr, 2, f'=IFERROR(INDEX(cl_Table,MATCH($B$7,cl_Names,0),{k})&"","")').font = S.font(10)
    meta = [(6, "Invoice #", '=ft_Prefix&TEXT(ft_NextNo,"0000")', None, "iv_No", False),
            (7, "Date", today, S.FMT_DATE, "iv_Date", True),
            (8, "Due", '=IF(G7="","",G7+ft_Terms)', S.FMT_DATE, "iv_Due", False),
            (9, "Work from", prev_start, S.FMT_DATE, "iv_From", True),
            (10, "Work to", month_start - timedelta(days=1), S.FMT_DATE, "iv_To", True)]
    for rr, label, v, fmt, name, inp in meta:
        S.style_label(iv.cell(rr, 6, label), bold=True, align=S.RIGHT)
        c = iv.cell(rr, 7, v)
        (S.style_input if inp else S.style_calc)(c, fmt, S.RIGHT)
        ctx.name(iv, name, f"G{rr}")
    S.date_validation(iv, "G7:G10")
    S.header_row(iv, 12, 2, ["Date", "Project", "Task", "Hours", "Rate", "Amount"])
    keys = [f'=IF(AND(C{r}=iv_Client,N{r}="Unbilled",B{r}>=iv_From,B{r}<=iv_To),B{r}+ROW()/1000000,1E9)'
            for r in range(L0, L1 + 1)]
    rank_helper(ctx, tl, 16, L0, keys, "tl_Rank")
    S.protect(tl)
    i0, i1 = 13, 12 + LINES
    for k in range(1, LINES + 1):
        r = 12 + k
        g = f"SMALL(tl_Rank,{k})>=1E9"
        mt = f"MATCH(SMALL(tl_Rank,{k}),tl_Rank,0)"
        iv.cell(r, 2, f'=IF({g},"",INDEX(tl_Date,{mt}))')
        iv.cell(r, 3, f'=IF({g},"",INDEX(tl_Project,{mt})&"")')
        iv.cell(r, 4, f'=IF({g},"",INDEX(tl_Task,{mt})&"")')
        iv.cell(r, 5, f'=IF({g},"",INDEX(tl_Hours,{mt}))')
        iv.cell(r, 7, f'=IF({g},"",INDEX(tl_Amount,{mt}))')
        iv.cell(r, 6, f'=IF(OR(E{r}="",N(E{r})=0),"",G{r}/E{r})')
        S.style_calc(iv.cell(r, 2), "m/d", S.CENTER)
        S.style_calc(iv.cell(r, 3))
        S.style_calc(iv.cell(r, 4))
        S.style_calc(iv.cell(r, 5), "0.00", S.CENTER)
        S.style_calc(iv.cell(r, 6), S.FMT_MONEY, S.RIGHT)
        S.style_calc(iv.cell(r, 7), S.FMT_MONEY, S.RIGHT)
        iv.row_dimensions[r].height = 16
    t = i1 + 2
    count_all = f'COUNTIFS(tl_Client,iv_Client,tl_Status,"Unbilled",tl_Date,">="&iv_From,tl_Date,"<="&iv_To)'
    iv.cell(i1 + 1, 2, f'=IF({count_all}>{LINES},"Note: "&{count_all}-{LINES}&" more entries: '
                       f'shorten the period and invoice them separately.","")').font = S.font(9, True, S.BAD)
    for k, (label, f, name) in enumerate([("Total hours", f"=SUM(E{i0}:E{i1})", "iv_Hours"),
                                          ("TOTAL DUE", f"=SUM(G{i0}:G{i1})", "iv_Total")]):
        r = t + k
        S.style_label(iv.cell(r, 6, label), bold=True, align=S.RIGHT)
        S.style_calc(iv.cell(r, 7, f), "0.00" if k == 0 else S.FMT_MONEY, S.RIGHT, bold=True)
        ctx.name(iv, name, f"G{r}")
    tot = iv.cell(t + 1, 7)
    tot.fill, tot.font = S.fill(S.ACCENT_LIGHT), S.serif(14, True, S.INK)
    for cc in (6, 7):
        iv.cell(t + 1, cc).border = Border(top=Side(style="medium", color=S.INK),
                                           bottom=Side(style="thin", color=S.INK))
    iv.row_dimensions[t + 1].height = 24
    S.style_label(iv.cell(t + 3, 2, "Payment"), bold=True, color=S.ACCENT_DARK)
    iv.merge_cells(start_row=t + 4, start_column=2, end_row=t + 5, end_column=7)
    iv.cell(t + 4, 2, "=ft_Pay").alignment = S.WRAP
    iv.cell(t + 4, 2).font = S.font(9)
    iv.merge_cells(start_row=t + 7, start_column=2, end_row=t + 7, end_column=7)
    iv.cell(t + 7, 2, "Thank you!").font = S.serif(11, False, S.ACCENT_DARK, italic=True)
    iv.cell(t + 7, 2).alignment = S.CENTER
    S.print_setup(iv, f"A1:H{t + 8}")
    S.protect(iv)

    # ------------------------------------------------------------ Invoices register
    rg = wb.create_sheet("Invoices")
    S.setup_sheet(rg, "Invoices", "Every invoice you send", {"B": 11, "C": 11, "D": 22, "E": 11,
                  "F": 9, "G": 12, "H": 10, "I": 11, "J": 10}, band_to_col=10)
    S.nav_links(rg, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice")])
    if ctx.macro:
        ctx.button(rg, "I5:J5", "MarkPaid", "Mark Paid")
    S.header_row(rg, 7, 2, ["Invoice #", "Date", "Client", "Due", "Hours", "Amount", "Status",
                            "Paid on", "Days late"], height=28)
    g0, g1 = 8, 7 + REG
    S.input_range(rg, f"B{g0}:B{g1}", None, S.CENTER)
    S.input_range(rg, f"C{g0}:C{g1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(rg, f"D{g0}:D{g1}")
    S.input_range(rg, f"E{g0}:E{g1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(rg, f"F{g0}:F{g1}", "0.00", S.CENTER)
    S.input_range(rg, f"G{g0}:G{g1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(rg, f"H{g0}:H{g1}", None, S.CENTER)
    S.input_range(rg, f"I{g0}:I{g1}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(g0, g1 + 1):
        rg.cell(r, 10, f'=IF(OR(B{r}="",H{r}<>"Unpaid",E{r}=""),"",MAX(0,TODAY()-E{r}))')
    S.calc_range(rg, f"J{g0}:J{g1}", '0;-0;"-"', S.CENTER)
    S.list_validation(rg, f"H{g0}:H{g1}", '"Unpaid,Paid"')
    rg.conditional_formatting.add(f"H{g0}:H{g1}", CellIsRule(operator="equal", formula=['"Paid"'],
                                                             font=S.font(10, True, S.GOOD)))
    rg.conditional_formatting.add(f"J{g0}:J{g1}", FormulaRule(
        formula=[f"AND(ISNUMBER(J{g0}),J{g0}>0)"], font=S.font(10, True, S.BAD), fill=S.fill(S.BAD_LIGHT)))
    for name, c in (("rg_No", "B"), ("rg_Date", "C"), ("rg_Client", "D"), ("rg_Amount", "G"),
                    ("rg_Status", "H"), ("rg_Late", "J")):
        ctx.name(rg, name, f"{c}{g0}:{c}{g1}")
    ctx.name(rg, "rg_Data", f"B{g0}:I{g1}")
    ctx.sample(rg, "Register", f"B{g0}:I{g1}")
    # register rows for the sample's billed hours
    billed = {}
    for i, (d, client, *_rest) in enumerate(rows[:LOG]):
        inv = tl.cell(L0 + i, 13).value
        if inv:
            billed.setdefault(inv, [client, d, 0.0])
            st_t, en = _rest[2], _rest[3]
            h = (datetime.combine(d, en) - datetime.combine(d, st_t)).seconds / 3600
            billed[inv][2] += h
    rates = {c[0]: (c[4] or 90) for c in CLIENT_ROWS}
    for k, (inv, (client, d, h)) in enumerate(sorted(billed.items())):
        r = g0 + k
        inv_date = date(d.year, d.month, 28) + timedelta(days=5)
        inv_date = inv_date.replace(day=1)
        paid = inv_date + timedelta(days=rnd.randint(5, 20))
        status = "Paid" if paid < today - timedelta(days=3) and k < len(billed) - 2 else "Unpaid"
        vals = [inv, inv_date, client, inv_date + timedelta(days=14), round(h, 2),
                round(h * rates[client], 2), status, paid if status == "Paid" else None]
        for j, v in enumerate(vals):
            if v is not None:
                rg.cell(r, 2 + j, v)
    st["C14"] = 1001 + len(billed)
    rg.freeze_panes = f"C{g0}"
    S.protect(rg)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Freelance Dashboard", "", [("< Start Here", "Start Here"),
                         ("Time Log", "Time Log"), ("Invoice", "Invoice")], index=1)
    db["B3"] = '=ft_Biz&"   |   "&TEXT(TODAY(),"mmmm d, yyyy")'
    m0 = 'DATE(YEAR(TODAY()),MONTH(TODAY()),1)'
    y0 = 'DATE(YEAR(TODAY()),1,1)'
    kpi_row(db, 7, [("Hours this month", f'=SUMIFS(tl_Hours,tl_Date,">="&{m0})', "0.0"),
                    ("Billable share (month)", f'=IFERROR(SUMIFS(tl_Hours,tl_Date,">="&{m0},tl_Billable,"Yes")'
                                               f'/SUMIFS(tl_Hours,tl_Date,">="&{m0}),0)', S.FMT_PCT),
                    ("Unbilled work", '=SUMIFS(tl_Amount,tl_Status,"Unbilled")', S.FMT_MONEY0),
                    ("Outstanding invoices", '=SUMIFS(rg_Amount,rg_Status,"Unpaid")', S.FMT_MONEY0)])
    db.cell(8, 8).font = S.serif(20, False, S.WARN)
    kpi_row(db, 10, [("Invoiced this year", f'=SUMIFS(rg_Amount,rg_Date,">="&{y0})', S.FMT_MONEY0),
                     ("Paid this year", f'=SUMIFS(rg_Amount,rg_Date,">="&{y0},rg_Status,"Paid")', S.FMT_MONEY0),
                     ("Hours this year", f'=SUMIFS(tl_Hours,tl_Date,">="&{y0})', "#,##0"),
                     ("Effective hourly rate", f'=IFERROR((SUMIFS(tl_Amount,tl_Date,">="&{y0}))'
                                               f'/SUMIFS(tl_Hours,tl_Date,">="&{y0}),0)', S.FMT_MONEY)])
    S.section(db, 13, 2, "This month by client", span=5)
    S.header_row(db, 14, 2, ["Client", "", "Hours", "Value", "Unbilled"])
    db.merge_cells("B14:C14")
    for k in range(8):
        r = 15 + k
        db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        db.cell(r, 2, f'=IF(Clients!B{7 + k}="","",Clients!B{7 + k})')
        db.cell(r, 4, f'=IF(B{r}="","",SUMIFS(tl_Hours,tl_Client,B{r},tl_Date,">="&{m0}))')
        db.cell(r, 5, f'=IF(B{r}="","",SUMIFS(tl_Amount,tl_Client,B{r},tl_Date,">="&{m0}))')
        db.cell(r, 6, f'=IF(B{r}="","",SUMIFS(tl_Amount,tl_Client,B{r},tl_Status,"Unbilled"))')
        S.style_calc(db.cell(r, 2))
        S.style_calc(db.cell(r, 3))
        S.style_calc(db.cell(r, 4), "0.0", S.CENTER)
        S.style_calc(db.cell(r, 5), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 6), S.FMT_MONEY0, S.RIGHT)
    S.section(db, 13, 8, "Hours per week", span=3)
    S.header_row(db, 14, 8, ["Week of", "Hours", "Billable"])
    for k in range(10):
        r = 15 + k
        db.cell(r, 8, f"=TODAY()-WEEKDAY(TODAY(),3)-7*{9 - k}")
        db.cell(r, 9, f'=SUMIFS(tl_Hours,tl_Date,">="&H{r},tl_Date,"<"&H{r}+7)')
        db.cell(r, 10, f'=SUMIFS(tl_Hours,tl_Date,">="&H{r},tl_Date,"<"&H{r}+7,tl_Billable,"Yes")')
        S.style_calc(db.cell(r, 8), "mmm d", S.CENTER)
        S.style_calc(db.cell(r, 9), "0.0", S.CENTER)
        S.style_calc(db.cell(r, 10), "0.0", S.CENTER)
        db.row_dimensions[r].height = 16
    bar_chart(db, "B27", "Hours per week (last 10 weeks)",
              Reference(db, min_col=9, max_col=10, min_row=14, max_row=24),
              Reference(db, min_col=8, min_row=15, max_row=24), [S.ACCENT_MID, S.ACCENT],
              width=29.5, height=6.8)
    S.print_setup(db, "A1:N41", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Time Log", "Invoice", "Invoices",
                                  "Clients", "Settings"]]
