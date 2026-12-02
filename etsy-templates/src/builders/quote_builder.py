"""#8 Quote & Estimate Builder: catalog with cost and markup, printable quote with
deposit and acceptance block, quotes log with win rate and margin."""
from __future__ import annotations

import random
from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Side

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             kpi_row)

LINES = 15
CLIENTS = 150
ITEMS = 200
LOG = 500
STATUSES = ["Draft", "Sent", "Accepted", "Declined"]

SPEC = TemplateSpec(
    slug="quote-builder",
    name="Quote and Estimate Builder",
    tagline="Professional quotes with consistent margins, deposits and a win-rate tracker",
    what_it_does=[
        "Price list with your cost and markup: every quote keeps the margin you want.",
        "Printable quote with validity date, tax, discount, deposit and an acceptance block.",
        "Internal margin check beside the quote (it does not print).",
        "Quotes log and dashboard: value quoted, accepted, win rate and average margin.",
    ],
    steps=[
        "Settings: business details, quote prefix, validity days, tax rate and deposit %.",
        "Price List: your products and services with cost and markup (or a fixed price).",
        "Clients: the people and companies you quote.",
        "Quote: pick the client and items, set quantities. Check the margin on the right.",
        "Quotes Log: update the status when the client accepts or declines.",
    ],
    macros=[
        ("Save Quote", "records the quote in the log, saves it as a PDF, moves to the next "
                       "number and clears the form."),
        ("New Quote", "clears the form without saving."),
        ("Accepted / Declined", "on the Quotes Log, closes the selected quote with today's "
                                "date."),
        ("Clear Sample Data", "removes the example clients, price list and quotes."),
    ],
    xlsx_notes=[
        "Quote number: change 'Next quote number' in Settings after each quote.",
        "PDF: File > Save As > PDF with the Quote sheet selected.",
        "Log: type one row per quote, including its status.",
    ],
    faq=[
        ("Markup or margin?", "Markup is added to cost (cost $100 + 50% markup = $150 price). "
         "Margin is profit as a share of price ($50 / $150 = 33%). The quote shows both."),
        ("Can I set a fixed price instead?", "Yes: type it in 'Fixed price' on the Price List; "
         "it overrides cost + markup."),
        ("When does a quote expire?", "Sent quotes past their 'Valid until' date are flagged "
         "Expired on the log."),
        ("Can I add my logo?", "Unprotect the Quote sheet (Review > Unprotect Sheet) and insert "
         "it in the header area."),
    ],
    capacity=[f"{LINES} lines per quote", f"{CLIENTS} clients", f"{ITEMS} price-list items",
              f"{LOG} quotes in the log"],
    vba_modules=["modQuote.bas"],
    nav=[("Quote", "Quote"), ("Quotes Log", "Quotes Log"), ("Dashboard", "Dashboard"),
         ("Price List", "Price List"), ("Clients", "Clients"), ("Settings", "Settings")],
)

CLIENT_ROWS = [
    ("Harbor Coffee Co.", "Jamie Fox", "12 Pier St", "Seattle, WA 98101", "jamie@harbor.example"),
    ("Summit Law Group", "Taylor Reed", "400 Main St, Floor 3", "Denver, CO 80202", "taylor@summit.example"),
    ("Maple Street Clinic", "Robin Hale", "77 Maple St", "Columbus, OH 43215", "robin@maple.example"),
    ("Brightside Tutoring", "Casey Wu", "15 Grove Ave", "Oakland, CA 94610", "casey@brightside.example"),
    ("Green Leaf Landscaping", "Pat Moreno", "901 Valley Rd", "Boise, ID 83702", "pat@greenleaf.example"),
]
PRICE_ROWS = [  # item, description, unit, cost, markup, fixed, taxable
    ("Interior painting", "Walls and trim, two coats, premium paint", "sq ft", 1.60, 0.75, None, "No"),
    ("Drywall repair", "Patch, tape, mud and sand", "hour", 38, 0.60, None, "No"),
    ("Cabinet refinishing", "Doors and frames, sprayed finish", "door", 45, 0.80, None, "No"),
    ("Paint (gallon)", "Premium interior paint", "gallon", 32, 0.35, None, "Yes"),
    ("Primer (gallon)", "Stain-blocking primer", "gallon", 24, 0.35, None, "Yes"),
    ("Furniture moving", "Move and cover furniture", "room", 30, 1.00, None, "No"),
    ("Site cleanup", "Daily cleanup and final clean", "job", 60, 0.0, 150, "No"),
    ("Exterior trim", "Scrape, prime and paint exterior trim", "lin ft", 2.10, 0.70, None, "No"),
    ("Pressure washing", "House exterior or deck", "sq ft", 0.12, 1.20, None, "No"),
    ("Color consultation", "In-home color selection session", "session", 0, 0, 95, "No"),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(8)
    today = date.today()

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Business details and quote defaults",
                  {"B": 30, "C": 46, "D": 4, "E": 44}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Quote", "Quote")])
    rows = [("Business name", "Fresh Coat Painting Co.", "qs_Biz", None),
            ("Address", "210 Oak Ave, Columbus, OH 43215", "qs_Addr", None),
            ("Email / phone", "hello@freshcoat.example  ·  (614) 555-0177", "qs_Contact", None),
            ("License / website", "License #OH-48213  ·  freshcoat.example", "qs_Web", None),
            (None, None, None, None),
            ("Quote number prefix", "Q-", "qs_Prefix", None),
            ("Next quote number", 1, "qs_NextNo", "0"),
            ("Quote valid for (days)", 30, "qs_Valid", "0"),
            ("Sales tax rate", 0.0725, "qs_Tax", "0.00%"),
            ("Deposit required", 0.30, "qs_Deposit", "0%"),
            (None, None, None, None),
            ("Terms", "Prices include labor and materials listed. A deposit confirms your "
             "start date; the balance is due on completion. Changes to the scope are quoted "
             "separately.", "qs_Terms", None),
            ("Closing note", "Thank you for the opportunity to quote this project.", "qs_Footer", None)]
    r = 7
    for label, v, name, fmt in rows:
        if label:
            S.style_label(st.cell(r, 2, label), bold=True)
            c = st.cell(r, 3, v)
            S.style_input(c, fmt)
            if name == "qs_Terms":
                c.alignment = S.WRAP
                st.row_dimensions[r].height = 48
            ctx.name(st, name, f"C{r}")
        r += 1
    S.number_validation(st, "C13:C14", "whole", 0, 999999, "Enter a whole number.")
    S.number_validation(st, "C15:C16", "decimal", 0, 1, "Enter a percentage.")
    S.note(st, 13, 5, "Increases by 1 each time you click Save Quote.")
    S.protect(st)

    # ------------------------------------------------------------ Clients
    cl = wb.create_sheet("Clients")
    S.setup_sheet(cl, "Clients", "Who you quote", {"B": 28, "C": 20, "D": 28, "E": 24, "F": 30},
                  band_to_col=6)
    S.nav_links(cl, 5, 2, [("< Start Here", "Start Here"), ("Quote", "Quote")])
    S.header_row(cl, 6, 2, ["Client", "Contact", "Address", "City, State ZIP", "Email"])
    S.input_range(cl, f"B7:F{6 + CLIENTS}")
    for i, row in enumerate(CLIENT_ROWS):
        for j, v in enumerate(row):
            cl.cell(7 + i, 2 + j, v)
    ctx.name(cl, "cl_Names", f"B7:B{6 + CLIENTS}")
    ctx.name(cl, "cl_Table", f"B7:F{6 + CLIENTS}")
    ctx.sample(cl, "Clients", f"B7:F{6 + CLIENTS}")
    S.protect(cl)

    # ------------------------------------------------------------ Price List
    pl = wb.create_sheet("Price List")
    S.setup_sheet(pl, "Price List", "Cost + markup = price (or a fixed price)", {
        "B": 24, "C": 38, "D": 9, "E": 11, "F": 10, "G": 11, "H": 9, "I": 12, "J": 10},
        band_to_col=10)
    S.nav_links(pl, 5, 2, [("< Start Here", "Start Here"), ("Quote", "Quote")])
    S.header_row(pl, 6, 2, ["Item", "Description", "Unit", "Unit cost", "Markup", "Fixed price",
                            "Taxable", "Price", "Margin"], height=28)
    p0, p1 = 7, 6 + ITEMS
    S.input_range(pl, f"B{p0}:D{p1}")
    S.input_range(pl, f"E{p0}:E{p1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(pl, f"F{p0}:F{p1}", "0%", S.CENTER)
    S.input_range(pl, f"G{p0}:G{p1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(pl, f"H{p0}:H{p1}", None, S.CENTER)
    for r in range(p0, p1 + 1):
        pl.cell(r, 9, f'=IF(B{r}="","",IF(ISNUMBER(G{r}),G{r},ROUND(N(E{r})*(1+N(F{r})),2)))')
        pl.cell(r, 10, f'=IF(OR(B{r}="",N(I{r})=0),"",(I{r}-N(E{r}))/I{r})')
    S.calc_range(pl, f"I{p0}:I{p1}", S.FMT_MONEY, S.RIGHT)
    S.calc_range(pl, f"J{p0}:J{p1}", S.FMT_PCT, S.CENTER)
    for r in range(p0, p1 + 1):
        pl.cell(r, 9).font = S.font(10, True)
    pl.conditional_formatting.add(f"J{p0}:J{p1}", FormulaRule(
        formula=[f"AND(ISNUMBER(J{p0}),J{p0}<0.2)"], font=S.font(10, True, S.BAD)))
    S.list_validation(pl, f"H{p0}:H{p1}", '"Yes,No"')
    for i, (item, desc, unit, cost, mk, fixed, tx) in enumerate(PRICE_ROWS):
        for j, v in enumerate([item, desc, unit, cost, mk, fixed, tx]):
            if v is not None:
                pl.cell(p0 + i, 2 + j, v)
    for name, c in (("pl_Items", "B"), ("pl_Desc", "C"), ("pl_Unit", "D"), ("pl_Cost", "E"),
                    ("pl_Taxable", "H"), ("pl_Price", "I")):
        ctx.name(pl, name, f"{c}{p0}:{c}{p1}")
    ctx.sample(pl, "Prices", f"B{p0}:H{p1}")
    S.note(pl, 5, 6, "Margin below 20% turns red. Item names must be unique.")
    pl.freeze_panes = f"C{p0}"
    S.protect(pl)

    # ------------------------------------------------------------ Quote
    q = wb.create_sheet("Quote")
    S.setup_sheet(q, "", "", {"B": 22, "C": 38, "D": 8, "E": 8, "F": 13, "G": 17, "H": 2.5,
                              "I": 3, "J": 16, "K": 14}, band_to_col=7)
    q["B2"] = "=qs_Biz"
    q["B2"].font = S.serif(22, False, S.INK)
    q["B3"] = '=qs_Addr&"  ·  "&qs_Contact'
    q["B3"].font = S.font(9, color=S.MUTED)
    q["G2"] = "QUOTE"
    q["G2"].font = S.serif(26, False, S.ACCENT)
    q["G2"].alignment = Alignment(horizontal="right", vertical="bottom")
    q["G3"] = "=qs_Web"
    q["G3"].font = S.font(9, color=S.MUTED)
    q["G3"].alignment = Alignment(horizontal="right")
    S.nav_links(q, 5, 10, [("Quotes Log", "Quotes Log")])
    ctx.button(q, "J7:K8", "SaveQuote", "Save Quote")
    ctx.button(q, "J10:K11", "NewQuote", "New Quote", secondary=True)

    S.style_label(q.cell(6, 2, "PREPARED FOR"), bold=True, color=S.ACCENT_DARK)
    q.merge_cells("B7:C7")
    S.style_input(q["B7"])
    q["B7"].font = S.font(11, True, S.INPUT_FONT)
    q["C7"].border = S.INPUT_BOX
    S.list_validation(q, "B7", "=cl_Names", prompt="Pick a client from the Clients sheet.")
    ctx.name(q, "q_Client", "B7")
    for r, c in ((8, 2), (9, 3), (10, 4), (11, 5)):
        q.cell(r, 2, f'=IF($B$7="","",IFERROR(INDEX(cl_Table,MATCH($B$7,cl_Names,0),{c})&"",""))')
        q.cell(r, 2).font = S.font(10)
    meta = [(6, "Quote #", '=qs_Prefix&TEXT(qs_NextNo,"0000")', None, "q_No", False),
            (7, "Date", today, S.FMT_DATE, "q_Date", True),
            (8, "Valid until", '=IF(G7="","",G7+qs_Valid)', S.FMT_DATE, "q_Valid", False)]
    for r, label, v, fmt, name, inp in meta:
        S.style_label(q.cell(r, 6, label), bold=True, align=S.RIGHT)
        c = q.cell(r, 7, v)
        (S.style_input if inp else S.style_calc)(c, fmt, S.RIGHT)
        ctx.name(q, name, f"G{r}")
    q["G6"].font = S.font(10, True)
    S.style_label(q.cell(12, 2, "PROJECT"), bold=True, color=S.ACCENT_DARK)
    q.merge_cells("C12:G12")
    S.style_input(q["C12"], align=S.LEFT)
    for cc in range(4, 8):
        q.cell(12, cc).border = S.INPUT_BOX
    q["C12"] = "Interior repaint: living room and hallway"
    ctx.name(q, "q_Project", "C12")
    q.row_dimensions[12].height = 20
    S.date_validation(q, "G7")

    S.header_row(q, 13, 2, ["Item", "Description", "Qty", "Unit", "Unit price", "Amount"])
    l0, l1 = 14, 13 + LINES
    for r in range(l0, l1 + 1):
        S.style_input(q.cell(r, 2))
        lk = f'INDEX({{n}},MATCH(B{r},pl_Items,0))'
        q.cell(r, 3, f'=IF(B{r}="","",IFERROR({lk.format(n="pl_Desc")}&"",""))')
        S.style_input(q.cell(r, 4), "#,##0.##", S.CENTER)
        q.cell(r, 5, f'=IF(B{r}="","",IFERROR({lk.format(n="pl_Unit")}&"",""))')
        q.cell(r, 6, f'=IF(B{r}="","",IFERROR({lk.format(n="pl_Price")},0))')
        q.cell(r, 7, f'=IF(OR(B{r}="",D{r}=""),"",ROUND(D{r}*F{r},2))')
        q.cell(r, 12, f'=IF(G{r}="","",D{r}*IFERROR({lk.format(n="pl_Cost")},0))')
        S.style_calc(q.cell(r, 3))
        S.style_calc(q.cell(r, 5), None, S.CENTER)
        S.style_calc(q.cell(r, 6), S.FMT_MONEY, S.RIGHT)
        S.style_calc(q.cell(r, 7), S.FMT_MONEY, S.RIGHT)
        q.cell(r, 12).font = S.font(8, color=S.WHITE)
    S.list_validation(q, f"B{l0}:B{l1}", "=pl_Items", prompt="Pick an item from the Price List.")
    S.number_validation(q, f"D{l0}:D{l1}", "decimal", 0, None, "Enter a quantity.")
    ctx.name(q, "q_Items", f"B{l0}:B{l1}")
    ctx.name(q, "q_Qty", f"D{l0}:D{l1}")
    ctx.name(q, "q_Amounts", f"G{l0}:G{l1}")
    ctx.name(q, "q_Costs", f"L{l0}:L{l1}")
    q.column_dimensions["L"].hidden = True

    t = l1 + 2
    taxable = (f"SUMPRODUCT(--(COUNTIFS(pl_Items,B{l0}:B{l1},pl_Taxable,\"Yes\")>0),G{l0}:G{l1})")
    totals = [("Subtotal", f"=SUM(G{l0}:G{l1})", False, "q_Subtotal"),
              ("Discount", None, True, "q_Discount"),
              ('="Tax ("&TEXT(qs_Tax,"0.00%")&")"',
               f"=IF(G{t}=0,0,ROUND({taxable}*(1-G{t + 1}/G{t})*qs_Tax,2))", False, "q_Tax"),
              ("TOTAL", f"=G{t}-G{t + 1}+G{t + 2}", False, "q_Total"),
              ('="Deposit to book ("&TEXT(qs_Deposit,"0%")&")"', f"=ROUND(G{t + 3}*qs_Deposit,2)",
               False, "q_DepositAmt")]
    for i, (label, f, inp, name) in enumerate(totals):
        r = t + i
        S.style_label(q.cell(r, 6, label), bold=True, align=S.RIGHT)
        c = q.cell(r, 7, f if f else 0)
        (S.style_input if inp else S.style_calc)(c, S.FMT_MONEY, S.RIGHT)
        ctx.name(q, name, f"G{r}")
    S.number_validation(q, f"G{t + 1}", "decimal", 0, None, "Enter a discount amount.")
    tot = q.cell(t + 3, 7)
    tot.fill, tot.font = S.fill(S.ACCENT_LIGHT), S.serif(14, True, S.INK)
    for cc in (6, 7):
        q.cell(t + 3, cc).border = Border(top=Side(style="medium", color=S.INK),
                                          bottom=Side(style="thin", color=S.INK))
    q.row_dimensions[t + 3].height = 24
    S.style_label(q.cell(t, 2, "Notes"), bold=True, color=S.ACCENT_DARK)
    q.merge_cells(start_row=t + 1, start_column=2, end_row=t + 4, end_column=4)
    S.style_input(q.cell(t + 1, 2), align=S.WRAP)
    for rr in range(t + 1, t + 5):
        for cc in (2, 3, 4):
            q.cell(rr, cc).border = S.INPUT_BOX
    ctx.name(q, "q_Notes", f"B{t + 1}")
    q.cell(t + 1, 2, "Includes surface prep and two coats. Ceilings not included.")

    p = t + 6
    S.style_label(q.cell(p, 2, "Terms"), bold=True, color=S.ACCENT_DARK)
    q.merge_cells(start_row=p + 1, start_column=2, end_row=p + 2, end_column=7)
    q.cell(p + 1, 2, "=qs_Terms").alignment = S.WRAP
    q.cell(p + 1, 2).font = S.font(9)
    a = p + 4
    S.style_label(q.cell(a, 2, "Acceptance"), bold=True, color=S.ACCENT_DARK)
    for i, label in enumerate(["Signature", "Name", "Date"]):
        r = a + 1 + i
        q.row_dimensions[r].height = 26
        S.style_label(q.cell(r, 2, label), color=S.MUTED)
        q.cell(r, 2).alignment = Alignment(vertical="bottom", indent=1)
        for cc in (3, 4):
            q.cell(r, cc).border = Border(bottom=Side(style="thin", color=S.INK))
    q.merge_cells(start_row=a + 5, start_column=2, end_row=a + 5, end_column=7)
    q.cell(a + 5, 2, "=qs_Footer").font = S.serif(11, False, S.ACCENT_DARK, italic=True)
    q.cell(a + 5, 2).alignment = S.CENTER

    # internal margin panel (outside the print area)
    S.section(q, 13, 10, "Internal (not printed)", span=2)
    for i, (label, f, fmt) in enumerate([
            ("Cost", f"=SUM(L{l0}:L{l1})", S.FMT_MONEY),
            ("Profit", f"=G{t}-G{t + 1}-K14", S.FMT_MONEY),
            ("Margin", f'=IF(G{t}-G{t + 1}<=0,"",K15/(G{t}-G{t + 1}))', S.FMT_PCT)]):
        r = 14 + i
        S.style_label(q.cell(r, 10, label), bold=True)
        S.style_calc(q.cell(r, 11, f), fmt, S.RIGHT, shade=True)
    q.conditional_formatting.add("K16", FormulaRule(formula=["AND(ISNUMBER(K16),K16<0.2)"],
                                                    font=S.font(10, True, S.BAD)))
    ctx.name(q, "q_Cost", "K14")
    q.column_dimensions["K"].width = 12
    S.print_setup(q, f"A1:H{a + 6}")
    q["B7"] = CLIENT_ROWS[0][0]
    for i, (item, qty) in enumerate([("Interior painting", 820), ("Drywall repair", 3),
                                     ("Paint (gallon)", 6), ("Primer (gallon)", 2),
                                     ("Furniture moving", 2), ("Site cleanup", 1)]):
        q.cell(l0 + i, 2, item)
        q.cell(l0 + i, 4, qty)
    S.protect(q)

    # ------------------------------------------------------------ Quotes Log
    lg = wb.create_sheet("Quotes Log")
    S.setup_sheet(lg, "Quotes Log", "Every quote you send, and how it ended", {
        "B": 11, "C": 11, "D": 24, "E": 12, "F": 12, "G": 11, "H": 11, "I": 12, "J": 12,
        "K": 11, "L": 12, "M": 9, "N": 10}, band_to_col=14)
    S.nav_links(lg, 5, 2, [("< Start Here", "Start Here"), ("Quote", "Quote"),
                           ("Dashboard", "Dashboard")])
    if ctx.macro:
        ctx.button(lg, "J5:K5", "MarkAccepted", "Accepted")
        ctx.button(lg, "L5:M5", "MarkDeclined", "Declined", secondary=True)
    S.header_row(lg, 7, 2, ["Quote #", "Date", "Client", "Valid until", "Subtotal",
                            "Discount", "Tax", "Total", "Cost", "Status", "Decision date",
                            "Margin", "Flag"], height=30)
    g0, g1 = 8, 7 + LOG
    S.input_range(lg, f"B{g0}:B{g1}", None, S.CENTER)
    S.input_range(lg, f"C{g0}:C{g1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(lg, f"D{g0}:D{g1}")
    S.input_range(lg, f"E{g0}:E{g1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(lg, f"F{g0}:H{g1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(lg, f"J{g0}:J{g1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(lg, f"K{g0}:K{g1}", None, S.CENTER)
    S.input_range(lg, f"L{g0}:L{g1}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(g0, g1 + 1):
        lg.row_dimensions[r].height = 18
        lg.cell(r, 9, f'=IF(B{r}="","",N(F{r})-N(G{r})+N(H{r}))')
        lg.cell(r, 13, f'=IF(OR(B{r}="",N(F{r})-N(G{r})<=0),"",(N(F{r})-N(G{r})-N(J{r}))/(N(F{r})-N(G{r})))')
        lg.cell(r, 14, f'=IF(OR(B{r}="",E{r}=""),"",IF(AND(OR(K{r}="Sent",K{r}="Draft"),E{r}<TODAY()),"Expired",'
                       f'IF(AND(K{r}="Sent",E{r}-TODAY()<=7),"Expiring","")))')
    S.calc_range(lg, f"I{g0}:I{g1}", S.FMT_MONEY, S.RIGHT, shade=True)
    S.calc_range(lg, f"M{g0}:M{g1}", S.FMT_PCT, S.CENTER)
    S.calc_range(lg, f"N{g0}:N{g1}", None, S.CENTER)
    S.list_validation(lg, f"K{g0}:K{g1}", f'"{",".join(STATUSES)}"')
    for stt, fc in (("Accepted", S.GOOD), ("Declined", S.MUTED)):
        lg.conditional_formatting.add(f"K{g0}:K{g1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(10, True, fc)))
    for flag, fc, bg in (("Expired", S.BAD, S.BAD_LIGHT), ("Expiring", S.WARN, S.WARN_LIGHT)):
        lg.conditional_formatting.add(f"N{g0}:N{g1}", CellIsRule(
            operator="equal", formula=[f'"{flag}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    for name, c in (("lg_No", "B"), ("lg_Date", "C"), ("lg_Total", "I"), ("lg_Status", "K"),
                    ("lg_Margin", "M"), ("lg_Flag", "N")):
        ctx.name(lg, name, f"{c}{g0}:{c}{g1}")
    ctx.name(lg, "lg_Data", f"B{g0}:H{g1}")
    ctx.sample(lg, "Log1", f"B{g0}:H{g1}")
    ctx.sample(lg, "Log2", f"J{g0}:L{g1}")
    n = 1001
    d = today - timedelta(days=300)
    r = g0
    while d < today - timedelta(days=2):
        sub = round(rnd.choice([850, 1400, 2200, 3100, 4600, 6800]) * rnd.uniform(.85, 1.2), 2)
        cost = round(sub * rnd.uniform(.52, .68), 2)
        age = (today - d).days
        status = ("Sent" if age < 25 else rnd.choices(["Accepted", "Declined", "Sent"], [5, 3, 1])[0])
        vals = [f"Q-{n:04d}", d, rnd.choice(CLIENT_ROWS)[0], d + timedelta(days=30), sub, 0,
                round(sub * 0.2 * 0.0725, 2), None, cost, status,
                d + timedelta(days=rnd.randint(4, 20)) if status in ("Accepted", "Declined") else None]
        for j, v in enumerate(vals):
            if v is not None:
                lg.cell(r, 2 + j, v)
        n += 1
        r += 1
        d += timedelta(days=rnd.randint(6, 14))
    st["C13"] = n
    lg.freeze_panes = f"C{g0}"
    lg.auto_filter.ref = f"B7:N{g1}"
    S.print_setup(lg, f"A1:N{g0 + 40}", landscape=True, repeat_rows="7:7")
    S.protect(lg)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Quotes Dashboard", "", [("< Start Here", "Start Here"),
                         ("Quote", "Quote"), ("Quotes Log", "Quotes Log")], index=3)
    db["B3"] = '="Last 12 months to "&TEXT(TODAY(),"mmmm d, yyyy")'
    since = '">="&EDATE(TODAY(),-12)'
    nacc = f'COUNTIFS(lg_Status,"Accepted",lg_Date,{since})'
    ndec = f'COUNTIFS(lg_Status,"Declined",lg_Date,{since})'
    kpi_row(db, 7, [("Quotes sent", f'=COUNTIFS(lg_No,"?*",lg_Date,{since})', S.FMT_INT),
                    ("Value quoted", f"=SUMIFS(lg_Total,lg_Date,{since})", S.FMT_MONEY0),
                    ("Value accepted", f'=SUMIFS(lg_Total,lg_Status,"Accepted",lg_Date,{since})',
                     S.FMT_MONEY0),
                    ("Win rate", f"=IF({nacc}+{ndec}=0,0,{nacc}/({nacc}+{ndec}))", S.FMT_PCT)])
    kpi_row(db, 10, [("Open quotes (sent)", '=SUMIFS(lg_Total,lg_Status,"Sent",lg_Flag,"<>Expired")',
                      S.FMT_MONEY0),
                     ("Expiring within 7 days", '=COUNTIF(lg_Flag,"Expiring")', S.FMT_INT),
                     ("Avg. margin (accepted)", '=IFERROR(AVERAGEIFS(lg_Margin,lg_Status,"Accepted"),0)',
                      S.FMT_PCT),
                     ("Average quote", f'=IFERROR(B8/COUNTIFS(lg_No,"?*",lg_Date,{since}),0)'.replace("B8", "E8"),
                      S.FMT_MONEY0)])
    db.cell(11, 5).font = S.serif(20, False, S.WARN)
    S.section(db, 13, 2, "By month", span=4)
    S.header_row(db, 14, 2, ["Month", "Quoted", "Accepted", "Quotes"])
    for k in range(12):
        r = 15 + k
        db.cell(r, 2, f"=DATE(YEAR(TODAY()),MONTH(TODAY())-{11 - k},1)")
        rng = f'lg_Date,">="&B{r},lg_Date,"<"&EDATE(B{r},1)'
        db.cell(r, 3, f"=SUMIFS(lg_Total,{rng})")
        db.cell(r, 4, f'=SUMIFS(lg_Total,{rng},lg_Status,"Accepted")')
        db.cell(r, 5, f"=COUNTIFS({rng})")
        S.style_calc(db.cell(r, 2), "mmm yy", S.CENTER)
        S.style_calc(db.cell(r, 3), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 4), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 5), "0", S.CENTER)
        db.row_dimensions[r].height = 16
    S.section(db, 13, 7, "By status (all time)", span=3)
    S.header_row(db, 14, 7, ["Status", "Quotes", "Value"])
    for i, stt in enumerate(STATUSES + ["Expired"]):
        r = 15 + i
        S.style_calc(db.cell(r, 7, stt))
        if stt == "Expired":
            db.cell(r, 8, '=COUNTIF(lg_Flag,"Expired")')
            db.cell(r, 9, '=SUMIFS(lg_Total,lg_Flag,"Expired")')
        else:
            db.cell(r, 8, f'=COUNTIF(lg_Status,G{r})')
            db.cell(r, 9, f'=SUMIFS(lg_Total,lg_Status,G{r})')
        S.style_calc(db.cell(r, 8), "0", S.CENTER)
        S.style_calc(db.cell(r, 9), S.FMT_MONEY0, S.RIGHT)
    bar_chart(db, "B29", "Quoted vs. accepted by month",
              Reference(db, min_col=3, max_col=4, min_row=14, max_row=26),
              Reference(db, min_col=2, min_row=15, max_row=26), [S.ACCENT_MID, S.ACCENT],
              money=True, width=29.5, height=7)
    S.print_setup(db, "A1:N44", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Quote", "Quotes Log", "Dashboard",
                                  "Price List", "Clients", "Settings"]]
