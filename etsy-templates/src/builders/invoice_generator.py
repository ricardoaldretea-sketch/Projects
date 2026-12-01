"""#7 Invoice Generator: invoice form, customer & item lists, register, dashboard."""
from __future__ import annotations

import random
from datetime import date, timedelta

from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment

import style as S
from builders.common import BuildContext, TemplateSpec

LINES = 12
CUST_ROWS = 100
ITEM_ROWS = 200
REG_ROWS = 500

SPEC = TemplateSpec(
    slug="invoice-generator",
    name="Invoice Generator",
    tagline="Professional invoices with automatic numbering, PDF export and a paid/unpaid register",
    what_it_does=[
        "Builds a clean, printable invoice from your customer list and item catalog.",
        "Calculates subtotal, discount, sales tax (only on taxable items), shipping and total.",
        "Keeps an invoice register with due dates, paid/unpaid status and aging.",
        "Dashboard: invoiced vs. collected by month, outstanding and overdue balances.",
    ],
    steps=[
        "Settings: enter your business details, tax rate, payment terms and starting invoice number.",
        "Customers and Items: add your customers and the products/services you sell.",
        "Invoice: pick the customer, set the date, choose items and quantities.",
        "Register: every saved invoice lands here. Mark invoices Paid when the money arrives.",
        "Dashboard: pick the year to see what you invoiced, collected and what is overdue.",
    ],
    macros=[
        ("Save Invoice", "copies the invoice to the Register, saves it as a PDF, moves to the "
                         "next invoice number and clears the form."),
        ("New Invoice", "clears the form without saving."),
        ("Mark Paid", "on the Register, marks the selected invoice as Paid with today's date."),
        ("Clear Sample Data", "removes the example customers, items and invoices and resets "
                              "the invoice number to 1."),
    ],
    xlsx_notes=[
        "Invoice number: change 'Next invoice number' in Settings after each invoice.",
        "PDF: File > Save As (or Print) > PDF with the Invoice sheet selected.",
        "Register: type one row per invoice (number, date, customer, amounts, status).",
    ],
    faq=[
        ("Can I add my logo?", "Yes. Unprotect the Invoice sheet (Review > Unprotect Sheet), "
         "then Insert > Pictures and place it in the dark header band."),
        ("Can I change the currency?", "Select the money cells, Ctrl+1 > Number > Currency and "
         "pick your symbol. The formulas do not change."),
        ("An item I need is not in the list.", "Add it to the Items sheet first; it then appears "
         "in the Item dropdown on the invoice."),
        ("Can I edit an invoice I already saved?", "The PDF is final. Fix the row on the Register "
         "if needed and issue a new invoice or a credit note."),
        ("Tax applies to some items only.", "Set Taxable = No for those items on the Items sheet. "
         "Discounts reduce the taxable amount proportionally."),
    ],
    capacity=[f"{LINES} lines per invoice", f"{CUST_ROWS} customers", f"{ITEM_ROWS} items",
              f"{REG_ROWS} invoices in the Register"],
    vba_modules=["modInvoice.bas"],
    nav=[("Invoice", "Invoice"), ("Register", "Register"), ("Dashboard", "Dashboard"),
         ("Customers", "Customers"), ("Items", "Items"), ("Settings", "Settings")],
)

CUSTOMERS = [
    ("Bluebird Bakery", "Dana Ortiz", "214 Maple Ave", "Springfield, IL 62701",
     "dana@bluebirdbakery.example", "(217) 555-0142"),
    ("Northwind Dental", "Dr. Sam Patel", "88 Harbor Rd, Suite 3", "Portland, ME 04101",
     "office@northwinddental.example", "(207) 555-0188"),
    ("Cedar & Pine Realty", "Morgan Lee", "1450 Elm St", "Boise, ID 83702",
     "morgan@cedarpine.example", "(208) 555-0119"),
    ("Lakeside Yoga Studio", "Priya Nair", "9 Shoreline Dr", "Madison, WI 53703",
     "hello@lakesideyoga.example", "(608) 555-0165"),
    ("Granite Peak Builders", "Chris Novak", "3020 Industrial Pkwy", "Denver, CO 80216",
     "chris@granitepeak.example", "(303) 555-0177"),
    ("Sunny Day Pet Care", "Alex Kim", "56 Oak Ln", "Austin, TX 78704",
     "alex@sunnydaypets.example", "(512) 555-0131"),
]

ITEMS = [
    ("Logo Design", "Custom logo, 3 concepts, 2 revision rounds", 450.00, "No"),
    ("Brand Style Guide", "Colors, typography and usage rules (PDF)", 300.00, "No"),
    ("Website Page", "Design and build of one web page", 275.00, "No"),
    ("Hourly Consulting", "Consulting, billed per hour", 85.00, "No"),
    ("Business Cards (250)", "Printed business cards, 250 pcs", 49.00, "Yes"),
    ("Flyers (500)", "Full-color flyers, 500 pcs", 129.00, "Yes"),
    ("Vinyl Banner 3x6 ft", "Outdoor vinyl banner with grommets", 89.00, "Yes"),
    ("Social Media Kit", "10 post templates + profile graphics", 180.00, "No"),
    ("Rush Fee", "Delivery within 48 hours", 75.00, "No"),
    ("Monthly Maintenance", "Website updates and backups, 1 month", 120.00, "No"),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    random.seed(7)
    today = date.today()

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Your business details and invoice defaults",
                  {"B": 30, "C": 46, "D": 4, "E": 40}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice")])
    rows = [
        ("Business name", "Brightline Creative Studio", "set_BizName", None),
        ("Address line 1", "120 Market St, Suite 4", "set_Addr1", None),
        ("Address line 2", "Columbus, OH 43215", "set_Addr2", None),
        ("Email", "billing@brightline.example", "set_Email", None),
        ("Phone", "(614) 555-0100", "set_Phone", None),
        ("Website / Tax ID (optional)", "brightline.example", "set_Web", None),
        (None, None, None, None),
        ("Invoice number prefix", "INV-", "set_Prefix", None),
        ("Next invoice number", 1043, "set_NextNo", "0"),
        ("Payment terms (days)", 30, "set_Terms", "0"),
        ("Sales tax rate", 0.0725, "set_TaxRate", "0.00%"),
        (None, None, None, None),
        ("Payment instructions", "Pay by bank transfer to Brightline Creative Studio, "
         "account 000-123456, or by card at brightline.example/pay. "
         "Please include the invoice number.", "set_PayInfo", None),
        ("Thank-you note", "Thank you for your business!", "set_Footer", None),
    ]
    r = 7
    S.section(st, 6, 2, "Business details & defaults", span=2)
    for label, value, name, fmt in rows:
        if label:
            S.style_label(st.cell(r, 2, label), bold=True)
            c = st.cell(r, 3, value)
            S.style_input(c, fmt)
            if name == "set_PayInfo":
                c.alignment = S.WRAP
                st.row_dimensions[r].height = 45
            ctx.name(st, name, f"C{r}")
        r += 1
    S.number_validation(st, "C15:C16", "whole", 1, 999999, "Enter a whole number.")
    S.number_validation(st, "C17", "decimal", 0, 1, "Enter a rate like 7.25%.")
    S.note(st, 7, 5, "These appear on every invoice.")
    S.note(st, 15, 5, "Increases by 1 each time you click Save Invoice.")
    S.note(st, 17, 5, "Applied only to items marked Taxable = Yes.")
    S.protect(st)

    # ------------------------------------------------------------ Customers
    cu = wb.create_sheet("Customers")
    S.setup_sheet(cu, "Customers", "Your customer list (feeds the Bill To dropdown)",
                  {"B": 28, "C": 20, "D": 26, "E": 26, "F": 30, "G": 16}, band_to_col=7)
    S.nav_links(cu, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice")])
    S.header_row(cu, 6, 2, ["Customer", "Contact", "Address", "City, State ZIP", "Email", "Phone"])
    last = 6 + CUST_ROWS
    S.input_range(cu, f"B7:G{last}")
    for i, row in enumerate(CUSTOMERS):
        for j, v in enumerate(row):
            cu.cell(7 + i, 2 + j, v)
    ctx.name(cu, "cust_Names", f"B7:B{last}")
    ctx.name(cu, "cust_Table", f"B7:G{last}")
    ctx.sample(cu, "Customers", f"B7:G{last}")
    cu.freeze_panes = "B7"
    S.protect(cu)

    # ------------------------------------------------------------ Items
    it = wb.create_sheet("Items")
    S.setup_sheet(it, "Items", "Products and services you sell (feeds the Item dropdown)",
                  {"B": 26, "C": 46, "D": 14, "E": 11}, band_to_col=6)
    S.nav_links(it, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice")])
    S.header_row(it, 6, 2, ["Item", "Description", "Unit Price", "Taxable"])
    last = 6 + ITEM_ROWS
    S.input_range(it, f"B7:C{last}")
    S.input_range(it, f"D7:D{last}", S.FMT_MONEY, S.RIGHT)
    S.input_range(it, f"E7:E{last}", align=S.CENTER)
    for i, row in enumerate(ITEMS):
        for j, v in enumerate(row):
            it.cell(7 + i, 2 + j, v)
    S.list_validation(it, f"E7:E{last}", '"Yes,No"')
    S.number_validation(it, f"D7:D{last}", "decimal", 0, None, "Enter a price of 0 or more.")
    ctx.name(it, "items_Names", f"B7:B{last}")
    ctx.name(it, "items_Desc", f"C7:C{last}")
    ctx.name(it, "items_Price", f"D7:D{last}")
    ctx.name(it, "items_Taxable", f"E7:E{last}")
    ctx.sample(it, "Items", f"B7:E{last}")
    S.note(it, 5, 4, "Item names must be unique.")
    it.freeze_panes = "B7"
    S.protect(it)

    # ------------------------------------------------------------ Invoice
    inv = wb.create_sheet("Invoice", 1)
    S.setup_sheet(inv, "", "", {"B": 22, "C": 36, "D": 8, "E": 18, "F": 16, "G": 2.5,
                                "H": 14, "I": 14, "J": 14}, band_to_col=7)
    inv["B2"] = "=set_BizName"
    inv["B2"].font = S.serif(22, False, S.INK)
    inv["B3"] = '=set_Addr1&"  ·  "&set_Addr2&"  ·  "&set_Email&"  ·  "&set_Phone'
    inv["B3"].font = S.font(9, color=S.MUTED)
    inv["F2"] = "INVOICE"
    inv["F2"].font = S.serif(26, False, S.ACCENT)
    inv["F2"].alignment = Alignment(horizontal="right", vertical="bottom")
    inv["F3"] = "=set_Web"
    inv["F3"].font = S.font(9, color=S.MUTED)
    inv["F3"].alignment = Alignment(horizontal="right")

    S.nav_links(inv, 5, 8, [("Register", "Register"), ("Dashboard", "Dashboard"),
                            ("Start Here", "Start Here")])
    ctx.button(inv, "H7:I8", "SaveInvoice", "Save Invoice")
    ctx.button(inv, "H10:I11", "NewInvoice", "New Invoice", secondary=True)

    S.style_label(inv.cell(6, 2, "BILL TO"), bold=True, color=S.ACCENT_DARK)
    inv.merge_cells("B7:C7")
    S.style_input(inv["B7"], align=S.LEFT)
    inv["C7"].border = S.BOX
    inv["B7"].font = S.font(11, True, S.INPUT_FONT)
    S.list_validation(inv, "B7", "=cust_Names", prompt="Pick a customer from the Customers sheet.")
    ctx.name(inv, "inv_Customer", "B7")
    lk = 'IFERROR(INDEX(cust_Table,MATCH($B$7,cust_Names,0),{c}),"")'
    for r, c in ((8, 2), (9, 3), (10, 4), (11, 5)):
        inv.cell(r, 2, f'=IF($B$7="","",{lk.format(c=c)}&"")')
        inv.cell(r, 2).font = S.font(10)

    meta = [(6, "Invoice #", '=set_Prefix&TEXT(set_NextNo,"0000")', None, "inv_No"),
            (7, "Date", today, S.FMT_DATE, "inv_Date"),
            (8, "Due date", '=IF(F7="","",F7+set_Terms)', S.FMT_DATE, "inv_Due"),
            (9, "Terms", '="Net "&set_Terms&" days"', None, None)]
    for r, label, val, fmt, name in meta:
        S.style_label(inv.cell(r, 5, label), bold=True, align=S.RIGHT)
        c = inv.cell(r, 6, val)
        if label == "Date":
            S.style_input(c, fmt, S.RIGHT)
        else:
            S.style_calc(c, fmt, S.RIGHT, bold=(label == "Invoice #"))
        if name:
            ctx.name(inv, name, f"F{r}")
    S.date_validation(inv, "F7")

    S.header_row(inv, 13, 2, ["Item", "Description", "Qty", "Unit Price", "Amount"])
    first, last = 14, 13 + LINES
    for r in range(first, last + 1):
        S.style_input(inv.cell(r, 2))
        inv.cell(r, 3, f'=IF(B{r}="","",IFERROR(INDEX(items_Desc,MATCH(B{r},items_Names,0))&"",""))')
        S.style_calc(inv.cell(r, 3))
        S.style_input(inv.cell(r, 4), "#,##0.##", S.CENTER)
        inv.cell(r, 5, f'=IF(B{r}="","",IFERROR(INDEX(items_Price,MATCH(B{r},items_Names,0)),0))')
        S.style_calc(inv.cell(r, 5), S.FMT_MONEY, S.RIGHT)
        inv.cell(r, 6, f'=IF(OR(B{r}="",D{r}=""),"",ROUND(D{r}*E{r},2))')
        S.style_calc(inv.cell(r, 6), S.FMT_MONEY, S.RIGHT)
    S.list_validation(inv, f"B{first}:B{last}", "=items_Names",
                      prompt="Pick an item. Add new ones on the Items sheet.")
    S.number_validation(inv, f"D{first}:D{last}", "decimal", 0, None, "Enter a quantity.")
    ctx.name(inv, "inv_Items", f"B{first}:B{last}")
    ctx.name(inv, "inv_Qty", f"D{first}:D{last}")
    ctx.name(inv, "inv_Amounts", f"F{first}:F{last}")

    t = last + 2  # totals block
    S.style_label(inv.cell(t, 2, "Notes"), bold=True, color=S.ACCENT_DARK)
    inv.merge_cells(start_row=t + 1, start_column=2, end_row=t + 4, end_column=3)
    S.style_input(inv.cell(t + 1, 2), align=S.WRAP)
    for rr in range(t + 1, t + 5):
        for cc in (2, 3):
            inv.cell(rr, cc).border = S.BOX
    ctx.name(inv, "inv_Notes", f"B{t + 1}")
    taxable = (f"SUMPRODUCT(--(COUNTIFS(items_Names,B{first}:B{last},items_Taxable,\"Yes\")>0),"
               f"F{first}:F{last})")
    totals = [
        ("Subtotal", f"=SUM(F{first}:F{last})", False, "inv_Subtotal"),
        ("Discount", None, True, "inv_Discount"),
        ('="Tax ("&TEXT(set_TaxRate,"0.00%")&")"',
         f"=IF(F{t}=0,0,ROUND({taxable}*(1-F{t + 1}/F{t})*set_TaxRate,2))", False, "inv_Tax"),
        ("Shipping", None, True, "inv_Shipping"),
        ("TOTAL DUE", f"=F{t}-F{t + 1}+F{t + 2}+F{t + 3}", False, "inv_Total"),
    ]
    for i, (label, formula, is_input, name) in enumerate(totals):
        r = t + i
        lab = inv.cell(r, 5, label)
        S.style_label(lab, bold=True, align=S.RIGHT)
        c = inv.cell(r, 6, formula if formula else 0)
        if is_input:
            S.style_input(c, S.FMT_MONEY, S.RIGHT)
        else:
            S.style_calc(c, S.FMT_MONEY, S.RIGHT, bold=True)
        ctx.name(inv, name, f"F{r}")
    tot = inv.cell(t + 4, 6)
    from openpyxl.styles import Border, Side
    tot.fill, tot.font = S.fill(S.ACCENT_LIGHT), S.serif(14, True, S.INK)
    for cc in (5, 6):
        inv.cell(t + 4, cc).border = Border(top=Side(style="medium", color=S.INK),
                                            bottom=Side(style="thin", color=S.INK))
    inv.cell(t + 4, 5).font = S.font(10, True, S.INK)
    inv.row_dimensions[t + 4].height = 24
    S.number_validation(inv, f"F{t + 1}", "decimal", 0, None, "Enter a discount amount.")
    S.number_validation(inv, f"F{t + 3}", "decimal", 0, None, "Enter a shipping amount.")

    p = t + 6
    S.style_label(inv.cell(p, 2, "Payment instructions"), bold=True, color=S.ACCENT_DARK)
    inv.merge_cells(start_row=p + 1, start_column=2, end_row=p + 2, end_column=6)
    inv.cell(p + 1, 2, "=set_PayInfo").alignment = S.WRAP
    inv.cell(p + 1, 2).font = S.font(9)
    inv.merge_cells(start_row=p + 4, start_column=2, end_row=p + 4, end_column=6)
    inv.cell(p + 4, 2, "=set_Footer").font = S.font(11, True, S.ACCENT_DARK, italic=True)
    inv.cell(p + 4, 2).alignment = S.CENTER
    S.print_setup(inv, f"A1:G{p + 5}")
    inv.sheet_view.zoomScale = 100

    # sample invoice on the form
    inv["B7"] = CUSTOMERS[0][0]
    for i, (item, qty) in enumerate([("Logo Design", 1), ("Business Cards (250)", 2),
                                     ("Hourly Consulting", 3.5)]):
        inv.cell(first + i, 2, item)
        inv.cell(first + i, 4, qty)
    inv.cell(t + 1, 2, "Project: brand refresh, phase 1.")
    S.protect(inv)

    # ------------------------------------------------------------ Register
    rg = wb.create_sheet("Register", 2)
    S.setup_sheet(rg, "Invoice Register", "Every saved invoice, with status and aging",
                  {"B": 12, "C": 12, "D": 26, "E": 12, "F": 12, "G": 11, "H": 11, "I": 11,
                   "J": 13, "K": 10, "L": 12, "M": 10, "N": 10}, band_to_col=14)
    S.nav_links(rg, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice"),
                           ("Dashboard", "Dashboard")])
    ctx.button(rg, "J5:K5", "MarkPaid", "Mark Paid")
    S.header_row(rg, 6, 2, ["Invoice #", "Date", "Customer", "Due Date", "Subtotal",
                            "Discount", "Tax", "Shipping", "Total", "Status", "Paid Date",
                            "Days Overdue", "Aging"], height=30)
    first, last = 7, 6 + REG_ROWS
    S.input_range(rg, f"B{first}:B{last}", align=S.CENTER)
    S.input_range(rg, f"C{first}:C{last}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(rg, f"D{first}:D{last}")
    S.input_range(rg, f"E{first}:E{last}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(rg, f"F{first}:I{last}", S.FMT_MONEY, S.RIGHT)
    S.input_range(rg, f"K{first}:K{last}", align=S.CENTER)
    S.input_range(rg, f"L{first}:L{last}", S.FMT_DATE_SHORT, S.CENTER)
    for r in range(first, last + 1):
        rg.cell(r, 10, f'=IF(B{r}="","",F{r}-G{r}+H{r}+I{r})')
        rg.cell(r, 13, f'=IF(OR(B{r}="",K{r}<>"Unpaid",E{r}=""),"",MAX(0,TODAY()-E{r}))')
        rg.cell(r, 14, f'=IF(M{r}="","",IF(M{r}=0,"Current",IF(M{r}<=30,"1-30",'
                       f'IF(M{r}<=60,"31-60","60+"))))')
    S.calc_range(rg, f"J{first}:J{last}", S.FMT_MONEY, S.RIGHT, shade=True)
    S.calc_range(rg, f"M{first}:M{last}", S.FMT_INT, S.CENTER)
    S.calc_range(rg, f"N{first}:N{last}", None, S.CENTER)
    S.list_validation(rg, f"K{first}:K{last}", '"Unpaid,Paid,Void"')
    S.date_validation(rg, f"C{first}:C{last}")
    rg.conditional_formatting.add(f"K{first}:K{last}", CellIsRule(
        operator="equal", formula=['"Paid"'], font=S.font(10, True, S.GOOD)))
    rg.conditional_formatting.add(f"M{first}:N{last}", FormulaRule(
        formula=[f'AND(ISNUMBER($M{first}),$M{first}>0)'], fill=S.fill(S.BAD_LIGHT),
        font=S.font(10, True, S.BAD)))
    ctx.name(rg, "reg_No", f"B{first}:B{last}")
    ctx.name(rg, "reg_Date", f"C{first}:C{last}")
    ctx.name(rg, "reg_Total", f"J{first}:J{last}")
    ctx.name(rg, "reg_Status", f"K{first}:K{last}")
    ctx.name(rg, "reg_Days", f"M{first}:M{last}")
    ctx.name(rg, "reg_Aging", f"N{first}:N{last}")
    ctx.sample(rg, "Register1", f"B{first}:I{last}")
    ctx.sample(rg, "Register2", f"K{first}:L{last}")

    # sample register: ~2 invoices / month over the last 12 months
    start = date(today.year, 1, 5) if today.month >= 11 else today - timedelta(days=330)
    n, d = 1019, start
    while d <= today - timedelta(days=3):
        cust = random.choice(CUSTOMERS)[0]
        sub = round(random.choice([275, 300, 450, 525, 640, 780, 960, 1250, 1480]) *
                    random.uniform(0.9, 1.1), 2)
        tax = round(sub * random.choice([0, 0, 0.0725 * 0.2]), 2)
        due = d + timedelta(days=30)
        if due < today - timedelta(days=20):
            status = "Paid" if random.random() < 0.9 else "Unpaid"
        else:
            status = "Unpaid" if random.random() < 0.7 else "Paid"
        r = first + (n - 1019)
        if today - timedelta(days=75) < due < today - timedelta(days=12) and n % 3 == 0:
            status = "Unpaid"  # a couple of overdue invoices make the demo realistic
        paid = d + timedelta(days=random.randint(8, 40)) if status == "Paid" else None
        if paid and paid > today:
            paid = today
        vals = [f"INV-{n:04d}", d, cust, due, sub, 0, tax, 0, None, status, paid]
        for j, v in enumerate(vals):
            if v is not None or j == 10:
                rg.cell(r, 2 + j, v)
        n += 1
        d += timedelta(days=random.randint(10, 20))
    rg.freeze_panes = "C7"
    rg.auto_filter.ref = f"B6:N{last}"
    S.print_setup(rg, f"A1:N{last}", landscape=True, repeat_rows="6:6")
    S.protect(rg)
    # Settings' next number continues the sample sequence
    st["C15"] = n

    # ------------------------------------------------------------ Dashboard
    db = wb.create_sheet("Dashboard", 3)
    S.setup_sheet(db, "Dashboard", "Invoiced, collected and outstanding",
                  {S.col(c): 12.5 for c in range(2, 14)}, band_to_col=14)
    db.column_dimensions["N"].width = 2.5
    db["B2"] = '=set_BizName&" - Invoicing Dashboard"'
    S.nav_links(db, 5, 2, [("< Start Here", "Start Here"), ("Invoice", "Invoice"),
                           ("Register", "Register")])
    S.style_label(db.cell(5, 11, "Year"), bold=True, align=S.RIGHT)
    S.style_input(db.cell(5, 12, today.year), "0", S.CENTER)
    S.number_validation(db, "L5", "whole", 2000, 2100, "Enter a year, e.g. 2027.")
    ctx.name(db, "dash_Year", "L5")
    y0, y1 = 'DATE(dash_Year,1,1)', 'DATE(dash_Year,12,31)'
    yr = f'reg_Date,">="&{y0},reg_Date,"<="&{y1}'
    tiles = [
        (2, "INVOICED (YEAR)", f'=SUMIFS(reg_Total,{yr},reg_Status,"<>Void")'),
        (5, "COLLECTED (YEAR)", f'=SUMIFS(reg_Total,{yr},reg_Status,"Paid")'),
        (8, "OUTSTANDING (ALL)", '=SUMIFS(reg_Total,reg_Status,"Unpaid")'),
        (11, "OVERDUE (ALL)", '=SUMIFS(reg_Total,reg_Status,"Unpaid",reg_Days,">0")'),
    ]
    for c, label, f in tiles:
        S.kpi(db, 7, c, label, f, S.FMT_MONEY0, span=3)
    db.cell(8, 11).font = S.serif(20, False, S.BAD)

    S.section(db, 10, 2, "By month", span=3)
    S.header_row(db, 11, 2, ["Month", "Invoiced", "Collected"])
    for m in range(1, 13):
        r = 11 + m
        db.cell(r, 2, f"=DATE(dash_Year,{m},1)")
        S.style_calc(db.cell(r, 2), "mmm", S.CENTER)
        rng = f'reg_Date,">="&B{r},reg_Date,"<"&DATE(dash_Year,{m}+1,1)'
        db.cell(r, 3, f'=SUMIFS(reg_Total,{rng},reg_Status,"<>Void")')
        db.cell(r, 4, f'=SUMIFS(reg_Total,{rng},reg_Status,"Paid")')
        S.style_calc(db.cell(r, 3), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 4), S.FMT_MONEY0, S.RIGHT)
    S.zebra(db, "B12:D23", "B", 12)
    db.cell(24, 2, "Total")
    S.style_calc(db.cell(24, 2), None, S.CENTER, bold=True, shade=True)
    for c in (3, 4):
        L = S.col(c)
        db.cell(24, c, f"=SUM({L}12:{L}23)")
        S.style_calc(db.cell(24, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)

    S.section(db, 10, 6, "Unpaid by age", span=3)
    S.header_row(db, 11, 6, ["Age (days)", "Amount", "Invoices"])
    for i, b_ in enumerate(["Current", "1-30", "31-60", "60+"]):
        r = 12 + i
        S.style_calc(db.cell(r, 6, b_), None, S.CENTER)
        db.cell(r, 7, f'=SUMIFS(reg_Total,reg_Aging,F{r},reg_Status,"Unpaid")')
        db.cell(r, 8, f'=COUNTIFS(reg_Aging,F{r},reg_Status,"Unpaid")')
        S.style_calc(db.cell(r, 7), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 8), S.FMT_INT, S.CENTER)

    S.section(db, 10, 10, "Collection", span=4)
    stats = [("Invoices this year", f'=COUNTIFS({yr},reg_Status,"<>Void")', S.FMT_INT),
             ("Average invoice", '=IFERROR(B8/L11,0)', S.FMT_MONEY),
             ("Collected", "=IFERROR(E8/B8,0)", S.FMT_PCT),
             ("Unpaid invoices", '=COUNTIF(reg_Status,"Unpaid")', S.FMT_INT)]
    for i, (label, f, fmt) in enumerate(stats):
        r = 11 + i
        db.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        S.style_calc(db.cell(r, 10, label), shade=True)
        db.cell(r, 11).border = S.BOX
        db.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        S.style_calc(db.cell(r, 12, f), fmt, S.RIGHT, bold=True)
        db.cell(r, 13).border = S.BOX

    ch = BarChart()
    ch.type, ch.grouping = "col", "clustered"
    ch.add_data(Reference(db, min_col=3, max_col=4, min_row=11, max_row=23), titles_from_data=True)
    ch.set_categories(Reference(db, min_col=2, min_row=12, max_row=23))
    S.chart_defaults(ch, "Invoiced vs. collected")
    S.axis_format(ch.y_axis, '"$"#,##0')
    ch.gapWidth = 60
    ch.series[0].graphicalProperties.solidFill = S.ACCENT
    ch.series[1].graphicalProperties.solidFill = S.SAND
    ch.height, ch.width = 7.2, 14.5
    db.add_chart(ch, "B27")

    ch2 = BarChart()
    ch2.type = "bar"
    ch2.add_data(Reference(db, min_col=7, min_row=11, max_row=15), titles_from_data=True)
    ch2.set_categories(Reference(db, min_col=6, min_row=12, max_row=15))
    S.chart_defaults(ch2, "Unpaid by age")
    ch2.legend = None
    ch2.gapWidth = 60
    ch2.x_axis.scaling.orientation = "maxMin"
    S.axis_format(ch2.y_axis, '"$"#,##0')
    ch2.series[0].graphicalProperties.solidFill = S.SAND
    ch2.height, ch2.width = 7.2, 14.5
    db.add_chart(ch2, "H27")
    S.print_setup(db, "A1:N46", landscape=True, fit_tall=1)
    S.protect(db)

    order = ["Start Here", "Invoice", "Register", "Dashboard", "Customers", "Items", "Settings"]
    wb._sheets = [wb[n] for n in order]
