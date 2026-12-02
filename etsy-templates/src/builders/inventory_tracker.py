"""#9 Inventory Tracker with Reorder Alerts: products, stock movements, on-hand stock,
reorder list, stock value and best sellers."""
from __future__ import annotations

import random
from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row, rank_helper, settings_sheet, top_list)

PRODUCTS = 300
MOVES = 2000
P0, P1 = 8, 7 + PRODUCTS
HDR = 11
M0, M1 = HDR + 1, HDR + MOVES
CATS = 12

SPEC = TemplateSpec(
    slug="inventory-tracker",
    name="Inventory Tracker",
    tagline="Stock in, stock out, what is left and what to reorder, at a glance",
    what_it_does=[
        "Product list with cost, price, reorder point and reorder quantity.",
        "Log purchases, sales, returns and adjustments; stock on hand updates itself.",
        "Automatic alerts: Reorder and Out of stock, plus a ready-to-send reorder list.",
        "Dashboard: stock value at cost and retail, value by category, best sellers.",
    ],
    steps=[
        "Settings: your product categories.",
        "Products: add each product with its SKU, cost, price, opening stock and reorder point.",
        "Movements: log every stock change (In for purchases and returns, Out for sales "
        "and losses).",
        "Reorder List: products at or below their reorder point, with a suggested quantity.",
        "Dashboard: stock value and best sellers of the last 30 days.",
    ],
    macros=[
        ("Add Movement", "adds the stock movement from the quick-entry panel."),
        ("Export Reorder List", "saves the Reorder List as a PDF to send to suppliers."),
        ("Clear Sample Data", "removes the example products and movements."),
    ],
    xlsx_notes=[
        "Movements: type them in the next empty row of the Movements table.",
        "PDF: select the Reorder List, then File > Save As > PDF.",
    ],
    faq=[
        ("How is stock on hand calculated?", "Opening stock + all 'In' movements - all 'Out' "
         "movements for that SKU."),
        ("How do I fix a count after a stocktake?", "Log the difference as a movement: 'In' if "
         "you found more, 'Out' if you found fewer. Write 'Stocktake' in the note."),
        ("What is the reorder point?", "The stock level at which you should order again. A "
         "simple rule: daily sales x supplier lead time in days + a safety buffer."),
        ("Can I use it for several locations?", "Use the Location column on Products for "
         "where an item lives. For stock per location, use one file per location."),
    ],
    capacity=[f"{PRODUCTS} products", f"{MOVES:,} stock movements", f"{CATS} categories"],
    vba_modules=["modInventory.bas"],
    nav=[("Dashboard", "Dashboard"), ("Products", "Products"), ("Movements", "Movements"),
         ("Reorder List", "Reorder List"), ("Settings", "Settings")],
)

CATEGORIES = ["Candles", "Soaps", "Bath & Body", "Gift Sets", "Accessories", "Packaging"]
ITEMS = [  # sku, name, category, supplier, cost, price, reorder pt, reorder qty, opening, daily
    ("CND-001", "Lavender soy candle 8oz", "Candles", "Northfield Wax", 6.40, 22.00, 20, 48, 64, 1.1),
    ("CND-002", "Cedar & sage candle 8oz", "Candles", "Northfield Wax", 6.40, 22.00, 20, 48, 40, 0.9),
    ("CND-003", "Travel tin candle 4oz", "Candles", "Northfield Wax", 3.10, 12.00, 30, 72, 90, 1.6),
    ("SOP-001", "Oatmeal honey soap", "Soaps", "Meadow Supply Co.", 2.20, 9.00, 40, 100, 120, 2.2),
    ("SOP-002", "Charcoal detox soap", "Soaps", "Meadow Supply Co.", 2.40, 9.50, 40, 100, 70, 1.8),
    ("SOP-003", "Goat milk soap", "Soaps", "Meadow Supply Co.", 2.60, 10.00, 30, 80, 35, 0.8),
    ("BTH-001", "Whipped body butter", "Bath & Body", "Pure Base Labs", 4.80, 18.00, 15, 36, 30, 0.7),
    ("BTH-002", "Sea salt bath soak", "Bath & Body", "Pure Base Labs", 3.30, 14.00, 20, 48, 18, 0.6),
    ("BTH-003", "Lip balm trio", "Bath & Body", "Pure Base Labs", 2.10, 11.00, 25, 60, 75, 1.2),
    ("GFT-001", "Relax gift box", "Gift Sets", "In-house", 14.50, 48.00, 8, 20, 16, 0.4),
    ("GFT-002", "Mini sampler set", "Gift Sets", "In-house", 7.90, 28.00, 10, 24, 6, 0.5),
    ("ACC-001", "Wooden soap dish", "Accessories", "Oak & Grain", 3.20, 12.00, 10, 30, 28, 0.3),
    ("ACC-002", "Candle wick trimmer", "Accessories", "Oak & Grain", 4.10, 16.00, 8, 20, 14, 0.2),
    ("PKG-001", "Kraft gift box (small)", "Packaging", "BoxCraft", 0.45, 0.00, 100, 300, 260, 2.5),
    ("PKG-002", "Tissue paper sheets", "Packaging", "BoxCraft", 0.05, 0.00, 200, 1000, 150, 4.0),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(9)
    today = date.today()

    # ------------------------------------------------------------ Settings
    items = [(7, None, "Categories", None, None, None)]
    st = settings_sheet(ctx, "Product categories", items,
                        [("< Start Here", "Start Here"), ("Products", "Products")])
    S.input_range(st, f"B8:B{7 + CATS}")
    for i, c in enumerate(CATEGORIES):
        st.cell(8 + i, 2, c)
    ctx.name(st, "inv_Cats", f"B8:B{7 + CATS}")
    S.note(st, 8, 5, "Categories feed the dropdown on Products and the dashboard chart.")
    S.protect(st)

    # ------------------------------------------------------------ Products
    pr = wb.create_sheet("Products")
    widths = {"B": 11, "C": 28, "D": 14, "E": 18, "F": 10, "G": 10, "H": 9, "I": 9, "J": 9,
              "K": 12, "L": 9, "M": 9, "N": 10, "O": 12, "P": 13, "Q": 9}
    S.setup_sheet(pr, "Products", "Your catalog and stock on hand", widths, band_to_col=17)
    S.nav_links(pr, 5, 2, [("< Start Here", "Start Here"), ("Movements", "Movements"),
                           ("Reorder List", "Reorder List")])
    S.section(pr, 6, 2, "Enter", span=10)
    S.section(pr, 6, 13, "Calculated", span=5)
    S.header_row(pr, P0 - 1, 2, ["SKU", "Product", "Category", "Supplier", "Unit cost",
                                 "Price", "Reorder point", "Reorder qty", "Opening stock",
                                 "Location", "In", "Out", "On hand", "Status", "Stock value",
                                 "Margin"], height=34)
    S.input_range(pr, f"B{P0}:E{P1}")
    S.input_range(pr, f"F{P0}:G{P1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(pr, f"H{P0}:J{P1}", "0", S.CENTER)
    S.input_range(pr, f"K{P0}:K{P1}")
    for r in range(P0, P1 + 1):
        pr.row_dimensions[r].height = 18
        blank = f'B{r}=""'
        pr.cell(r, 12, f'=IF({blank},"",SUMIFS(mv_Qty,mv_SKU,B{r},mv_Type,"In"))')
        pr.cell(r, 13, f'=IF({blank},"",SUMIFS(mv_Qty,mv_SKU,B{r},mv_Type,"Out"))')
        pr.cell(r, 14, f'=IF({blank},"",N(J{r})+L{r}-M{r})')
        pr.cell(r, 15, f'=IF({blank},"",IF(N{r}<=0,"Out of stock",IF(N{r}<=N(H{r}),"Reorder","OK")))')
        pr.cell(r, 16, f'=IF({blank},"",MAX(0,N{r})*N(F{r}))')
        pr.cell(r, 17, f'=IF(OR({blank},N(G{r})=0),"",(G{r}-N(F{r}))/G{r})')
    S.calc_range(pr, f"L{P0}:N{P1}", "0", S.CENTER)
    S.calc_range(pr, f"O{P0}:O{P1}", None, S.CENTER)
    S.calc_range(pr, f"P{P0}:P{P1}", S.FMT_MONEY, S.RIGHT)
    S.calc_range(pr, f"Q{P0}:Q{P1}", S.FMT_PCT, S.CENTER)
    for r in range(P0, P1 + 1):
        pr.cell(r, 14).font = S.font(10, True)
    for stt, fc, bg in (("Out of stock", S.BAD, S.BAD_LIGHT), ("Reorder", S.WARN, S.WARN_LIGHT),
                        ("OK", S.GOOD, S.GOOD_LIGHT)):
        pr.conditional_formatting.add(f"O{P0}:O{P1}", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(9, True, fc), fill=S.fill(bg)))
    S.list_validation(pr, f"D{P0}:D{P1}", "=inv_Cats")
    S.number_validation(pr, f"F{P0}:G{P1}", "decimal", 0, None, "Enter 0 or more.")
    S.number_validation(pr, f"H{P0}:J{P1}", "decimal", 0, None, "Enter 0 or more.")
    for name, c in (("pr_SKU", "B"), ("pr_Name", "C"), ("pr_Cat", "D"), ("pr_Supplier", "E"),
                    ("pr_Cost", "F"), ("pr_Price", "G"), ("pr_ROP", "H"), ("pr_ROQ", "I"),
                    ("pr_OnHand", "N"), ("pr_Status", "O"), ("pr_Value", "P")):
        ctx.name(pr, name, f"{c}{P0}:{c}{P1}")
    ctx.sample(pr, "Products", f"B{P0}:K{P1}")
    for i, it in enumerate(ITEMS):
        for j, v in enumerate(it[:9]):
            pr.cell(P0 + i, 2 + j, v)
        pr.cell(P0 + i, 11, "Shelf " + "ABC"[i % 3] + str(i % 4 + 1))
    S.note(pr, 5, 13, "SKUs must be unique. Price 0 = not sold (packaging, supplies).")
    pr.freeze_panes = f"D{P0}"
    pr.auto_filter.ref = f"B{P0 - 1}:Q{P1}"
    S.print_setup(pr, f"A1:Q{P0 + 30}", landscape=True, repeat_rows=f"{P0 - 1}:{P0 - 1}")
    S.protect(pr)

    # ------------------------------------------------------------ Movements
    mv = wb.create_sheet("Movements")
    S.setup_sheet(mv, "Stock Movements", "Every unit in and out", {
        "B": 12, "C": 12, "D": 30, "E": 9, "F": 9, "G": 34, "H": 4, "I": 14, "J": 14},
        band_to_col=10)
    S.nav_links(mv, 5, 2, [("< Start Here", "Start Here"), ("Products", "Products")])
    entry_panel(ctx, mv, 6, 2, [("Date", "mv_inDate", S.FMT_DATE_SHORT, today),
                                ("SKU", "mv_inSKU", None, None), ("Product", "mv_inName", None, None),
                                ("In / Out", "mv_inType", None, "Out"), ("Qty", "mv_inQty", "0", None),
                                ("Note", "mv_inNote", None, None)],
                "AddMovement", "Add Movement")
    if ctx.macro:
        mv["D8"] = '=IFERROR(INDEX(pr_Name,MATCH(C8,pr_SKU,0)),"")'
        S.style_calc(mv["D8"])
        mv["D8"].protection = mv["D8"].protection.copy(locked=True)
        S.list_validation(mv, "C8", "=pr_SKU")
        S.list_validation(mv, "E8", '"In,Out"')
        S.number_validation(mv, "F8", "decimal", 0.0001, None, "Enter a positive quantity.")
    S.header_row(mv, HDR, 2, ["Date", "SKU", "Product", "In / Out", "Qty", "Note"], height=26)
    S.input_range(mv, f"B{M0}:B{M1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(mv, f"C{M0}:C{M1}", None, S.CENTER)
    S.input_range(mv, f"E{M0}:F{M1}", "0", S.CENTER)
    S.input_range(mv, f"G{M0}:G{M1}")
    for r in range(M0, M1 + 1):
        mv.cell(r, 4, f'=IF(C{r}="","",IFERROR(INDEX(pr_Name,MATCH(C{r},pr_SKU,0)),"Unknown SKU"))')
    S.calc_range(mv, f"D{M0}:D{M1}", shade=True)
    mv.conditional_formatting.add(f"D{M0}:D{M1}", CellIsRule(
        operator="equal", formula=['"Unknown SKU"'], font=S.font(10, True, S.BAD)))
    mv.conditional_formatting.add(f"E{M0}:E{M1}", CellIsRule(
        operator="equal", formula=['"In"'], font=S.font(10, True, S.GOOD)))
    S.list_validation(mv, f"C{M0}:C{M1}", "=pr_SKU")
    S.list_validation(mv, f"E{M0}:E{M1}", '"In,Out"')
    S.date_validation(mv, f"B{M0}:B{M1}")
    for name, c in (("mv_Date", "B"), ("mv_SKU", "C"), ("mv_Type", "E"), ("mv_Qty", "F")):
        ctx.name(mv, name, f"{c}{M0}:{c}{M1}")
    ctx.name(mv, "mv_Data", f"B{M0}:C{M1}")
    ctx.sample(mv, "Moves1", f"B{M0}:C{M1}")
    ctx.sample(mv, "Moves2", f"E{M0}:G{M1}")
    rows = []
    for (sku, name, cat, sup, cost, price, rop, roq, opening, daily) in ITEMS:
        for d in range(60, 0, -1):
            day = today - timedelta(days=d)
            q = rnd.random() * daily * 2
            if q >= 1 and price > 0 or (price == 0 and rnd.random() < 0.3):
                rows.append((day, sku, "Out", max(1, round(q)), "Etsy order" if rnd.random() < .7 else "Market sale"))
        rows.append((today - timedelta(days=rnd.randint(25, 45)), sku, "In", roq, "PO from " + sup))
    rows.append((today - timedelta(days=12), "SOP-002", "Out", 3, "Damaged in shipping"))
    rows.sort()
    # opening stock chosen so the demo ends with a realistic mix of OK / Reorder / Out
    target = {"CND-001": 46, "CND-002": 12, "CND-003": 55, "SOP-001": 80, "SOP-002": 0,
              "SOP-003": 22, "BTH-001": 25, "BTH-002": 9, "BTH-003": 40, "GFT-001": 11,
              "GFT-002": 0, "ACC-001": 18, "ACC-002": 5, "PKG-001": 160, "PKG-002": 140}
    for i, it in enumerate(ITEMS):
        sku, roq = it[0], it[7]
        outs = sum(q for d, s_, t, q, n in rows if s_ == sku and t == "Out")
        if target[sku] + outs < roq:      # no purchase needed in the sample period
            rows = [x for x in rows if not (x[1] == sku and x[2] == "In")]
            ins = 0
        else:
            ins = roq
        pr.cell(P0 + i, 10, target[sku] + outs - ins)
    for i, (d, sku, typ, q, note) in enumerate(rows[:MOVES]):
        r = M0 + i
        for j, v in ((2, d), (3, sku), (5, typ), (6, q), (7, note)):
            mv.cell(r, j, v)
    mv.freeze_panes = f"B{M0}"
    mv.auto_filter.ref = f"B{HDR}:G{M1}"
    S.print_setup(mv, f"A1:G{M0 + 40}", repeat_rows=f"{HDR}:{HDR}")
    S.protect(mv)

    # ------------------------------------------------------------ Reorder List
    ro = wb.create_sheet("Reorder List")
    S.setup_sheet(ro, "Reorder List", "Products at or below their reorder point", {
        "B": 5, "C": 11, "D": 30, "E": 18, "F": 10, "G": 10, "H": 11, "I": 12, "J": 14},
        band_to_col=10)
    ro["B3"] = '="As of "&TEXT(TODAY(),"mmmm d, yyyy")&"   |   "&COUNTIF(pr_Status,"Reorder")+COUNTIF(pr_Status,"Out of stock")&" product(s) to order"'
    S.nav_links(ro, 5, 2, [("< Start Here", "Start Here"), ("Products", "Products")])
    if ctx.macro:
        ctx.button(ro, "H5:J5", "ExportReorderList", "Export Reorder List")
    keys = [f'=IF(OR(Products!B{r}="",Products!O{r}="OK"),1E9,'
            f'Products!N{r}-N(Products!H{r})+ROW()/1000000)' for r in range(P0, P1 + 1)]
    rank_helper(ctx, ro, 14, 8, keys, "ro_Rank")
    top_list(ro, 6, 2, "To order (lowest stock first)",
             ["#", "SKU", "Product", "Supplier", "On hand", "Reorder pt", "Order qty",
              "Unit cost", "Est. cost"], 40, "ro_Rank",
             [(0, None, "0", S.CENTER, 1), (1, "pr_SKU", None, S.CENTER, 1),
              (2, "pr_Name", None, None, 1), (3, "pr_Supplier", None, None, 1),
              (4, "pr_OnHand", "0", S.CENTER, 1), (5, "pr_ROP", "0", S.CENTER, 1),
              (6, "pr_ROQ", "0", S.CENTER, 1), (7, "pr_Cost", S.FMT_MONEY, S.RIGHT, 1)],
             largest=False, span_title=9)
    S.header_row(ro, 7, 10, ["Est. cost"])
    for i in range(40):
        r = 8 + i
        ro.cell(r, 10, f'=IF(H{r}="","",H{r}*I{r})')
        S.style_calc(ro.cell(r, 10), S.FMT_MONEY, S.RIGHT)
    ro.cell(48, 9, "Total")
    S.style_calc(ro.cell(48, 9), bold=True, shade=True)
    ro.cell(48, 10, "=SUM(J8:J47)")
    S.style_calc(ro.cell(48, 10), S.FMT_MONEY, S.RIGHT, bold=True, shade=True)
    ro.conditional_formatting.add("F8:F47", FormulaRule(
        formula=["AND(ISNUMBER(F8),F8<=0)"], font=S.font(10, True, S.BAD)))
    S.print_setup(ro, "A1:J48", fit_tall=1)
    S.protect(ro)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Inventory Dashboard", "", [("< Start Here", "Start Here"),
                         ("Products", "Products"), ("Reorder List", "Reorder List")], index=1)
    db["B3"] = '="Stock as of "&TEXT(TODAY(),"mmmm d, yyyy")'
    kpi_row(db, 7, [("Products", '=COUNTIF(pr_SKU,"?*")', S.FMT_INT),
                    ("Stock value (cost)", "=SUM(pr_Value)", S.FMT_MONEY0),
                    ("Retail value", "=SUMPRODUCT((pr_OnHand>0)*1,pr_OnHand,pr_Price)", S.FMT_MONEY0),
                    ("Units on hand", '=SUMIF(pr_OnHand,">0")', S.FMT_INT)])
    kpi_row(db, 10, [("To reorder", '=COUNTIF(pr_Status,"Reorder")', S.FMT_INT),
                     ("Out of stock", '=COUNTIF(pr_Status,"Out of stock")', S.FMT_INT),
                     ("Units sold, last 30 days",
                      '=SUMIFS(mv_Qty,mv_Type,"Out",mv_Date,">="&TODAY()-30)', S.FMT_INT),
                     ("Reorder cost (est.)", "='Reorder List'!J48", S.FMT_MONEY0)])
    db.cell(11, 2).font = S.serif(20, False, S.WARN)
    db.cell(11, 5).font = S.serif(20, False, S.BAD)

    S.section(db, 13, 2, "Stock value by category", span=4)
    S.header_row(db, 14, 2, ["Category", "Products", "Units", "Value (cost)"])
    for i in range(CATS):
        r = 15 + i
        db.cell(r, 2, f'=IF(Settings!B{8 + i}="","",Settings!B{8 + i})')
        db.cell(r, 3, f'=IF(B{r}="","",COUNTIF(pr_Cat,B{r}))')
        db.cell(r, 4, f'=IF(B{r}="","",SUMIFS(pr_OnHand,pr_Cat,B{r},pr_OnHand,">0"))')
        db.cell(r, 5, f'=IF(B{r}="","",SUMIF(pr_Cat,B{r},pr_Value))')
        S.style_calc(db.cell(r, 2))
        S.style_calc(db.cell(r, 3), S.FMT_INT, S.CENTER)
        S.style_calc(db.cell(r, 4), S.FMT_INT, S.CENTER)
        S.style_calc(db.cell(r, 5), S.FMT_MONEY0, S.RIGHT)
    db.conditional_formatting.add("E15:E26", DataBarRule(start_type="num", start_value=0,
                                                         end_type="max", color=S.ACCENT_MID))

    keys = [f'=IF(Products!B{r}="",0,SUMIFS(mv_Qty,mv_SKU,Products!B{r},mv_Type,"Out",'
            f'mv_Date,">="&TODAY()-30)+(1000-ROW())/1000000)' for r in range(P0, P1 + 1)]
    rank_helper(ctx, db, 16, 15, keys, "db_Sold")
    top_list(db, 13, 7, "Best sellers, last 30 days", ["#", "Product", "Units sold", "On hand", "Status"],
             8, "db_Sold", [(0, None, "0", S.CENTER, 1), (1, "pr_Name", None, None, 3),
                            (4, "db_Sold", "0", S.CENTER, 1), (5, "pr_OnHand", "0", S.CENTER, 1),
                            (6, "pr_Status", None, S.CENTER, 1)])
    for stt, fc in (("Out of stock", S.BAD), ("Reorder", S.WARN)):
        db.conditional_formatting.add("M15:M22", CellIsRule(
            operator="equal", formula=[f'"{stt}"'], font=S.font(10, True, fc)))
    bar_chart(db, "B29", "Stock value by category",
              Reference(db, min_col=5, min_row=14, max_row=14 + len(CATEGORIES)),
              Reference(db, min_col=2, min_row=15, max_row=14 + len(CATEGORIES)), [S.ACCENT],
              money=True, legend=False, width=29.5, height=6.5)
    S.print_setup(db, "A1:N43", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Products", "Movements",
                                  "Reorder List", "Settings"]]
