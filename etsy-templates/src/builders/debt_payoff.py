"""#14 Debt Payoff Planner: snowball vs avalanche vs minimum payments, simulated month by
month with formulas (extra money cascades through debts in priority order)."""
from __future__ import annotations

from datetime import date

from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import FormulaRule

import style as S
from builders.common import BuildContext, TemplateSpec, dashboard_sheet, kpi_row

DEBTS = 10
MONTHS = 240
D0, D1 = 8, 7 + DEBTS          # rows on the Debts sheet
R0 = 10                        # first month row on schedule sheets

SPEC = TemplateSpec(
    slug="debt-payoff-planner",
    name="Debt Payoff Planner",
    tagline="Snowball or avalanche? See your debt-free date and the interest you save",
    what_it_does=[
        "List up to 10 debts with balance, interest rate and minimum payment.",
        "Simulates every month: minimums first, then all extra money goes to the priority "
        "debt and rolls to the next one when it is paid off.",
        "Compares snowball (smallest balance first), avalanche (highest rate first) and "
        "minimum payments only.",
        "Debt-free date, total interest and interest saved, plus a payoff chart.",
    ],
    steps=[
        "Debts: enter each debt's current balance, APR and minimum monthly payment.",
        "Plan: enter how much you can pay toward debt every month in total, and the month "
        "you start.",
        "Dashboard: compare the strategies and pick the one that motivates you.",
        "Payoff Order: the order and payoff date of every debt under your strategy.",
        "Update the balances every few months to keep the plan accurate.",
    ],
    macros=[
        ("Export Plan", "saves the Dashboard and payoff order as a PDF."),
        ("Clear Sample Data", "removes the example debts."),
    ],
    xlsx_notes=[
        "Everything calculates with formulas: the .xlsx version is complete.",
        "PDF: select the Dashboard, then File > Save As > PDF.",
    ],
    faq=[
        ("Snowball or avalanche?", "Avalanche (highest APR first) always costs the least "
         "interest. Snowball (smallest balance first) gives quick wins that keep many people "
         "motivated. The dashboard shows exactly how much the difference is."),
        ("What if my budget is lower than the minimums?", "The dashboard shows a warning: "
         "every minimum must be paid, so increase the monthly budget."),
        ("Does it handle 0% promotional rates?", "Enter 0% now and update the APR when the "
         "promotion ends."),
        ("Why does a debt never get paid off?", "Its minimum payment is lower than the "
         "monthly interest. Raise the payment or the total budget."),
        ("Is the result exact?", "It is a close estimate: lenders compute interest daily and "
         "minimums change with the balance. Update your balances regularly."),
    ],
    capacity=[f"{DEBTS} debts", f"{MONTHS // 12} years of monthly simulation"],
    vba_modules=["modDebt.bas"],
    nav=[("Dashboard", "Dashboard"), ("Debts", "Debts"), ("Payoff Order", "Payoff Order")],
)

SAMPLE = [("Store card", 640, 0.2699, 35), ("Visa credit card", 4850, 0.2249, 120),
          ("Medical bill", 1200, 0.0, 50), ("Car loan", 11800, 0.0689, 310),
          ("Personal loan", 6400, 0.1199, 175), ("Student loan", 18500, 0.0499, 205)]


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()
    start = date(today.year + (today.month // 12), today.month % 12 + 1, 1)

    # ------------------------------------------------------------ Debts + plan inputs
    dt = wb.create_sheet("Debts")
    S.setup_sheet(dt, "Debts", "What you owe today, and your monthly plan", {
        "B": 24, "C": 14, "D": 10, "E": 14, "F": 12, "G": 12, "H": 4, "I": 30, "J": 16},
        band_to_col=10)
    S.nav_links(dt, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(dt, D0 - 1, 2, ["Debt", "Balance", "APR", "Minimum payment",
                                 "Snowball order", "Avalanche order"], height=30)
    S.input_range(dt, f"B{D0}:B{D1}")
    S.input_range(dt, f"C{D0}:C{D1}", S.FMT_MONEY, S.RIGHT)
    S.input_range(dt, f"D{D0}:D{D1}", "0.00%", S.CENTER)
    S.input_range(dt, f"E{D0}:E{D1}", S.FMT_MONEY, S.RIGHT)
    for r in range(D0, D1 + 1):
        dt.row_dimensions[r].height = 20
        act = f'AND(B{r}<>"",N(C{r})>0)'
        dt.cell(r, 6, f'=IF({act},COUNTIFS($C${D0}:$C${D1},"<"&C{r},$C${D0}:$C${D1},">0",'
                      f'$B${D0}:$B${D1},"<>")+COUNTIFS($C${D0}:C{r},C{r},$B${D0}:B{r},"<>"),99)')
        dt.cell(r, 7, f'=IF({act},COUNTIFS($D${D0}:$D${D1},">"&D{r},$B${D0}:$B${D1},"<>",'
                      f'$C${D0}:$C${D1},">0")+COUNTIFS($D${D0}:D{r},D{r},$B${D0}:B{r},"<>",'
                      f'$C${D0}:C{r},">0"),99)')
    S.calc_range(dt, f"F{D0}:G{D1}", '0;-0;"-"', S.CENTER)
    for r in range(D0, D1 + 1):
        for c in (6, 7):
            dt.cell(r, c).number_format = '[<99]0;"-"'
    t = D1 + 1
    dt.cell(t, 2, "Total")
    S.style_calc(dt.cell(t, 2), bold=True, shade=True)
    for c, f, fmt in ((3, f"=SUM(C{D0}:C{D1})", S.FMT_MONEY), (5, f"=SUM(E{D0}:E{D1})", S.FMT_MONEY)):
        dt.cell(t, c, f)
        S.style_calc(dt.cell(t, c), fmt, S.RIGHT, bold=True, shade=True)
    dt.cell(t, 4, f'=IF(C{t}=0,"",SUMPRODUCT(C{D0}:C{D1},D{D0}:D{D1})/C{t})')
    S.style_calc(dt.cell(t, 4), "0.00%", S.CENTER, bold=True, shade=True)
    for c in (6, 7):
        S.style_calc(dt.cell(t, c), shade=True)
    S.number_validation(dt, f"C{D0}:C{D1}", "decimal", 0, None, "Enter the balance.")
    S.number_validation(dt, f"D{D0}:D{D1}", "decimal", 0, 1, "Enter the APR, e.g. 19.99%.")
    S.number_validation(dt, f"E{D0}:E{D1}", "decimal", 0, None, "Enter the minimum payment.")
    for name, c in (("debt_Name", "B"), ("debt_Bal", "C"), ("debt_APR", "D"), ("debt_Min", "E"),
                    ("debt_Snow", "F"), ("debt_Aval", "G")):
        ctx.name(dt, name, f"{c}{D0}:{c}{D1}")
    ctx.name(dt, "debt_Total", f"C{t}")
    ctx.name(dt, "debt_MinTotal", f"E{t}")
    for i, (n, b, a, m) in enumerate(SAMPLE):
        for j, v in enumerate([n, b, a, m]):
            dt.cell(D0 + i, 2 + j, v)
    ctx.sample(dt, "Debts", f"B{D0}:E{D1}")

    S.section(dt, 7, 9, "Your plan", span=2)
    plan = [(8, "Total paid toward debt / month", 1250, S.FMT_MONEY, "debt_Budget"),
            (9, "First payment month", start, "mmmm yyyy", "debt_Start"),
            (10, "Strategy for Payoff Order", "Avalanche", None, "debt_Strategy")]
    for r, label, v, fmt, name in plan:
        S.style_label(dt.cell(r, 9, label), bold=True)
        S.style_input(dt.cell(r, 10, v), fmt, S.CENTER)
        ctx.name(dt, name, f"J{r}")
    S.list_validation(dt, "J10", '"Avalanche,Snowball"')
    S.number_validation(dt, "J8", "decimal", 0, None, "Enter a monthly amount.")
    S.date_validation(dt, "J9")
    dt["I12"] = '=IF(debt_Budget<debt_MinTotal,"Warning: your budget is "&TEXT(debt_MinTotal-debt_Budget,"$#,##0")&" below the minimum payments.","Extra beyond minimums: "&TEXT(debt_Budget-debt_MinTotal,"$#,##0")&" / month")'
    dt["I12"].font = S.font(10, True, S.ACCENT_DARK)
    dt.conditional_formatting.add("I12", FormulaRule(formula=["debt_Budget<debt_MinTotal"],
                                                     font=S.font(10, True, S.BAD)))
    S.note(dt, 14, 9, "Order 1 is paid off first. Ties keep the list order.")
    S.print_setup(dt, f"A1:J{t}", landscape=True, fit_tall=1)
    S.protect(dt)

    # ------------------------------------------------------------ schedule sheets
    sums = {}
    for strat, prio_name in (("Snowball", "debt_Snow"), ("Avalanche", "debt_Aval"),
                             ("Minimums", None)):
        sums[strat] = schedule_sheet(ctx, strat, prio_name)

    # ------------------------------------------------------------ Payoff Order
    po = wb.create_sheet("Payoff Order")
    S.setup_sheet(po, "Payoff Order", "", {"B": 6, "C": 26, "D": 14, "E": 10, "F": 14,
                  "G": 16, "H": 13}, band_to_col=8)
    po["B3"] = '="Strategy: "&debt_Strategy&"   |   "&TEXT(debt_Budget,"$#,##0")&" per month"'
    S.nav_links(po, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(po, 7, 2, ["Order", "Debt", "Balance", "APR", "Minimum", "Paid off",
                            "Interest"], height=26)
    for k in range(1, DEBTS + 1):
        r = 7 + k
        po.row_dimensions[r].height = 22
        idx = (f'IFERROR(IF(debt_Strategy="Snowball",MATCH({k},debt_Snow,0),'
               f'MATCH({k},debt_Aval,0)),0)')
        po.cell(r, 2, f'=IF({idx}=0,"",{k})')
        po.cell(r, 3, f'=IF(B{r}="","",INDEX(debt_Name,{idx}))')
        po.cell(r, 4, f'=IF(B{r}="","",INDEX(debt_Bal,{idx}))')
        po.cell(r, 5, f'=IF(B{r}="","",INDEX(debt_APR,{idx}))')
        po.cell(r, 6, f'=IF(B{r}="","",INDEX(debt_Min,{idx}))')
        sn, av = sums["Snowball"], sums["Avalanche"]
        po.cell(r, 7, f'=IF(B{r}="","",IF(debt_Strategy="Snowball",INDEX({sn}_Payoff,{idx}),'
                      f'INDEX({av}_Payoff,{idx})))')
        po.cell(r, 8, f'=IF(B{r}="","",IF(debt_Strategy="Snowball",INDEX({sn}_Interest,{idx}),'
                      f'INDEX({av}_Interest,{idx})))')
        S.style_calc(po.cell(r, 2), "0", S.CENTER)
        po.cell(r, 2).font = S.serif(14, False, S.ACCENT)
        S.style_calc(po.cell(r, 3), bold=True)
        S.style_calc(po.cell(r, 4), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(po.cell(r, 5), "0.0%", S.CENTER)
        S.style_calc(po.cell(r, 6), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(po.cell(r, 7), "mmm yyyy", S.CENTER)
        S.style_calc(po.cell(r, 8), S.FMT_MONEY0, S.RIGHT)
    S.note(po, 19, 2, "All extra money goes to the debt at the top. When it is paid off, its "
                      "payment rolls to the next one.")
    S.print_setup(po, "A1:H20", fit_tall=1)
    S.protect(po)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Debt-Free Plan", "", [("< Start Here", "Start Here"),
                         ("Debts", "Debts"), ("Payoff Order", "Payoff Order")], index=1)
    db["B3"] = '="Paying "&TEXT(debt_Budget,"$#,##0")&" a month from "&TEXT(debt_Start,"mmmm yyyy")'
    if ctx.macro:
        ctx.button(db, "K5:M5", "ExportDebtPlan", "Export Plan", secondary=True)
    ch = '"Snowball"'
    pick = lambda a, b: f'IF(debt_Strategy={ch},{a},{b})'  # noqa: E731
    sn, av, mn = sums["Snowball"], sums["Avalanche"], sums["Minimums"]
    kpi_row(db, 7, [("Total debt", "=debt_Total", S.FMT_MONEY0),
                    ("Debt-free (" + "your strategy)", "=" + pick(f"{sn}_Free", f"{av}_Free"), "mmm yyyy"),
                    ("Interest you will pay", "=" + pick(f"{sn}_TotInt", f"{av}_TotInt"), S.FMT_MONEY0),
                    ("Saved vs. minimums only", "=" + f"{mn}_TotInt-" + pick(f"{sn}_TotInt", f"{av}_TotInt"),
                     S.FMT_MONEY0)])
    db.cell(8, 11).font = S.serif(20, False, S.GOOD)
    db["B11"] = '=IF(debt_Budget<debt_MinTotal,"Your monthly budget is below the minimum payments: increase it on the Debts sheet.","")'
    db["B11"].font = S.font(10, True, S.BAD)
    db.row_dimensions[10].height = 8
    db.row_dimensions[12].height = 8

    S.section(db, 13, 2, "Compare strategies", span=12)
    S.header_row(db, 14, 2, ["Strategy", "", "", "Debt-free", "", "Months", "",
                             "Total interest", "", "Interest saved", "", ""])
    for a, b in (("B", "D"), ("E", "F"), ("G", "H"), ("I", "J"), ("K", "M")):
        db.merge_cells(f"{a}14:{b}14")
    rows = [("Avalanche (highest rate first)", av), ("Snowball (smallest balance first)", sn),
            ("Minimum payments only", mn)]
    for i, (label, p) in enumerate(rows):
        r = 15 + i
        db.row_dimensions[r].height = 24
        vals = [(2, 4, label, None, None), (5, 6, f"={p}_Free", "mmm yyyy", S.CENTER),
                (7, 8, f"={p}_Months", '0" mo";;"-"', S.CENTER),
                (9, 10, f"={p}_TotInt", S.FMT_MONEY0, S.RIGHT),
                (11, 13, f"={mn}_TotInt-{p}_TotInt", S.FMT_MONEY0, S.RIGHT)]
        for c0, c1, v, fmt, al in vals:
            db.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
            db.cell(r, c0, v)
            for c in range(c0, c1 + 1):
                S.style_calc(db.cell(r, c), fmt, al)
        db.cell(r, 2).font = S.font(10, True)
    db.conditional_formatting.add("B15:M16", FormulaRule(
        formula=['$B15=IF(debt_Strategy="Snowball","Snowball (smallest balance first)",'
                 '"Avalanche (highest rate first)")'], fill=S.fill(S.ACCENT_LIGHT)))
    S.note(db, 18, 2, "Highlighted row = your strategy (change it on the Debts sheet). Months "
                      "show 240 if a debt is not paid off within 20 years.")

    lc = LineChart()
    for strat, color, dash in (("Avalanche", S.ACCENT, False), ("Snowball", S.SAND, False),
                               ("Minimums", S.MUTED, True)):
        ws = wb[strat]
        from openpyxl.chart import Series
        s_ = Series(Reference(ws, min_col=3, min_row=R0, max_row=R0 + 119), title=strat)
        lc.series.append(s_)
        s_.graphicalProperties.line.solidFill = color
        s_.graphicalProperties.line.width = 28575
        s_.smooth = False
        if dash:
            s_.graphicalProperties.line.dashStyle = "dash"
    lc.set_categories(Reference(wb["Avalanche"], min_col=2, min_row=R0, max_row=R0 + 119))
    S.chart_defaults(lc, "Total balance over the next 10 years")
    S.axis_format(lc.y_axis, '"$"#,##0')
    lc.x_axis.tickLblSkip = 12
    lc.x_axis.tickMarkSkip = 12
    lc.height, lc.width = 8.5, 29.5
    db.add_chart(lc, "B20")
    S.print_setup(db, "A1:N38", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Debts", "Payoff Order",
                                  "Avalanche", "Snowball", "Minimums"]]


def schedule_sheet(ctx: BuildContext, strat: str, prio_name: str | None) -> str:
    """Month-by-month simulation. Blocks of DEBTS columns: Owed, Minimum, Need, Extra,
    Balance. Returns the name prefix of its summary ranges."""
    wb = ctx.wb
    ws = wb.create_sheet(strat)
    key = f"s{strat[:3]}"
    ws.sheet_properties.tabColor = S.MUTED
    S.setup_sheet(ws, f"{strat} schedule", "Month-by-month calculation (no need to edit)",
                  {"B": 10, "C": 12, "D": 11, "E": 3}, tab_color=S.MUTED, band_to_col=12)
    blocks = ["Owed", "Minimum", "Need", "Extra", "Balance"]
    if prio_name is None:
        blocks = ["Owed", "Minimum", "Balance"]
    col0 = 6
    bstart = {b: col0 + i * (DEBTS + 1) for i, b in enumerate(blocks)}
    for b, c in bstart.items():
        S.section(ws, 7, c, b, span=DEBTS)
        for j in range(DEBTS):
            ws.column_dimensions[S.col(c + j)].width = 9
            h = ws.cell(R0 - 1, c + j, f'=IF(INDEX(debt_Name,{j + 1})="","",INDEX(debt_Name,{j + 1}))')
            h.font, h.fill = S.font(7, True), S.fill(S.STONE)
        ws.column_dimensions[S.col(c + DEBTS)].width = 2
    if prio_name:
        for j in range(DEBTS):
            c = ws.cell(8, bstart["Need"] + j, f"=INDEX({prio_name},{j + 1})")
            c.font = S.font(7, color=S.MUTED)
    for label, c in (("Month", 2), ("Total balance", 3), ("Paid", 4)):
        h = ws.cell(R0 - 1, c, label)
        h.font, h.fill = S.font(8, True), S.fill(S.STONE)
    prio_row = f"${S.col(bstart.get('Need', 1))}$8:${S.col(bstart.get('Need', 1) + DEBTS - 1)}$8"
    for m in range(MONTHS):
        r = R0 + m
        ws.cell(r, 2, f"=EDATE(debt_Start,{m})").number_format = "mmm yy"
        bal_first, bal_last = S.col(bstart["Balance"]), S.col(bstart["Balance"] + DEBTS - 1)
        ws.cell(r, 3, f"=SUM({bal_first}{r}:{bal_last}{r})").number_format = S.FMT_MONEY0
        mins = f"{S.col(bstart['Minimum'])}{r}:{S.col(bstart['Minimum'] + DEBTS - 1)}{r}"
        if prio_name:
            ext = f"{S.col(bstart['Extra'])}{r}:{S.col(bstart['Extra'] + DEBTS - 1)}{r}"
            ws.cell(r, 4, f"=SUM({mins})+SUM({ext})")
        else:
            ws.cell(r, 4, f"=SUM({mins})")
        ws.cell(r, 4).number_format = S.FMT_MONEY0
        for j in range(DEBTS):
            o = f"{S.col(bstart['Owed'] + j)}{r}"
            mi = f"{S.col(bstart['Minimum'] + j)}{r}"
            b = f"{S.col(bstart['Balance'] + j)}{r}"
            prev = f"N(INDEX(debt_Bal,{j + 1}))" if m == 0 else f"{S.col(bstart['Balance'] + j)}{r - 1}"
            ws[o] = f"=IF({prev}<=0.005,0,{prev}*(1+N(INDEX(debt_APR,{j + 1}))/12))"
            ws[mi] = f"=MIN({o},N(INDEX(debt_Min,{j + 1})))"
            if prio_name:
                nd = f"{S.col(bstart['Need'] + j)}{r}"
                ex = f"{S.col(bstart['Extra'] + j)}{r}"
                needs = f"${S.col(bstart['Need'])}{r}:${S.col(bstart['Need'] + DEBTS - 1)}{r}"
                pc = f"{S.col(bstart['Need'] + j)}$8"
                ws[nd] = f"={o}-{mi}"
                ws[ex] = (f"=MIN({nd},MAX(0,debt_Budget-SUM({mins})"
                          f"-SUMIF({prio_row},\"<\"&{pc},{needs})))")
                ws[b] = f"=ROUND({o}-{mi}-{ex},2)"
            else:
                ws[b] = f"=ROUND({o}-{mi},2)"
        for c in range(bstart["Owed"], bstart["Balance"] + DEBTS):
            ws.cell(r, c).number_format = '#,##0;-#,##0;"-"'
            ws.cell(r, c).font = S.font(8, color=S.MUTED)
    last = R0 + MONTHS - 1
    # per-debt summary rows (above the grid, right side of the Balance block header)
    srow = 4
    ws.cell(srow, bstart["Owed"] - 1, "Payoff").font = S.font(7, True)
    ws.cell(srow + 1, bstart["Owed"] - 1, "Interest").font = S.font(7, True)
    for j in range(DEBTS):
        c = bstart["Owed"] + j
        bal = f"{S.col(bstart['Balance'] + j)}{R0}:{S.col(bstart['Balance'] + j)}{last}"
        own = f"{S.col(c)}{R0}:{S.col(c)}{last}"
        bal_rng_prev = f"{S.col(bstart['Balance'] + j)}{R0}:{S.col(bstart['Balance'] + j)}{last - 1}"
        months = f"COUNTIF({bal},\">0.005\")"
        ws.cell(srow, c, f'=IF(N(INDEX(debt_Bal,{j + 1}))<=0,"",IF({months}>={MONTHS},"",'
                         f'EDATE(debt_Start,{months})))').number_format = "mmm yy"
        # interest = sum(owed) - sum(previous balances) = owed - balance carried in
        ws.cell(srow + 1, c, f'=IF(N(INDEX(debt_Bal,{j + 1}))<=0,0,SUM({own})-N(INDEX(debt_Bal,{j + 1}))'
                             f'-SUM({bal_rng_prev}))').number_format = '#,##0'
        for rr in (srow, srow + 1):
            ws.cell(rr, c).font = S.font(7)
    ctx.name(ws, f"{key}_Payoff", f"{S.col(bstart['Owed'])}{srow}:{S.col(bstart['Owed'] + DEBTS - 1)}{srow}")
    ctx.name(ws, f"{key}_Interest", f"{S.col(bstart['Owed'])}{srow + 1}:{S.col(bstart['Owed'] + DEBTS - 1)}{srow + 1}")
    tb = f"C{R0}:C{last}"
    ws["D4"] = f'=IF(debt_Total=0,0,MIN({MONTHS},COUNTIF({tb},">0.005")+1))'
    ws["D5"] = f'=IF(debt_Total=0,"",EDATE(debt_Start,D4-1))'
    ws["D6"] = f"=SUM({key}_Interest)"
    for ref, fmt in (("D4", "0"), ("D5", "mmm yy"), ("D6", S.FMT_MONEY0)):
        ws[ref].number_format = fmt
        ws[ref].font = S.font(8, True)
    for ref, label in (("C4", "Months"), ("C5", "Debt-free"), ("C6", "Interest")):
        ws[ref] = label
        ws[ref].font = S.font(8, color=S.MUTED)
    ctx.name(ws, f"{key}_Months", "D4")
    ctx.name(ws, f"{key}_Free", "D5")
    ctx.name(ws, f"{key}_TotInt", "D6")
    ws.freeze_panes = ws.cell(R0, 5)
    S.protect(ws)
    return key
