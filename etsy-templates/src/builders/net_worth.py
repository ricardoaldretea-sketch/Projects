"""#17 Net Worth Tracker: accounts, monthly snapshots, net worth trend, allocation by
category and changes over time."""
from __future__ import annotations

import random
from datetime import date

from openpyxl.chart import LineChart, Reference, Series
from openpyxl.formatting.rule import DataBarRule, FormulaRule

import style as S
from builders.common import BuildContext, TemplateSpec, bar_chart, dashboard_sheet, kpi_row

ACCTS = 30
SNAPS = 36
A0, A1 = 8, 7 + ACCTS
ASSET_CATS = ["Cash", "Investments", "Retirement", "Real estate", "Vehicles", "Other assets"]
DEBT_CATS = ["Credit cards", "Student loans", "Auto loans", "Mortgage", "Other debts"]

SPEC = TemplateSpec(
    slug="net-worth-tracker",
    name="Net Worth Tracker",
    tagline="Everything you own minus everything you owe, tracked month by month",
    what_it_does=[
        "List your accounts once: bank, investments, retirement, home, car, loans, cards.",
        "Record balances once a month (36 monthly snapshots = 3 years).",
        "Net worth trend, change since last month and since you started.",
        "Where your wealth sits (by category) and your debt-to-asset ratio.",
    ],
    steps=[
        "Accounts: list each account as an Asset or a Liability and pick a category.",
        "Snapshots: once a month, type today's date at the top of the next column and each "
        "account's balance below it (liabilities as positive amounts).",
        "Dashboard: watch the trend. The latest snapshot is the last column with a date.",
    ],
    macros=[
        ("Take Snapshot", "adds today's column and copies last month's balances so you only "
                          "update what changed."),
        ("Clear Sample Data", "removes the example accounts and snapshots."),
    ],
    xlsx_notes=["New snapshot: type the date in the next empty column, then the balances "
                "(copy the previous column and edit it)."],
    faq=[
        ("Do I enter debts as negative numbers?", "No. Enter what you owe as a positive amount "
         "and set the account type to Liability; it is subtracted for you."),
        ("What value do I use for my home or car?", "A conservative estimate of what it would "
         "sell for today. Update it once or twice a year."),
        ("How often should I update?", "Once a month, on the same day, is plenty."),
        ("Is my data private?", "Yes: everything stays in your file. Nothing connects to your "
         "bank."),
    ],
    capacity=[f"{ACCTS} accounts", f"{SNAPS} snapshots"],
    vba_modules=["modNetWorth.bas"],
    nav=[("Dashboard", "Dashboard"), ("Snapshots", "Snapshots"), ("Accounts", "Accounts")],
)

ACCOUNTS = [  # name, type, category, start value, monthly drift, noise
    ("Checking", "Asset", "Cash", 3200, 40, 400), ("High-yield savings", "Asset", "Cash", 8500, 260, 60),
    ("Brokerage account", "Asset", "Investments", 14200, 420, 700),
    ("401(k)", "Asset", "Retirement", 48500, 900, 1400), ("Roth IRA", "Asset", "Retirement", 16800, 380, 500),
    ("Home (estimated value)", "Asset", "Real estate", 385000, 600, 0),
    ("Car (estimated value)", "Asset", "Vehicles", 21000, -260, 0),
    ("Mortgage", "Liability", "Mortgage", 298000, -620, 0),
    ("Car loan", "Liability", "Auto loans", 13900, -330, 0),
    ("Credit card", "Liability", "Credit cards", 2400, -90, 350),
    ("Student loan", "Liability", "Student loans", 17600, -210, 0),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(17)
    today = date.today()

    # ------------------------------------------------------------ Accounts
    ac = wb.create_sheet("Accounts")
    S.setup_sheet(ac, "Accounts", "What you own and what you owe", {
        "B": 28, "C": 12, "D": 18, "E": 36, "F": 4, "G": 18, "H": 18}, band_to_col=8)
    S.nav_links(ac, 5, 2, [("< Start Here", "Start Here"), ("Snapshots", "Snapshots")])
    S.header_row(ac, A0 - 1, 2, ["Account", "Type", "Category", "Notes"])
    S.input_range(ac, f"B{A0}:B{A1}")
    S.input_range(ac, f"C{A0}:D{A1}", None, S.CENTER)
    S.input_range(ac, f"E{A0}:E{A1}")
    S.list_validation(ac, f"C{A0}:C{A1}", '"Asset,Liability"')
    S.list_validation(ac, f"D{A0}:D{A1}", '"' + ",".join(ASSET_CATS + DEBT_CATS) + '"')
    for i, (n, t, cat, *_ ) in enumerate(ACCOUNTS):
        ac.cell(A0 + i, 2, n)
        ac.cell(A0 + i, 3, t)
        ac.cell(A0 + i, 4, cat)
    ac.cell(A0 + 5, 5, "Update once a year")
    ctx.name(ac, "nw_Acct", f"B{A0}:B{A1}")
    ctx.name(ac, "nw_Type", f"C{A0}:C{A1}")
    ctx.name(ac, "nw_Cat", f"D{A0}:D{A1}")
    ctx.sample(ac, "Accounts", f"B{A0}:E{A1}")
    S.header_row(ac, A0 - 1, 7, ["Asset categories", "Liability categories"])
    for i, c in enumerate(ASSET_CATS):
        S.style_calc(ac.cell(A0 + i, 7, c))
    for i, c in enumerate(DEBT_CATS):
        S.style_calc(ac.cell(A0 + i, 8, c))
    S.protect(ac)

    # ------------------------------------------------------------ Snapshots
    sn = wb.create_sheet("Snapshots")
    widths = {"B": 26, "C": 10}
    widths.update({S.col(4 + k): 11 for k in range(SNAPS)})
    S.setup_sheet(sn, "Snapshots", "One column per month: the balance of every account",
                  widths, band_to_col=3 + SNAPS)
    S.nav_links(sn, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    if ctx.macro:
        ctx.button(sn, "E5:F5", "TakeSnapshot", "Take Snapshot")
    last = S.col(3 + SNAPS)
    S.header_row(sn, A0 - 1, 2, ["Account", "Type"] + [""] * SNAPS, height=24)
    S.input_range(sn, f"D{A0 - 1}:{last}{A0 - 1}", "mmm yy", S.CENTER)
    for k in range(SNAPS):
        sn.cell(A0 - 1, 4 + k).font = S.font(9, True, S.INPUT_FONT)
    for r in range(A0, A1 + 1):
        sn.row_dimensions[r].height = 17
        sn.cell(r, 2, f'=IF(Accounts!B{r}="","",Accounts!B{r})')
        sn.cell(r, 3, f'=IF(Accounts!B{r}="","",Accounts!C{r}&"")')
    S.calc_range(sn, f"B{A0}:C{A1}", shade=True)
    S.input_range(sn, f"D{A0}:{last}{A1}", S.FMT_MONEY0, S.RIGHT)
    sn.conditional_formatting.add(f"B{A0}:C{A1}", FormulaRule(
        formula=[f'$C{A0}="Liability"'], font=S.font(10, color=S.BAD)))
    t = A1 + 1
    labels = [("Assets", '=IF({L}${h}="","",SUMIF($C${a}:$C${b},"Asset",{L}{a}:{L}{b}))'),
              ("Liabilities", '=IF({L}${h}="","",SUMIF($C${a}:$C${b},"Liability",{L}{a}:{L}{b}))'),
              ("Net worth", '=IF({L}${h}="","",{L}{t0}-{L}{t1})')]
    for i, (label, f) in enumerate(labels):
        r = t + i
        sn.cell(r, 2, label)
        S.style_calc(sn.cell(r, 2), bold=True, shade=True)
        S.style_calc(sn.cell(r, 3), shade=True)
        for k in range(SNAPS):
            L = S.col(4 + k)
            sn.cell(r, 4 + k, f.format(L=L, h=A0 - 1, a=A0, b=A1, t0=t, t1=t + 1))
            S.style_calc(sn.cell(r, 4 + k), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    sn.cell(t + 2, 2).font = S.serif(11, True, S.INK)
    # chart helper: net worth or #N/A (gap) for empty snapshots
    hr = t + 4
    sn.cell(hr, 2, "Net worth (chart)").font = S.font(8, color=S.MUTED)
    for k in range(SNAPS):
        L = S.col(4 + k)
        c = sn.cell(hr, 4 + k, f'=IF({L}{t + 2}="",NA(),{L}{t + 2})')
        c.font = S.font(8, color=S.WHITE)
    sn.row_dimensions[hr].height = 3   # chart helper row (white text)
    ctx.name(sn, "chartna_NW", f"D{hr}:{last}{hr}")
    ctx.name(sn, "nw_Dates", f"D{A0 - 1}:{last}{A0 - 1}")
    ctx.name(sn, "nw_Grid", f"D{A0}:{last}{A1}")
    ctx.name(sn, "nw_Assets", f"D{t}:{last}{t}")
    ctx.name(sn, "nw_Liab", f"D{t + 1}:{last}{t + 1}")
    ctx.name(sn, "nw_Net", f"D{t + 2}:{last}{t + 2}")
    ctx.sample(sn, "Snaps", f"D{A0 - 1}:{last}{A1}")
    n = 18
    vals = [a[3] for a in ACCOUNTS]
    for k in range(n):
        m = today.month - (n - k)
        d = date(today.year + (m - 1) // 12, (m - 1) % 12 + 1, 1)
        sn.cell(A0 - 1, 4 + k, d)
        for i, (nm, tp, cat, v0, drift, noise) in enumerate(ACCOUNTS):
            if k > 0:
                vals[i] = max(0, vals[i] + drift + rnd.gauss(0, noise / 3))
            sn.cell(A0 + i, 4 + k, round(vals[i], -1 if v0 > 5000 else 0))
    sn.freeze_panes = f"D{A0}"
    S.print_setup(sn, f"A1:{S.col(3 + n)}{t + 2}", landscape=True, fit_tall=1)
    S.protect(sn)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Net Worth", "", [("< Start Here", "Start Here"),
                         ("Snapshots", "Snapshots"), ("Accounts", "Accounts")], index=1)
    db["B3"] = '=IF(nw_N=0,"No snapshots yet","Latest snapshot: "&TEXT(INDEX(nw_Dates,nw_N),"mmmm yyyy"))'
    db["O5"] = "=COUNT(nw_Dates)"
    db["O5"].font = S.font(8, color=S.WHITE)
    ctx.name(db, "nw_N", "O5")
    at = lambda name, k="nw_N": f'IF({k}<1,"",INDEX({name},{k}))'  # noqa: E731
    kpi_row(db, 7, [("Net worth", "=" + at("nw_Net"), S.FMT_MONEY0),
                    ("Change vs. last snapshot",
                     '=IF(nw_N<2,"",INDEX(nw_Net,nw_N)-INDEX(nw_Net,nw_N-1))', S.FMT_MONEY0),
                    ("Change since first snapshot",
                     '=IF(nw_N<2,"",INDEX(nw_Net,nw_N)-INDEX(nw_Net,1))', S.FMT_MONEY0),
                    ("Average change / month",
                     '=IF(nw_N<2,"",(INDEX(nw_Net,nw_N)-INDEX(nw_Net,1))/(nw_N-1))', S.FMT_MONEY0)])
    for ref in ("E8", "H8", "K8"):
        db.conditional_formatting.add(ref, FormulaRule(formula=[f"AND(ISNUMBER({ref}),{ref}<0)"],
                                                       font=S.serif(20, False, S.BAD)))
        db.conditional_formatting.add(ref, FormulaRule(formula=[f"AND(ISNUMBER({ref}),{ref}>0)"],
                                                       font=S.serif(20, False, S.GOOD)))
    kpi_row(db, 10, [("Total assets", "=" + at("nw_Assets"), S.FMT_MONEY0),
                     ("Total liabilities", "=" + at("nw_Liab"), S.FMT_MONEY0),
                     ("Debt-to-asset ratio",
                      '=IF(OR(nw_N<1,N(B11)=0),"",E11/B11)', S.FMT_PCT),
                     ("Snapshots", "=nw_N", S.FMT_INT)])

    S.section(db, 13, 2, "Where it is (latest snapshot)", span=5)
    S.header_row(db, 14, 2, ["Category", "", "Type", "Amount", "Share"])
    db.merge_cells("B14:C14")
    cats = [(c, "Asset") for c in ASSET_CATS] + [(c, "Liability") for c in DEBT_CATS]
    for i, (c, tp) in enumerate(cats):
        r = 15 + i
        db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        S.style_calc(db.cell(r, 2, c))
        S.style_calc(db.cell(r, 3))
        S.style_calc(db.cell(r, 4, tp), None, S.CENTER)
        db.cell(r, 5, f'=IF(nw_N<1,0,SUMPRODUCT((nw_Cat=B{r})*(nw_Type=D{r}),INDEX(nw_Grid,0,nw_N)))')
        db.cell(r, 6, f'=IF(N(IF(D{r}="Asset",$B$11,$E$11))=0,"",E{r}/IF(D{r}="Asset",$B$11,$E$11))')
        S.style_calc(db.cell(r, 5), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(db.cell(r, 6), S.FMT_PCT, S.CENTER)
        db.row_dimensions[r].height = 17
    db.conditional_formatting.add("F15:F20", DataBarRule(start_type="num", start_value=0,
                                                         end_type="num", end_value=1, color=S.ACCENT_MID))
    db.conditional_formatting.add("F21:F25", DataBarRule(start_type="num", start_value=0,
                                                         end_type="num", end_value=1, color=S.BAD_LIGHT))
    db.conditional_formatting.add("B21:E25", FormulaRule(formula=["TRUE"], font=S.font(10, color=S.BAD)))

    snap = wb["Snapshots"]
    lc = LineChart()
    s_ = Series(Reference(snap, min_col=4, max_col=3 + SNAPS, min_row=hr), title="Net worth")
    s_.graphicalProperties.line.solidFill = S.ACCENT
    s_.graphicalProperties.line.width = 31750
    s_.smooth = False
    lc.series.append(s_)
    lc.set_categories(Reference(snap, min_col=4, max_col=3 + SNAPS, min_row=A0 - 1))
    S.chart_defaults(lc, "Net worth over time")
    lc.legend = None
    S.axis_format(lc.y_axis, '"$"#,##0')
    lc.visible_cells_only = False
    lc.height, lc.width = 7.5, 29.5
    db.add_chart(lc, "B28")
    bar_chart(db, "H13", "Assets by category (latest)",
              Reference(db, min_col=5, min_row=14, max_row=20),
              Reference(db, min_col=2, min_row=15, max_row=20), [S.ACCENT], kind="bar",
              money=True, legend=False, width=14, height=6.8)
    db._charts[-1].x_axis.scaling.orientation = "maxMin"
    S.print_setup(db, "A1:N44", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Snapshots", "Accounts"]]
