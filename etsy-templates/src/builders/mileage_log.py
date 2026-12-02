"""#11 Mileage Log: trips with odometer or miles, purpose-based rates, year summary by
month and vehicle (business-use %), dashboard."""
from __future__ import annotations

import random
from datetime import date, timedelta

from openpyxl.chart import Reference
from openpyxl.formatting.rule import FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, bar_chart, dashboard_sheet,
                             entry_panel, kpi_row)

TRIPS = 1500
HDR = 11
T0, T1 = HDR + 1, HDR + TRIPS
PURPOSES = ["Business", "Medical", "Charity", "Personal"]
VEHICLES = 5

SPEC = TemplateSpec(
    slug="mileage-log",
    name="Mileage Log",
    tagline="A clean, year-round record of business miles with the deduction calculated",
    what_it_does=[
        "Log trips with odometer readings or just the miles; round trips double "
        "automatically.",
        "Business, medical, charity and personal purposes, each with its own rate per mile.",
        "Year Summary by month and by vehicle, including business-use % per vehicle.",
        "Dashboard with miles by month and the year-to-date deduction.",
    ],
    steps=[
        "Settings: tax year, your vehicles and the rate per mile for each purpose. Enter the "
        "official standard mileage rates for your year (check irs.gov).",
        "Trips: log each trip the day you drive: date, vehicle, purpose, where and why.",
        "Use odometer start/end, or leave them blank and type the miles.",
        "Year Summary: print it or save it as PDF for your tax preparer.",
    ],
    macros=[
        ("Add Trip", "adds the trip from the quick-entry panel. If you leave the starting "
                     "odometer blank, it continues from that vehicle's last reading."),
        ("Repeat Last Trip", "logs your most recent trip again with today's date (great for "
                             "regular routes)."),
        ("Start New Year", "saves an archive copy, clears the trips and moves to next year."),
        ("Export Summary", "saves the Year Summary as a PDF."),
        ("Clear Sample Data", "removes the example trips."),
    ],
    xlsx_notes=[
        "Trips: type them in the next empty row of the table.",
        "New year: save a copy of the file, then delete the trips and change the year.",
        "PDF: select Year Summary, then File > Save As > PDF.",
    ],
    faq=[
        ("Which rate should I use?", "The standard mileage rate published for your tax year "
         "(IRS in the US). The rates in the file are examples: replace them."),
        ("Is this tax advice?", "No. The log helps you keep records; ask your tax preparer what "
         "you can deduct."),
        ("What should the description say?", "The business reason: who you met or what you "
         "did (e.g. 'Client meeting - Bluebird Bakery'). It makes the record credible."),
        ("Do commuting miles count?", "Usually not: driving from home to your regular workplace "
         "is personal. Log it as Personal if you want a complete record."),
    ],
    capacity=[f"{TRIPS:,} trips per year", f"{VEHICLES} vehicles"],
    vba_modules=["modMileage.bas"],
    nav=[("Dashboard", "Dashboard"), ("Trips", "Trips"), ("Year Summary", "Year Summary"),
         ("Settings", "Settings")],
)

ROUTES = [  # from, to, why, miles one way, purpose, weight
    ("Office", "Bluebird Bakery", "Client meeting - menu redesign", 12.4, "Business", 6),
    ("Office", "Granite Peak Builders", "Site visit - signage install", 18.9, "Business", 4),
    ("Office", "Print Shop", "Pick up print order", 6.2, "Business", 8),
    ("Office", "Post office", "Ship client orders", 3.1, "Business", 10),
    ("Office", "Northwind Dental", "Quarterly review", 22.5, "Business", 2),
    ("Home", "Maple Street Clinic", "Medical appointment", 9.8, "Medical", 2),
    ("Home", "Food bank", "Volunteer shift", 7.4, "Charity", 2),
    ("Home", "Lake cabin", "Weekend trip", 64.0, "Personal", 1),
]


def build(ctx: BuildContext):
    wb = ctx.wb
    rnd = random.Random(11)
    today = date.today()
    year = today.year

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Tax year, rates and vehicles",
                  {"B": 30, "C": 18, "D": 4, "E": 58}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Trips", "Trips")])
    S.style_label(st.cell(7, 2, "Tax year"), bold=True)
    S.style_input(st.cell(7, 3, year), "0", S.CENTER)
    ctx.name(st, "mil_Year", "C7")
    S.style_label(st.cell(8, 2, "Driver / business"), bold=True)
    S.style_input(st.cell(8, 3, "Brightline Creative Studio"))
    ctx.name(st, "mil_Owner", "C8")
    S.header_row(st, 10, 2, ["Purpose", "Rate per mile"])
    rates = {"Business": 0.70, "Medical": 0.21, "Charity": 0.14, "Personal": 0}
    for i, p in enumerate(PURPOSES):
        S.style_calc(st.cell(11 + i, 2, p), bold=True)
        S.style_input(st.cell(11 + i, 3, rates[p]), '"$"0.000', S.CENTER)
    ctx.name(st, "mil_Purposes", "B11:B14")
    ctx.name(st, "mil_Rates", "C11:C14")
    S.note(st, 11, 5, "EXAMPLE rates: replace them with the official rates for your tax year.",
           color=S.BAD)
    S.note(st, 12, 5, "In the US, the IRS publishes standard mileage rates each year (irs.gov).")
    S.note(st, 14, 5, "Personal miles are logged but never deducted.")
    S.header_row(st, 16, 2, ["Vehicle", "Starting odometer"])
    S.input_range(st, f"B17:B{16 + VEHICLES}")
    S.input_range(st, f"C17:C{16 + VEHICLES}", "#,##0", S.CENTER)
    st["B17"], st["C17"] = "2021 Honda CR-V", 41250
    st["B18"], st["C18"] = "2019 Ford Transit", 68120
    ctx.name(st, "mil_Vehicles", f"B17:B{16 + VEHICLES}")
    ctx.name(st, "mil_StartOdo", f"C17:C{16 + VEHICLES}")
    S.note(st, 17, 5, "Starting odometer: the reading on January 1 (optional).")
    S.number_validation(st, "C7", "whole", 2000, 2100, "Enter a year.")
    S.protect(st)

    # ------------------------------------------------------------ Trips
    tp = wb.create_sheet("Trips")
    widths = {"B": 11, "C": 17, "D": 11, "E": 16, "F": 20, "G": 32, "H": 10, "I": 10,
              "J": 8, "K": 8, "L": 9, "M": 9, "N": 11}
    S.setup_sheet(tp, "Trips", "One row per trip", widths, band_to_col=14)
    S.nav_links(tp, 5, 2, [("< Start Here", "Start Here"), ("Year Summary", "Year Summary")])
    entry_panel(ctx, tp, 6, 2, [
        ("Date", "tp_inDate", S.FMT_DATE_SHORT, today), ("Vehicle", "tp_inVehicle", None, None),
        ("Purpose", "tp_inPurpose", None, "Business"), ("From", "tp_inFrom", None, None),
        ("To", "tp_inTo", None, None), ("Description", "tp_inWhy", None, None),
        ("Odometer start", "tp_inOdo1", "#,##0", None), ("Odometer end", "tp_inOdo2", "#,##0", None),
        ("Miles", "tp_inMiles", "0.0", None), ("Round trip", "tp_inRound", None, "No")],
        "AddTrip", "Add Trip")
    if ctx.macro:
        S.list_validation(tp, "C8", "=mil_Vehicles")
        S.list_validation(tp, "D8", "=mil_Purposes")
        S.list_validation(tp, "K8", '"Yes,No"')
        ctx.button(tp, "M5:N5", "RepeatLastTrip", "Repeat Last Trip", secondary=True)
    S.header_row(tp, HDR, 2, ["Date", "Vehicle", "Purpose", "From", "To", "Description",
                              "Odometer start", "Odometer end", "Miles (if no odo.)",
                              "Round trip", "Miles", "Rate", "Deduction"], height=34)
    S.input_range(tp, f"B{T0}:B{T1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(tp, f"C{T0}:G{T1}")
    S.input_range(tp, f"H{T0}:I{T1}", "#,##0", S.CENTER)
    S.input_range(tp, f"J{T0}:J{T1}", "0.0", S.CENTER)
    S.input_range(tp, f"K{T0}:K{T1}", None, S.CENTER)
    for r in range(T0, T1 + 1):
        tp.cell(r, 12, f'=IF(B{r}="","",IF(AND(ISNUMBER(H{r}),ISNUMBER(I{r})),MAX(0,I{r}-H{r}),'
                       f'N(J{r}))*IF(K{r}="Yes",2,1))')
        tp.cell(r, 13, f'=IF(B{r}="","",IFERROR(INDEX(mil_Rates,MATCH(D{r},mil_Purposes,0)),0))')
        tp.cell(r, 14, f'=IF(B{r}="","",ROUND(L{r}*M{r},2))')
    S.calc_range(tp, f"L{T0}:L{T1}", "#,##0.0", S.CENTER)
    S.calc_range(tp, f"M{T0}:M{T1}", '"$"0.000', S.CENTER)
    S.calc_range(tp, f"N{T0}:N{T1}", S.FMT_MONEY, S.RIGHT)
    S.list_validation(tp, f"C{T0}:C{T1}", "=mil_Vehicles")
    S.list_validation(tp, f"D{T0}:D{T1}", "=mil_Purposes")
    S.list_validation(tp, f"K{T0}:K{T1}", '"Yes,No"')
    S.date_validation(tp, f"B{T0}:B{T1}")
    tp.conditional_formatting.add(f"H{T0}:I{T1}", FormulaRule(
        formula=[f"AND(ISNUMBER($H{T0}),ISNUMBER($I{T0}),$I{T0}<$H{T0})"],
        fill=S.fill(S.BAD_LIGHT), font=S.font(10, True, S.BAD)))
    tp.conditional_formatting.add(f"D{T0}:D{T1}", FormulaRule(
        formula=[f'$D{T0}="Personal"'], font=S.font(10, color=S.MUTED)))
    for name, c in (("tp_Date", "B"), ("tp_Vehicle", "C"), ("tp_Purpose", "D"),
                    ("tp_Odo2", "I"), ("tp_Miles", "L"), ("tp_Ded", "N")):
        ctx.name(tp, name, f"{c}{T0}:{c}{T1}")
    ctx.name(tp, "tp_Data", f"B{T0}:K{T1}")
    ctx.sample(tp, "Trips", f"B{T0}:K{T1}")
    # sample: Jan 2 .. today, odometer continuous per vehicle
    odo = {"2021 Honda CR-V": 41250, "2019 Ford Transit": 68120}
    weights = [w for *_, w in ROUTES]
    d, r = date(year, 1, 2), T0
    while d <= today and r <= T1:
        if d.weekday() < 5 or rnd.random() < 0.15:
            for _ in range(rnd.choice([0, 1, 1, 1, 2])):
                frm, to, why, miles, purpose, _w = rnd.choices(ROUTES, weights)[0]
                veh = "2019 Ford Transit" if (purpose == "Business" and rnd.random() < 0.3) \
                    else "2021 Honda CR-V"
                rt = "Yes" if miles < 30 else "No"
                dist = round(miles * rnd.uniform(0.96, 1.05), 0) * (2 if rt == "Yes" else 1)
                use_odo = rnd.random() < 0.6
                vals = [d, veh, purpose, frm, to, why]
                vals += ([odo[veh], odo[veh] + dist, None, "No"] if use_odo else
                         [None, None, round(dist / (2 if rt == "Yes" else 1), 1), rt])
                odo[veh] += dist
                for j, v in enumerate(vals):
                    tp.cell(r, 2 + j, v)
                r += 1
        d += timedelta(days=1)
    tp.freeze_panes = f"C{T0}"
    tp.auto_filter.ref = f"B{HDR}:N{T1}"
    S.print_setup(tp, f"A1:N{T0 + 40}", landscape=True, repeat_rows=f"{HDR}:{HDR}")
    S.protect(tp)

    # ------------------------------------------------------------ Year Summary
    ys = wb.create_sheet("Year Summary")
    S.setup_sheet(ys, "Mileage Summary", "", {"B": 14, "C": 13, "D": 13, "E": 13, "F": 13,
                  "G": 13, "H": 15}, band_to_col=8)
    ys["B2"] = '="Mileage Summary "&mil_Year'
    ys["B3"] = '=mil_Owner&"   |   prepared "&TEXT(TODAY(),"mmmm d, yyyy")'
    S.nav_links(ys, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    if ctx.macro:
        ctx.button(ys, "G5:H5", "ExportMileageSummary", "Export Summary", secondary=True)
    S.section(ys, 7, 2, "By month", span=7)
    S.header_row(ys, 8, 2, ["Month"] + PURPOSES + ["Total miles", "Deduction"])
    for m in range(12):
        r = 9 + m
        ys.cell(r, 2, f"=DATE(mil_Year,{m + 1},1)")
        rng = f'tp_Date,">="&B{r},tp_Date,"<"&DATE(mil_Year,{m + 2},1)'
        for j, p in enumerate(PURPOSES):
            ys.cell(r, 3 + j, f'=SUMIFS(tp_Miles,{rng},tp_Purpose,"{p}")')
            S.style_calc(ys.cell(r, 3 + j), "#,##0", S.CENTER)
        ys.cell(r, 7, f"=SUM(C{r}:F{r})")
        ys.cell(r, 8, f"=SUMIFS(tp_Ded,{rng})")
        S.style_calc(ys.cell(r, 2), "mmmm", None)
        S.style_calc(ys.cell(r, 7), "#,##0", S.CENTER, bold=True)
        S.style_calc(ys.cell(r, 8), S.FMT_MONEY, S.RIGHT, bold=True)
    ys.cell(21, 2, "Total")
    S.style_calc(ys.cell(21, 2), bold=True, shade=True)
    for c in range(3, 9):
        L = S.col(c)
        ys.cell(21, c, f"=SUM({L}9:{L}20)")
        S.style_calc(ys.cell(21, c), S.FMT_MONEY if c == 8 else "#,##0",
                     S.RIGHT if c == 8 else S.CENTER, bold=True, shade=True)
    ctx.name(ys, "ys_Total", "G21")
    ctx.name(ys, "ys_Ded", "H21")
    ctx.name(ys, "ys_Business", "C21")

    S.section(ys, 23, 2, "By vehicle", span=7)
    S.header_row(ys, 24, 2, ["Vehicle", "", "Trips", "Business mi", "Total miles",
                             "Business use", "Last odometer"])
    ys.merge_cells("B24:C24")
    for i in range(VEHICLES):
        r = 25 + i
        ys.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        v = f"Settings!B{17 + i}"
        ys.cell(r, 2, f'=IF({v}="","",{v})')
        ys.cell(r, 4, f'=IF(B{r}="","",COUNTIF(tp_Vehicle,B{r}))')
        ys.cell(r, 5, f'=IF(B{r}="","",SUMIFS(tp_Miles,tp_Vehicle,B{r},tp_Purpose,"Business"))')
        ys.cell(r, 6, f'=IF(B{r}="","",SUMIFS(tp_Miles,tp_Vehicle,B{r}))')
        ys.cell(r, 7, f'=IF(OR(B{r}="",N(F{r})=0),"",E{r}/F{r})')
        ys.cell(r, 8, f'=IF(B{r}="","",MAX(N(Settings!C{17 + i}),SUMPRODUCT(MAX((tp_Vehicle=B{r})*("0"&tp_Odo2)))))')
        S.style_calc(ys.cell(r, 2))
        S.style_calc(ys.cell(r, 3))
        for c, fmt in ((4, "0"), (5, "#,##0"), (6, "#,##0"), (7, S.FMT_PCT), (8, "#,##0")):
            S.style_calc(ys.cell(r, c), fmt, S.CENTER)
    ctx.name(ys, "ys_LastOdo", f"H25:H{24 + VEHICLES}")
    S.note(ys, 31, 2, "Records kept for tax purposes. This summary is not tax advice; confirm "
                      "deductible amounts with your tax preparer.")
    S.print_setup(ys, "A1:H32", fit_tall=1)
    S.protect(ys)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Mileage Dashboard", "", [("< Start Here", "Start Here"),
                         ("Trips", "Trips"), ("Year Summary", "Year Summary")], index=1)
    db["B3"] = '="Tax year "&mil_Year&"   |   "&mil_Owner'
    if ctx.macro:
        ctx.button(db, "K5:M5", "StartNewYear", "Start New Year", secondary=True)
    kpi_row(db, 7, [("Business miles", "=ys_Business", "#,##0"),
                    ("Deduction (estimate)", "=ys_Ded", S.FMT_MONEY0),
                    ("Trips logged", '=COUNT(tp_Date)', S.FMT_INT),
                    ("Business share of miles", "=IF(ys_Total=0,0,ys_Business/ys_Total)", S.FMT_PCT)])
    kpi_row(db, 10, [("Medical + charity miles", "='Year Summary'!D21+'Year Summary'!E21", "#,##0"),
                     ("Average business trip (mi)",
                      '=IFERROR(ys_Business/COUNTIF(tp_Purpose,"Business"),0)', "0.0"),
                     ("Total miles", "=ys_Total", "#,##0"),
                     ("Last trip", '=IF(COUNT(tp_Date)=0,"",MAX(tp_Date))', S.FMT_DATE)])
    bar_chart(db, "B13", "Miles by month and purpose",
              Reference(ys, min_col=3, max_col=6, min_row=8, max_row=20),
              Reference(ys, min_col=2, min_row=9, max_row=20),
              [S.ACCENT, S.SAND, S.ACCENT_MID, S.RULE], stacked=True, width=29.5, height=8)
    S.print_setup(db, "A1:N31", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Trips", "Year Summary", "Settings"]]
