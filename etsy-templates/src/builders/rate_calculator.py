"""#22 Freelance Rate & Project Quote Calculator: from desired income to hourly and day
rate (with a sensitivity table), then a phased project quote at that rate."""
from __future__ import annotations

from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Side

import style as S
from builders.common import BuildContext, TemplateSpec, kpi_row

PHASES = 12

SPEC = TemplateSpec(
    slug="freelance-rate-calculator",
    name="Freelance Rate and Quote Calculator",
    tagline="Work out the hourly rate you really need, then quote projects at that rate",
    what_it_does=[
        "Starts from the income you want to take home, your costs and your time off.",
        "Accounts for non-billable time (admin, sales, learning) that most people forget.",
        "Minimum and recommended hourly rate, day rate and a sensitivity table.",
        "Project quote by phases with contingency, discount and deposit, plus the effective "
        "hourly rate of a fixed price.",
    ],
    steps=[
        "Rate Calculator: enter your target take-home pay, tax estimate and yearly costs.",
        "Enter your weeks off, hours per day and the share of time that is billable.",
        "Read your minimum and recommended rate. The table shows how they change with "
        "billable time.",
        "Project Quote: list the phases and hours; the quote uses your recommended rate.",
    ],
    macros=[("Export Quote", "saves the Project Quote as a PDF to send to your client."),
            ("Clear Sample Data", "removes the example costs and quote phases.")],
    xlsx_notes=["Everything calculates with formulas: the .xlsx version is complete.",
                "PDF: select Project Quote, then File > Save As > PDF."],
    faq=[
        ("Why is my rate higher than I expected?", "Because only part of your time is billable "
         "and you also pay for software, equipment, insurance, taxes and time off. Employees do "
         "not see these costs; freelancers must charge for them."),
        ("What is a good billable share?", "Many solo freelancers bill 50-70% of their working "
         "hours. The rest goes to admin, sales and learning."),
        ("What tax rate should I enter?", "An estimate of your total income tax rate. Ask your "
         "tax preparer; this file is not tax advice."),
        ("Fixed price or hourly?", "Use the Project Quote to set a fixed price from an hourly "
         "estimate. The 'effective hourly rate' tells you what you earn if the hours run over."),
    ],
    capacity=["12 cost lines", f"{PHASES} quote phases"],
    vba_modules=["modRate.bas"],
    nav=[("Rate Calculator", "Rate Calculator"), ("Project Quote", "Project Quote")],
)

COSTS = [("Software and subscriptions", 1800), ("Computer and equipment", 1200),
         ("Health insurance", 5400), ("Retirement savings", 6000), ("Business insurance", 600),
         ("Accounting and legal", 900), ("Phone and internet", 1100), ("Coworking / home office", 2400),
         ("Marketing and website", 700), ("Education and conferences", 800)]
QUOTE = [("Discovery", "Kickoff call, goals, research", 6), ("Design", "Concepts and two revision rounds", 22),
         ("Build", "Development of 8 pages", 40), ("Content", "Copy and image setup", 10),
         ("Testing", "Browser and device checks", 8), ("Launch", "Go-live and training session", 6)]


def build(ctx: BuildContext):
    wb = ctx.wb
    # ------------------------------------------------------------ Rate Calculator
    rc = wb.create_sheet("Rate Calculator")
    S.setup_sheet(rc, "Rate Calculator", "From the life you want to the rate you need",
                  {"B": 40, "C": 15, "D": 4, "E": 30, "F": 15, "G": 4, "H": 12, "I": 12, "J": 12,
                   "K": 12, "L": 12, "M": 12}, band_to_col=13)
    S.nav_links(rc, 5, 2, [("< Start Here", "Start Here"), ("Project Quote", "Project Quote")])
    S.section(rc, 7, 2, "Income and taxes", span=2)
    inputs = [(8, "Take-home pay you want per year", 70000, S.FMT_MONEY0, "rt_Net"),
              (9, "Estimated income tax rate", 0.25, "0%", "rt_Tax"),
              (10, "Profit buffer (savings, slow months)", 0.10, "0%", "rt_Buffer")]
    for r, label, v, fmt, name in inputs:
        S.style_label(rc.cell(r, 2, label))
        S.style_input(rc.cell(r, 3, v), fmt, S.RIGHT)
        ctx.name(rc, name, f"C{r}")
    S.section(rc, 12, 2, "Your time", span=2)
    time_inputs = [(13, "Working days per week", 5, "0", "rt_Days"),
                   (14, "Hours per working day", 7.5, "0.0", "rt_Hours"),
                   (15, "Weeks off per year (vacation, holidays, sick)", 7, "0", "rt_Off"),
                   (16, "Billable share of working time", 0.6, "0%", "rt_Bill")]
    for r, label, v, fmt, name in time_inputs:
        S.style_label(rc.cell(r, 2, label))
        S.style_input(rc.cell(r, 3, v), fmt, S.RIGHT)
        ctx.name(rc, name, f"C{r}")
    S.number_validation(rc, "C9:C10", "decimal", 0, 0.9, "Enter a percentage.")
    S.number_validation(rc, "C16", "decimal", 0.05, 1, "Enter 5% to 100%.")
    S.number_validation(rc, "C13", "decimal", 1, 7, "Days per week (1-7).")
    S.number_validation(rc, "C15", "decimal", 0, 51, "Weeks off (0-51).")

    S.section(rc, 7, 5, "Yearly business costs", span=2)
    S.header_row(rc, 8, 5, ["Cost", "Per year"], height=20)
    S.input_range(rc, "E9:E20")
    S.input_range(rc, "F9:F20", S.FMT_MONEY0, S.RIGHT)
    for i, (n, v) in enumerate(COSTS):
        rc.cell(9 + i, 5, n)
        rc.cell(9 + i, 6, v)
    rc.cell(21, 5, "Total costs")
    S.style_calc(rc.cell(21, 5), bold=True, shade=True)
    rc.cell(21, 6, "=SUM(F9:F20)")
    S.style_calc(rc.cell(21, 6), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    ctx.name(rc, "rt_Costs", "F21")
    ctx.sample(rc, "Costs", "E9:F20")

    S.section(rc, 18, 2, "How it adds up", span=2)
    calc = [(19, "Income needed before tax", '=IF(rt_Tax>=1,0,rt_Net/(1-rt_Tax))', S.FMT_MONEY0, "rt_Gross"),
            (20, "+ Business costs", "=rt_Costs", S.FMT_MONEY0, None),
            (21, "+ Profit buffer", "=(rt_Gross+rt_Costs)*rt_Buffer", S.FMT_MONEY0, None),
            (22, "Revenue you need per year", "=rt_Gross+rt_Costs+C21", S.FMT_MONEY0, "rt_Revenue"),
            (24, "Working weeks per year", "=MAX(0,52-rt_Off)", "0", "rt_Weeks"),
            (25, "Working hours per year", "=rt_Weeks*rt_Days*rt_Hours", "#,##0", "rt_WorkH"),
            (26, "Billable hours per year", "=rt_WorkH*rt_Bill", "#,##0", "rt_BillH")]
    for r, label, f, fmt, name in calc:
        total = r == 22
        S.style_label(rc.cell(r, 2, label), bold=total)
        S.style_calc(rc.cell(r, 3, f), fmt, S.RIGHT, bold=total)
        if name:
            ctx.name(rc, name, f"C{r}")
    rc.cell(22, 3).border = Border(top=Side(style="medium", color=S.INK))

    kpi_rows = 28
    for i, (label, f, fmt) in enumerate([
            ("Minimum hourly rate", '=IF(rt_BillH=0,0,(rt_Gross+rt_Costs)/rt_BillH)', S.FMT_MONEY0),
            ("Recommended hourly rate", "=IF(rt_BillH=0,0,CEILING(rt_Revenue/rt_BillH,5))", S.FMT_MONEY0),
            ("Day rate", "=rt_Rec*rt_Hours", S.FMT_MONEY0),
            ("Monthly revenue goal", "=rt_Revenue/12", S.FMT_MONEY0)]):
        c = 2 + (i % 2) * 3
        r = kpi_rows + (i // 2) * 3
        S.kpi(rc, r, c, label, f, fmt, span=2)
        ctx.name(rc, ["rt_Min", "rt_Rec", "rt_Day", "rt_Month"][i], f"{S.col(c)}{r + 1}")
    rc.cell(29, 5).font = S.serif(22, False, S.ACCENT_DARK)
    S.note(rc, 34, 2, "Recommended rate = revenue you need / billable hours, rounded up to $5. "
                      "Day rate = recommended rate x hours per day.")

    S.section(rc, 7, 8, "Hourly rate by billable share and take-home pay", span=6)
    rc.cell(8, 8, "Billable ↓  /  Take-home →").font = S.font(8, True, S.MUTED)
    nets = [-20000, -10000, 0, 10000, 20000]
    shares = [0.4, 0.5, 0.6, 0.7, 0.8, 0.9]
    for j, dn in enumerate(nets):
        c = rc.cell(9, 9 + j, f"=MAX(0,rt_Net+({dn}))")
        c.number_format, c.font, c.fill, c.alignment = S.FMT_MONEY0, S.font(9, True), S.fill(S.STONE), S.CENTER
    for i, sh in enumerate(shares):
        r = 10 + i
        c = rc.cell(r, 8, sh)
        c.number_format, c.font, c.fill, c.alignment = "0%", S.font(9, True), S.fill(S.STONE), S.CENTER
        for j in range(len(nets)):
            L = S.col(9 + j)
            f = (f"=IF(rt_WorkH*$H{r}=0,0,CEILING(((({L}$9/(1-rt_Tax))+rt_Costs)*(1+rt_Buffer))"
                 f"/(rt_WorkH*$H{r}),5))")
            cell = rc.cell(r, 9 + j, f)
            cell.number_format, cell.alignment, cell.font = S.FMT_MONEY0, S.CENTER, S.font(10)
            cell.border = Border(*(Side(style="thin", color=S.WHITE),) * 4)
        rc.row_dimensions[r].height = 22
    rc.conditional_formatting.add("I10:M15", ColorScaleRule(start_type="min", start_color=S.WHITE,
                                                            end_type="max", end_color=S.ACCENT_MID))
    rc.conditional_formatting.add("I10:M15", FormulaRule(
        formula=["AND(ABS($H10-rt_Bill)<0.001,I$9=rt_Net)"], font=S.font(10, True, S.INK),
        border=Border(*(Side(style="medium", color=S.INK),) * 4)))
    S.note(rc, 16, 8, "Outlined cell = your current inputs. Recommended rates include the buffer.")
    S.print_setup(rc, "A1:M35", landscape=True, fit_tall=1)
    S.protect(rc)

    # ------------------------------------------------------------ Project Quote
    pq = wb.create_sheet("Project Quote")
    S.setup_sheet(pq, "", "", {"B": 24, "C": 34, "D": 9, "E": 12, "F": 14, "G": 2.5, "H": 18,
                               "I": 14}, band_to_col=6)
    head = [("B2", "=qt_From", S.serif(22, False, S.INK)), ("B3", "=qt_Contact", S.font(9, color=S.MUTED)),
            ("F2", "QUOTE", S.serif(26, False, S.ACCENT))]
    for ref, v, f in head:
        pq[ref] = v
        pq[ref].font = f
    pq["F2"].alignment = Alignment(horizontal="right", vertical="bottom")
    S.nav_links(pq, 5, 8, [("Rate Calculator", "Rate Calculator")])
    ctx.button(pq, "H7:I8", "ExportQuote", "Export Quote")
    S.section(pq, 6, 8, "Your details", span=2)
    for r, (label, v, name) in enumerate([("From", "Riley Chen Design", "qt_From"),
                                          ("Contact", "riley@rileychen.example  ·  (503) 555-0147", "qt_Contact")]):
        S.style_label(pq.cell(10 + r * 2, 8, label), bold=True)
        S.style_input(pq.cell(11 + r * 2, 8, v))
        pq.merge_cells(start_row=11 + r * 2, start_column=8, end_row=11 + r * 2, end_column=9)
        ctx.name(pq, name, f"H{11 + r * 2}")
    fields = [(6, "Client", "Harbor Coffee Co.", None, "qt_Client"),
              (7, "Project", "Website redesign", None, "qt_Project"),
              (8, "Date", "=TODAY()", S.FMT_DATE, None)]
    for r, label, v, fmt, name in fields:
        S.style_label(pq.cell(r, 2, label), bold=True, color=S.ACCENT_DARK)
        c = pq.cell(r, 3, v)
        (S.style_calc if name is None else S.style_input)(c, fmt)
        if name:
            ctx.name(pq, name, f"C{r}")
    S.header_row(pq, 10, 2, ["Phase", "Description", "Hours", "Rate", "Amount"])
    q0, q1 = 11, 10 + PHASES
    S.input_range(pq, f"B{q0}:C{q1}")
    S.input_range(pq, f"D{q0}:D{q1}", "0.0", S.CENTER)
    for r in range(q0, q1 + 1):
        pq.cell(r, 5, f'=IF(D{r}="","",rt_Rec)')
        pq.cell(r, 6, f'=IF(D{r}="","",D{r}*E{r})')
        S.style_calc(pq.cell(r, 5), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(pq.cell(r, 6), S.FMT_MONEY0, S.RIGHT)
    for i, (ph, desc, h) in enumerate(QUOTE):
        pq.cell(q0 + i, 2, ph)
        pq.cell(q0 + i, 3, desc)
        pq.cell(q0 + i, 4, h)
    ctx.sample(pq, "Quote", f"B{q0}:D{q1}")
    t = q1 + 2
    rows = [("Labor", f"=SUM(F{q0}:F{q1})", False, S.FMT_MONEY0),
            ("Materials and costs", 350, True, S.FMT_MONEY0),
            ("Contingency %", 0.10, True, "0%"),
            ("Contingency", f"=ROUND((F{t}+F{t + 1})*F{t + 2},0)", False, S.FMT_MONEY0),
            ("Discount", 0, True, S.FMT_MONEY0),
            ("PROJECT PRICE", f"=F{t}+F{t + 1}+F{t + 3}-F{t + 4}", False, S.FMT_MONEY0),
            ("Deposit to start (%)", 0.4, True, "0%"),
            ("Deposit amount", f"=ROUND(F{t + 5}*F{t + 6},0)", False, S.FMT_MONEY0)]
    for i, (label, v, inp, fmt) in enumerate(rows):
        r = t + i
        S.style_label(pq.cell(r, 5, label), bold=True, align=S.RIGHT)
        c = pq.cell(r, 6, v)
        (S.style_input if inp else S.style_calc)(c, fmt, S.RIGHT)
    pq.cell(t + 5, 6).fill, pq.cell(t + 5, 6).font = S.fill(S.ACCENT_LIGHT), S.serif(14, True, S.INK)
    for cc in (5, 6):
        pq.cell(t + 5, cc).border = Border(top=Side(style="medium", color=S.INK),
                                           bottom=Side(style="thin", color=S.INK))
    pq.row_dimensions[t + 5].height = 24
    ctx.name(pq, "qt_Price", f"F{t + 5}")
    S.style_label(pq.cell(t, 2, "Timeline and terms"), bold=True, color=S.ACCENT_DARK)
    pq.merge_cells(start_row=t + 1, start_column=2, end_row=t + 4, end_column=3)
    S.style_input(pq.cell(t + 1, 2, "About 6 weeks from the deposit. Two revision rounds per "
                                    "phase included; extra work billed at the hourly rate."), align=S.WRAP)
    for rr in range(t + 1, t + 5):
        for cc in (2, 3):
            pq.cell(rr, cc).border = S.INPUT_BOX
    # internal check
    S.section(pq, t, 8, "Internal (not printed)", span=2)
    for i, (label, f, fmt) in enumerate([("Total hours", f"=SUM(D{q0}:D{q1})", "0.0"),
                                         ("Effective rate", f"=IF(SUM(D{q0}:D{q1})=0,0,(F{t + 5}-F{t + 1})/SUM(D{q0}:D{q1}))",
                                          S.FMT_MONEY0),
                                         ("If hours run 20% over", f"=IF(SUM(D{q0}:D{q1})=0,0,(F{t + 5}-F{t + 1})/(SUM(D{q0}:D{q1})*1.2))",
                                          S.FMT_MONEY0)]):
        S.style_label(pq.cell(t + 1 + i, 8, label))
        S.style_calc(pq.cell(t + 1 + i, 9, f), fmt, S.RIGHT, shade=True)
    S.print_setup(pq, f"A1:G{t + 9}")
    S.protect(pq)

    wb._sheets = [wb[n] for n in ["Start Here", "Rate Calculator", "Project Quote"]]
