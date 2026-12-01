"""#2 Earned Value (EVM) Tracker: time-phased PV/EV/AC, cumulative metrics (CV, SV,
CPI, SPI, EAC, ETC, VAC, TCPI), S-curve, CPI/SPI trend, control accounts, history."""
from __future__ import annotations

from datetime import date

from openpyxl.chart import Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule

import style as S
from builders.common import (BuildContext, TemplateSpec, dashboard_sheet, kpi_row,
                             line_chart)

PERIODS = 24
P0 = 9
P1 = P0 + PERIODS - 1
CAS = 30
HIST = 60

SPEC = TemplateSpec(
    slug="evm-tracker",
    name="Earned Value Tracker",
    tagline="Cost and schedule performance with CPI, SPI, EAC and an S-curve, period by period",
    what_it_does=[
        "Enter planned value (PV), earned value (EV) and actual cost (AC) per period.",
        "Calculates CV, SV, CPI, SPI, EAC (three methods), ETC, VAC, TCPI, % complete and "
        "% spent at the latest reported period.",
        "S-curve of cumulative PV, EV and AC, plus a CPI/SPI trend chart.",
        "Optional control-account breakdown and a period-close history.",
    ],
    steps=[
        "Settings: project name, first period date, Monthly or Weekly periods and the "
        "green/yellow thresholds for CPI and SPI.",
        "Plan & Actuals: enter the planned value (PV) of every period. Their total is the "
        "Budget at Completion (BAC).",
        "Each period, enter the earned value (EV) and actual cost (AC) of that period.",
        "Dashboard: the status period is the last one with both EV and AC.",
        "Control Accounts (optional): the same metrics by work package or department.",
    ],
    macros=[
        ("Close Period", "saves this period's metrics and your status comment to the "
                         "History sheet."),
        ("Export Report", "saves the Dashboard as a PDF status report."),
        ("Clear Sample Data", "removes the example project data."),
    ],
    xlsx_notes=[
        "History: copy the Dashboard numbers into the next History row at each period close.",
        "PDF: select the Dashboard, then File > Save As > PDF.",
    ],
    faq=[
        ("What do CPI and SPI mean?", "CPI = EV / AC (value earned per dollar spent). SPI = EV / "
         "PV (work done vs. work planned). Above 1.0 is good, below 1.0 is over budget or "
         "behind schedule."),
        ("Which EAC should I use?", "EAC (CPI) assumes current cost efficiency continues; EAC "
         "(budget rate) assumes remaining work goes as planned; EAC (CPI x SPI) also weights "
         "schedule pressure. Most teams report EAC (CPI)."),
        ("What is TCPI?", "The cost efficiency needed on the remaining work to finish on "
         "budget: (BAC - EV) / (BAC - AC). Above 1.1 is usually hard to achieve."),
        ("Do I enter cumulative or period values?", "Period values (what happened in that "
         "period only). The sheet accumulates them."),
        ("How do I measure EV?", "Any consistent method: % complete x budget, 0/50/100 or "
         "milestone weights. Use the same method every period."),
    ],
    capacity=[f"{PERIODS} periods (months or weeks)", f"{CAS} control accounts",
              f"{HIST} history snapshots"],
    vba_modules=["modEvm.bas"],
    nav=[("Dashboard", "Dashboard"), ("Plan & Actuals", "Plan & Actuals"),
         ("Control Accounts", "Control Accounts"), ("History", "History"),
         ("Settings", "Settings")],
)

PV_SHAPE = [3, 5, 7, 9, 11, 12, 12, 11, 10, 8, 7, 5]
BAC = 480000
CA_SAMPLE = [("1.1", "Project management", "Alex", 0.09, 0.96, 1.02),
             ("1.2", "Requirements and design", "Jordan", 0.14, 1.00, 0.97),
             ("1.3", "Development", "Sam", 0.38, 0.86, 0.91),
             ("1.4", "Testing", "Priya", 0.16, 0.80, 0.95),
             ("1.5", "Training and rollout", "Morgan", 0.11, 0.70, 1.00),
             ("1.6", "Hardware and licenses", "Chris", 0.12, 1.00, 0.88)]


def sample_series(n_reported: int):
    pv = [round(BAC * s / 100, 0) for s in PV_SHAPE]
    cum_pv, run = [], 0
    for v in pv:
        run += v
        cum_pv.append(run)
    ev, ac, cum_ev_prev, cum_ac_prev = [], [], 0, 0
    for k in range(n_reported):
        spi = 0.98 - 0.012 * k
        cpi = 0.99 - 0.009 * k
        cev = round(cum_pv[k] * spi, 0)
        cac = round(cev / cpi, 0)
        ev.append(cev - cum_ev_prev)
        ac.append(cac - cum_ac_prev)
        cum_ev_prev, cum_ac_prev = cev, cac
    return pv, ev, ac


def build(ctx: BuildContext):
    wb = ctx.wb
    today = date.today()
    # sample: monthly project that started 7 months ago, reported through last month
    m = today.month - 7
    start = date(today.year + (m - 1) // 12, (m - 1) % 12 + 1, 1)
    n_rep = 7

    # ------------------------------------------------------------ Settings
    st = wb.create_sheet("Settings")
    S.setup_sheet(st, "Settings", "Project details, periods and thresholds",
                  {"B": 30, "C": 18, "D": 4, "E": 50}, tab_color=S.MUTED, band_to_col=5)
    S.nav_links(st, 5, 2, [("< Start Here", "Start Here"), ("Plan & Actuals", "Plan & Actuals")])
    rows = [(7, "Project name", "Customer Portal Upgrade", None, "evm_Project"),
            (8, "Project manager", "Alex Morgan", None, "evm_PM"),
            (10, "First period starts", start, S.FMT_DATE, "evm_Start"),
            (11, "Period length", "Monthly", None, "evm_Freq"),
            (13, "CPI / SPI green at or above", 0.95, "0.00", "evm_Green"),
            (14, "CPI / SPI yellow at or above", 0.90, "0.00", "evm_Yellow")]
    for r, label, v, fmt, name in rows:
        S.style_label(st.cell(r, 2, label), bold=True)
        S.style_input(st.cell(r, 3, v), fmt)
        ctx.name(st, name, f"C{r}")
    S.list_validation(st, "C11", '"Monthly,Weekly"')
    S.date_validation(st, "C10")
    S.number_validation(st, "C13:C14", "decimal", 0, 2, "Enter a ratio such as 0.95.")
    S.note(st, 13, 5, "Below the yellow threshold the indicator turns red.")
    S.note(st, 10, 5, "Every period date on Plan & Actuals is calculated from this one.")
    S.protect(st)

    # ------------------------------------------------------------ Plan & Actuals
    pa = wb.create_sheet("Plan & Actuals")
    widths = {"B": 6, "C": 12, "D": 13, "E": 13, "F": 13, "G": 14, "H": 14, "I": 14,
              "J": 12, "K": 12, "L": 8, "M": 8, "N": 14, "O": 10, "P": 3}
    widths.update({c: 10 for c in "QRSTUV"})
    S.setup_sheet(pa, "Plan & Actuals", "Period values in, cumulative performance out",
                  widths, band_to_col=15)
    S.nav_links(pa, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.section(pa, 7, 4, "Enter per period", span=3)
    S.section(pa, 7, 7, "Cumulative and indices (calculated)", span=9)
    S.header_row(pa, 8, 2, ["#", "Period", "Planned value (PV)", "Earned value (EV)",
                            "Actual cost (AC)", "Cum. PV", "Cum. EV", "Cum. AC", "CV", "SV",
                            "CPI", "SPI", "EAC (CPI)", "% complete"], height=34)
    S.header_row(pa, 8, 17, ["Planned (PV)", "Earned (EV)", "Actual cost (AC)", "CPI", "SPI",
                             "Target 1.0"], height=34)
    for r in range(P0, P1 + 1):
        k = r - P0 + 1
        pa.row_dimensions[r].height = 18
        pa.cell(r, 2, k)
        S.style_calc(pa.cell(r, 2), "0", S.CENTER, shade=True)
        prev = f"C{r - 1}"
        pa.cell(r, 3, "=evm_Start" if k == 1 else
                f'=IF(evm_Freq="Weekly",{prev}+7,DATE(YEAR({prev}),MONTH({prev})+1,1))')
        S.style_calc(pa.cell(r, 3), S.FMT_DATE_SHORT, S.CENTER, shade=True)
        rep = f'OR(E{r}="",F{r}="")'
        f = {
            7: f"=SUM($D${P0}:D{r})",
            8: f'=IF({rep},"",SUM($E${P0}:E{r}))',
            9: f'=IF({rep},"",SUM($F${P0}:F{r}))',
            10: f'=IF(H{r}="","",H{r}-I{r})',
            11: f'=IF(H{r}="","",H{r}-G{r})',
            12: f'=IF(OR(H{r}="",N(I{r})=0),"",H{r}/I{r})',
            13: f'=IF(OR(H{r}="",G{r}=0),"",H{r}/G{r})',
            14: f'=IF(OR(L{r}="",N(L{r})=0),"",evm_BAC/L{r})',
            15: f'=IF(OR(H{r}="",evm_BAC=0),"",H{r}/evm_BAC)',
            17: f"=G{r}",
            18: f'=IF(H{r}="",NA(),H{r})',
            19: f'=IF(I{r}="",NA(),I{r})',
            20: f'=IF(L{r}="",NA(),L{r})',
            21: f'=IF(M{r}="",NA(),M{r})',
            22: "=1",
        }
        for c, formula in f.items():
            pa.cell(r, c, formula)
        S.calc_range(pa, f"G{r}:K{r}", S.FMT_MONEY0, S.RIGHT)
        S.calc_range(pa, f"L{r}:M{r}", "0.00", S.CENTER)
        S.style_calc(pa.cell(r, 14), S.FMT_MONEY0, S.RIGHT)
        S.style_calc(pa.cell(r, 15), S.FMT_PCT, S.CENTER)
        for c in range(17, 23):
            pa.cell(r, c).font = S.font(8, color=S.MUTED)
    S.input_range(pa, f"D{P0}:F{P1}", S.FMT_MONEY0, S.RIGHT)
    S.number_validation(pa, f"D{P0}:F{P1}", "decimal", 0, None, "Enter 0 or a positive amount.")
    for col_ in "QRSTUV":
        pa.column_dimensions[col_].hidden = True
    t = P1 + 1
    pa.cell(t, 3, "Total")
    S.style_calc(pa.cell(t, 3), None, S.CENTER, bold=True, shade=True)
    for c in (4, 5, 6):
        L = S.col(c)
        pa.cell(t, c, f"=SUM({L}{P0}:{L}{P1})")
        S.style_calc(pa.cell(t, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    ctx.name(pa, "evm_BAC", f"D{t}")
    S.note(pa, t + 1, 4, "Total planned value = Budget at Completion (BAC).")
    for name, c in (("evm_No", "B"), ("evm_Date", "C"), ("evm_PV", "D"), ("evm_EV", "E"),
                    ("evm_AC", "F"), ("evm_cPV", "G"), ("evm_cEV", "H"), ("evm_cAC", "I"),
                    ("evm_CPIs", "L"), ("evm_SPIs", "M")):
        ctx.name(pa, name, f"{c}{P0}:{c}{P1}")
    ctx.name(pa, "chartna_EVM", f"R{P0}:U{P1}")   # #N/A on purpose: hidden chart gaps
    for idx in ("L", "M"):
        rng = f"{idx}{P0}:{idx}{P1}"
        pa.conditional_formatting.add(rng, FormulaRule(
            formula=[f'AND(ISNUMBER({idx}{P0}),{idx}{P0}>=evm_Green)'], font=S.font(10, True, S.GOOD)))
        pa.conditional_formatting.add(rng, FormulaRule(
            formula=[f'AND(ISNUMBER({idx}{P0}),{idx}{P0}<evm_Yellow)'], font=S.font(10, True, S.BAD)))
        pa.conditional_formatting.add(rng, FormulaRule(
            formula=[f'ISNUMBER({idx}{P0})'], font=S.font(10, True, S.WARN)))
    pv, ev, ac = sample_series(n_rep)
    for i, v in enumerate(pv):
        pa.cell(P0 + i, 4, v)
    for i in range(n_rep):
        pa.cell(P0 + i, 5, ev[i])
        pa.cell(P0 + i, 6, ac[i])
    ctx.sample(pa, "Periods", f"D{P0}:F{P1}")
    pa.freeze_panes = f"D{P0}"
    S.print_setup(pa, f"A1:O{t + 1}", landscape=True)
    S.protect(pa)

    # ------------------------------------------------------------ Control Accounts
    ca = wb.create_sheet("Control Accounts")
    S.setup_sheet(ca, "Control Accounts", "Optional: performance by work package, department "
                  "or contract", {"B": 9, "C": 30, "D": 12, "E": 13, "F": 13, "G": 13, "H": 8,
                                  "I": 12, "J": 11, "K": 13, "L": 12}, band_to_col=12)
    S.nav_links(ca, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(ca, 7, 2, ["Code", "Control account", "Owner", "Budget (BAC)", "EV to date",
                            "AC to date", "CPI", "CV", "% complete", "EAC", "VAC"], height=30)
    c0, c1 = 8, 7 + CAS
    S.input_range(ca, f"B{c0}:D{c1}")
    S.input_range(ca, f"E{c0}:G{c1}", S.FMT_MONEY0, S.RIGHT)
    for r in range(c0, c1 + 1):
        ca.row_dimensions[r].height = 18
        ca.cell(r, 8, f'=IF(OR(F{r}="",N(G{r})=0),"",F{r}/G{r})')
        ca.cell(r, 9, f'=IF(F{r}="","",F{r}-G{r})')
        ca.cell(r, 10, f'=IF(OR(F{r}="",N(E{r})=0),"",F{r}/E{r})')
        ca.cell(r, 11, f'=IF(OR(H{r}="",N(H{r})=0),"",E{r}/H{r})')
        ca.cell(r, 12, f'=IF(K{r}="","",E{r}-K{r})')
    S.calc_range(ca, f"H{c0}:H{c1}", "0.00", S.CENTER)
    S.calc_range(ca, f"I{c0}:I{c1}", S.FMT_MONEY0, S.RIGHT)
    S.calc_range(ca, f"J{c0}:J{c1}", S.FMT_PCT, S.CENTER)
    S.calc_range(ca, f"K{c0}:L{c1}", S.FMT_MONEY0, S.RIGHT)
    t2 = c1 + 1
    ca.cell(t2, 3, "Total")
    S.style_calc(ca.cell(t2, 3), bold=True, shade=True)
    for c in (5, 6, 7, 9, 11, 12):
        L = S.col(c)
        ca.cell(t2, c, f"=SUM({L}{c0}:{L}{c1})")
        S.style_calc(ca.cell(t2, c), S.FMT_MONEY0, S.RIGHT, bold=True, shade=True)
    ca.cell(t2, 8, f'=IF(G{t2}=0,"",F{t2}/G{t2})')
    S.style_calc(ca.cell(t2, 8), "0.00", S.CENTER, bold=True, shade=True)
    ca.cell(t2, 10, f'=IF(E{t2}=0,"",F{t2}/E{t2})')
    S.style_calc(ca.cell(t2, 10), S.FMT_PCT, S.CENTER, bold=True, shade=True)
    rng = f"H{c0}:H{t2}"
    ca.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND(ISNUMBER(H{c0}),H{c0}<evm_Yellow)'], font=S.font(10, True, S.BAD)))
    ca.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND(ISNUMBER(H{c0}),H{c0}<evm_Green)'], font=S.font(10, True, S.WARN)))
    ca.conditional_formatting.add(rng, FormulaRule(
        formula=[f'ISNUMBER(H{c0})'], font=S.font(10, True, S.GOOD)))
    cev = sum(ev)
    cac = sum(ac)
    for i, (code, desc, owner, share, evf, cpi) in enumerate(CA_SAMPLE):
        r = c0 + i
        e = round(cev * share * evf / sum(s * f for _, _, _, s, f, _ in CA_SAMPLE), 0)
        for j, v in enumerate([code, desc, owner, round(BAC * share, 0), e, round(e / cpi, 0)]):
            ca.cell(r, 2 + j, v)
    ctx.sample(ca, "CAs", f"B{c0}:G{c1}")
    S.note(ca, t2 + 2, 3, "Tip: control-account totals should match the status period on "
                          "Plan & Actuals.")
    ca.freeze_panes = f"D{c0}"
    S.print_setup(ca, f"A1:L{t2 + 2}", landscape=True)
    S.protect(ca)

    # ------------------------------------------------------------ History
    hs = wb.create_sheet("History")
    S.setup_sheet(hs, "History", "Snapshot of each closed period", {
        "B": 12, "C": 7, "D": 12, "E": 13, "F": 13, "G": 13, "H": 13, "I": 8, "J": 8,
        "K": 13, "L": 50}, tab_color=S.MUTED, band_to_col=12)
    S.nav_links(hs, 5, 2, [("< Start Here", "Start Here"), ("Dashboard", "Dashboard")])
    S.header_row(hs, 7, 2, ["Closed on", "Period", "Period date", "BAC", "PV", "EV", "AC",
                            "CPI", "SPI", "EAC", "Status comment"], height=30)
    h0, h1 = 8, 7 + HIST
    S.input_range(hs, f"B{h0}:B{h1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(hs, f"C{h0}:C{h1}", "0", S.CENTER)
    S.input_range(hs, f"D{h0}:D{h1}", S.FMT_DATE_SHORT, S.CENTER)
    S.input_range(hs, f"E{h0}:H{h1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(hs, f"I{h0}:J{h1}", "0.00", S.CENTER)
    S.input_range(hs, f"K{h0}:K{h1}", S.FMT_MONEY0, S.RIGHT)
    S.input_range(hs, f"L{h0}:L{h1}", align=S.WRAP)
    ctx.name(hs, "hist_Data", f"B{h0}:L{h1}")
    ctx.sample(hs, "History", f"B{h0}:L{h1}")
    hs.freeze_panes = f"B{h0}"
    S.protect(hs)

    # ------------------------------------------------------------ Dashboard
    db = dashboard_sheet(ctx, "Earned Value Dashboard", "", [("< Start Here", "Start Here"),
                         ("Plan & Actuals", "Plan & Actuals"), ("History", "History")], index=1)
    db["B2"] = '=evm_Project&" - Earned Value"'
    db["B3"] = ('=IF(evm_StatusNo=0,"No actuals yet: enter EV and AC on Plan & Actuals",'
                '"Status at period "&evm_StatusNo&" ("&TEXT(INDEX(evm_Date,evm_StatusNo),'
                '"mmm d, yyyy")&")   |   "&evm_PM)')
    if ctx.macro:
        ctx.button(db, "I5:J5", "ClosePeriod", "Close Period")
        ctx.button(db, "K5:M5", "ExportEvmReport", "Export Report", secondary=True)
    # status period index (hidden helper)
    db["O6"] = (f"=SUMPRODUCT(MAX((evm_EV<>\"\")*(evm_AC<>\"\")*evm_No))")
    db["O6"].font = S.font(8, color=S.WHITE)
    ctx.name(db, "evm_StatusNo", "O6")

    def at(name):
        return f'IF(evm_StatusNo=0,"",INDEX({name},evm_StatusNo))'

    kpi_row(db, 7, [("Budget at completion (BAC)", "=evm_BAC", S.FMT_MONEY0),
                    ("Planned value (PV)", "=" + at("evm_cPV"), S.FMT_MONEY0),
                    ("Earned value (EV)", "=" + at("evm_cEV"), S.FMT_MONEY0),
                    ("Actual cost (AC)", "=" + at("evm_cAC"), S.FMT_MONEY0)])
    kpi_row(db, 10, [("Cost performance (CPI)", "=" + at("evm_CPIs"), "0.00"),
                     ("Schedule performance (SPI)", "=" + at("evm_SPIs"), "0.00"),
                     ("Estimate at completion (EAC)", '=IF(OR(B11="",N(B11)=0),"",B8/B11)',
                      S.FMT_MONEY0),
                     ("Variance at completion (VAC)", '=IF(H11="","",B8-H11)', S.FMT_MONEY0)])
    for ref in ("B11", "E11"):
        db.conditional_formatting.add(ref, FormulaRule(
            formula=[f"AND(ISNUMBER({ref}),{ref}>=evm_Green)"], font=S.serif(20, False, S.GOOD)))
        db.conditional_formatting.add(ref, FormulaRule(
            formula=[f"AND(ISNUMBER({ref}),{ref}<evm_Yellow)"], font=S.serif(20, False, S.BAD)))
        db.conditional_formatting.add(ref, FormulaRule(
            formula=[f"ISNUMBER({ref})"], font=S.serif(20, False, S.WARN)))
    db.conditional_formatting.add("K11", FormulaRule(
        formula=["AND(ISNUMBER(K11),K11<0)"], font=S.serif(20, False, S.BAD)))

    S.section(db, 13, 2, "Performance detail", span=6)
    S.header_row(db, 14, 2, ["Measure", "", "Value", "How it is calculated", "", ""])
    db.merge_cells("B14:C14")
    db.merge_cells("E14:G14")
    detail = [
        ("Cost variance (CV)", '=IF(H8="","",H8-K8)', S.FMT_MONEY0, "EV - AC"),
        ("Schedule variance (SV)", '=IF(H8="","",H8-E8)', S.FMT_MONEY0, "EV - PV"),
        ("% complete", '=IF(OR(H8="",B8=0),"",H8/B8)', S.FMT_PCT, "EV / BAC"),
        ("% spent", '=IF(OR(K8="",B8=0),"",K8/B8)', S.FMT_PCT, "AC / BAC"),
        ("Estimate to complete (ETC)", '=IF(H11="","",H11-K8)', S.FMT_MONEY0, "EAC - AC"),
        ("To-complete index (TCPI)", '=IF(OR(H8="",K8=""),"",IF(B8-K8<=0,"",(B8-H8)/(B8-K8)))', "0.00",
         "(BAC - EV) / (BAC - AC)"),
        ("EAC (budget rate)", '=IF(H8="","",K8+B8-H8)', S.FMT_MONEY0, "AC + (BAC - EV)"),
        ("EAC (CPI x SPI)", '=IF(OR(B11="",E11="",N(B11)*N(E11)=0),"",K8+(B8-H8)/(B11*E11))',
         S.FMT_MONEY0, "AC + (BAC - EV) / (CPI x SPI)"),
    ]
    for i, (label, f, fmt, how) in enumerate(detail):
        r = 15 + i
        db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        db.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        S.style_calc(db.cell(r, 2, label), bold=True)
        S.style_calc(db.cell(r, 3))
        S.style_calc(db.cell(r, 4, f), fmt, S.RIGHT)
        S.style_calc(db.cell(r, 5, how))
        db.cell(r, 5).font = S.font(9, color=S.MUTED)
        for c in (6, 7):
            S.style_calc(db.cell(r, c))
        db.row_dimensions[r].height = 19
    db.conditional_formatting.add("D15:D16", FormulaRule(
        formula=["AND(ISNUMBER(D15),D15<0)"], font=S.font(10, True, S.BAD)))

    S.section(db, 13, 9, "Status comment", span=5)
    db.merge_cells("I14:M19")
    S.style_input(db["I14"], align=S.WRAP)
    for r in range(14, 20):
        for c in range(9, 14):
            db.cell(r, c).border = S.INPUT_BOX
    db["I14"] = ("Development is behind plan after the vendor API delay; testing started two "
                 "weeks late. Recovery plan: add one developer for 6 weeks.")
    ctx.name(db, "evm_Comment", "I14:M19")
    ctx.sample(db, "Comment", "I14:M19")
    S.note(db, 20, 9, "Saved to History with each Close Period.")

    pa_ref = wb["Plan & Actuals"]
    line_chart(db, "B25", "S-curve: cumulative PV, EV and AC",
               Reference(pa_ref, min_col=17, max_col=19, min_row=8, max_row=P0 + 11),
               Reference(pa_ref, min_col=3, min_row=P0, max_row=P0 + 11),
               [S.MUTED, S.ACCENT, S.SAND], money=True, dashed=(0,))
    line_chart(db, "H25", "CPI and SPI trend",
               Reference(pa_ref, min_col=20, max_col=22, min_row=8, max_row=P0 + 11),
               Reference(pa_ref, min_col=3, min_row=P0, max_row=P0 + 11),
               [S.ACCENT, S.SAND, S.RULE], number_format="0.00", dashed=(2,))
    S.note(db, 40, 2, "Charts show the first 12 periods; extend their data range on Plan & "
                      "Actuals if your project is longer.")
    S.print_setup(db, "A1:N41", landscape=True, fit_tall=1)
    S.protect(db)

    wb._sheets = [wb[n] for n in ["Start Here", "Dashboard", "Plan & Actuals",
                                  "Control Accounts", "History", "Settings"]]
