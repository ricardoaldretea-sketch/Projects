"""User Guide PDF + README.txt for each template, from its TemplateSpec."""
from __future__ import annotations

from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (KeepTogether, ListFlowable, ListItem, Paragraph,
                                SimpleDocTemplate, Spacer, Table, TableStyle)

import style as S
from builders.common import DIST, TemplateSpec

INK, ACCENT, ACCENT_DARK = (colors.HexColor("#" + c) for c in (S.INK, S.ACCENT, S.ACCENT_DARK))
LIGHT, BAND, MUTED = (colors.HexColor("#" + c) for c in (S.PAPER, S.BAND, S.MUTED))
INPUT = colors.HexColor("#" + S.INPUT_FILL)
STONE, RULE = colors.HexColor("#" + S.STONE), colors.HexColor("#" + S.RULE)

base = dict(fontName="Helvetica", fontSize=10, leading=14, textColor=INK)
st = {
    "body": ParagraphStyle("body", **base),
    "small": ParagraphStyle("small", **{**base, "fontSize": 8.5, "leading": 11, "textColor": MUTED}),
    "h1": ParagraphStyle("h1", **{**base, "fontName": "Times-Bold", "fontSize": 15,
                                  "leading": 18, "textColor": INK, "spaceBefore": 14,
                                  "spaceAfter": 6}),
    "h2": ParagraphStyle("h2", **{**base, "fontName": "Helvetica-Bold", "fontSize": 10.5,
                                  "spaceBefore": 6, "spaceAfter": 2}),
    "cell": ParagraphStyle("cell", **{**base, "fontSize": 9, "leading": 12}),
    "cellb": ParagraphStyle("cellb", **{**base, "fontName": "Helvetica-Bold", "fontSize": 9,
                                        "leading": 12}),
}


def bullets(items, numbered=False):
    return ListFlowable(
        [ListItem(Paragraph(t, st["body"]), leftIndent=14) for t in items],
        bulletType="1" if numbered else "bullet", start="1" if numbered else None,
        bulletFontSize=8 if not numbered else 9, leftIndent=14, bulletColor=ACCENT_DARK)


def callout(title, lines):
    rows = [[Paragraph(f"<b>{title}</b>", st["cellb"])]] + [[Paragraph(l, st["cell"])] for l in lines]
    t = Table(rows, colWidths=[6.9 * inch])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
        ("LINEBEFORE", (0, 0), (0, -1), 2, ACCENT),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return t


def two_col(rows, widths=(1.8, 5.1), header=None):
    data = ([[Paragraph(f"<b>{h.upper()}</b>", ParagraphStyle("hh", parent=st["cellb"],
                                                               fontSize=8)) for h in header]]
            if header else [])
    data += [[Paragraph(f"<b>{a}</b>", st["cell"]), Paragraph(b, st["cell"])] for a, b in rows]
    t = Table(data, colWidths=[w * inch for w in widths])
    style = [("LINEBELOW", (0, 0), (-1, -1), 0.4, colors.HexColor("#" + S.BORDER)),
             ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 4),
             ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]
    if header:
        style += [("BACKGROUND", (0, 0), (-1, 0), STONE),
                  ("LINEBELOW", (0, 0), (-1, 0), 0.8, INK)]
    for i in range(1 if header else 0, len(data)):
        if i % 2 == 0:
            style.append(("BACKGROUND", (0, i), (-1, i), BAND))
    t.setStyle(TableStyle(style))
    return t


def build_guide(spec: TemplateSpec, out: Path):
    def page(canvas, doc):
        w, h = LETTER
        canvas.saveState()
        if doc.page == 1:
            canvas.setFillColor(MUTED)
            canvas.setFont("Helvetica-Bold", 8)
            canvas.drawString(0.75 * inch, h - 0.62 * inch, "USER GUIDE")
            canvas.setFillColor(INK)
            canvas.setFont("Times-Roman", 30)
            canvas.drawString(0.75 * inch, h - 1.05 * inch, spec.name)
            canvas.setStrokeColor(ACCENT)
            canvas.setLineWidth(1)
            canvas.line(0.75 * inch, h - 1.25 * inch, w - 0.75 * inch, h - 1.25 * inch)
        else:
            canvas.setStrokeColor(RULE)
            canvas.setLineWidth(0.5)
            canvas.line(0.75 * inch, h - 0.55 * inch, w - 0.75 * inch, h - 0.55 * inch)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(MUTED)
        canvas.drawString(0.75 * inch, 0.5 * inch, f"{spec.name}  |  User Guide")
        canvas.drawRightString(w - 0.75 * inch, 0.5 * inch, f"Page {doc.page}")
        canvas.restoreState()

    doc = SimpleDocTemplate(str(out), pagesize=LETTER, leftMargin=0.75 * inch,
                            rightMargin=0.75 * inch, topMargin=0.75 * inch,
                            bottomMargin=0.8 * inch, title=f"{spec.name} - User Guide",
                            author="", subject=spec.tagline)
    f = [Spacer(1, 0.75 * inch), Paragraph(f"<i>{spec.tagline}</i>", st["body"])]

    f += [Paragraph("What's in the download", st["h1"]), two_col([
        (f"{spec.name}.xlsm", "Full version with buttons (macros). Excel for Windows 2016 or "
                              "newer, including Microsoft 365."),
        (f"{spec.name}.xlsx", "No-macro version. Excel for Mac, Excel for the web, and any "
                              "Excel that blocks macros. All formulas, dashboards and charts work."),
        ("User Guide (this PDF)", "Setup, daily use and answers to common questions."),
    ])]
    f += [Paragraph("What it does", st["h1"]), bullets(spec.what_it_does)]

    f += [Paragraph("1. Open the file", st["h1"]), KeepTogether([
        callout("Windows: unblock the file first (once)", [
            "Windows blocks macros in files downloaded from the internet. Before opening:",
            "Right-click the .xlsm file > <b>Properties</b> > check <b>Unblock</b> "
            "(bottom of the General tab) > <b>OK</b>.",
            "If you unzipped a folder, unblock the .zip before extracting.",
            "A red bar saying <b>Microsoft has blocked macros</b> means this step is still "
            "needed: close the file, unblock it, open it again.",
        ]),
        Spacer(1, 6),
        callout("Enable the macros", [
            "Open the .xlsm. If a yellow bar says <b>SECURITY WARNING</b>, click "
            "<b>Enable Content</b>.",
            "Still no buttons? File > Options > Trust Center > Trust Center Settings > "
            "Macro Settings: choose 'Disable all macros with notification', then reopen.",
        ]),
        Spacer(1, 6),
        callout("Mac, Excel for the web, iPad", [
            "Use the <b>.xlsx</b> version. Everything calculates; tasks the buttons automate "
            "are done by hand (see section 4).",
        ]),
    ])]

    f += [Paragraph("2. Quick start", st["h1"]), bullets(spec.steps, numbered=True),
          Spacer(1, 4),
          Paragraph("<b>Yellow cells</b> are where you type. Everything else is calculated and "
                    "locked so formulas are not overwritten by accident. Sheets are protected "
                    "<b>without a password</b>: Review > Unprotect Sheet if you want to customize.",
                    st["body"]),
          Paragraph("The file opens with <b>example data</b> so you can see how it works. "
                    "Click <b>Clear Sample Data</b> on the Start Here sheet (or delete the "
                    "yellow cells in the .xlsx) when you are ready to use your own.", st["body"])]

    f += [Paragraph("3. Buttons (.xlsm)", st["h1"]),
          two_col(spec.macros, header=("Button", "What it does")),
          Spacer(1, 4),
          Paragraph("The macros only work inside this workbook: they never connect to the "
                    "internet, run other programs or delete files. The VBA code is not locked; "
                    "press Alt+F11 to read it.", st["small"])]

    f += [Paragraph("4. Using the .xlsx (no macros)", st["h1"]), bullets(spec.xlsx_notes)]
    f += [Paragraph("Capacity", st["h1"]), bullets(spec.capacity)]
    if spec.requires_365:
        f += [Paragraph("Requires Microsoft 365 or Excel 2021+ (uses dynamic array functions).",
                        st["body"])]

    f += [Paragraph("FAQ", st["h1"])]
    for q, a in spec.faq + [
        ("The buttons do nothing.", "Macros are disabled: see section 1 (Unblock, then Enable "
         "Content). The .xlsx has no buttons by design."),
        ("Can I use it on Google Sheets?", "It is designed for Excel. Google Sheets can open the "
         ".xlsx, but some formatting and charts may look different."),
    ]:
        f.append(KeepTogether([Paragraph(q, st["h2"]), Paragraph(a, st["body"])]))

    f += [KeepTogether([
        Paragraph("License", st["h1"]),
        Paragraph("For your personal use or internal use in your business. You may not "
                  "resell, share or redistribute the files, modified or not.", st["body"]),
        Spacer(1, 6),
        Paragraph("Questions? Contact us through the shop where you bought this file. We are happy to help.",
                  st["body"])])]
    doc.build(f, onFirstPage=page, onLaterPages=page)


def build_readme(spec: TemplateSpec, out: Path):
    lines = [
        spec.name.upper(), "=" * len(spec.name), "", spec.tagline, "",
        "FILES", "-----",
        f"{spec.name}.xlsm             Full version with buttons (Excel for Windows 2016+ / 365)",
        f"{spec.name}.xlsx             No-macro version (Mac, Excel for the web, iPad)",
        f"{spec.name} - User Guide.pdf  Setup instructions and FAQ", "",
        "QUICK START", "-----------",
        "1. Windows: right-click the .xlsm > Properties > check 'Unblock' > OK.",
        "2. Open it and click 'Enable Content'.",
        "3. Read the 'Start Here' sheet. Yellow cells are where you type.",
        "4. Click 'Clear Sample Data' when you are ready to use your own data.", "",
        "Mac / Excel for the web: use the .xlsx file.", "",
        "The macros only work inside the workbook (no internet, no other files).",
        "The VBA code is unlocked: press Alt+F11 to read it.", "",
        "License: personal use or internal business use. Do not resell or share.",
        "Questions? Contact us through the shop where you bought this file.", "",
    ]
    out.write_text("\r\n".join(lines), encoding="utf-8")


def build_docs(spec: TemplateSpec) -> list[Path]:
    d = DIST / spec.slug
    d.mkdir(parents=True, exist_ok=True)
    guide = d / f"{spec.name} - User Guide.pdf"
    readme = d / "README.txt"
    build_guide(spec, guide)
    build_readme(spec, readme)
    return [guide, readme]
