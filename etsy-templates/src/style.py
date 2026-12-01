"""Shared visual system for every template in the catalog.

One palette, one font, one button style. Builders must use these helpers instead of
ad-hoc colors so the whole catalog looks like one product family.
"""
from __future__ import annotations

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------- palette
# Light, editorial look: white pages, charcoal type, forest-green accent, warm neutrals.
# No dark title bands or white-on-dark headers.
INK = "23262B"          # charcoal: titles, numbers, chart series
ACCENT = "3E6B5A"       # forest green: rules, bars, primary buttons
ACCENT_DARK = "2C4F42"
ACCENT_MID = "A9C7BA"   # light bars (planned work)
ACCENT_LIGHT = "E8F0EC"
SAND = "C8A46B"         # secondary accent (charts)
STONE = "F2EFE9"        # table headers
PAPER = "FAF8F4"        # KPI tiles, panels
BAND = "F8F6F2"         # zebra rows
BORDER = "E3DED5"
RULE = "CFC8BB"
MUTED = "7A7468"
WHITE = "FFFFFF"
INPUT_FILL = "FFFAEF"   # every editable cell, everywhere
INPUT_BORDER = "EEE2C4"
INPUT_FONT = "1F4E79"
GOOD = "3C7A4E"
GOOD_LIGHT = "E3F0E6"
WARN = "B7802A"
WARN_LIGHT = "F7EBD3"
BAD = "B1473B"
BAD_LIGHT = "F6E1DD"

# Macro buttons (drawn by Excel COM): primary = forest, secondary = outlined stone
BUTTON = {"fill": ACCENT, "font": WHITE, "fill_secondary": STONE, "font_secondary": ACCENT_DARK,
          "line_secondary": RULE, "font_size": 10}

FONT_NAME = "Arial"
SERIF = "Georgia"       # titles only; installed on Windows and Mac

# ---------------------------------------------------------------- number formats
FMT_MONEY = '"$"#,##0.00;[Red]-"$"#,##0.00;"-"'
FMT_MONEY0 = '"$"#,##0;[Red]-"$"#,##0;"-"'
FMT_INT = '#,##0;-#,##0;"-"'
FMT_PCT = '0%;-0%;"-"'
FMT_PCT1 = '0.0%;-0.0%;"-"'
FMT_DATE = "mmm d, yyyy"
FMT_DATE_SHORT = "m/d/yy"
FMT_MONTH = "mmm yyyy"

# ---------------------------------------------------------------- primitives
thin = Side(style="thin", color=BORDER)
hair = Side(style="hair", color=RULE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
BOTTOM = Border(bottom=thin)
INPUT_BOX = Border(*(Side(style="thin", color=INPUT_BORDER),) * 4)


def font(size=10, bold=False, color=INK, italic=False, underline=None, name=FONT_NAME):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic,
                underline=underline)


def serif(size=20, bold=False, color=INK, italic=False):
    return font(size, bold, color, italic, name=SERIF)


TITLE_FONT = serif(22, False, INK)
SUBTITLE_FONT = font(10, False, MUTED)


def fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


LEFT = Alignment(horizontal="left", vertical="center", indent=1)
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center", indent=1)
WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)


# ---------------------------------------------------------------- sheet scaffolding
def setup_sheet(ws, title: str, subtitle: str = "", widths: dict | None = None,
                tab_color: str = ACCENT, band_to_col: int = 14):
    """Serif title + muted subtitle on white, closed by a thin accent rule (row 3)."""
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab_color
    ws.column_dimensions["A"].width = 2.5
    for col_, w in (widths or {}).items():
        ws.column_dimensions[col_].width = w
    ws.row_dimensions[1].height = 12
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 20
    t = ws.cell(2, 2, title)
    t.font = TITLE_FONT
    t.alignment = Alignment(vertical="bottom")
    s = ws.cell(3, 2, subtitle)
    s.font = SUBTITLE_FONT
    s.alignment = Alignment(vertical="top")
    for c in range(2, band_to_col + 1):
        ws.cell(3, c).border = Border(bottom=Side(style="thin", color=ACCENT))
    ws.row_dimensions[4].height = 10


def section(ws, row: int, col: int, text: str, span: int = 4):
    c = ws.cell(row, col, text)
    c.font = serif(12, True, INK)
    c.alignment = Alignment(vertical="bottom")
    for i in range(span):
        ws.cell(row, col + i).border = Border(bottom=Side(style="thin", color=RULE))
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 15, 20)
    return c


def header_row(ws, row: int, col: int, labels: list[str], height: float = 24):
    """Stone fill, dark small caps, darker rule below."""
    ws.row_dimensions[row].height = height
    for i, label in enumerate(labels):
        c = ws.cell(row, col + i, label.upper() if label else label)
        c.font = font(8, True, INK)
        c.fill = fill(STONE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(top=Side(style="thin", color=RULE),
                          bottom=Side(style="thin", color=INK),
                          left=Side(style="thin", color=STONE),
                          right=Side(style="thin", color=STONE))


def style_input(cell, fmt: str | None = None, align=None):
    cell.fill = fill(INPUT_FILL)
    cell.font = font(10, color=INPUT_FONT)
    cell.border = INPUT_BOX
    cell.protection = cell.protection.copy(locked=False)
    if fmt:
        cell.number_format = fmt
    cell.alignment = align or LEFT


def style_calc(cell, fmt: str | None = None, align=None, bold=False, shade=False):
    cell.font = font(10, bold)
    cell.border = Border(bottom=thin)
    if shade:
        cell.fill = fill(BAND)
    if fmt:
        cell.number_format = fmt
    cell.alignment = align or LEFT


def style_label(cell, bold=False, color=INK, align=None):
    cell.font = font(10, bold, color)
    cell.alignment = align or LEFT


def input_range(ws, ref: str, fmt: str | None = None, align=None):
    for row in ws[ref]:
        for c in row:
            style_input(c, fmt, align)


def calc_range(ws, ref: str, fmt: str | None = None, align=None, shade=False):
    for row in ws[ref]:
        for c in row:
            style_calc(c, fmt, align, shade=shade)


def kpi(ws, row: int, col: int, label: str, formula: str, fmt: str, span: int = 2):
    """Two-row KPI tile: paper fill, accent bar on the left, small label, big number."""
    bar = Side(style="thick", color=ACCENT)
    for i in range(span):
        for r in (row, row + 1):
            c = ws.cell(r, col + i)
            c.fill = fill(PAPER)
            c.border = Border(left=bar if i == 0 else None,
                              top=Side(style="thin", color=BORDER) if r == row else None,
                              bottom=Side(style="thin", color=BORDER) if r == row + 1 else None,
                              right=Side(style="thin", color=BORDER) if i == span - 1 else None)
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1,
                   end_column=col + span - 1)
    lab = ws.cell(row, col, label.upper())
    lab.font = font(8, True, MUTED)
    lab.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
    val = ws.cell(row + 1, col, formula)
    val.font = serif(20, False, INK)
    val.number_format = fmt
    val.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 18
    ws.row_dimensions[row + 1].height = 34


def note(ws, row: int, col: int, text: str, color=MUTED, size=9):
    c = ws.cell(row, col, text)
    c.font = font(size, False, color, italic=True)
    c.alignment = Alignment(vertical="center")
    return c


def nav_links(ws, row: int, col: int, targets: list[tuple[str, str]]):
    """Quiet text links to other sheets (work with or without macros).

    Each link merges as many columns as it needs so the label is never clipped."""
    from openpyxl.worksheet.hyperlink import Hyperlink
    ws.row_dimensions[row].height = 20
    c0 = col
    for label, sheet in targets:
        text = label if label.startswith("<") else f"{label}  \u203a"
        text = text.replace("< ", "\u2039  ")
        need, span, width = len(text) + 3, 0, 0.0
        while width < need:
            width += ws.column_dimensions[get_column_letter(c0 + span)].width or 8.43
            span += 1
        if span > 1:
            ws.merge_cells(start_row=row, start_column=c0, end_row=row, end_column=c0 + span - 1)
        c = ws.cell(row, c0, text)
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sheet}'!A1", display=text)
        c.font = font(9, True, ACCENT_DARK)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for i in range(span):
            ws.cell(row, c0 + i).border = Border(bottom=Side(style="thin", color=ACCENT_MID))
        c0 += span


def list_validation(ws, ref: str, source: str, strict: bool = True, prompt: str | None = None):
    dv = DataValidation(type="list", formula1=source, allow_blank=True,
                        showErrorMessage=strict)
    if prompt:
        dv.promptTitle, dv.prompt, dv.showInputMessage = "Tip", prompt, True
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def number_validation(ws, ref: str, kind: str = "decimal", minimum=0, maximum=None,
                      message: str = "Enter a number."):
    if maximum is None:
        dv = DataValidation(type=kind, operator="greaterThanOrEqual", formula1=str(minimum))
    else:
        dv = DataValidation(type=kind, operator="between", formula1=str(minimum),
                            formula2=str(maximum))
    dv.error, dv.errorTitle, dv.showErrorMessage = message, "Invalid value", True
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def date_validation(ws, ref: str):
    dv = DataValidation(type="date", operator="greaterThan", formula1="1")
    dv.error, dv.errorTitle, dv.showErrorMessage = "Enter a date, e.g. 3/15/2027.", "Invalid date", True
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def define_name(wb, name: str, ws, ref: str):
    """Workbook-level name. VBA and tests address everything through names."""
    from openpyxl.utils.cell import absolute_coordinate, quote_sheetname
    dn = DefinedName(name, attr_text=f"{quote_sheetname(ws.title)}!{absolute_coordinate(ref)}")
    wb.defined_names[name] = dn


def protect(ws):
    """Lock formulas, leave inputs editable. No password (documented in the guide)."""
    p = ws.protection
    p.sheet = True
    p.formatColumns = False   # False = allowed
    p.formatRows = False
    p.formatCells = False
    p.autoFilter = False
    p.sort = True
    p.selectLockedCells = False
    p.selectUnlockedCells = False


def zebra(ws, ref: str, formula_col: str, first_row: int):  # noqa: D401
    """Subtle banding on filled rows only."""
    ws.conditional_formatting.add(
        ref, FormulaRule(formula=[f"AND(${formula_col}{first_row}<>\"\",MOD(ROW(),2)=0)"],
                         fill=fill(BAND), stopIfTrue=False))


def print_setup(ws, area: str, landscape: bool = False, fit_wide: int = 1, fit_tall: int = 0,
                repeat_rows: str | None = None):
    ws.print_area = area
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = fit_wide
    ws.page_setup.fitToHeight = fit_tall
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = True
    if repeat_rows:
        ws.print_title_rows = repeat_rows


def col(n: int) -> str:
    return get_column_letter(n)


def chart_defaults(chart, title: str | None = None, axes: bool = True):
    """Apply the safe-rendering defaults Excel needs."""
    from openpyxl.chart.text import RichText, Text
    from openpyxl.chart.title import Title
    from openpyxl.drawing.text import (CharacterProperties, Font as DFont, Paragraph,
                                       ParagraphProperties, RegularTextRun)

    def props(size, bold=False, color=INK):
        return CharacterProperties(latin=DFont(typeface=FONT_NAME), sz=size * 100, b=bold,
                                   solidFill=color)

    chart.roundedCorners = False
    chart.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props(9, color=MUTED)),
                                       endParaRPr=props(9, color=MUTED))])
    if title:
        run = RegularTextRun(rPr=props(11, True), t=title)
        para = Paragraph(pPr=ParagraphProperties(defRPr=props(11, True)), r=[run])
        chart.title = Title(tx=Text(rich=RichText(p=[para])), overlay=False)
    if chart.legend is not None:
        chart.legend.overlay = False
        chart.legend.position = "b"
    if axes:
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.y_axis.majorGridlines = None
    chart.style = 2
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill=BORDER))
    return chart


def axis_format(axis, code: str):
    from openpyxl.chart.data_source import NumFmt
    axis.numFmt = NumFmt(formatCode=code, sourceLinked=False)
