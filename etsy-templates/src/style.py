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
INK = "1F2A44"          # headings, header bands
ACCENT = "1A7F8E"       # teal: buttons, bars, highlights
ACCENT_DARK = "125C67"
ACCENT_LIGHT = "D7EEF1"
BAND = "F3F5F8"         # zebra / panels
BORDER = "D0D5DD"
MUTED = "6B7280"
WHITE = "FFFFFF"
INPUT_FILL = "FFF6DB"   # every editable cell, everywhere
INPUT_FONT = "1D3F8F"
GOOD = "2E8B57"
GOOD_LIGHT = "DDF2E5"
WARN = "C98A00"
WARN_LIGHT = "FCEFCF"
BAD = "C0392B"
BAD_LIGHT = "F8DEDB"

# Excel shape colors for the COM step (RGB as Excel's BGR long is computed there)
BUTTON = {"fill": ACCENT, "fill_secondary": INK, "font": WHITE, "font_size": 10}

FONT_NAME = "Arial"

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
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
BOTTOM = Border(bottom=thin)


def font(size=10, bold=False, color=INK, italic=False, underline=None):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic,
                underline=underline)


def fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


LEFT = Alignment(horizontal="left", vertical="center", indent=1)
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center", indent=1)
WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)


# ---------------------------------------------------------------- sheet scaffolding
def setup_sheet(ws, title: str, subtitle: str = "", widths: dict | None = None,
                tab_color: str = ACCENT, band_to_col: int = 14):
    """Title band in rows 1-3, gutter column A, gridlines off."""
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab_color
    ws.column_dimensions["A"].width = 2.5
    for col, w in (widths or {}).items():
        ws.column_dimensions[col].width = w
    for c in range(1, band_to_col + 1):
        for r in (1, 2, 3):
            ws.cell(r, c).fill = fill(INK)
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 20
    t = ws.cell(2, 2, title)
    t.font = font(18, True, WHITE)
    t.alignment = Alignment(vertical="center")
    s = ws.cell(3, 2, subtitle)
    s.font = font(10, False, "C9D2E3", italic=True)
    s.alignment = Alignment(vertical="top")
    ws.row_dimensions[4].height = 10


def section(ws, row: int, col: int, text: str, span: int = 4):
    c = ws.cell(row, col, text)
    c.font = font(11, True, ACCENT_DARK)
    for i in range(span):
        ws.cell(row, col + i).border = Border(bottom=Side(style="medium", color=ACCENT))
    return c


def header_row(ws, row: int, col: int, labels: list[str], height: float = 22):
    ws.row_dimensions[row].height = height
    for i, label in enumerate(labels):
        c = ws.cell(row, col + i, label)
        c.font = font(10, True, WHITE)
        c.fill = fill(INK)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX


def style_input(cell, fmt: str | None = None, align=None):
    cell.fill = fill(INPUT_FILL)
    cell.font = font(10, color=INPUT_FONT)
    cell.border = BOX
    cell.protection = cell.protection.copy(locked=False)
    if fmt:
        cell.number_format = fmt
    cell.alignment = align or LEFT


def style_calc(cell, fmt: str | None = None, align=None, bold=False, shade=False):
    cell.font = font(10, bold)
    cell.border = BOX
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
    """Two-row KPI tile: small label, big number."""
    for i in range(span):
        for r in (row, row + 1):
            ws.cell(r, col + i).fill = fill(ACCENT_LIGHT)
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1,
                   end_column=col + span - 1)
    lab = ws.cell(row, col, label)
    lab.font = font(9, True, ACCENT_DARK)
    lab.alignment = Alignment(horizontal="center", vertical="bottom")
    val = ws.cell(row + 1, col, formula)
    val.font = font(16, True, INK)
    val.number_format = fmt
    val.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row + 1].height = 30


def note(ws, row: int, col: int, text: str, color=MUTED, size=9):
    c = ws.cell(row, col, text)
    c.font = font(size, False, color, italic=True)
    c.alignment = Alignment(vertical="center")
    return c


def nav_links(ws, row: int, col: int, targets: list[tuple[str, str]]):
    """Hyperlink 'pills' to other sheets. Works with or without macros."""
    ws.row_dimensions[row].height = 20
    for i, (label, sheet) in enumerate(targets):
        c = ws.cell(row, col + i, label)
        from openpyxl.worksheet.hyperlink import Hyperlink
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sheet}'!A1", display=label)
        c.font = font(9, True, ACCENT_DARK, underline=None)
        c.fill = fill(ACCENT_LIGHT)
        c.alignment = CENTER
        c.border = BOX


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


def zebra(ws, ref: str, formula_col: str, first_row: int):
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
    return chart


def axis_format(axis, code: str):
    from openpyxl.chart.data_source import NumFmt
    axis.numFmt = NumFmt(formatCode=code, sourceLinked=False)
