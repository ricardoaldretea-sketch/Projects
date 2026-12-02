"""Shared scaffolding for template builders.

Every builder module exposes:
    SPEC: TemplateSpec           metadata (name, slug, sheets, guide content)
    build(ctx: BuildContext)     fills ctx.wb

A build runs twice: once with ctx.macro=True (base for the .xlsm; buttons recorded in
the manifest and added later by Excel COM) and once with ctx.macro=False (the final
macro-free .xlsx).
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment

import style as S

ROOT = Path(__file__).resolve().parents[2]
BUILD = ROOT / "build"
DIST = ROOT / "dist"
VBA = ROOT / "src" / "vba"

SAMPLE_PREFIX = "smp_"   # names starting with this are cleared by "Clear Sample Data"


@dataclass
class TemplateSpec:
    slug: str
    name: str                     # product file name, e.g. "Invoice Generator"
    tagline: str
    what_it_does: list[str]
    steps: list[str]              # "How to use" on Start Here (both versions)
    macros: list[tuple[str, str]]  # (button caption, what it does) for Start Here + guide
    xlsx_notes: list[str]         # how to do the macro tasks by hand in the .xlsx
    faq: list[tuple[str, str]]
    capacity: list[str]
    vba_modules: list[str]        # file names under src/vba/<slug>/
    nav: list[tuple[str, str]]    # (label, sheet name)
    requires_365: bool = False


@dataclass
class Button:
    sheet: str
    anchor: str          # cell range the button covers, e.g. "J5:K6"
    macro: str
    caption: str
    secondary: bool = False


@dataclass
class BuildContext:
    spec: TemplateSpec
    macro: bool
    wb: Workbook = field(default_factory=Workbook)
    buttons: list[Button] = field(default_factory=list)

    def button(self, ws, anchor: str, macro: str, caption: str, secondary=False):
        """Reserve a button area. In the .xlsx it shows a hint instead."""
        if self.macro:
            self.buttons.append(Button(ws.title, anchor, macro, caption, secondary))
        else:
            first = anchor.split(":")[0]
            c = ws[first]
            c.value = f"({caption}: see the .xlsm version)"
            c.font = S.font(8, color=S.MUTED, italic=True)
            c.alignment = Alignment(vertical="center")

    def name(self, ws, name: str, ref: str):
        S.define_name(self.wb, name, ws, ref)

    def sample(self, ws, key: str, ref: str):
        """Register a range of sample input data (cleared by Clear Sample Data)."""
        S.define_name(self.wb, f"{SAMPLE_PREFIX}{key}", ws, ref)


def build_start_here(ctx: BuildContext):
    spec = ctx.spec
    ws = ctx.wb.active
    ws.title = "Start Here"
    S.setup_sheet(ws, spec.name, spec.tagline, {"B": 4, "C": 34, "D": 34, "E": 34, "F": 4},
                  band_to_col=6)
    r = 5
    S.nav_links(ws, r, 3, spec.nav[:3])
    if len(spec.nav) > 3:
        S.nav_links(ws, r + 1, 3, spec.nav[3:6])
        r += 1
    r += 2

    def block(title, lines, numbered=False):
        nonlocal r
        S.section(ws, r, 2, title, span=4)
        r += 1
        for i, line in enumerate(lines, 1):
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
            c = ws.cell(r, 3, f"{i}. {line}" if numbered else f"•  {line}")
            c.font = S.font(10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.row_dimensions[r].height = 15 * max(1, (len(line) // 95) + 1)
            r += 1
        r += 1

    block("What this template does", spec.what_it_does)
    block("How to use it", spec.steps, numbered=True)

    # Legend
    S.section(ws, r, 2, "Color legend", span=4)
    r += 1
    S.style_input(ws.cell(r, 3, "Yellow cells: type here"))
    ws.cell(r, 4, "White/grey cells: formulas (locked)").font = S.font(10)
    ws.cell(r, 4).border = S.BOX
    r += 1
    S.note(ws, r, 3, "Sheets are protected without a password so formulas are not overwritten "
                     "by accident. Review > Unprotect Sheet to customize.")
    r += 2

    if ctx.macro:
        block("Buttons (macros)", [f"{cap}: {what}" for cap, what in spec.macros])
        block("Enable macros (one time)", [
            "Right-click the downloaded file > Properties > check 'Unblock' > OK (Windows "
            "blocks macros in files from the internet until you do this).",
            "Open the file and click 'Enable Content' on the yellow bar.",
            "The macros only work inside this workbook: no internet access, no other files "
            "touched. The VBA code is unlocked and commented (Alt+F11 to read it).",
        ], numbered=True)
        S.section(ws, r, 2, "Try it", span=4)
        r += 1
        ctx.button(ws, f"C{r}:C{r + 1}", "ClearSampleData", "Clear Sample Data", secondary=True)
        S.note(ws, r, 4, "Removes the example data so you can start with your own.")
        r += 3
    else:
        block("This is the no-macro version (.xlsx)", [
            "Works in Excel for Windows and Mac, Excel for the web and most viewers.",
            "All formulas, dashboards and charts work. Repetitive tasks are manual:",
            *spec.xlsx_notes,
            "To start fresh: delete the example rows in the yellow cells (formulas stay).",
        ])

    block("Capacity", spec.capacity)
    S.note(ws, r, 3, "Need help? Contact us through the shop where you bought this file. See the User Guide PDF for details.")
    ws.sheet_view.zoomScale = 100
    S.print_setup(ws, f"A1:F{r}")
    S.protect(ws)
    return ws


def save(ctx: BuildContext) -> Path:
    spec = ctx.spec
    ctx.wb.calculation.fullCalcOnLoad = True
    ctx.wb.active = 0
    for ws in ctx.wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Start Here"
    if ctx.macro:
        out = BUILD / spec.slug / f"{spec.name}_base.xlsx"
        out.parent.mkdir(parents=True, exist_ok=True)
        ctx.wb.save(out)
        manifest = {
            "slug": spec.slug,
            "name": spec.name,
            "base_xlsx": out.name,
            "xlsm": f"{spec.name}.xlsm",
            "vba_modules": ["_common/modCommon.bas"] + [f"{spec.slug}/{m}" for m in spec.vba_modules],
            "buttons": [b.__dict__ for b in ctx.buttons],
            "button_style": S.BUTTON,
        }
        (out.parent / "manifest.json").write_text(json.dumps(manifest, indent=2))
    else:
        out = DIST / spec.slug / f"{spec.name}.xlsx"
        out.parent.mkdir(parents=True, exist_ok=True)
        ctx.wb.save(out)
    return out


def run_builder(module) -> list[Path]:
    outs = []
    for macro in (True, False):
        ctx = BuildContext(module.SPEC, macro)
        build_start_here(ctx)
        module.build(ctx)
        outs.append(save(ctx))
    return outs


# ---------------------------------------------------------------- shared sheet helpers
def dashboard_sheet(ctx: BuildContext, title: str, subtitle: str, nav, index=None, cols=12,
                    sheet_name="Dashboard"):
    """Standard dashboard canvas: 12 equal columns (B..M), KPI tiles span 3 columns."""
    ws = (ctx.wb.create_sheet(sheet_name, index) if index is not None
          else ctx.wb.create_sheet(sheet_name))
    S.setup_sheet(ws, title, subtitle, {S.col(c): 12.5 for c in range(2, 2 + cols)},
                  band_to_col=1 + cols)
    ws.column_dimensions[S.col(2 + cols)].width = 2.5
    S.nav_links(ws, 5, 2, nav)
    return ws


def kpi_row(ws, row: int, tiles):
    """tiles: list of (label, formula, fmt) - up to 4, each 3 columns wide."""
    for i, (label, formula, fmt) in enumerate(tiles):
        S.kpi(ws, row, 2 + i * 3, label, formula, fmt, span=3)


def table_block(ws, top: int, left: int, headers: list[str], n_rows: int,
                inputs: dict | None = None, formulas: dict | None = None, row_height=18):
    """Header + n_rows. inputs: {col_offset: (fmt, align)}; formulas: {col_offset:
    (template using {r}, fmt, align)}. Returns (first_row, last_row)."""
    S.header_row(ws, top, left, headers, height=30)
    first, last = top + 1, top + n_rows
    for r in range(first, last + 1):
        ws.row_dimensions[r].height = row_height
        for off, (fmt, align) in (inputs or {}).items():
            S.style_input(ws.cell(r, left + off), fmt, align)
        for off, (tpl, fmt, align) in (formulas or {}).items():
            c = ws.cell(r, left + off, tpl.format(r=r))
            S.style_calc(c, fmt, align)
    return first, last


def bar_chart(ws, anchor, title, data_ref, cats_ref, colors, kind="col", money=False,
              pct=False, width=14.5, height=7.2, legend=True, stacked=False):
    from openpyxl.chart import BarChart
    ch = BarChart()
    ch.type = kind
    if stacked:
        ch.grouping, ch.overlap = "stacked", 100
    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats_ref)
    S.chart_defaults(ch, title)
    if not legend:
        ch.legend = None
    if money:
        S.axis_format(ch.y_axis, '"$"#,##0')
    if pct:
        S.axis_format(ch.y_axis, "0%")
    ch.gapWidth = 60
    for s, c in zip(ch.series, colors):
        s.graphicalProperties.solidFill = c
        s.graphicalProperties.line.solidFill = c
    ch.height, ch.width = height, width
    ws.add_chart(ch, anchor)
    return ch


def line_chart(ws, anchor, title, data_ref, cats_ref, colors, money=False, width=14.5,
               height=7.2, dashed=(), number_format=None, date_axis=False):
    from openpyxl.chart import LineChart
    ch = LineChart()
    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats_ref)
    S.chart_defaults(ch, title)
    if money:
        S.axis_format(ch.y_axis, '"$"#,##0')
    if number_format:
        S.axis_format(ch.y_axis, number_format)
    for i, (s, c) in enumerate(zip(ch.series, colors)):
        s.graphicalProperties.line.solidFill = c
        s.graphicalProperties.line.width = 28575  # 2.25 pt
        s.smooth = False
        if i in dashed:
            s.graphicalProperties.line.dashStyle = "dash"
    ch.visible_cells_only = False   # chart helper columns may be hidden
    ch.display_blanks = "gap"
    ch.height, ch.width = height, width
    ws.add_chart(ch, anchor)
    return ch


def settings_sheet(ctx: BuildContext, subtitle: str, items, nav, widths=None):
    """items: (row, label, value, fmt, name, note). Inputs in column C."""
    ws = ctx.wb.create_sheet("Settings")
    S.setup_sheet(ws, "Settings", subtitle, widths or {"B": 32, "C": 22, "D": 4, "E": 56},
                  tab_color=S.MUTED, band_to_col=5)
    S.nav_links(ws, 5, 2, nav)
    for row, label, value, fmt, name, note in items:
        if label is None:
            S.section(ws, row, 2, value, span=2)
            continue
        S.style_label(ws.cell(row, 2, label), bold=True)
        S.style_input(ws.cell(row, 3, value), fmt)
        if name:
            ctx.name(ws, name, f"C{row}")
        if note:
            S.note(ws, row, 5, note)
    return ws


def entry_panel(ctx: BuildContext, ws, row: int, col: int, fields, macro: str, caption: str,
                title="Quick entry", hint="Type each entry in the next empty row of the table below."):
    """fields: (label, name, fmt, default). Header at row+1, inputs at row+2.
    In the .xlsx the panel is replaced by a hint."""
    if not ctx.macro:
        S.note(ws, row + 1, col, hint, size=10)
        return
    S.section(ws, row, col, title, span=len(fields))
    S.header_row(ws, row + 1, col, [f[0] for f in fields], height=20)
    for i, (label, name, fmt, default) in enumerate(fields):
        c = ws.cell(row + 2, col + i, default)
        S.style_input(c, fmt)
        ctx.name(ws, name, c.coordinate)
    ws.row_dimensions[row + 2].height = 20
    end = col + len(fields)
    ctx.button(ws, f"{S.col(end + 1)}{row + 1}:{S.col(end + 2)}{row + 2}", macro, caption)


def rank_helper(ctx: BuildContext, ws, col: int, first: int, formulas: list[str], name: str):
    """Hidden helper column with one sortable key per row (0 or 1E9 = excluded)."""
    for i, f in enumerate(formulas):
        c = ws.cell(first + i, col, f)
        c.font = S.font(8, color=S.WHITE)
    # Practically invisible instead of hidden: LibreOffice (our verification engine) skips
    # long hidden columns, Excel calculates both the same.
    ws.column_dimensions[S.col(col)].width = 0.6
    ctx.name(ws, name, f"{S.col(col)}{first}:{S.col(col)}{first + len(formulas) - 1}")


def top_list(ws, top: int, left: int, title: str, headers, k: int, rank: str, columns,
             largest=True, empty_msg="", span_title=None):
    """Ranked list. columns: (col_offset, source_name_or_None, fmt, align, merge_cols).
    The first column with source None shows the rank number."""
    S.section(ws, top, left, title, span=span_title or sum(c[4] for c in columns))
    labels = []
    for (off, src, fmt, al, m), h in zip(columns, headers):
        labels += [h] + [""] * (m - 1)
    S.header_row(ws, top + 1, left, labels)
    for off, src, fmt, al, m in columns:
        if m > 1:
            ws.merge_cells(start_row=top + 1, start_column=left + off, end_row=top + 1,
                           end_column=left + off + m - 1)
    fn = "LARGE" if largest else "SMALL"
    bad = "<=0" if largest else ">=1E9"
    for i in range(1, k + 1):
        r = top + 1 + i
        g = f"{fn}({rank},{i}){bad}"
        mt = f"MATCH({fn}({rank},{i}),{rank},0)"
        first_text = True
        for off, src, fmt, al, m in columns:
            c = left + off
            if src is None:
                v = f'=IF({g},"",{i})'
            else:
                v = f'=IF({g},{chr(34) + empty_msg + chr(34) if (i == 1 and first_text and empty_msg) else chr(34) * 2},INDEX({src},{mt}))'
                first_text = False
            ws.cell(r, c, v)
            S.style_calc(ws.cell(r, c), fmt, al)
            if m > 1:
                ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + m - 1)
                for j in range(1, m):
                    S.style_calc(ws.cell(r, c + j))
        ws.row_dimensions[r].height = 19
    return top + 2, top + 1 + k
