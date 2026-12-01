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
    S.note(ws, r, 3, "Need help? Message the shop on Etsy. See the User Guide PDF for details.")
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
