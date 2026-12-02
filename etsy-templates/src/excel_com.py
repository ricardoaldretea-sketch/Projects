"""Shared helpers to drive real Excel through COM (Windows only).

openpyxl cannot write VBA, so the pipeline is:
    1. build the workbook with openpyxl and save it as .xlsx
    2. open it in Excel via COM, import the .bas/.cls modules, add buttons
    3. SaveAs .xlsm (FileFormat=52)
"""
from __future__ import annotations

import contextlib
import os
import sys
from pathlib import Path

XL_OPENXML_WORKBOOK = 51            # .xlsx
XL_OPENXML_WORKBOOK_MACRO = 52      # .xlsm
MSO_AUTOMATION_SECURITY_LOW = 1     # let macros run in files opened by automation

TRUST_VBOM_HELP = """\
Excel is not allowing programmatic access to the VBA project. Turn it on once:
  Excel > File > Options > Trust Center > Trust Center Settings... >
  Macro Settings > check "Trust access to the VBA project object model" > OK.
(In Spanish: Archivo > Opciones > Centro de confianza > Configuracion del Centro de
 confianza > Configuracion de macros > "Confiar en el acceso al modelo de objetos de
 proyectos de VBA".) Then close Excel completely and run this again."""


class ExcelComError(RuntimeError):
    pass


def com_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    return True


@contextlib.contextmanager
def excel_app(visible: bool = False):
    """Start a private Excel instance and always quit it, even on errors."""
    if not com_available():
        raise ExcelComError("Excel COM needs Windows + Excel + pywin32 (pip install pywin32).")
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("Excel.Application")  # new process, late-bound
    try:
        app.Visible = visible
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_LOW
        yield app
    finally:
        with contextlib.suppress(Exception):
            for wb in list(app.Workbooks):
                wb.Close(SaveChanges=False)
        with contextlib.suppress(Exception):
            app.Quit()
        del app
        pythoncom.CoUninitialize()


def check_vbom_access(wb) -> None:
    try:
        _ = wb.VBProject.VBComponents.Count
    except Exception as exc:  # COM raises a generic error when access is off
        raise ExcelComError(TRUST_VBOM_HELP) from exc


def import_vba_modules(wb, module_paths: list[Path]) -> None:
    check_vbom_access(wb)
    comps = wb.VBProject.VBComponents
    for path in module_paths:
        path = Path(path).resolve()
        if not path.exists():
            raise ExcelComError(f"VBA module not found: {path}")
        comps.Import(str(path))


def add_macro_button(ws, macro: str, caption: str, left: float, top: float,
                     width: float = 140, height: float = 28):
    """Plain form-control button (used by the Phase 0 smoke test)."""
    btn = ws.Buttons().Add(left, top, width, height)
    btn.OnAction = macro
    btn.Caption = caption  # Characters().Text fails late-bound ("Member not found")
    return btn


def _excel_rgb(hex_color: str) -> int:
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
    return r + g * 256 + b * 65536


MSO_ROUNDED_RECT = 5
MSO_ALIGN_CENTER = 2
MSO_ANCHOR_MIDDLE = 3
XL_MOVE = 2


def add_shape_button(ws, rng, macro: str, caption: str, style: dict, secondary=False):
    """Styled rounded-rectangle button covering `rng`, wired to `macro`.

    Shapes with OnAction work in Excel for Windows and Mac and keep working on
    protected sheets."""
    pad = 2
    shp = ws.Shapes.AddShape(MSO_ROUNDED_RECT, rng.Left + pad, rng.Top + pad,
                             rng.Width - 2 * pad, rng.Height - 2 * pad)
    shp.Name = f"btn_{macro}"
    try:
        shp.Adjustments.SetItem(1, 0.25)   # softer corners; cosmetic, ignore if unsupported
    except Exception:
        pass
    shp.Fill.ForeColor.RGB = _excel_rgb(style["fill_secondary"] if secondary else style["fill"])
    if secondary:
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = _excel_rgb(style["line_secondary"])
        shp.Line.Weight = 0.75
    else:
        shp.Line.Visible = False
    shp.Shadow.Visible = False
    tr = shp.TextFrame2.TextRange
    tr.Text = caption
    tr.Font.Name = "Arial"
    tr.Font.Size = style.get("font_size", 10)
    tr.Font.Bold = True
    tr.Font.Fill.ForeColor.RGB = _excel_rgb(style["font_secondary"] if secondary else style["font"])
    tr.ParagraphFormat.Alignment = MSO_ALIGN_CENTER
    shp.TextFrame2.VerticalAnchor = MSO_ANCHOR_MIDDLE
    shp.TextFrame2.MarginLeft = shp.TextFrame2.MarginRight = 2
    shp.Placement = XL_MOVE
    shp.OnAction = macro
    shp.AlternativeText = f"Button: {caption}"
    return shp


def open_workbook(app, path: Path):
    return app.Workbooks.Open(str(Path(path).resolve()))


def save_as_xlsm(wb, path: Path) -> Path:
    path = Path(path).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        os.remove(path)
    wb.SaveAs(str(path), FileFormat=XL_OPENXML_WORKBOOK_MACRO)
    return path


def run_macro(app, wb, name: str, *args):
    return app.Run(f"'{wb.Name}'!{name}", *args)
