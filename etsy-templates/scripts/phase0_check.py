"""Phase 0: verify the toolchain and the openpyxl -> COM -> .xlsm pipeline.

Usage (from the etsy-templates folder):
    python scripts/phase0_check.py

On Windows with Excel it builds build/phase0/Hello.xlsm with a button wired to
HelloWorld, reopens it, runs the macros with Application.Run and checks the result.
Elsewhere it runs only the steps that do not need Excel and reports what is missing.
"""
from __future__ import annotations

import importlib
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import excel_com  # noqa: E402

OUT = ROOT / "build" / "phase0"
VBA = ROOT / "src" / "vba" / "_phase0" / "modHello.bas"


def check_libs() -> bool:
    ok = True
    print(f"Python {sys.version.split()[0]} on {sys.platform}")
    libs = {"openpyxl": "openpyxl", "pymupdf": "pymupdf", "PIL": "pillow"}
    if sys.platform == "win32":
        libs["win32com"] = "pywin32"
    for mod, pkg in libs.items():
        try:
            m = importlib.import_module(mod)
            print(f"  [ok] {pkg} {getattr(m, '__version__', getattr(m, 'VersionBind', ''))}")
        except ImportError:
            print(f"  [missing] {pkg}  -> pip install {pkg}")
            ok = False
    return ok


def build_base_xlsx() -> Path:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Start"
    ws["B2"] = "Phase 0 smoke test"
    ws["B4"] = "(click the button)"
    ws.column_dimensions["B"].width = 28
    OUT.mkdir(parents=True, exist_ok=True)
    path = OUT / "Hello_base.xlsx"
    wb.save(path)
    print(f"  [ok] openpyxl built {path.relative_to(ROOT)}")
    return path


def com_roundtrip(base: Path) -> None:
    xlsm = OUT / "Hello.xlsm"
    with excel_com.excel_app() as app:
        print(f"  [ok] Excel {app.Version} started via COM")
        wb = excel_com.open_workbook(app, base)
        excel_com.import_vba_modules(wb, [VBA])
        print("  [ok] VBA module imported (Trust access to VBA project is ON)")
        excel_com.add_macro_button(wb.Worksheets("Start"), "HelloWorld", "Say hello", 200, 40)
        excel_com.save_as_xlsm(wb, xlsm)
        wb.Close(SaveChanges=False)
        print(f"  [ok] saved {xlsm.relative_to(ROOT)}")

        # Reopen the saved file to prove the macros persisted.
        wb = excel_com.open_workbook(app, xlsm)
        assert wb.HasVBProject, "saved workbook has no VBA project"
        value = excel_com.run_macro(app, wb, "HelloValue")
        assert value == "Hello from VBA", f"HelloValue returned {value!r}"
        excel_com.run_macro(app, wb, "HelloWorld")
        cell = wb.Worksheets("Start").Range("B4").Value
        assert cell == "Hello from VBA", f"B4 is {cell!r}"
        buttons = wb.Worksheets("Start").Buttons().Count
        assert buttons == 1, f"expected 1 button, found {buttons}"
        wb.Close(SaveChanges=False)
        print("  [ok] Application.Run HelloValue/HelloWorld worked; button present")


def main() -> int:
    print("1) Libraries")
    libs_ok = check_libs()
    print("2) openpyxl")
    base = build_base_xlsx()
    print("3) Excel COM")
    if not excel_com.com_available():
        print("  [skip] Excel COM is not available here (needs Windows + Excel + pywin32).")
        return 1
    try:
        com_roundtrip(base)
    except excel_com.ExcelComError as exc:
        print(f"  [blocked] {exc}")
        return 2
    print("\nPhase 0 PASSED" if libs_ok else "\nCOM passed, but install the missing libraries")
    return 0 if libs_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
