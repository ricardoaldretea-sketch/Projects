"""Turn build/<slug>/<Name>_base.xlsx into dist/<slug>/<Name>.xlsm (Windows + Excel only).

Steps: open the base workbook in Excel, import the VBA modules listed in the
manifest, draw the styled macro buttons, re-protect every sheet and SaveAs .xlsm.

    python src/build_xlsm.py [slug ...]
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

SRC = Path(__file__).resolve().parent
ROOT = SRC.parent
sys.path.insert(0, str(SRC))

import excel_com  # noqa: E402


def build_xlsm(slug: str) -> Path:
    bdir = ROOT / "build" / slug
    manifest = json.loads((bdir / "manifest.json").read_text())
    base = bdir / manifest["base_xlsx"]
    out = ROOT / "dist" / slug / manifest["xlsm"]
    modules = [SRC / "vba" / m for m in manifest["vba_modules"]]
    with excel_com.excel_app() as app:
        wb = excel_com.open_workbook(app, base)
        excel_com.import_vba_modules(wb, modules)
        for b in manifest["buttons"]:
            ws = wb.Worksheets(b["sheet"])
            ws.Unprotect()
            excel_com.add_shape_button(ws, ws.Range(b["anchor"]), b["macro"], b["caption"],
                                       manifest["button_style"], b.get("secondary", False))
        app.Run(f"'{wb.Name}'!ProtectAll")
        wb.Worksheets("Start Here").Activate()
        wb.Worksheets("Start Here").Range("A1").Select()
        excel_com.save_as_xlsm(wb, out)
        wb.Close(SaveChanges=False)
    return out


if __name__ == "__main__":
    if not excel_com.com_available():
        sys.exit("Excel COM not available: run this on Windows with Excel and pywin32.")
    slugs = sys.argv[1:] or [p.name for p in (ROOT / "build").iterdir() if (p / "manifest.json").exists()]
    for s in slugs:
        print(build_xlsm(s))
