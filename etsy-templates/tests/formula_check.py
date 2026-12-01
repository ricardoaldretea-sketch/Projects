"""Recalculate a workbook with LibreOffice and report formula errors.

Used by tests on machines without Excel. Relies on the recalc.py script that ships with
the Anthropic xlsx skill; point XLSX_RECALC at it if it is not found automatically.

    python tests/formula_check.py dist/invoice-generator/"Invoice Generator.xlsx" [--empty]

--empty clears every smp_* named range first (simulates "Clear Sample Data").
"""
from __future__ import annotations

import glob
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ERRORS = ("#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!")


def find_recalc() -> str | None:
    env = os.environ.get("XLSX_RECALC")
    if env and Path(env).exists():
        return env
    hits = glob.glob(str(Path.home() / ".claude" / "**" / "xlsx" / "scripts" / "recalc.py"),
                     recursive=True)
    return hits[0] if hits else None


def clear_sample(path: Path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    for name, dn in list(wb.defined_names.items()):
        if not name.lower().startswith("smp_"):
            continue
        for sheet, ref in dn.destinations:
            for row in wb[sheet][ref.replace("$", "")]:
                for c in row:
                    if c.__class__.__name__ != "MergedCell":
                        c.value = None
    wb.save(path)


def check(path: Path, empty: bool = False) -> dict:
    recalc = find_recalc()
    if not recalc:
        raise RuntimeError("recalc.py not found; set XLSX_RECALC")
    tmp = Path(tempfile.mkdtemp()) / path.name
    shutil.copy(path, tmp)
    if empty:
        clear_sample(tmp)
    out = subprocess.run([sys.executable, recalc, str(tmp), "90"], capture_output=True,
                         text=True, cwd=str(Path(recalc).parent))
    try:
        result = json.loads(out.stdout)
    except json.JSONDecodeError:
        raise RuntimeError(f"recalc failed: {out.stdout}\n{out.stderr}")
    result["_recalculated_copy"] = str(tmp)
    return result


if __name__ == "__main__":
    p = Path(sys.argv[1])
    print(json.dumps(check(p, "--empty" in sys.argv), indent=2))
