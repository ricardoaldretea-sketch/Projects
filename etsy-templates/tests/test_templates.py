"""Checks that run on any OS (no Excel needed). Build first: python src/build.py --no-com"""
import re
import zipfile

import pymupdf
import pytest
from openpyxl import load_workbook

from conftest import ROOT, manifest

import formula_check

BANNED_VBA = [r"\bShell\b", r"\bKill\b", r"CreateObject", r"GetObject", r"\bDeclare\b",
              r"SaveSetting", r"DeleteSetting", r"GetSetting", r"URLDownload", r"XMLHTTP",
              r"WinHttp", r"FileSystemObject", r"\bRmDir\b", r"\bEnviron\b", r"Password",
              r"\.Delete\b", r"FollowHyperlink", r"Workbooks\.Open"]


def allowed_na_cells(path):
    """Cells inside names starting with chartna_ may hold #N/A on purpose: they are
    hidden chart helper columns (Excel draws #N/A as a gap in line charts)."""
    from openpyxl.utils.cell import range_boundaries, get_column_letter
    wb = load_workbook(path)
    cells = set()
    for name, dn in wb.defined_names.items():
        if not name.lower().startswith("chartna_"):
            continue
        for sheet, ref in dn.destinations:
            c1, r1, c2, r2 = range_boundaries(ref.replace("$", ""))
            for c in range(c1, c2 + 1):
                for r in range(r1, r2 + 1):
                    cells.add(f"{sheet}!{get_column_letter(c)}{r}")
    return cells


def xlsx_path(slug):
    return ROOT / "dist" / slug / f"{manifest(slug)['name']}.xlsx"


def test_xlsx_has_no_macros(slug):
    with zipfile.ZipFile(xlsx_path(slug)) as z:
        names = z.namelist()
        assert not any("vbaProject" in n for n in names)
        assert "macroEnabled" not in z.read("[Content_Types].xml").decode()


def test_xlsx_structure(slug):
    wb = load_workbook(xlsx_path(slug))
    assert wb.sheetnames[0] == "Start Here"
    links = 0
    for ws in wb.worksheets:
        assert ws.protection.sheet, f"{ws.title} should be protected"
        for row in ws.iter_rows():
            for c in row:
                if c.hyperlink:
                    assert c.hyperlink.location, f"{ws.title}!{c.coordinate}: not an in-book link"
                    target = c.hyperlink.location.split("!")[0].strip("'")
                    assert target in wb.sheetnames, f"broken link to {target}"
                    links += 1
    assert links >= 5, "navigation links missing"
    for name, dn in wb.defined_names.items():
        for sheet, _ in dn.destinations:
            assert sheet in wb.sheetnames, f"name {name} points to missing sheet {sheet}"
    assert any(n.startswith("smp_") for n in wb.defined_names), "no sample-data ranges"


@pytest.mark.parametrize("empty", [False, True], ids=["sample", "empty"])
def test_no_formula_errors(slug, empty):
    if not formula_check.find_recalc():
        pytest.skip("LibreOffice recalc script not available (set XLSX_RECALC)")
    r = formula_check.check(xlsx_path(slug), empty=empty)
    assert "error" not in r, r
    allowed = allowed_na_cells(xlsx_path(slug))
    bad = {k: [loc for loc in v["locations"] if loc not in allowed]
           for k, v in r.get("error_summary", {}).items()}
    bad = {k: v for k, v in bad.items() if v}
    listed = sum(len(v["locations"]) for v in r.get("error_summary", {}).values())
    assert listed == r["total_errors"], "error list truncated; cannot verify"
    assert not bad, bad
    assert not r.get("not_computed"), r["not_computed"]


def test_docs(slug):
    d = ROOT / "dist" / slug
    name = manifest(slug)["name"]
    doc = pymupdf.open(d / f"{name} - User Guide.pdf")
    assert 2 <= len(doc) <= 4
    text = "".join(p.get_text() for p in doc)
    assert "Unblock" in text and "Enable Content" in text
    assert (d / "README.txt").read_text().startswith(name.upper())


def test_vba_is_safe_readable_and_complete(slug):
    m = manifest(slug)
    code = ""
    for rel in m["vba_modules"]:
        raw = (ROOT / "src" / "vba" / rel).read_bytes()
        assert raw.isascii(), f"{rel} must be ASCII"
        assert b"\r\n" in raw and b"\n" not in raw.replace(b"\r\n", b""), f"{rel} must be CRLF"
        text = raw.decode()
        assert text.startswith("Attribute VB_Name")
        for pat in BANNED_VBA:
            assert not re.search(pat, text), f"{rel}: forbidden pattern {pat}"
        code += text
    defined = set(re.findall(r"Public Sub (\w+)\(", code))
    for b in m["buttons"]:
        assert b["macro"] in defined, f"button {b['caption']} -> missing macro {b['macro']}"
    assert "ClearSampleData" in defined and "ProtectAll" in defined


def test_listing_metadata():
    import json
    from listing_meta import validate
    assert validate() == []
    for p in (ROOT / "listings").glob("*/listing.json"):
        d = json.loads(p.read_text())
        assert "{{AI_DISCLOSURE}}" in d["description"], p
        assert d["type"] == "download" and d["state"] == "draft" and d["quantity"] == 999
        assert 1 <= len(d["files"]) <= 5
        assert len(d["images"]) <= 10
