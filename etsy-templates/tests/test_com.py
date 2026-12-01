"""End-to-end macro tests with real Excel (Windows only).

    python src/build.py           # builds the .xlsm through COM
    python -m pytest tests -v

Every macro is run with Application.Run in test mode (no dialogs; files go to a temp
folder), its effect is checked, and every sheet is scanned for formula errors.
"""
import shutil
import tempfile
from pathlib import Path

import pytest

from conftest import ROOT, manifest

import excel_com

pytestmark = pytest.mark.skipif(not excel_com.com_available(),
                                reason="needs Windows + Excel + pywin32")

# CVErr values as returned through COM
XL_ERRORS = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?",
             -2146826288: "#NULL!", -2146826252: "#NUM!", -2146826265: "#REF!",
             -2146826273: "#VALUE!"}


@pytest.fixture(scope="module")
def app():
    with excel_com.excel_app() as a:
        yield a


@pytest.fixture
def book(app, request):
    slug = request.param
    tmp = Path(tempfile.mkdtemp())
    src = ROOT / "dist" / slug / manifest(slug)["xlsm"]
    dst = tmp / src.name
    shutil.copy(src, dst)
    wb = app.Workbooks.Open(str(dst))
    run = lambda name, *a: app.Run(f"'{wb.Name}'!{name}", *a)  # noqa: E731
    run("SetTestMode", True, str(tmp))
    yield wb, run, tmp
    wb.Close(SaveChanges=False)
    shutil.rmtree(tmp, ignore_errors=True)


def rng(wb, name):
    return wb.Names(name).RefersToRange


def errors(wb):
    wb.Application.CalculateFull()
    found = []
    for ws in wb.Worksheets:
        vals = ws.UsedRange.Value
        if not isinstance(vals, tuple):
            vals = ((vals,),)
        for i, row in enumerate(vals):
            for j, v in enumerate(row):
                if isinstance(v, int) and v in XL_ERRORS:
                    found.append(f"{ws.Name}!R{i + 1}C{j + 1} {XL_ERRORS[v]}")
    return found


def filled(r):
    return sum(1 for row in r.Value for v in row if v not in (None, ""))


def test_buttons_and_vba(app):
    for slug in ["invoice-generator", "monthly-budget", "gantt-chart-planner"]:
        m = manifest(slug)
        wb = app.Workbooks.Open(str(ROOT / "dist" / slug / m["xlsm"]), ReadOnly=True)
        try:
            assert wb.HasVBProject
            shapes = {s.Name for ws in wb.Worksheets for s in ws.Shapes}
            for b in m["buttons"]:
                assert f"btn_{b['macro']}" in shapes
            assert not errors(wb)
        finally:
            wb.Close(SaveChanges=False)


@pytest.mark.parametrize("book", ["invoice-generator"], indirect=True)
def test_invoice_macros(book):
    wb, run, tmp = book
    reg_before = filled(rng(wb, "reg_No"))
    no = rng(wb, "set_NextNo").Value
    inv_no = rng(wb, "inv_No").Value
    run("SaveInvoice")
    assert filled(rng(wb, "reg_No")) == reg_before + 1
    assert rng(wb, "set_NextNo").Value == no + 1
    assert list(tmp.glob(f"{inv_no}*.pdf")), "invoice PDF not created"
    assert filled(rng(wb, "inv_Items")) == 0 and rng(wb, "inv_Customer").Value in (None, "")
    reg = wb.Worksheets("Register")
    reg.Activate()
    r = rng(wb, "reg_No").Row + reg_before          # the invoice just saved
    reg.Cells(r, 2).Select()
    run("MarkPaid")
    assert reg.Cells(r, 11).Value == "Paid" and reg.Cells(r, 12).Value is not None
    run("NewInvoice")
    assert not errors(wb)
    run("ClearSampleData")
    assert filled(rng(wb, "reg_No")) == 0 and rng(wb, "set_NextNo").Value == 1
    assert not errors(wb)


@pytest.mark.parametrize("book", ["monthly-budget"], indirect=True)
def test_budget_macros(book):
    wb, run, tmp = book
    before = filled(rng(wb, "tx_Date"))
    yr = int(rng(wb, "bud_Year").Value)
    ws = wb.Worksheets("Transactions")
    ws.Unprotect()
    rng(wb, "tx_inDate").Value = f"{yr}-03-15"
    rng(wb, "tx_inDesc").Value = "Test purchase"
    rng(wb, "tx_inCat").Value = "Groceries"
    rng(wb, "tx_inAmt").Value = 42.5
    run("AddTransaction")
    assert filled(rng(wb, "tx_Date")) == before + 1
    assert rng(wb, "tx_inAmt").Value is None
    wb.Worksheets("Month View").Unprotect()
    rng(wb, "dash_Month").Value = "March"
    run("StartNewMonth")
    assert rng(wb, "dash_Month").Value == "April"
    assert not errors(wb)
    run("StartNewYear")
    assert int(rng(wb, "bud_Year").Value) == yr + 1
    assert filled(rng(wb, "tx_Date")) == 0
    assert list(tmp.glob("Budget*archive*.xlsm")), "archive copy not saved"
    assert rng(wb, "dash_Month").Value == "January"
    assert not errors(wb)
    run("ClearSampleData")
    assert filled(rng(wb, "plan_Grid")) == 0
    assert not errors(wb)


@pytest.mark.parametrize("book", ["gantt-chart-planner"], indirect=True)
def test_gantt_macros(book):
    wb, run, tmp = book
    g = wb.Worksheets("Gantt")
    g.Activate()
    rows_before = rng(wb, "gantt_Task").Rows.Count
    tasks_before = filled(rng(wb, "gantt_Task"))
    first = rng(wb, "gantt_Task").Row
    g.Cells(first + 1, 4).Select()
    run("AddTaskBelow")
    assert rng(wb, "gantt_Task").Rows.Count == rows_before + 1
    new_row = first + 2
    assert g.Cells(new_row, 2).Value == rows_before + 1          # new ID
    assert g.Cells(new_row, 9).HasFormula and g.Cells(new_row, 14).HasFormula
    g.Cells(new_row, 4).Select()
    run("IndentTask")
    assert g.Cells(new_row, 4).IndentLevel == 1
    run("OutdentTask")
    scale = rng(wb, "gantt_Scale").Value
    run("ToggleScale")
    assert rng(wb, "gantt_Scale").Value != scale
    run("ToggleScale")
    run("GoToToday")
    assert rng(wb, "gantt_TLStart").Value is not None
    run("ExportGanttPdf")
    assert list(tmp.glob("*Gantt.pdf")), "Gantt PDF not created"
    assert filled(rng(wb, "gantt_Task")) == tasks_before
    assert not errors(wb)
    run("ClearSampleData")
    assert filled(rng(wb, "gantt_Task")) == 0
    assert not errors(wb)
