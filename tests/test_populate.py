import json, openpyxl
from cfg import TEMPLATE_DIR
import populate_workbook as pw

def _populate(tmp_path):
    inp = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    out = tmp_path / "out.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    return openpyxl.load_workbook(out)

def test_equipment_rows_written(tmp_path):
    wb = _populate(tmp_path); es = wb["Equipment Summary"]
    assert es.cell(row=7, column=3).value == 6      # existing RTU qty
    assert es.cell(row=7, column=12).value == 0.5    # sampling
    assert es.cell(row=36, column=3).value == 7      # TAB systems
    assert es.cell(row=43, column=4).value == 4      # fixture types

def test_unmapped_rows_zeroed(tmp_path):
    wb = _populate(tmp_path); es = wb["Equipment Summary"]
    assert (es.cell(row=54, column=3).value or 0) == 0   # lighting ctrl panel (electrical) stays 0

def test_alternates_sheet_and_recalc(tmp_path):
    wb = _populate(tmp_path)
    assert "Alternates" in wb.sheetnames
    assert wb.calculation.fullCalcOnLoad is True

def test_no_audit_notes_written(tmp_path):
    # per-equipment notes must NOT be written into the workbook (kept clean like the
    # SES example); a "note" in the input is ignored by populate.
    inp = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    inp["equipment"]["rtu_existing"]["note"] = "AUDIT NOTE SHOULD NOT APPEAR"
    out = tmp_path / "clean.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    wb = openpyxl.load_workbook(out)
    es = wb["Equipment Summary"]
    q_notes = [es.cell(row=r, column=17).value for r in range(1, 150)
               if es.cell(row=r, column=17).value is not None]
    assert q_notes == [], f"workbook column Q should be empty, found {q_notes}"
    assert wb["WBS"]["B154"].value is None   # no travel note written to the sheet
