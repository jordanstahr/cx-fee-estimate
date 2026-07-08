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
