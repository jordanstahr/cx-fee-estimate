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
    assert es.cell(row=36, column=3).value == 1      # TAB: single review line (Kenny method)
    assert es.cell(row=43, column=4).value == 1      # fixture types (consolidated)
    assert es.cell(row=43, column=12).value == 0.15  # fixtures sample 15% (map default)

def test_unmapped_rows_zeroed(tmp_path):
    wb = _populate(tmp_path); es = wb["Equipment Summary"]
    assert (es.cell(row=54, column=3).value or 0) == 0   # lighting ctrl panel (electrical) stays 0

def test_no_alternates_tab_and_recalc(tmp_path):
    wb = _populate(tmp_path)
    assert "Alternates" not in wb.sheetnames   # alternates are separate estimates, not a tab
    assert wb.calculation.fullCalcOnLoad is True

def test_management_scales_with_project_size(tmp_path):
    # Management/coordination hours auto-scale with equipment-driven FPT field hours.
    small = {"equipment": {"exhaust_fan": {"qty": 2, "types": 1}}}          # ~2 FPT hrs -> scale 1.0
    o1 = tmp_path / "s.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", small, o1)
    e30_small = openpyxl.load_workbook(o1)["WBS"]["E30"].value
    # ATU carries a 20% sampling default (Kenny method), so quantities are sized to still
    # land in the large FPT band (~116 hrs) after sampling is applied.
    large = {"equipment": {"air_terminal_unit": {"qty": 600, "types": 2},
                           "boiler": {"qty": 6, "types": 1},
                           "rtu_packaged_new": {"qty": 8, "types": 1}}}
    o2 = tmp_path / "l.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", large, o2)
    e30_large = openpyxl.load_workbook(o2)["WBS"]["E30"].value
    assert e30_small == 6                 # small project stays at the base (scale 1.0)
    assert e30_large > e30_small          # big project scales management up automatically

def test_alternate_mode_is_lean(tmp_path):
    # A priced alternate rides on the base project's mobilization: no standard management
    # hours or Cx software; equipment-driven hours only (+ any explicit wbs_overrides).
    inp = {"alternate": True,
           "equipment": {"exhaust_fan": {"qty": 1, "types": 1}},
           "metadata": {"project": "Proj - Alternate #5"}}
    out = tmp_path / "alt.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    wb = openpyxl.load_workbook(out); w = wb["WBS"]
    assert (w["E30"].value or 0) == 0     # no standard PM management
    assert (w["E69"].value or 0) == 0     # no standard meetings
    assert (w["C148"].value or 0) == 0    # no separate Cx software
    assert wb["Equipment Summary"]["C21"].value == 1   # alternate equipment written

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
