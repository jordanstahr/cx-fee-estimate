import json, tempfile, openpyxl
from cfg import TEMPLATE_DIR
import populate_workbook as pw, recompute_fee as rf

def test_golden_labor(tmp_path):
    # Kenny-method Dermatology reference (consolidated equipment, 15% sampling,
    # single TAB line, no IST-control-points row).
    inp = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    out = tmp_path / "out.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    res = rf.recompute(out)
    assert res["equip_totals"]["O138"] == 26.0
    assert res["labor"] == 24200
    assert res["expenses"] == 1940
    assert res["contract_total"] == 27420
    assert res["metrics"]["pct_construction"] == 0.91
    assert res["metrics"]["per_sf"] == 2.69
