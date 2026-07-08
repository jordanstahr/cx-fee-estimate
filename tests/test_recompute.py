import json, tempfile, openpyxl
from cfg import TEMPLATE_DIR
import populate_workbook as pw, recompute_fee as rf

def test_golden_labor_31500(tmp_path):
    inp = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    out = tmp_path / "out.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    res = rf.recompute(out)
    assert res["equip_totals"]["O138"] == 54.5
    assert res["labor"] == 31500
    assert res["expenses"] == 1998
    assert res["contract_total"] == 34778
    assert res["metrics"]["pct_construction"] == 1.16
    assert res["metrics"]["per_sf"] == 3.41
