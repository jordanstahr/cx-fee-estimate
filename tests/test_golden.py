import json, docx
from cfg import TEMPLATE_DIR
import populate_workbook as pw, recompute_fee as rf, rewrite_proposal as rp

def test_end_to_end_dermatology(tmp_path):
    pin = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    xlsx = tmp_path / "est.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", pin, xlsx)
    fee = rf.recompute(xlsx)
    # Kenny-method reference scope: consolidated equipment, 15% plumbing/lighting sampling,
    # single TAB review line, no IST-control-points row (integration testing folded into
    # equipment FPT + listed in the proposal). See kenny-canonical methodology.
    assert fee["labor"] == 24200
    assert fee["equip_totals"]["O138"] == 26.0

    prin = json.load(open("tests/fixtures/derm/proposal_input.json", encoding="utf-8"))
    docx_out = tmp_path / "prop.docx"
    rp.rewrite(TEMPLATE_DIR / "SES_Proposal_master.docx", prin, docx_out)
    text = "\n".join(p.text for p in docx.Document(docx_out).paragraphs)
    assert "Cath Lab" not in text and "$31,500" in text
    assert sum(1 for p in docx.Document(docx_out).paragraphs if p.text.strip().endswith("Base Scope")) == 13
