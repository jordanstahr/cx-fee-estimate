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
    dd = docx.Document(docx_out)
    text = "\n".join(p.text for p in dd.paragraphs)
    assert "Cath Lab" not in text and "$25,000" in text
    # Kenny-format proposal: quantified Commissioned-Systems list (sampling shown) + Exclusions
    from docx.text.paragraph import Paragraph
    hdr = next(p for p in dd.paragraphs if "Commissioned Systems" in p.text)
    body = hdr._parent; n = 0; el = hdr._p.getnext()
    while el is not None and el.tag.endswith('}p') and Paragraph(el, body).style.name == "List Paragraph":
        n += 1; el = el.getnext()
    assert n == 13 and "(15%)" in text
