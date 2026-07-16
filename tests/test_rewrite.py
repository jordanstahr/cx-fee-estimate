import json, docx
from cfg import TEMPLATE_DIR
import rewrite_proposal as rp

def test_rewrite(tmp_path):
    inp = json.load(open("tests/fixtures/derm/proposal_input.json", encoding="utf-8"))
    out = tmp_path / "prop.docx"
    rp.rewrite(TEMPLATE_DIR / "SES_Proposal_master.docx", inp, out)
    d = docx.Document(out); text = "\n".join(p.text for p in d.paragraphs)
    assert "Cath Lab" not in text
    assert "$31,500" in text and "26036.000" in text
    listcount = sum(1 for p in d.paragraphs if p.text.strip().endswith("Base Scope"))
    assert listcount == 13

def test_recipient_is_settable(tmp_path):
    # The recipient block (company/address/attn/salutation) is now project-specific.
    inp = json.load(open("tests/fixtures/derm/proposal_input.json", encoding="utf-8"))
    inp.update({
        "recipient_company": "Acme Owner's Rep, LLC",
        "recipient_addr1": "100 Test Ave",
        "recipient_addr2": "Springfield, IL 62701",
        "recipient_attn": "Attn:\tJane Doe",
        "salutation": "Dear Jane:",
    })
    out = tmp_path / "prop.docx"
    rp.rewrite(TEMPLATE_DIR / "SES_Proposal_master.docx", inp, out)
    text = "\n".join(p.text for p in docx.Document(out).paragraphs)
    assert "Acme Owner's Rep, LLC" in text and "100 Test Ave" in text and "Springfield, IL 62701" in text
    assert "Jane Doe" in text and "Dear Jane:" in text
    assert "Capital Performance Management" not in text and "Aaron Clay" not in text
