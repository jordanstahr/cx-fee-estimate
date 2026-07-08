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
