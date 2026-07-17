import json, docx
from docx.text.paragraph import Paragraph
from cfg import TEMPLATE_DIR
import rewrite_proposal as rp

def _list_after(d, anchor):
    hdr = next(p for p in d.paragraphs if anchor in p.text)
    body = hdr._parent; items = []; el = hdr._p.getnext()
    while el is not None and el.tag.endswith('}p'):
        para = Paragraph(el, body)
        if para.style.name != "List Paragraph":
            break
        items.append(para); el = el.getnext()
    return items

def test_rewrite(tmp_path):
    inp = json.load(open("tests/fixtures/derm/proposal_input.json", encoding="utf-8"))
    out = tmp_path / "prop.docx"
    rp.rewrite(TEMPLATE_DIR / "SES_Proposal_master.docx", inp, out)
    d = docx.Document(out); text = "\n".join(p.text for p in d.paragraphs)
    assert "Cath Lab" not in text
    # Kenny-format: lump-sum fee, quantified Commissioned-Systems list with sampling,
    # Exclusions, a priced Alternate, and the boilerplate Services-by-Owner section.
    assert "$25,000" in text and "Twenty-Five Thousand" in text and "26036.000" in text
    assert len(_list_after(d, "Commissioned Systems")) == 13
    assert len(_list_after(d, "Exclusions")) == 6
    assert "(15%)" in text                              # sampling shown in the systems list
    assert "$2,800 in addition to base fee" in text     # the priced alternate
    assert "Services by Owner" in text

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
