import openpyxl, docx
from cfg import TEMPLATE_DIR

def test_estimate_master_is_blank():
    wb = openpyxl.load_workbook(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx")
    es = wb["Equipment Summary"]
    nonzero = [(r) for r in range(6,135)
               if (es.cell(row=r,column=3).value or 0) or (es.cell(row=r,column=4).value or 0)]
    assert nonzero == [], f"master not blank at rows {nonzero}"

def test_proposal_master_has_anchors():
    d = docx.Document(TEMPLATE_DIR / "SES_Proposal_master.docx")
    text = "\n".join(p.text for p in d.paragraphs)
    for anchor in ["Systems (As Specified):", "We propose a fixed fee", "Estimated Expenses"]:
        assert anchor in text

def test_proposal_master_has_alternates_caveat():
    # Standing boilerplate: alternate incorporated into base if selected together;
    # standalone alternate may need added hours for its own trips/meetings.
    d = docx.Document(TEMPLATE_DIR / "SES_Proposal_master.docx")
    text = "\n".join(p.text for p in d.paragraphs)
    assert "incorporated into the base scope of work" in text
    assert "standalone basis" in text and "testing trips, meetings" in text
