import openpyxl, docx
from cfg import TEMPLATE_DIR

def test_estimate_master_is_blank():
    wb = openpyxl.load_workbook(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx")
    es = wb["Equipment Summary"]
    nonzero = [(r) for r in range(6,135)
               if (es.cell(row=r,column=3).value or 0) or (es.cell(row=r,column=4).value or 0)]
    assert nonzero == [], f"master not blank at rows {nonzero}"

def test_work_plan_expense_block_references_wbs():
    # The Work Plan expense inputs must reference the WBS (not carry independent, stale
    # mileage/nights) so the tracking sheet can never drift from the fee-driving WBS.
    wb = openpyxl.load_workbook(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx")
    wp = wb["Work Plan"]
    for wpr, wbr in {131:137, 134:140, 135:141}.items():
        assert wp.cell(row=wpr, column=6).value == f"=WBS!F{wbr}", \
            f"Work Plan F{wpr} should reference WBS!F{wbr}"

def test_proposal_master_has_anchors():
    # Kenny-format master: quantified Commissioned-Systems header, Exclusions and
    # Services-by-Owner sections, fee + expenses anchors.
    d = docx.Document(TEMPLATE_DIR / "SES_Proposal_master.docx")
    text = "\n".join(p.text for p in d.paragraphs)
    for anchor in ["Commissioned Systems", "Exclusions", "Services by Owner",
                   "We propose a", "Estimated Expenses",
                   "Alternates accepted with the Base Bid"]:
        assert anchor in text, f"master missing anchor: {anchor}"

def test_proposal_master_has_alternates_caveat():
    # Standing boilerplate: alternate incorporated into base if selected together;
    # standalone alternate may need added hours for its own trips/meetings.
    d = docx.Document(TEMPLATE_DIR / "SES_Proposal_master.docx")
    text = "\n".join(p.text for p in d.paragraphs)
    assert "included in the base scope of work" in text
    assert "pursued on its own" in text and "trips, meetings" in text
