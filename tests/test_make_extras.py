import json
import make_extras as me

def test_extras(tmp_path):
    inp = {"project":"Test Proj",
           "missing_sections":["26 08 00","Div 01 General Cx"],
           "open_questions":["Include lighting controls in base?"],
           "decisions":[{"q":"Electrical","a":"Optional + RFI"}],
           "flags":["Construction value estimated $3M"],
           "equipment_notes":["RTU-7 NEW packaged gas/DX"],
           "travel_basis":"Nearest office Omaha (~140 mi); ground travel, no airfare.",
           "extraction":{"hvac":[{"item":"RTU-7","qty":1,"types":1}]}}
    res = me.make(inp, tmp_path)
    rfi = open(res["rfi_email"], encoding="utf-8").read()
    assert "26 08 00" in rfi and "lighting controls" in rfi
    memo = open(res["memo"], encoding="utf-8").read()
    assert "Electrical" in memo and "$3M" in memo
    # equipment notes + travel basis land in the memo, not the workbook
    assert "RTU-7 NEW packaged gas/DX" in memo and "Omaha" in memo
