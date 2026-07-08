"""Populate the SES Cx estimate workbook from an input dict."""
import argparse, json, shutil
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
import cfg

NOTE_COL = 17  # column Q for per-row audit notes

def populate(template_path, inp, out_path):
    shutil.copy(template_path, out_path)
    wb = openpyxl.load_workbook(out_path)
    es = wb["Equipment Summary"]; wbs = wb["WBS"]; summ = wb["Summary"]
    by_key = cfg.equipment_by_key()

    # 1. zero all data rows first (clean slate)
    for r in range(6, 135):
        if es.cell(row=r, column=9).value is not None:
            es.cell(row=r, column=3).value = 0
            es.cell(row=r, column=4).value = 0

    # 2. write mapped equipment
    for key, v in inp.get("equipment", {}).items():
        if key not in by_key:
            raise KeyError(f"equipment key '{key}' not in equipment_map.yaml (config/equipment_map.yaml)")
        row = by_key[key]["row"]
        es.cell(row=row, column=3).value = v.get("qty", 0)
        es.cell(row=row, column=4).value = v.get("types", 0)
        samp = v.get("sampling", by_key[key].get("sampling"))
        if samp is not None:
            es.cell(row=row, column=12).value = samp
        if v.get("note"):
            es.cell(row=row, column=NOTE_COL).value = v["note"]

    # 3. WBS manual hours from defaults (+ Div01 bump) then overrides
    defaults = cfg.load("wbs_defaults")
    hours = dict(defaults["manual_hours"])
    if inp.get("missing_div01"):
        for cell, add in defaults["missing_div01_bump"].items():
            hours[cell] = hours.get(cell, 0) + add
    hours.update(inp.get("wbs_overrides", {}))
    for cell, val in hours.items():
        wbs[cell] = val
    for cell, val in defaults["trips"].items():
        wbs[cell] = val
    wbs["C148"] = inp.get("software_months", defaults["software_months"])

    # 4. expense inputs (rows 140/141) mapped by symbolic name
    ei = inp.get("expense_inputs", {})
    m = {"F140_miles": (140,6), "E140_flights": (140,5), "F141_miles": (141,6),
         "E141_flights": (141,5), "H141_site_days": (141,8), "I141_nights": (141,9)}
    for name, val in ei.items():
        r, c = m[name]; wbs.cell(row=r, column=c).value = val

    # 5. metadata + metrics
    md = inp.get("metadata", {})
    if md.get("project"): summ["B2"] = md["project"]
    if md.get("construction_value"): summ["C27"] = md["construction_value"]
    if md.get("sf"): summ["C28"] = md["sf"]

    # 6. Alternates sheet
    _write_alternates(wb, inp.get("alternates", []))

    # 7. travel note
    if inp.get("travel_note"):
        wbs["B154"] = inp["travel_note"]; wbs["B154"].font = Font(italic=True, size=9)

    wb.calculation.fullCalcOnLoad = True; wb.calculation.calcId = 0
    wb.save(out_path)
    return out_path

def _write_alternates(wb, alts):
    """Create/replace the Alternates sheet listing bid-alternate Cx scope, hours, and fee."""
    if "Alternates" in wb.sheetnames: del wb["Alternates"]
    ws = wb.create_sheet("Alternates", index=wb.sheetnames.index("Summary")+1)
    thin = Side(style="thin", color="808080"); bord = Border(thin,thin,thin,thin)
    bold = Font(bold=True); wrap = Alignment(wrap_text=True, vertical="top")
    ws["A1"] = "COMMISSIONING FEE - BID ALTERNATES"; ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "=Summary!B2"
    hdr = ["Alt No.","Description","Cx Scope?","Add'l Cx Hrs","Add'l Cx Fee","Notes / Basis"]
    for c,h in enumerate(hdr,1):
        cell = ws.cell(row=6, column=c, value=h); cell.font=bold; cell.border=bord; cell.alignment=wrap
    r = 7
    for a in alts:
        ws.cell(row=r,column=1,value=a["no"]).border=bord
        ws.cell(row=r,column=2,value=a["desc"]).border=bord
        ws.cell(row=r,column=3,value=a["scope"]).border=bord
        ws.cell(row=r,column=4,value=a["hrs"]).border=bord
        fc = ws.cell(row=r,column=5,value=a["fee"]); fc.border=bord; fc.number_format='$#,##0'
        ws.cell(row=r,column=6,value=a["note"]).border=bord
        r += 1
    ws.cell(row=r, column=2, value="TOTAL - Alternates Cx").font = bold
    tc = ws.cell(row=r, column=5, value=f"=SUM(E7:E{r-1})"); tc.number_format='$#,##0'; tc.font=bold
    for col,w in zip("ABCDEF",[8,42,12,12,12,60]): ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=str(cfg.TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx"))
    ap.add_argument("--input", required=True); ap.add_argument("--out", required=True)
    a = ap.parse_args()
    inp = json.load(open(a.input, encoding="utf-8"))
    populate(a.template, inp, a.out)
    print("wrote", a.out)

if __name__ == "__main__":
    main()
