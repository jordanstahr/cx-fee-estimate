"""Populate the SES Cx estimate workbook from an input dict."""
import argparse, json, math, shutil
import openpyxl
import cfg


def _size_scale(es, size_bands):
    """Pick the management-hours scale factor from the equipment-driven FPT field hours.
    Signal = sum over populated Equipment Summary rows of I(FPT-test factor) x Qty x sampling,
    ceiled to 0.5 (mirrors the O138 total). Bands are checked low-to-high; first match wins."""
    fpt = 0.0
    for row in range(6, 135):
        I = es.cell(row=row, column=9).value
        C = es.cell(row=row, column=3).value
        L = es.cell(row=row, column=12).value
        if isinstance(I, (int, float)) and isinstance(C, (int, float)) and C:
            fpt += I * C * (L if isinstance(L, (int, float)) else 1)
    fpt = math.ceil(round(fpt, 6) * 2) / 2
    for band in size_bands:
        if fpt <= band["max_fpt_hours"]:
            return band["scale"]
    return 1.0

# Per-equipment audit notes and the travel basis are intentionally NOT written into
# the workbook — it is kept clean to match the SES example template. Those notes
# flow into the assumptions memo instead (see make_extras.py).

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

    # 3. WBS manual hours. Zero the standard manual + trip cells first so nothing leaks
    #    from the template's own dev history, then apply. A base project uses wbs_defaults
    #    (+ Div01 bump). A priced alternate ("alternate": true) is LEAN — it rides on the
    #    base project's mobilization, so it carries only equipment-driven hours plus any
    #    explicit wbs_overrides (and no separate Cx software month).
    defaults = cfg.load("wbs_defaults")
    for cell in list(defaults["manual_hours"]) + list(defaults["trips"]):
        wbs[cell] = 0
    if inp.get("alternate"):
        hours = {}
    else:
        hours = dict(defaults["manual_hours"])
        if inp.get("missing_div01"):
            for cell, add in defaults["missing_div01_bump"].items():
                hours[cell] = hours.get(cell, 0) + add
        hours.update(defaults["trips"])
        # project-size auto-scaling: scale the size-driven cells by the band chosen from
        # the equipment-driven FPT field hours (Equipment Summary O-total). Overrides win.
        scale = _size_scale(es, defaults.get("size_bands", []))
        rhu = lambda x: int(math.floor(x + 0.5))   # round half up
        for cell in defaults.get("scalable_cells", []):
            if cell in hours:
                hours[cell] = rhu(hours[cell] * scale)
    hours.update(inp.get("wbs_overrides", {}))
    for cell, val in hours.items():
        wbs[cell] = val
    wbs["C148"] = inp.get("software_months", 0 if inp.get("alternate") else defaults["software_months"])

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

    # Alternates are NOT a tab on this workbook. Each priced bid alternate is its own
    # standalone estimate — call populate() again per alternate with "alternate": true,
    # the alternate's equipment scope, and a project name like "<Project> - Alternate #N".

    wb.calculation.fullCalcOnLoad = True; wb.calculation.calcId = 0
    wb.save(out_path)
    return out_path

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
