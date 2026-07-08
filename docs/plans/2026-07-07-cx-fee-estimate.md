# Cx Fee Estimate + Proposal Generator Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A `cx-fee-estimate` skill that turns a CD drawing set PDF + Project Manual PDF into a populated SES Cx estimate workbook, a project-specific proposal, an RFI email, an assumptions memo, and per-discipline extraction tables — for any project, from drawings + specs alone.

**Architecture:** Approach A — an orchestrating `SKILL.md` runs the pipeline; judgment/vision steps run as subagents (reuse `cx-reviewer` + `cxalloy-extractor`); deterministic mechanics are bundled, tested Python helpers driven by YAML config. The workbook/proposal are fixed-format templates; only project-specific inputs change.

**Tech Stack:** Python 3.11+, `openpyxl`, `python-docx`, `pypdf`, `pyyaml`, `pytest`. Runs on Windows (Git Bash + PowerShell available).

## Global Constraints

- Location: everything under `skills/cx-fee-estimate/` in the `ses-commissioning` repo; branch `feat/cx-fee-estimate`.
- Scripts invoked as `python "skills/cx-fee-estimate/scripts/<name>.py" <args>` (matches existing `cx-doc-review` convention).
- Never overwrite user inputs; write outputs to an output dir, copy templates first.
- openpyxl cannot recalc — every workbook write sets `wb.calculation.fullCalcOnLoad=True; wb.calculation.calcId=0`.
- Rates from the workbook's `Unit Costs` sheet ($200 technical, $110 admin) — never hardcode; read them.
- Golden regression: re-running against the Dermatology & Plastics Relocation dataset must reproduce labor ≈ $31,500, the populated Equipment Summary rows, the 13-item proposal systems list, and Alternates Alt #5 = $1,200.
- Config-driven: no equipment row numbers, paragraph indices, or office coords hardcoded in scripts — all in `config/*.yaml`.

**Reference material (already validated this session):**
- Finished example outputs: `C:\Users\jstahr\Desktop\Dermatology - Plastics Relocation\SES_Cx_Estimate_v7_jjs.xlsx` and `Contract - Dermatology & Plastics Relocation.docx`.
- Blank-able template source: `...\Dermatology - Plastics Relocation\_backup_original\SES_Cx_Estimate_v7_jjs_ORIGINAL.xlsx` and `Contract 5_13_26_jjs_ORIGINAL.docx`.
- The scratchpad `/tmp/*.py` scripts (populate/verify/contract/alts/build_map logic) are the proven basis for the helpers below.

---

## File Structure

```
skills/cx-fee-estimate/
  SKILL.md                     orchestrating pipeline (Task 9)
  requirements.txt             openpyxl, python-docx, pypdf, pyyaml (Task 1)
  templates/
    SES_Cx_Estimate_master.xlsx    blank estimate (Task 2)
    SES_Proposal_master.docx       proposal letter (Task 2)
  config/
    equipment_map.yaml         row -> canonical key, all ~120 rows (Task 1)
    proposal_map.yaml          proposal anchors + field ids (Task 1)
    offices.yaml               SES offices + coords + nearest_airport (Task 1)
    wbs_defaults.yaml          default WBS hours + expense assumptions (Task 1)
  scripts/
    cfg.py                     shared config loader (Task 1)
    pick_office.py             nearest office + travel reasoning (Task 3)
    populate_workbook.py       write Equipment Summary/WBS/metadata/Alternates (Task 4)
    recompute_fee.py           mirror formula chain -> predicted fee (Task 5)
    rewrite_proposal.py        anchor-matched docx edits (Task 6)
    build_map.py               drawing index + spec sections + disciplines (Task 7)
    make_extras.py             RFI email + assumptions memo + extraction tables (Task 8)
tests/
  fixtures/derm/               dataset JSONs derived from this project (Task 4+)
  test_cfg.py  test_pick_office.py  test_populate.py  test_recompute.py
  test_rewrite.py  test_build_map.py  test_make_extras.py  test_golden.py
.claude-plugin/marketplace.json  + cx-fee-estimate plugin entry (Task 9)
```

Each script has a single responsibility and a `main()` with argparse so it runs standalone and is unit-testable by importing its functions.

---

### Task 1: Scaffolding, config schema, and config loader

**Files:**
- Create: `skills/cx-fee-estimate/requirements.txt`
- Create: `skills/cx-fee-estimate/config/offices.yaml`
- Create: `skills/cx-fee-estimate/config/wbs_defaults.yaml`
- Create: `skills/cx-fee-estimate/config/equipment_map.yaml` (generated — see Step 3)
- Create: `skills/cx-fee-estimate/config/proposal_map.yaml`
- Create: `skills/cx-fee-estimate/scripts/cfg.py`
- Test: `tests/test_cfg.py`

**Interfaces:**
- Produces: `cfg.load(name) -> dict` (loads `config/<name>.yaml`); `cfg.equipment_rows() -> list[dict]` (each `{row:int, key:str, label:str, sampling:float|None, catchall:bool}`); `cfg.CONFIG_DIR` Path.

- [ ] **Step 1: Write requirements.txt**

```
openpyxl>=3.1
python-docx>=1.1
pypdf>=4.0
pyyaml>=6.0
pytest>=8.0
```

- [ ] **Step 2: Write `scripts/cfg.py`**

```python
"""Shared config loader for the cx-fee-estimate skill."""
from pathlib import Path
import yaml

SKILL_DIR = Path(__file__).resolve().parent.parent
CONFIG_DIR = SKILL_DIR / "config"
TEMPLATE_DIR = SKILL_DIR / "templates"

def load(name: str) -> dict:
    with open(CONFIG_DIR / f"{name}.yaml", encoding="utf-8") as f:
        return yaml.safe_load(f)

def equipment_rows() -> list:
    """Return the equipment_map rows as a list of dicts."""
    data = load("equipment_map")
    return data["rows"]

def equipment_by_key() -> dict:
    return {r["key"]: r for r in equipment_rows() if r.get("key")}
```

- [ ] **Step 3: Generate `config/equipment_map.yaml` from the template**

Run this one-off generator (not committed as a script — its OUTPUT yaml is committed). It reads the master template's `Equipment Summary` col B labels for data rows and emits a starter map; then hand-assign `key`s and mark catch-all rows.

```python
# scratch generator — run once, then edit the yaml by hand
import openpyxl, re
wb = openpyxl.load_workbook(r"...\_backup_original\SES_Cx_Estimate_v7_jjs_ORIGINAL.xlsx")
es = wb["Equipment Summary"]
def slug(s): return re.sub(r'[^a-z0-9]+','_', (s or '').strip().lower()).strip('_')
for r in range(6, 135):
    label = es.cell(row=r, column=2).value
    if label and es.cell(row=r, column=9).value is not None:  # has an FPT factor -> data row
        print(f"  - {{row: {r}, key: {slug(label)}, label: {label!r}}}")
```

Then write `config/equipment_map.yaml` with the reviewed keys (abbreviated here — the committed file lists ALL data rows 6–134):

```yaml
rows:
  # HVAC
  - {row: 6,  key: rtu_packaged_new,    label: "Air Handling Unit (AHU)"}
  - {row: 7,  key: rtu_existing,        label: "Existing RTU", sampling: 0.5}
  - {row: 8,  key: dx_split,            label: "DX A/C Split System"}
  - {row: 15, key: elec_duct_reheat,    label: "Electric Duct Reheat Coil"}
  - {row: 16, key: humidifier,          label: "Humidifier"}
  - {row: 17, key: air_terminal_unit,   label: "Air Terminal Unit (ATU)"}
  - {row: 21, key: exhaust_fan,         label: "Exhaust Fan (EF)"}
  - {row: 34, key: duct_pressure_test,  label: "Duct Pressure Testing (review report)"}
  - {row: 35, key: pipework_test,       label: "Pipework testing (review report)"}
  - {row: 36, key: tab_air_systems,     label: "TAB (review report) Per System"}
  - {row: 38, key: room_pressure_med,   label: "Room Pressure Test (Medical)"}
  - {row: 40, key: ist_control_points,  label: "Integrated System Testing (Control Points)"}
  # Plumbing
  - {row: 42, key: water_heater,        label: "Water Heater (DWH)"}
  - {row: 43, key: plumbing_fixtures,   label: "Fixtures"}
  - {row: 44, key: circ_pump,           label: "Circulation Pumps"}
  - {row: 45, key: mixing_valve,        label: "Thermostatic Mixing Valves"}
  - {row: 46, key: hydrostatic_test,    label: "Hydrostatic Testing (review report)"}
  # ... (all remaining rows through 134, including electrical/emergency/fire/specialty)
  # catch-all per section:
  - {row: 116, key: specialty_other,    label: "Galley Equipment", catchall: true}
sections:
  hvac: [6, 40]
  plumbing: [42, 52]
  electrical: [54, 68]
  emergency_power: [70, 77]
  # ... section -> [first_row, last_row] for catch-all routing
```

- [ ] **Step 4: Write `config/offices.yaml`**

```yaml
default: omaha
offices:
  - {key: omaha,        name: "Omaha, NE",         lat: 41.2565, lon: -95.9345, nearest_airport: OMA}
  - {key: denver,       name: "Denver, CO",        lat: 39.7392, lon: -104.9903, nearest_airport: DEN}
  - {key: charlotte,    name: "Charlotte, NC",     lat: 35.2271, lon: -80.8431, nearest_airport: CLT}
  - {key: indianapolis, name: "Indianapolis, IN",  lat: 39.7684, lon: -86.1581, nearest_airport: IND}
  - {key: philadelphia, name: "Philadelphia, PA",  lat: 39.9526, lon: -75.1652, nearest_airport: PHL}
  - {key: ft_lauderdale,name: "Fort Lauderdale, FL",lat: 26.1224, lon: -80.1373, nearest_airport: FLL}
  - {key: ogallala,     name: "Ogallala, NE",      lat: 41.1280, lon: -101.7199, nearest_airport: LBF}
# city coords used when a project city is not geocoded live
cities:
  "st. joseph, mo": {lat: 39.7675, lon: -94.8467}
```

- [ ] **Step 5: Write `config/wbs_defaults.yaml`**

```yaml
# Manual WBS hours (PM col E) by project-size band; equipment-driven rows are computed, not here.
# Bands by renovated SF.
bands:
  small:  {max_sf: 5000}
  medium: {max_sf: 20000}
  large:  {max_sf: 999999}
manual_hours:              # cell -> hours, applied for all bands then scaled
  "E30": 6    # 1.1 Project Management
  "E33": 2    # 1.2 QA/QC
  "E34": 4    # 1.3 CxAlloy Management
  "E45": 2    # 2.4 CD Review
  "E46": 1    # 2.5 Final CD Review
  "E54": 4    # 3.1 Cx Plan
  "E56": 2    # 3.3 OPR (raise when Div 01 Gen Cx Reqs missing)
  "E57": 1    # 3.4 BOD Review
  "E69": 4    # 4.1 Cx Meetings
  "E71": 3    # 4.2 Issues Log
  "E72": 1    # 4.3 ATP Reviews
  "E74": 4    # 4.4.1 Surveillance travel
  "E75": 6    # 4.4.2 Surveillance site
  "E76": 1    # 4.4.3 Site reports
  "E85": 2    # 4.7 Startup review
  "E91": 2    # 5.1 Test meetings
  "E99": 6    # 5.4.1 FPT travel
  "E104": 2   # 5.5 Trend reviews
  "E110": 2   # 6.1 Training
  "E112": 4   # 6.3 Cx Report
  "E115": 2   # 6.6 Systems Manual
  "E129": 6   # 7.2.2 Deferred/seasonal testing
  "E130": 2   # 7.2.3 Report update
trips:
  "C73": 2    # surveillance trips
  "C98": 2    # FPT trips
software_months: 8
missing_div01_bump: {"E54": 4, "E56": 2, "E115": 2}  # ensure these are priced when Div01 absent
```

- [ ] **Step 6: Write `config/proposal_map.yaml`**

```yaml
# Each field: how to find the paragraph (anchor substring) + what kind.
fields:
  date:            {anchor: "", index: 0, kind: para}
  project_name:    {anchor: "\tMosaic", kind: para}        # Re-block project line
  ses_number:      {anchor: "SES Project #", kind: para}
  opening:         {anchor: "This letter represents the proposal", kind: para}
  description:     {anchor: "The project will consist of commissioning services", kind: para}
  software_months: {anchor: "months of team access to commissioning", kind: para}
  integrated_test: {anchor: "Perform integrated system testing", kind: para}
  systems_list:    {anchor: "Systems (As Specified):", kind: list_after, count_field: systems}
  fee:             {anchor: "We propose a fixed fee", kind: para}
  expenses:        {anchor: "Estimated Expenses", kind: para}
```

- [ ] **Step 7: Write `tests/test_cfg.py`**

```python
from skills_path import add  # helper adds scripts dir to sys.path; or use conftest
import cfg

def test_equipment_rows_unique_and_keyed():
    rows = cfg.equipment_rows()
    row_nums = [r["row"] for r in rows]
    assert len(row_nums) == len(set(row_nums)), "duplicate row numbers"
    assert all(r.get("key") for r in rows), "every mapped row needs a key"

def test_offices_has_seven_with_coords():
    off = cfg.load("offices")
    assert off["default"] == "omaha"
    assert len(off["offices"]) == 7
    assert all("lat" in o and "lon" in o for o in off["offices"])

def test_known_keys_present():
    keys = set(cfg.equipment_by_key())
    for k in ["rtu_existing", "exhaust_fan", "plumbing_fixtures", "tab_air_systems"]:
        assert k in keys
```

Add `tests/conftest.py`:
```python
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent / "skills" / "cx-fee-estimate" / "scripts"))
```

- [ ] **Step 8: Run tests to verify they pass**

Run: `pytest tests/test_cfg.py -v`
Expected: 3 passed.

- [ ] **Step 9: Commit**

```bash
git add skills/cx-fee-estimate/config skills/cx-fee-estimate/scripts/cfg.py skills/cx-fee-estimate/requirements.txt tests/test_cfg.py tests/conftest.py
git commit -m "feat(cx-fee-estimate): config schema (equipment map, offices, wbs defaults, proposal map) + loader"
```

---

### Task 2: Master templates

**Files:**
- Create: `skills/cx-fee-estimate/templates/SES_Cx_Estimate_master.xlsx`
- Create: `skills/cx-fee-estimate/templates/SES_Proposal_master.docx`
- Test: `tests/test_templates.py`

**Interfaces:**
- Produces: the two master files the pipeline copies. The xlsx master has every equipment Qty/Types (cols C/D) zeroed and metadata cleared; the docx master is the SES proposal letter with intact styles/headers/footers.

- [ ] **Step 1: Build the blank estimate master**

```python
import openpyxl
wb = openpyxl.load_workbook(r"...\_backup_original\SES_Cx_Estimate_v7_jjs_ORIGINAL.xlsx")
es = wb["Equipment Summary"]
for r in range(6, 135):            # zero all Qty (C) and Types (D)
    if es.cell(row=r, column=9).value is not None:
        es.cell(row=r, column=3).value = 0
        es.cell(row=r, column=4).value = 0
wb["Summary"]["B2"] = "<PROJECT NAME>"
wb.calculation.fullCalcOnLoad = True; wb.calculation.calcId = 0
wb.save(r"skills\cx-fee-estimate\templates\SES_Cx_Estimate_master.xlsx")
```

- [ ] **Step 2: Copy the proposal master**

Copy `_backup_original\Contract 5_13_26_jjs_ORIGINAL.docx` → `templates\SES_Proposal_master.docx` verbatim (the rewrite step replaces project-specific anchors; boilerplate/styles stay).

- [ ] **Step 3: Write `tests/test_templates.py`**

```python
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
```

- [ ] **Step 4: Run tests**

Run: `pytest tests/test_templates.py -v`
Expected: 2 passed.

- [ ] **Step 5: Commit**

```bash
git add skills/cx-fee-estimate/templates tests/test_templates.py
git commit -m "feat(cx-fee-estimate): blank estimate + proposal master templates"
```

---

### Task 3: pick_office.py (nearest office + travel reasoning)

**Files:**
- Create: `skills/cx-fee-estimate/scripts/pick_office.py`
- Test: `tests/test_pick_office.py`

**Interfaces:**
- Produces: `nearest_office(lat, lon) -> dict` (office dict + `distance_mi`); `travel_recommendation(office, project_latlon) -> dict` with keys `mode` ('drive'|'fly'|'ambiguous'), `distance_mi`, `reason`, `expense_inputs` (dict of WBS cells → values for rows 140/141), `prompt` (bool).

- [ ] **Step 1: Write the failing test**

```python
import pick_office

def test_nearest_office_is_omaha_for_st_joseph():
    o = pick_office.nearest_office(39.7675, -94.8467)   # St. Joseph, MO
    assert o["key"] == "omaha"
    assert round(o["distance_mi"]) <= 60   # ~46 mi

def test_short_drive_recommends_drive_no_prompt():
    o = pick_office.nearest_office(39.7675, -94.8467)
    rec = pick_office.travel_recommendation(o, (39.7675, -94.8467))
    assert rec["mode"] == "drive"
    assert rec["expense_inputs"]["E141_flights"] == 0
    assert rec["prompt"] is False

def test_far_trip_with_airports_flags_prompt():
    o = pick_office.nearest_office(26.12, -80.14)        # near Ft Lauderdale
    rec = pick_office.travel_recommendation(o, (47.6, -122.3))  # Seattle
    assert rec["mode"] in ("fly", "ambiguous")
    assert rec["prompt"] is True
```

- [ ] **Step 2: Run to verify it fails**

Run: `pytest tests/test_pick_office.py -v`
Expected: FAIL (module not found).

- [ ] **Step 3: Implement**

```python
"""Nearest SES office + travel-mode reasoning."""
import math, argparse, json
import cfg

def _haversine_mi(a, b):
    R = 3958.8
    (lat1, lon1), (lat2, lon2) = a, b
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1); dl = math.radians(lon2 - lon1)
    h = math.sin(dphi/2)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2*R*math.asin(math.sqrt(h))

def nearest_office(lat, lon):
    offices = cfg.load("offices")["offices"]
    best = min(offices, key=lambda o: _haversine_mi((o["lat"], o["lon"]), (lat, lon)))
    d = _haversine_mi((best["lat"], best["lon"]), (lat, lon))
    return {**best, "distance_mi": d}

def travel_recommendation(office, project_latlon):
    d = _haversine_mi((office["lat"], office["lon"]), project_latlon)
    # Reasoned, not a hard threshold: short = drive; long = fly; mid = ambiguous -> prompt.
    if d <= 250:
        mode, prompt, reason = "drive", False, f"{d:.0f} mi drivable from {office['name']}"
    elif d >= 500:
        mode, prompt, reason = "fly", True, f"{d:.0f} mi from {office['name']}; fly (confirm trips/nights)"
    else:
        mode, prompt, reason = "ambiguous", True, f"{d:.0f} mi from {office['name']}; drive vs fly depends on airport proximity"
    drive = mode == "drive"
    rt_mi = round(d*2/50)*50 or 50
    expense = {
        "F140_miles": rt_mi if drive else 0, "E140_flights": 0 if drive else 1,
        "F141_miles": rt_mi if drive else 0, "E141_flights": 0 if drive else 1,
        "H141_site_days": 3, "I141_nights": 2 if (not drive or d > 120) else 1,
    }
    return {"mode": mode, "distance_mi": d, "reason": reason,
            "office": office["name"], "expense_inputs": expense, "prompt": prompt}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lat", type=float, required=True)
    ap.add_argument("--lon", type=float, required=True)
    a = ap.parse_args()
    o = nearest_office(a.lat, a.lon)
    print(json.dumps(travel_recommendation(o, (a.lat, a.lon)), indent=2))

if __name__ == "__main__":
    main()
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_pick_office.py -v`
Expected: 3 passed.

- [ ] **Step 5: Commit**

```bash
git add skills/cx-fee-estimate/scripts/pick_office.py tests/test_pick_office.py
git commit -m "feat(cx-fee-estimate): nearest-office + travel-mode reasoning"
```

---

### Task 4: populate_workbook.py

**Files:**
- Create: `skills/cx-fee-estimate/scripts/populate_workbook.py`
- Create: `tests/fixtures/derm/populate_input.json`
- Test: `tests/test_populate.py`

**Interfaces:**
- Consumes: `cfg`, `equipment_map`, `wbs_defaults`; an input JSON `{equipment:{key:{qty,types,sampling?,note?}}, wbs_overrides:{cell:val}, expense_inputs:{...}, metadata:{project,construction_value,sf}, alternates:[{no,desc,scope,hrs,fee,note}], software_months, missing_div01:bool}`.
- Produces: `populate(template_path, input_dict, out_path) -> out_path`. Writes Equipment Summary C/D (+ sampling in L, note in Q), zeroes unmapped data rows, writes WBS manual hours + expense inputs, metadata, Alternates sheet; sets `fullCalcOnLoad`.

- [ ] **Step 1: Write `tests/fixtures/derm/populate_input.json`** (the Dermatology dataset)

```json
{
  "metadata": {"project": "Dermatology & Plastics Relocation", "construction_value": 3000000, "sf": 10200},
  "equipment": {
    "rtu_packaged_new": {"qty": 1, "types": 1, "note": "RTU-7 new packaged"},
    "rtu_existing": {"qty": 6, "types": 1, "sampling": 0.5, "note": "RTU-1..6 existing"},
    "elec_duct_reheat": {"qty": 5, "types": 2}, "humidifier": {"qty": 1, "types": 1},
    "exhaust_fan": {"qty": 3, "types": 1}, "duct_pressure_test": {"qty": 1, "types": 1},
    "pipework_test": {"qty": 1, "types": 1}, "tab_air_systems": {"qty": 7, "types": 1},
    "room_pressure_med": {"qty": 5, "types": 1}, "ist_control_points": {"qty": 45, "types": 0},
    "plumbing_fixtures": {"qty": 40, "types": 4}, "circ_pump": {"qty": 1, "types": 1},
    "mixing_valve": {"qty": 2, "types": 2}, "hydrostatic_test": {"qty": 2, "types": 1}
  },
  "software_months": 8, "missing_div01": true,
  "expense_inputs": {"F140_miles":300,"E140_flights":0,"F141_miles":300,"E141_flights":0,"H141_site_days":3,"I141_nights":2},
  "alternates": [
    {"no":"G1","desc":"Deduct Performance/Payment Bonds","scope":"No","hrs":0,"fee":0,"note":"Financial."},
    {"no":"5","desc":"Install EV Chargers","scope":"Elec (opt.)","hrs":6,"fee":1200,"note":"New Panel EV/SPD/meter; only if electrical Cx elected."}
  ]
}
```

- [ ] **Step 2: Write the failing test**

```python
import json, openpyxl
from cfg import TEMPLATE_DIR
import populate_workbook as pw

def _populate(tmp_path):
    inp = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    out = tmp_path / "out.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    return openpyxl.load_workbook(out)

def test_equipment_rows_written(tmp_path):
    wb = _populate(tmp_path); es = wb["Equipment Summary"]
    assert es.cell(row=7, column=3).value == 6      # existing RTU qty
    assert es.cell(row=7, column=12).value == 0.5    # sampling
    assert es.cell(row=36, column=3).value == 7      # TAB systems
    assert es.cell(row=43, column=4).value == 4      # fixture types

def test_unmapped_rows_zeroed(tmp_path):
    wb = _populate(tmp_path); es = wb["Equipment Summary"]
    assert (es.cell(row=54, column=3).value or 0) == 0   # lighting ctrl panel (electrical) stays 0

def test_alternates_sheet_and_recalc(tmp_path):
    wb = _populate(tmp_path)
    assert "Alternates" in wb.sheetnames
    assert wb.calculation.fullCalcOnLoad is True
```

- [ ] **Step 3: Run to verify it fails**

Run: `pytest tests/test_populate.py -v`
Expected: FAIL (module not found).

- [ ] **Step 4: Implement `populate_workbook.py`**

```python
"""Populate the SES Cx estimate workbook from an input dict."""
import argparse, json, shutil
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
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
        hours.update(defaults["missing_div01_bump"])
    hours.update({k: v for k, v in inp.get("wbs_overrides", {}).items()})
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
    _write_alternates(wb, inp.get("alternates", []), summ)

    # 7. travel note
    if inp.get("travel_note"):
        wbs["B154"] = inp["travel_note"]; wbs["B154"].font = Font(italic=True, size=9)

    wb.calculation.fullCalcOnLoad = True; wb.calculation.calcId = 0
    wb.save(out_path)
    return out_path

def _write_alternates(wb, alts, summ):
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
```

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest tests/test_populate.py -v`
Expected: 3 passed.

- [ ] **Step 6: Commit**

```bash
git add skills/cx-fee-estimate/scripts/populate_workbook.py tests/fixtures/derm/populate_input.json tests/test_populate.py
git commit -m "feat(cx-fee-estimate): populate estimate workbook (equipment, WBS, metadata, alternates)"
```

---

### Task 5: recompute_fee.py (formula-chain mirror)

**Files:**
- Create: `skills/cx-fee-estimate/scripts/recompute_fee.py`
- Test: `tests/test_recompute.py`

**Interfaces:**
- Consumes: a populated workbook path.
- Produces: `recompute(path) -> dict` with `equip_totals` (J138,K138,M138,N138,O138), `labor`, `software`, `expenses`, `contract_total`, `contingency`, `metrics`.

- [ ] **Step 1: Write the failing test**

```python
import json, tempfile, openpyxl
from cfg import TEMPLATE_DIR
import populate_workbook as pw, recompute_fee as rf

def test_golden_labor_31500(tmp_path):
    inp = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    out = tmp_path / "out.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", inp, out)
    res = rf.recompute(out)
    assert res["equip_totals"]["O138"] == 54.5
    assert res["labor"] == 31500
```

- [ ] **Step 2: Run to verify it fails**

Run: `pytest tests/test_recompute.py -v`
Expected: FAIL (module not found).

- [ ] **Step 3: Implement `recompute_fee.py`** (mirror of the validated `/tmp/verify.py`)

```python
"""Mirror the workbook's formula chain to predict the fee (openpyxl can't recalc)."""
import argparse, json, math
import openpyxl

def _g(ws, r, c):
    v = ws.cell(row=r, column=c).value
    return v if isinstance(v, (int, float)) else 0

def _num(ws, a):
    v = ws[a].value
    return v if isinstance(v, (int, float)) else 0

def recompute(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    es, wbs, uc, summ = wb["Equipment Summary"], wb["WBS"], wb["Unit Costs"], wb["Summary"]
    ceil5 = lambda x: math.ceil(round(x, 6) * 2) / 2
    J = K = M = N = O = 0
    for r in range(6, 135):
        C,D,E,F,G,H,I = (_g(es,r,c) for c in (3,4,5,6,7,8,9))
        L = _g(es, r, 12) or 1
        Jr = E*D*L if r == 43 else E*D
        J += Jr; K += F*D; M += G*C*L; N += H*D; O += I*C*L
    tot = {k: ceil5(v) for k, v in zip("JKMNO", (J,K,M,N,O))}
    totals = {f"{k}138": tot[k] for k in "JKMNO"}

    rates = {4:_num(uc,'B6'),5:_num(uc,'B7'),6:_num(uc,'B8'),7:_num(uc,'B9'),8:_num(uc,'B10'),9:_num(uc,'B11')}
    linked = {(55,5):tot['J'], (62,5):tot['K'], (63,5):tot['N'], (100,5):tot['O']}
    detail_rows = (list(range(30,37))+list(range(42,49))+list(range(54,64))+list(range(68,86))
                   +list(range(91,105))+list(range(110,118))+list(range(123,132)))
    labor = 0
    for r in detail_rows:
        for c in range(4, 10):
            val = linked.get((r, c), _g(wbs, r, c))
            labor += val * rates[c]

    software = _g(wbs,148,3) * _num(uc,'B18') + _g(wbs,149,4)
    perdiem,hotel,mile,rental,air1 = (_num(uc,x) for x in ('B16','B15','B24','B25','B22'))
    wbs.cell(row=140,column=3).value = _g(wbs,73,3); wbs.cell(row=141,column=3).value = _g(wbs,98,3)
    exp = 0
    for r in range(137, 144):
        C,Dv,E,Fm,Gt,Hd,I,Jr = (_g(wbs,r,c) for c in (3,4,5,6,7,8,9,10))
        exp += (C*Dv*I*hotel)+(C*Dv*(Gt+Hd)*perdiem)+(C*Jr*rental)+(C*Dv*Fm*mile)+(C*Dv*E*air1)

    cv, sf = _num(summ,'C27'), _num(summ,'C28')
    return {"equip_totals": totals, "labor": round(labor), "software": round(software),
            "expenses": round(exp,2), "contract_total": round(labor+software+exp),
            "contingency": round(0.1*labor),
            "metrics": {"pct_construction": round(labor/cv*100,2) if cv else None,
                        "per_sf": round(labor/sf,2) if sf else None}}

def main():
    ap = argparse.ArgumentParser(); ap.add_argument("path"); a = ap.parse_args()
    print(json.dumps(recompute(a.path), indent=2))

if __name__ == "__main__":
    main()
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_recompute.py -v`
Expected: 1 passed (labor == 31500).

- [ ] **Step 5: Commit**

```bash
git add skills/cx-fee-estimate/scripts/recompute_fee.py tests/test_recompute.py
git commit -m "feat(cx-fee-estimate): fee recompute (formula-chain mirror) + golden labor check"
```

---

### Task 6: rewrite_proposal.py (format-preserving docx)

**Files:**
- Create: `skills/cx-fee-estimate/scripts/rewrite_proposal.py`
- Create: `tests/fixtures/derm/proposal_input.json`
- Test: `tests/test_rewrite.py`

**Interfaces:**
- Consumes: `proposal_map`, an input JSON `{date, project_name, ses_number, opening, description, software_months, integrated_test, systems:[...], fee_text, expenses_text, alternates_para}`.
- Produces: `rewrite(template_path, inp, out_path) -> out_path` — replaces only mapped paragraphs' run-0 text, clones list items for the systems list, preserves all styles/headers/footers.

- [ ] **Step 1: Write `tests/fixtures/derm/proposal_input.json`**

```json
{
  "date": "July 7, 2026",
  "project_name": "\tDermatology & Plastics Relocation",
  "ses_number": "\tSES Project #26036.000",
  "opening": "This letter represents the proposal from Specialized Engineering Solutions (SES) to provide commissioning services for the Dermatology & Plastics Relocation project on the campus of Mosaic Life Care located in St. Joseph, Missouri...",
  "description": "The project will consist of commissioning services for the Dermatology & Plastics Relocation...",
  "software_months": "Provide up to 8 months of team access to commissioning management software.",
  "integrated_test": "Perform integrated system testing including the RTU-7 economizer, hot-gas reheat, and humidification sequences...",
  "systems": [
    "Packaged Rooftop Unit RTU-7 (gas heat / DX cooling, economizer, hot-gas reheat, humidification, integral controls) - Base Scope",
    "Existing Rooftop Units RTU-1 through RTU-6 - rebalancing verification and TAB field verification - Base Scope",
    "Electric Duct Reheat Coils EDH-7 (5) - Base Scope",
    "Electric Steam Humidifier HUM-7 - Base Scope",
    "Exhaust Fans EF-1, EF-2, and EF-3 - Base Scope",
    "Clinical Room Pressurization - Base Scope",
    "HVAC Sequence of Operation - Base Scope",
    "Natural Gas Piping to RTU-7 - Base Scope",
    "Ductwork Leakage/Pressure Testing - Base Scope",
    "Domestic Hot Water Recirculation Pump (DHWCP-1) and TMVs - Base Scope",
    "Plumbing Fixtures - Base Scope",
    "Domestic Water/DWV/Storm Piping Testing - Base Scope",
    "TAB Field Verification - Base Scope"
  ],
  "fee_text": "We propose a fixed fee of $31,500 (Thirty-One Thousand, Five Hundred Dollars) for our Construction and Occupancy phase services...",
  "expenses_text": "Estimated Expenses - $1,800"
}
```

- [ ] **Step 2: Write the failing test**

```python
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
```

- [ ] **Step 3: Run to verify it fails**

Run: `pytest tests/test_rewrite.py -v`
Expected: FAIL (module not found).

- [ ] **Step 4: Implement `rewrite_proposal.py`** (based on validated `/tmp/contract.py`)

```python
"""Format-preserving rewrite of the SES proposal letter, driven by proposal_map.yaml."""
import argparse, json, copy
import docx
from docx.text.paragraph import Paragraph
import cfg

def _set_text(p, text):
    if not p.runs: p.add_run(text); return
    p.runs[0].text = text
    for r in p.runs[1:]: r.text = ""

def _find(paras, anchor, index=None):
    if index is not None and not anchor:
        return paras[index]
    return next(p for p in paras if anchor in p.text)

def rewrite(template_path, inp, out_path):
    d = docx.Document(template_path)
    fields = cfg.load("proposal_map")["fields"]
    P = d.paragraphs
    simple = ["date","project_name","ses_number","opening","description",
              "software_months","integrated_test","fee","expenses"]
    keymap = {"fee":"fee_text","expenses":"expenses_text"}
    for f in simple:
        if f not in fields: continue
        spec = fields[f]; val = inp.get(keymap.get(f, f))
        if val is None: continue
        _set_text(_find(P, spec.get("anchor",""), spec.get("index")), val)
    # systems list: rewrite existing List Paragraphs after the anchor, clone extras
    sl = fields["systems_list"]
    header = _find(P, sl["anchor"])
    items = inp["systems"]
    # collect the contiguous List Paragraph run following the header
    body = header._parent
    existing = []
    el = header._p.getnext()
    while el is not None and el.tag.endswith('}p'):
        para = Paragraph(el, body)
        if para.style.name != "List Paragraph": break
        existing.append(para); el = el.getnext()
    for i, para in enumerate(existing):
        if i < len(items): _set_text(para, items[i])
    last = existing[-1]
    for extra in items[len(existing):]:
        new_el = copy.deepcopy(existing[-1]._p)
        last._p.addnext(new_el); last = Paragraph(new_el, body); _set_text(last, extra)
    # trim if fewer items than existing paragraphs
    for para in existing[len(items):]:
        para._p.getparent().remove(para._p)
    d.save(out_path)
    return out_path

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=str(cfg.TEMPLATE_DIR / "SES_Proposal_master.docx"))
    ap.add_argument("--input", required=True); ap.add_argument("--out", required=True)
    a = ap.parse_args()
    rewrite(a.template, json.load(open(a.input, encoding="utf-8")), a.out)
    print("wrote", a.out)

if __name__ == "__main__":
    main()
```

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest tests/test_rewrite.py -v`
Expected: 1 passed.

- [ ] **Step 6: Commit**

```bash
git add skills/cx-fee-estimate/scripts/rewrite_proposal.py tests/fixtures/derm/proposal_input.json tests/test_rewrite.py
git commit -m "feat(cx-fee-estimate): format-preserving proposal rewrite"
```

---

### Task 7: build_map.py (drawing index + spec sections)

**Files:**
- Create: `skills/cx-fee-estimate/scripts/build_map.py`
- Create: `tests/fixtures/mini_cd.pdf`, `tests/fixtures/mini_manual.pdf` (tiny 2-page synthetic PDFs)
- Test: `tests/test_build_map.py`

**Interfaces:**
- Produces: `spec_sections(pdf_path) -> list[{code,page}]`; `drawing_index(pdf_path) -> list[{page,sheet,head}]`; `disciplines(sections) -> list[str]`.

- [ ] **Step 1: Create tiny fixture PDFs**

```python
# scratch: build 2-page fixtures with reportlab or pypdf blank + overlay; commit the PDFs.
# mini_manual.pdf page text must contain "SECTION 230800" and "SECTION 220800".
# mini_cd.pdf footer text must contain a sheet id like "M6.0".
```

- [ ] **Step 2: Write the failing test**

```python
import build_map as bm

def test_spec_sections_found():
    secs = bm.spec_sections("tests/fixtures/mini_manual.pdf")
    codes = {s["code"] for s in secs}
    assert "230800" in codes and "220800" in codes

def test_disciplines_from_sections():
    secs = [{"code":"230800","page":1},{"code":"220800","page":2}]
    d = bm.disciplines(secs)
    assert "hvac" in d and "plumbing" in d
```

- [ ] **Step 3: Run to verify it fails**

Run: `pytest tests/test_build_map.py -v`
Expected: FAIL (module not found).

- [ ] **Step 4: Implement `build_map.py`** (based on validated `/tmp/pm_map.py`, `/tmp/cd_index.py`)

```python
"""Extract the drawing index, spec-section list, and disciplines present."""
import argparse, json, re
import pypdf

_SEC_RE = re.compile(r'\b(\d{6})\s+\d+\s*$', re.M)
_SEC_HDR = re.compile(r'SECTION\s+(\d{6})')
_DIV_DISCIPLINE = {"22":"plumbing","23":"hvac","26":"electrical","27":"communications",
                   "28":"security","21":"fire_suppression"}

def spec_sections(pdf_path):
    r = pypdf.PdfReader(pdf_path); out = {}
    for i, p in enumerate(r.pages):
        t = p.extract_text() or ""
        for m in list(_SEC_RE.finditer(t)) + list(_SEC_HDR.finditer(t)):
            code = m.group(1)
            out.setdefault(code, i + 1)
    return [{"code": c, "page": out[c]} for c in sorted(out)]

def drawing_index(pdf_path):
    r = pypdf.PdfReader(pdf_path); out = []
    pat = re.compile(r'([A-Z]{1,3}[0-9]{1,3}(?:\.[0-9A-Z]+)?)')
    for i, p in enumerate(r.pages):
        t = " ".join((p.extract_text() or "").split())
        m = pat.search(t)
        out.append({"page": i + 1, "sheet": m.group(1) if m else "?", "head": t[:80]})
    return out

def disciplines(sections):
    found = []
    for s in sections:
        d = _DIV_DISCIPLINE.get(s["code"][:2])
        if d and d not in found: found.append(d)
    return found

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--manual", required=True); ap.add_argument("--cd")
    a = ap.parse_args()
    secs = spec_sections(a.manual)
    res = {"sections": secs, "disciplines": disciplines(secs)}
    if a.cd: res["drawings"] = drawing_index(a.cd)
    print(json.dumps(res, indent=2))

if __name__ == "__main__":
    main()
```

- [ ] **Step 5: Run tests to verify they pass**

Run: `pytest tests/test_build_map.py -v`
Expected: 2 passed.

- [ ] **Step 6: Commit**

```bash
git add skills/cx-fee-estimate/scripts/build_map.py tests/fixtures/mini_cd.pdf tests/fixtures/mini_manual.pdf tests/test_build_map.py
git commit -m "feat(cx-fee-estimate): PDF drawing index + spec-section + discipline map"
```

---

### Task 8: make_extras.py (RFI email, assumptions memo, extraction tables)

**Files:**
- Create: `skills/cx-fee-estimate/scripts/make_extras.py`
- Test: `tests/test_make_extras.py`

**Interfaces:**
- Consumes: an input JSON `{project, missing_sections:[...], open_questions:[...], decisions:[...], flags:[...], extraction:{discipline:[rows]}}`.
- Produces: `make(inp, out_dir) -> {rfi_email, memo, tables}` paths. Writes `rfi_email.md`, `assumptions_memo.md`, `extraction_tables.md`.

- [ ] **Step 1: Write the failing test**

```python
import json
import make_extras as me

def test_extras(tmp_path):
    inp = {"project":"Test Proj",
           "missing_sections":["26 08 00","Div 01 General Cx"],
           "open_questions":["Include lighting controls in base?"],
           "decisions":[{"q":"Electrical","a":"Optional + RFI"}],
           "flags":["Construction value estimated $3M"],
           "extraction":{"hvac":[{"item":"RTU-7","qty":1,"types":1}]}}
    res = me.make(inp, tmp_path)
    rfi = open(res["rfi_email"], encoding="utf-8").read()
    assert "26 08 00" in rfi and "lighting controls" in rfi
    memo = open(res["memo"], encoding="utf-8").read()
    assert "Electrical" in memo and "$3M" in memo
```

- [ ] **Step 2: Run to verify it fails**

Run: `pytest tests/test_make_extras.py -v`
Expected: FAIL (module not found).

- [ ] **Step 3: Implement `make_extras.py`**

```python
"""Generate the RFI email, assumptions memo, and extraction tables."""
import argparse, json
from pathlib import Path

def make(inp, out_dir):
    out = Path(out_dir); out.mkdir(parents=True, exist_ok=True)
    proj = inp.get("project", "the project")

    miss = inp.get("missing_sections", [])
    q = inp.get("open_questions", [])
    rfi = ["All -", "", f"Working on our Cx proposal for {proj}.", ""]
    if miss:
        rfi.append("Couple things we noticed that were probably just missed in the set: "
                   + ", ".join(miss) + " don't seem to be included. Can you confirm whether those are coming?")
    for item in q:
        rfi.append(item)
    rfi += ["", "Thanks,"]
    rfi_path = out / "rfi_email.md"; rfi_path.write_text("\n".join(rfi), encoding="utf-8")

    memo = [f"# Assumptions & Decisions - {proj}", ""]
    memo.append("## Decisions")
    for d in inp.get("decisions", []): memo.append(f"- **{d['q']}:** {d['a']}")
    memo.append("\n## Flags")
    for fl in inp.get("flags", []): memo.append(f"- {fl}")
    memo.append("\n## Missing spec sections")
    for m in miss: memo.append(f"- {m}")
    memo_path = out / "assumptions_memo.md"; memo_path.write_text("\n".join(memo), encoding="utf-8")

    tbl = [f"# Extraction Tables - {proj}", ""]
    for disc, rows in inp.get("extraction", {}).items():
        tbl.append(f"## {disc.upper()}")
        tbl.append("| Item | Qty | Types |"); tbl.append("|---|---|---|")
        for r in rows: tbl.append(f"| {r.get('item','')} | {r.get('qty','')} | {r.get('types','')} |")
        tbl.append("")
    tbl_path = out / "extraction_tables.md"; tbl_path.write_text("\n".join(tbl), encoding="utf-8")

    return {"rfi_email": str(rfi_path), "memo": str(memo_path), "tables": str(tbl_path)}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True); ap.add_argument("--out", required=True)
    a = ap.parse_args()
    print(json.dumps(make(json.load(open(a.input, encoding="utf-8")), a.out), indent=2))

if __name__ == "__main__":
    main()
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_make_extras.py -v`
Expected: 1 passed.

- [ ] **Step 5: Commit**

```bash
git add skills/cx-fee-estimate/scripts/make_extras.py tests/test_make_extras.py
git commit -m "feat(cx-fee-estimate): RFI email + assumptions memo + extraction tables"
```

---

### Task 9: SKILL.md orchestrator + marketplace registration

**Files:**
- Create: `skills/cx-fee-estimate/SKILL.md`
- Create: `skills/cx-fee-estimate/references/model_notes.md`
- Modify: `.claude-plugin/marketplace.json` (add plugin entry)
- Test: `tests/test_marketplace.py`

**Interfaces:**
- Produces: the human-facing skill that runs Phases 0–5 (spec §4), invoking subagents for extraction/scope/metadata and the six scripts for the deterministic steps.

- [ ] **Step 1: Write `SKILL.md`**

Frontmatter + pipeline (abbreviated — full prose in file):
```markdown
---
name: cx-fee-estimate
description: Use when building an SES commissioning fee estimate and proposal for a project from its drawings + specs. Produces a populated SES Cx estimate workbook, a project-specific proposal letter, an RFI/scope email, an assumptions memo, and per-discipline extraction tables. Triggers - "Cx fee estimate", "commissioning proposal", "price this project", "fill out the estimate", "build the proposal".
---

# Cx Fee Estimate + Proposal Generator

## Inputs
Required: CD set PDF + Project Manual (spec) PDF. Optional: template overrides.

## Pipeline
1. **Map** - `python "<skill>/scripts/build_map.py" --manual M.pdf --cd CD.pdf` -> sections + disciplines.
2. **Extract (fan-out)** - one `cxalloy-extractor` per discipline present + one `cx-reviewer` for scope
   + one metadata agent. Each returns source-cited Qty/#Types/new-existing. (Reuse existing agents;
   fall back to general-purpose if an agent is absent.)
3. **Match** - map extracted items to equipment keys (config/equipment_map.yaml); route no-match to the
   section catch-all row and flag it.
4. **Scope gate** - prompt ONLY on detected gaps/conflicts (missing Cx spec section for a drawn system;
   missing Div 01 Gen Cx Reqs), plus existing-equipment treatment, warranty phase, SF basis, unstated
   construction value. Recommended default pre-selected.
5. **Travel** - `python "<skill>/scripts/pick_office.py" --lat .. --lon ..`; default Omaha; prompt when
   mode/trips materially affect fee.
6. **Populate** - assemble populate_input.json; `python "<skill>/scripts/populate_workbook.py" --input .. --out ..`.
7. **QA** - `python "<skill>/scripts/recompute_fee.py" out.xlsx`; show the fee breakdown; confirm.
8. **Proposal** - assemble proposal_input.json; `python "<skill>/scripts/rewrite_proposal.py" --input .. --out ..`.
9. **Extras** - `python "<skill>/scripts/make_extras.py" --input .. --out ..`.
10. **Deliver** - all files + flags summary. Never overwrite inputs; back up any existing outputs.

## Notes
Excel recalculates on open (fullCalcOnLoad is set). See references/model_notes.md for the workbook math.
```

- [ ] **Step 2: Write `references/model_notes.md`**

Copy the mechanics summary: Equipment Summary Qty/Types → J138/K138/N138/O138 → WBS 3.2/3.9/3.10/5.4.2 → Summary; rates from Unit Costs; M138 informational; openpyxl-can't-recalc gotcha.

- [ ] **Step 3: Add plugin entry to `.claude-plugin/marketplace.json`**

Add to the `plugins` array:
```json
{
  "name": "cx-fee-estimate",
  "source": "./",
  "description": "Generate an SES commissioning fee estimate workbook + project-specific proposal from a CD drawing set and Project Manual - dynamic per-discipline extraction, semantic equipment mapping, alternates fee sheet, nearest-office travel, plus RFI email and assumptions memo.",
  "version": "0.1.0",
  "author": { "name": "Jordan Stahr" }
}
```

- [ ] **Step 4: Write `tests/test_marketplace.py`**

```python
import json
def test_plugin_registered():
    mp = json.load(open(".claude-plugin/marketplace.json", encoding="utf-8"))
    names = {p["name"] for p in mp["plugins"]}
    assert "cx-fee-estimate" in names
```

- [ ] **Step 5: Run tests**

Run: `pytest tests/test_marketplace.py -v`
Expected: 1 passed.

- [ ] **Step 6: Commit**

```bash
git add skills/cx-fee-estimate/SKILL.md skills/cx-fee-estimate/references .claude-plugin/marketplace.json tests/test_marketplace.py
git commit -m "feat(cx-fee-estimate): orchestrating SKILL.md + marketplace registration"
```

---

### Task 10: Golden end-to-end regression

**Files:**
- Test: `tests/test_golden.py`

**Interfaces:**
- Consumes: all scripts + the Dermatology fixtures.

- [ ] **Step 1: Write the golden test**

```python
import json, docx
from cfg import TEMPLATE_DIR
import populate_workbook as pw, recompute_fee as rf, rewrite_proposal as rp

def test_end_to_end_dermatology(tmp_path):
    pin = json.load(open("tests/fixtures/derm/populate_input.json", encoding="utf-8"))
    xlsx = tmp_path / "est.xlsx"
    pw.populate(TEMPLATE_DIR / "SES_Cx_Estimate_master.xlsx", pin, xlsx)
    fee = rf.recompute(xlsx)
    assert fee["labor"] == 31500
    assert fee["equip_totals"]["O138"] == 54.5

    prin = json.load(open("tests/fixtures/derm/proposal_input.json", encoding="utf-8"))
    docx_out = tmp_path / "prop.docx"
    rp.rewrite(TEMPLATE_DIR / "SES_Proposal_master.docx", prin, docx_out)
    text = "\n".join(p.text for p in docx.Document(docx_out).paragraphs)
    assert "Cath Lab" not in text and "$31,500" in text
    assert sum(1 for p in docx.Document(docx_out).paragraphs if p.text.strip().endswith("Base Scope")) == 13
```

- [ ] **Step 2: Run the full suite**

Run: `pytest tests/ -v`
Expected: all tests pass (config, templates, pick_office, populate, recompute, rewrite, build_map, make_extras, marketplace, golden).

- [ ] **Step 3: Commit**

```bash
git add tests/test_golden.py
git commit -m "test(cx-fee-estimate): golden end-to-end regression on Dermatology dataset"
```

---

## Self-Review

**Spec coverage:**
- §3 architecture/layout → Tasks 1,2,9. §4 pipeline phases → build_map (7), extraction/scope/metadata are agent steps invoked by SKILL.md (9), match+scope-gate+travel (3,4,9), populate+QA (4,5), proposal+extras (6,8), deliver (9). §5 cell-map config → Task 1. §6 travel → Task 3. §7 deliverables → Tasks 4 (workbook+alternates), 6 (proposal), 8 (RFI/memo/tables). §9 testing/golden → Task 10. All covered.
- Agent-driven extraction (Phase 1) is intentionally NOT a Python task — it reuses existing subagents; SKILL.md (Task 9) documents the invocation. The scripts consume the agents' JSON output; fixtures stand in for that output in tests.

**Placeholder scan:** Equipment_map.yaml and offices city table are the only abbreviated artifacts — Task 1 Step 3 gives the exact generator to produce the full row list, and the committed yaml must list all data rows 6–134 (not "..."). Flagged inline as a required expansion, not a code placeholder.

**Type consistency:** `populate(template, inp, out)`, `recompute(path) -> dict` with `equip_totals`/`labor`, `rewrite(template, inp, out)`, `nearest_office(lat,lon)`/`travel_recommendation(office, latlon)`, `spec_sections/drawing_index/disciplines`, `make(inp, out_dir) -> {rfi_email,memo,tables}` — names/returns consistent across tasks and the golden test.

**Scope:** Single skill, one cohesive pipeline. Focused.
