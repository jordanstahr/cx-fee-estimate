# Cx Fee Estimate + Proposal Generator — Design Spec

**Status:** Approved (brainstorming) — 2026-07-07
**Author:** Jordan Stahr / SES
**Skill:** `cx-fee-estimate` (new skill in the `ses-commissioning` marketplace)
**Reference implementation:** Mosaic Life Care – Dermatology & Plastics Relocation (SES 26036.000)

---

## 1. Problem

Producing an SES commissioning fee estimate + client proposal for a new project is a repeatable but
labor-intensive process: read the whole drawing set and spec book, count every commissioned
equipment type by quantity and number-of-types, decide scope (what's actually in the Cx contract),
populate the fixed-format `SES_Cx_Estimate` workbook, and rewrite the fixed-format SES proposal
letter to be project-specific — preserving all fonts, headers, footers, and boilerplate.

The workbook and proposal are **fixed-format templates that never change structure**. Only the
project-specific inputs change. The goal is a skill that reproduces — for **any** project, from
**drawings + specs alone** — exactly what was done by hand on the Dermatology & Plastics Relocation
project.

## 2. Goals / Non-goals

**Goals**
- One command turns a CD drawing set PDF + Project Manual (spec) PDF into: a populated estimate
  workbook, a project-specific proposal, an RFI/scope-clarification email, an assumptions memo, and
  source-cited per-discipline extraction tables.
- Work with **any equipment type** and **any discipline** present in the documents.
- Require **only drawings + specs** (submittals / Cx plan / OPR optional).
- Keep the estimator in control of genuine judgment calls via interactive prompts with recommended
  defaults.
- Deterministic, exact mechanics (cell population, fee math, format-preserving docx edits) via
  bundled, tested Python — no re-improvisation per run.

**Non-goals**
- Not a design-review tool (that is `cx-doc-review`). This tool prices and proposes; it does not
  produce a Cx Design Review log or RFI markups.
- Does not change the structure of the estimate or proposal templates.
- Does not recalculate the workbook itself (openpyxl cannot); Excel recalculates on open
  (`fullCalcOnLoad`), and a Python mirror predicts the fee for pre-delivery review.

## 3. Architecture (Approach A — orchestrating skill + bundled helpers)

Judgment/vision steps run as **subagents**; deterministic mechanics run as **bundled, tested Python**
driven by **config files**. Layout inside the existing `ses-commissioning` repo:

```
agents/
  cx-reviewer.md            (existing — reused for Cx scope reading)
  cxalloy-extractor.md      (reused for equipment extraction; falls back to general-purpose if absent)
skills/cx-fee-estimate/
  SKILL.md                  orchestrating skill (the pipeline below)
  templates/
    SES_Cx_Estimate_master.xlsx     canonical blank estimate (overridable via arg)
    SES_Proposal_master.docx        canonical proposal letter (overridable via arg)
  config/
    equipment_map.yaml      every Equipment Summary row -> canonical equipment key (+ per-row options)
    proposal_map.yaml        proposal paragraph anchors + which are project-specific
    offices.yaml             SES offices (name, coords, drive/fly rule)
    wbs_defaults.yaml        default manual WBS hours + expense assumptions by project size band
  scripts/
    build_map.py            drawing index + spec-section map from the two PDFs
    populate_workbook.py    write Equipment Summary + WBS + metadata + Alternates sheet; set recalc
    recompute_fee.py        mirror the formula chain -> predicted fee breakdown (QA)
    rewrite_proposal.py     format-preserving docx edits (anchor-matched, run-0 only)
    pick_office.py          nearest office + travel-basis expense inputs
    make_extras.py          RFI email + assumptions memo + extraction tables
  references/
    model_notes.md          how the workbook computes (the mechanics)
docs/specs/2026-07-07-cx-fee-estimate-design.md
tests/fixtures/             tiny sample CD+manual for regression
```

Registered as its own plugin entry in `.claude-plugin/marketplace.json` so it installs independently.

## 4. Pipeline (the conductor — SKILL.md)

### Phase 0 — Preflight & map
Inputs: `cd_set` PDF + `project_manual` PDF (required); optional `estimate_template` /
`proposal_template` overrides. `build_map.py` extracts the drawing index (per-sheet id/title) and the
spec-section list (division/section → first page), and identifies which **disciplines are present**.

### Phase 1 — Extract (dynamic fan-out)
Spawn **one extractor subagent per discipline present** (mechanical, plumbing, electrical, fire
alarm, fire suppression, emergency power, low-voltage/security, elevators, medical gas, kitchen,
envelope, specialty, …) plus one **scope** agent (Cx spec sections + Div 01 general Cx requirements)
and one **metadata** agent (SF, construction value, team, schedule, alternates, nearest-city).
Each returns source-cited rows: equipment description, Qty, #Types, new/existing, citation.

### Phase 2 — Match & decide
- **Semantic match**: map each extracted item to the best-fit Equipment Summary row via
  `equipment_map.yaml` keys. No confident match → route to the section's specialty/catch-all row and
  **flag** it (never dropped).
- **Scope from the spec (default).** Commissioned-systems scope is taken directly from the Cx spec
  sections present (which normally spell it out accurately, electrical included when applicable). The
  **interactive scope gate fires only on a detected gap or conflict** — e.g. a system present on the
  drawings and named in the owner's bid/narrative but with **no corresponding Cx spec section**, or a
  **missing Div 01 General Commissioning Requirements** section. On a clean spec, no scope prompt is
  needed. Other prompts (existing-equipment treatment, warranty/seasonal phase, SF basis, unstated
  construction value) fire only when the documents leave them genuinely ambiguous, each with a
  recommended default pre-selected.
- **Travel** (`pick_office.py`): default origin office **Omaha**; if another office is materially
  closer to the project, prompt to confirm. Travel *mode* is reasoned per project from **distance +
  airport proximity at both ends** (not a fixed mileage threshold) and confirmed with the user when it
  affects the fee — see §6.

### Phase 3 — Populate & QA
`populate_workbook.py` copies the master; writes Equipment Summary Qty/Types (col C/D, per-row
sampling where set), **zeroes any mapped row not populated this run**, writes WBS manual hours from
`wbs_defaults.yaml` (adjusted for missing Div 01 general Cx section → explicitly price Cx Plan /
OPR-BoD / Systems Manual / training), metadata, the **Alternates** fee sheet, and the travel-basis
note; sets `fullCalcOnLoad`. `recompute_fee.py` mirrors the Equipment Summary → WBS → Summary chain
and prints the predicted fee breakdown for review.

### Phase 4 — Proposal & extras
`rewrite_proposal.py` edits only the `proposal_map.yaml` anchors (date, Re-block + SES #, opening
narrative, project description, integrated-system-testing paragraph, Systems-As-Specified list,
software term, fee, expenses, Alternates section), matching by **anchor text** and replacing **run-0
text only** so fonts/styles/headers/footers survive. Fixes any number-vs-words fee mismatch.
`make_extras.py` emits the RFI email, assumptions/decisions memo, and per-discipline extraction
tables.

### Phase 5 — Deliver
All artifacts + a flags summary (assumptions, catch-all-mapped equipment, missing spec sections,
SF/value basis). Originals never overwritten (backup folder).

## 5. Config: the cell-map (the crux of "exactly")

`equipment_map.yaml` — one entry per Equipment Summary data row (~120), e.g.:
```yaml
- row: 6    key: rtu_packaged_new     label: "Air Handling Unit (AHU)"
- row: 7    key: rtu_existing         sampling: 0.5
- row: 15   key: elec_duct_reheat
- row: 16   key: humidifier
- row: 21   key: exhaust_fan
- row: 36   key: tab_air_systems
- row: 38   key: room_pressure_medical
- row: 43   key: plumbing_fixtures
# ... all rows, including per-section specialty/catch-all keys
```
`proposal_map.yaml` — anchor text + field id + list-vs-paragraph for each project-specific block.
Anchor-matching (not paragraph index) survives minor template edits.

## 6. Office / travel logic

`offices.yaml`: Omaha (default), Denver, Charlotte, Indianapolis, Philadelphia, Fort Lauderdale,
Ogallala — each with `lat/lon` and `nearest_airport`. `pick_office.py`:

1. **Origin office** — default **Omaha**; compute distance from each office to the project city and,
   if another office is materially closer, **prompt** to confirm which office serves the project.
2. **Travel mode is reasoned, not thresholded.** Consider driving distance/time from the chosen
   office to the project **and airport proximity at both ends** (is there a practical flight, and how
   far is each airport from office/site?). A 300-mi drive with no convenient flight drives; a 600-mi
   trip with good airports at both ends flies; a mid-range case is genuinely ambiguous. When the mode
   materially affects the fee, **prompt** the user with a recommendation (drive vs. fly, trip count,
   nights); otherwise apply the recommendation.
3. **Set expense inputs** accordingly: drive → mileage @ IRS rate, no airfare, overnight only for
   multi-day testing; fly → airfare + rental + nights + per-diem. Trip count/nights scale with the
   FPT field days.
4. Write the audit note (chosen office, distance, mode + basis) to the workbook expense area.

## 7. Deliverables (per run)

1. **Estimate workbook** (populated Equipment Summary + WBS + metrics + **Alternates** sheet + travel note).
2. **Proposal** (project-specific, format-preserving).
3. **RFI / scope-clarification email** (missing spec sections, open scope questions).
4. **Assumptions & decisions memo** (every judgment call, SF/value/office basis, flags).
5. **Per-discipline extraction tables** (source-cited, for defensibility).

## 8. Cost / control

- Dynamic fan-out sized to disciplines present (no wasted agents).
- Deterministic mechanics in Python (cheap, exact) rather than re-derived by the model each run.
- Interactive prompts only at genuine decision points; everything else defaulted and flagged.

## 9. Testing / validation

- `tests/fixtures/` holds a tiny sample CD + manual; a regression run asserts the predicted fee and
  key populated cells, guarding against template/mapping drift.
- **Golden test:** re-running against the Dermatology & Plastics Relocation inputs must reproduce the
  hand-built result (labor ≈ $31,500; Equipment Summary rows 6/7/15/16/21/36/38/43/44/45/46; proposal
  systems list; Alternates Alt #5 = $1,200).
- `recompute_fee.py` mirror is validated against a known-good Excel recalculation.

## 10. Decisions & open items

**Resolved (per SES direction 2026-07-07):**
- **Travel** is reasoned per project from distance + airport proximity at both ends, not a fixed
  mileage threshold; user is prompted when mode/trips materially affect the fee (§6).
- **Scope** is taken from the Cx spec sections by default (specs normally spell it out accurately,
  electrical included when applicable); prompts fire only on a detected gap/conflict (§4 Phase 2).
  The Dermatology & Plastics missing 26 08 00 / Div 01 was an outlier oversight, not the norm.
- **Origin office** defaults to **Omaha**; prompt only when another office is materially closer (§6).

**Open (non-blocking):**
- Per-diem/night default amounts and IRS mileage rate live in `wbs_defaults.yaml` / `Unit Costs`
  (update annually).
- Geocoding source for the project city — start with an offline city→coords table for SES metros;
  fall back to reasoning if a city is unknown.
- Confirm packaging: separate plugin entry vs. riding in the existing plugin (default: separate entry).
