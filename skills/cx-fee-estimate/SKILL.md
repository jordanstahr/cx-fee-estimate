---
name: cx-fee-estimate
description: Use when building an SES commissioning fee estimate and proposal for a project from its drawings + specs. Produces a populated SES Cx estimate workbook, a project-specific proposal letter, an RFI/scope email, an assumptions memo, and per-discipline extraction tables. Triggers - "Cx fee estimate", "commissioning proposal", "price this project", "fill out the estimate", "build the proposal".
---

# Cx Fee Estimate + Proposal Generator

Turn a CD drawing set + Project Manual (spec) into a priced, client-ready commissioning proposal —
for **any** project, from **drawings + specs alone**:
1. **SES Cx Estimate workbook (.xlsx)** — the fixed-format estimate template, populated: Equipment
   Summary Qty/#Types per equipment row, WBS manual hours, metadata/metrics. Kept clean (no extra
   tabs). Each priced bid alternate is generated as its **own** standalone estimate file. Built with
   `scripts/populate_workbook.py`.
2. **Proposal letter (.docx)** — the fixed-format SES proposal, rewritten to be project-specific
   (date, Re-block/SES #, opening, description, Systems-As-Specified list, software term, fee,
   expenses, Alternates section) with every font/header/footer/boilerplate preserved. Built with
   `scripts/rewrite_proposal.py`.
3. **RFI / scope-clarification email** — missing spec sections and open scope questions, ready to
   send to the design team.
4. **Assumptions & decisions memo** — every judgment call made this run (scope, SF/value basis,
   office/travel basis) plus every flag (catch-all-mapped equipment, missing sections) that needs a
   human's eyes before the proposal goes out.
5. **Per-discipline extraction tables** — source-cited Qty/#Types rows, for defensibility.

**The workbook and proposal never change structure.** Only project-specific inputs change — see
`references/model_notes.md` for exactly how the workbook computes the fee from those inputs. This
skill is a **pricing/proposal** tool, not a design review — for commissioning document review (Cx
Design Review log, RFI markups) use `cx-doc-review` instead.

## Inputs
**Required:** the CD drawing set PDF and the Project Manual (spec) PDF.
**Optional:** `--template` overrides for either master (`populate_workbook.py --template`,
`rewrite_proposal.py --template`) if the project supplies its own base workbook/letter; submittals /
Cx plan / OPR (used only if provided — never required).

Read documents directly from what the user uploaded or pointed to; do not reach into network drives
unless told. Never overwrite the input PDFs, the master templates, or any existing output file for
this project — write new files and back up anything you'd otherwise clobber.

## Takeoff methodology (canonical — the SES/"Kenny" pattern)

Every estimate and proposal must follow SES's canonical takeoff logic. These rules govern all
phases below; they exist because the naive "count everything, test everything" approach over-scopes
the fee by ~20%.

- **Consolidate like-equipment into one Equipment Summary row.** All DX / split-system / heat-pump
  condensing units → `dx_split`; don't split VFD vs non-VFD pumps unless the schedules genuinely
  differ. Fewer, correct rows beat many fragmented ones.
- **Sample high-count populations and SHOW the ratio in the proposal.** Default sampling lives in
  `equipment_map.yaml` (`sampling:` per row): VAV/terminals 0.2, split/heat-pump 0.5, plumbing
  fixtures 0.15, occupancy-sensor/lighting zones 0.15, existing RTUs 0.5. The proposal's
  Commissioned-Systems list states the math, e.g. "Supply VAV terminals (20%) – 21 of 101".
- **Single review lines** for TAB and pipework/duct pressure (Qty = 1 each), NOT per-system, even on
  large multi-system buildings. Don't add a separate hydrostatic line by default — fold it into
  pipework.
- **Do NOT populate the "Integrated System Testing (Control Points)" row** (`ist_control_points`,
  row 40). Interlock/integration testing is folded into the equipment FPT + site time. Instead the
  *proposal* lists the specific integration counts — "Fire alarm integration with HVAC – N",
  "Fire smoke dampers integration with HVAC – N", "BMS control interface". SES reviews the fire
  alarm / life-safety acceptance documentation but does **not** commission the fire alarm system.
- **Omit OPR and Systems Manual** lines unless the project explicitly requires them.
- **Alternates — don't dismiss them.** Two failure modes to avoid: (1) a bid alternate that adds a
  *system* still carries Cx scope for the **MEP equipment that serves it** — e.g. "add garage
  elevator" isn't commissioned (elevators aren't), but the **split-system heat pump serving that
  elevator room is** HVAC and gets priced as its own `_AltN` estimate. Read the alternate for the
  equipment it drags in, not just its headline. (2) Beyond the owner's bid alternates, offer SES's
  standard menu of **optional value-add Cx alternates** where they fit: post-occupancy BMS
  monitoring with facility check-ins, automated functional testing of 100% of terminal units
  (vs. the sampled base), and additional seasonal/deferred testing. Each goes in the proposal's
  Alternates list as "$X in addition to base fee."
- **Get project size right.** Pull construction value and SF from the actual title block / spec cover,
  not a guess — an inflated size distorts the %-of-construction and $/SF metrics and the management
  scaling.
- **Fee presentation:** the proposal headline is a **lump sum = labor + software**, rounded to a
  clean number, with **reimbursable expenses stated separately** ("estimated at $X"), never folded
  into the headline. The Fee Basis line itemizes what the lump sum buys (N trips, N meetings, N days
  FPT, 1 day TAB, 1 seasonal visit). Alternates are each listed with a "$X in addition to base fee."
- **Proposal format is detailed** (Kenny's letter is the template): Project Description → Scope of
  Basic Services (Construction & Acceptance bullets + Occupancy) → Functional Performance Testing +
  FPT Pre-requisites → Commissioned Systems (sampling shown) → Exclusions → Fee Basis →
  Reimbursable Expenses → Alternates → Additional Services → Services by Owner → Terms & Conditions.

The `tests/fixtures/derm` golden fixture is a worked example of this methodology.

### Phase 0 — Map
Run the mapper against the spec (and, if provided, the drawing set) to get the spec-section index
and the disciplines present:
```
python "<skill>/scripts/build_map.py" --manual "Project Manual.pdf" --cd "CD Set.pdf"
```
This returns `{"sections": [...], "disciplines": [...], "drawings": [...]}` — the section list drives
the scope gate (Phase 2) and the Div 01 check; `disciplines` sizes the extraction fan-out below.

### Phase 1 — Extract (dynamic fan-out)
Spawn **one extractor subagent per discipline present** (mechanical, plumbing, electrical, fire
alarm, fire suppression, emergency power, low-voltage/security, elevators, medical gas, kitchen,
envelope, specialty, …), plus **one scope agent** and **one metadata agent**:
- **Per-discipline extractors** — `subagent_type: "cxalloy-extractor"` (fall back to
  `general-purpose` if that agent is unavailable in this installation). Point each at the drawings +
  spec sections for its discipline; each must return **source-cited** rows: equipment description,
  Qty, #Types, new-vs-existing, and the sheet/section citation it read them from. Never accept an
  uncited row.
- **Scope agent** — `subagent_type: "cx-reviewer"` (fall back to `general-purpose`). Reads the Cx
  spec sections (commissioning-scope narrative + Div 01 General Commissioning Requirements) and
  returns which systems are explicitly in the Cx contract, and whether Div 01 Gen Cx Reqs exists at
  all.
- **Metadata agent** — `general-purpose`. Pulls SF, construction value, project team, schedule,
  alternates/bid-alternates, and the project city/address (for travel) from the spec cover sheet,
  drawing title block, and Division 01 general requirements.

Every returned row must carry its citation; treat an uncited row the same as a missing one.

### Phase 2 — Match & scope gate
**Match.** Map each extracted item to the best-fit Equipment Summary row using
`config/equipment_map.yaml` (`key` → `row`). When nothing in the map is a confident match, route the
item to that section's catch-all row (`catchall: true` in the map) instead of dropping it, and
**flag it in the assumptions memo** for human confirmation. Note: the catch-all flags for the
Electrical, Access Control, and CCTV sections are "last row in that section" heuristics (e.g.
`sub_meters` for Electrical, `access_control_workstations` for Access, `cctv_workstations` for
CCTV) rather than a labeled "Other" row — always call these out by name in the memo so a human
confirms the placement actually makes sense for what was found, not just that a row exists.

**Scope gate — prompt only on a detected gap or conflict**, never on every run:
- A system that's drawn (or named in the owner's narrative/bid documents) but has **no
  corresponding Cx spec section** — confirm whether it's in scope before pricing it.
- **Missing Div 01 General Commissioning Requirements** — confirm the Cx Plan / OPR-BoD / Systems
  Manual / training scope by hand (and price it — see the `missing_div01` input to
  `populate_workbook.py`, which bumps WBS hours per `wbs_defaults.yaml`'s `missing_div01_bump`).
- Existing-equipment treatment (commission vs. verify-only vs. exclude) when the documents don't say.
- Warranty/seasonal-testing phase timing, when ambiguous.
- SF basis (which area figure to price against), when more than one appears.
- Unstated construction value, when the spec/drawings don't state one.

Each prompt carries a **recommended default, pre-selected** — the estimator confirms or overrides,
they don't start from a blank decision. On a clean spec with no gaps, skip the scope prompt
entirely and proceed on the spec's stated scope.

### Phase 3 — Travel
```
python "<skill>/scripts/pick_office.py" --lat <project_lat> --lon <project_lon>
```
Default origin office is **Omaha** (`offices.yaml`'s `default` key). `choose_office()` picks
Omaha unless another office is materially closer — at least 100 mi closer than Omaha — in which
case it returns that office instead and sets `office_prompt: true` so the orchestrator confirms
with the user which office serves the project. This is one of two distinct prompts the script can
raise; don't conflate them.

The second is travel mode. `travel_recommendation()` uses distance bands as a first-cut
recommendation, not the final answer: ≤250 mi recommends drive with `prompt: false` (confident
enough to apply silently); ≥500 mi recommends fly, and the mid-range is genuinely ambiguous —
both of these set `prompt: true`. The real drive-vs-fly call in those two bands also depends on
airport proximity at both ends, which the script does not compute (`nearest_airport` in
`offices.yaml` is reference metadata for that judgment, not a formula input). **Prompt the user**
whenever `office_prompt` or the travel `prompt` is true, surfacing the recommendation and the
reason so the user can confirm or override with airport knowledge the script doesn't have.
Otherwise apply the recommendation silently and record it as the `travel_basis` in the assumptions
memo (Phase 7) — the workbook itself is kept clean. The script's `expense_inputs` feed
`populate_workbook.py`'s `expense_inputs` block directly.

### Phase 4 — Populate
Assemble a `populate_input.json` from the matched equipment (Phase 2), the WBS overrides implied by
the scope gate (e.g. `missing_div01`), the metadata (Phase 1), and the travel result
(Phase 3):
```json
{
  "equipment": {"rtu_packaged_new": {"qty": 4, "types": 1}, "...": {}},
  "missing_div01": false,
  "wbs_overrides": {},
  "software_months": 8,
  "expense_inputs": {"F140_miles": 0, "E140_flights": 1, "...": "..."},
  "metadata": {"project": "...", "construction_value": 0, "sf": 0}
}
```
Keep per-equipment audit notes and the travel basis OUT of `populate_input.json` — the workbook is
kept clean to match the SES example. Those go into the assumptions memo via Phase 7's
`equipment_notes` and `travel_basis`. Bid alternates are NOT written into this workbook either —
each priced alternate is its own estimate (Phase 4b below).

Then populate the workbook:
```
python "<skill>/scripts/populate_workbook.py" --input populate_input.json --out "Project Cx Estimate.xlsx"
```
`populate_workbook.py` copies the master (never edits it in place), zeroes every mapped row not
populated this run (clean slate — no stale data from the template's dev history), writes Equipment
Summary Qty/#Types + per-row sampling factor, WBS manual hours from `config/wbs_defaults.yaml`
(bumped when Div 01 is missing, and **auto-scaled by project size**: the management/coordination/
site-visit cells are multiplied by a band factor chosen from the project's equipment-driven FPT
field hours — a small fit-up stays at 1.0, a large central-plant building scales up, so you don't
hand-bump management hours for big jobs; explicit `wbs_overrides` still win), and metadata, and sets
`fullCalcOnLoad` so Excel recalculates the
formula chain on open (openpyxl cannot compute formulas itself — see `references/model_notes.md`).
It writes **no** per-equipment audit notes, travel note, or alternates tab into the workbook — the
sheet is kept clean to match the SES example; that traceability lives in the assumptions memo, and
alternates are separate estimates (next).

### Phase 4b — Per-alternate estimates
Each **priced** bid alternate (one with real Cx scope) becomes its **own** standalone estimate,
"like its own project." For each, build a lean `populate_input.json` and run `populate_workbook.py`
again to a separate file:
```json
{
  "alternate": true,
  "equipment": {"panelboards": {"qty": 1, "types": 1}, "spd": {"qty": 1, "types": 1}},
  "wbs_overrides": {"E30": 1, "E69": 1, "E112": 1},
  "metadata": {"project": "<Project> – Alternate #5 (EV Chargers)", "construction_value": 0, "sf": 0}
}
```
```
python "<skill>/scripts/populate_workbook.py" --input alt5_input.json --out "<base-estimate-name>_Alt5.xlsx"
```
**Name each alternate file the same as the base estimate plus a small `_AltN` marker** — e.g. base
`SES_Cx_Estimate_v7_jjs.xlsx` → alternate `SES_Cx_Estimate_v7_jjs_Alt5.xlsx`. Keep the rest of the
filename identical so the alternate reads as the same project's estimate; the only difference is the
`_AltN` suffix.

`"alternate": true` makes it **lean** — it zeroes the standard management/meeting/report/trip hours
and the Cx software month (the alternate rides on the base project's mobilization), so the fee is the
alternate's equipment-driven hours plus whatever light coordination you add in `wbs_overrides`. Run
`recompute_fee.py` on each alternate file for its own fee, and reference that fee in the proposal's
Alternates section. Bid alternates with no Cx scope get no file — just note them as $0 if listed.

### Phase 5 — QA
```
python "<skill>/scripts/recompute_fee.py" "Project Cx Estimate.xlsx"
```
This mirrors the Equipment Summary → WBS → Summary formula chain in Python and prints the predicted
fee breakdown (equipment totals, labor, software, expenses, contract total, contingency, %-of-
construction and $/SF). **Show this breakdown to the user and get confirmation before finalizing**
— it's the last chance to catch a mis-mapped row or an obviously-wrong total before the proposal
letter is generated from the same fee figure. Note the known limitation: the expense mirror
double-counts/misses the WBS `G` (travel-days) term at nonzero values — currently harmless because
`G` is 0 on every populated project row, but call it out if a project ever needs nonzero travel-days
so the QA number isn't silently wrong for that run (see `references/model_notes.md`).

### Phase 6 — Proposal
Assemble `proposal_input.json` from the same confirmed data and generate the **Kenny-format**
letter (see the Takeoff methodology section above). Fields:
- **Header/meta:** `date`, `project_name`, `ses_number`, recipient block
  (`recipient_company`/`recipient_addr1`/`recipient_addr2`/`recipient_attn`/`salutation`),
  `opening`, `description`.
- **Quantified scope bullets:** `software_months` (full sentence), `site_obs` ("Perform up to N
  site observations…"), `meetings` ("Lead up to N commissioning coordination meetings…"),
  `integrated_test`.
- **`systems`** — the Commissioned-Systems list with **sampling shown** ("Plumbing fixtures (15%) –
  6 of 40", "Fire alarm integration with HVAC – 1", etc.). Grown/trimmed to match.
- **`exclusions`** (optional) — overrides the master's standard boilerplate exclusions when the
  project differs (e.g. an alternate carve-out). Omit to keep the standard set.
- **`alternates`** — one line per priced alternate: "Alternate No. N (desc) … $X in addition to
  base fee." Omit/empty → the alternates list clears to none (only the caveat remains).
- **`fee_text`** — the **lump sum = labor + software**, rounded, with the itemized breakdown
  (N trips, N meetings, N days FPT, 1 day TAB, 1 seasonal visit). **`expenses_text`** — the
  reimbursable estimate, stated separately.
```
python "<skill>/scripts/rewrite_proposal.py" --input proposal_input.json --out "Project Proposal.docx"
```
`rewrite_proposal.py` matches each field by **anchor text** (`config/proposal_map.yaml`) and
replaces **run-0 text only** — so fonts, styles, headers, and footers survive untouched. Exclusions
and Services-by-Owner ship as standard boilerplate in the master and only need input when a project
differs. Double-check the lump-sum figure and its numeral-vs-words rendering match the Phase-5
recompute (labor + software), and that expenses are shown separately.

### Phase 7 — Extras
```
python "<skill>/scripts/make_extras.py" --input extras_input.json --out "Cx Estimate Extras/"
```
Emits three files from one input (missing spec sections, open questions, decisions made at each
prompt, flags carried from Phase 2, the per-discipline extraction rows from Phase 1, plus
`equipment_notes` and `travel_basis` — the per-equipment notes and travel decision that are kept OUT
of the clean workbook): `rfi_email.md` (scope-clarification email), `assumptions_memo.md` (every
decision + every flag + equipment notes + travel basis, including the catch-all placements from
Phase 2), and `extraction_tables.md` (source-cited Qty/#Types tables per discipline, for
defensibility).

### Phase 8 — Deliver
Report all file paths: the workbook, the proposal, and the three extras files. Summarize the flags
(catch-all-mapped equipment needing confirmation, missing spec sections, the SF/construction-value
basis used, the travel basis) so nothing quietly rides through unconfirmed. Never overwrite the
input PDFs or the master templates; if an output path already exists from a prior run, back it up
before writing the new one.

## Notes
- Excel recalculates the workbook's formula chain on open (`fullCalcOnLoad` is set by
  `populate_workbook.py`) — opening the delivered `.xlsx` in Excel is what produces the final live
  numbers; `recompute_fee.py` is a Python-side prediction for pre-delivery QA, not a replacement for
  that recalc. See `references/model_notes.md` for the full mechanics (Equipment Summary → WBS →
  Summary, rates, and the openpyxl-can't-recalc gotcha).
- Scale extraction effort to what's provided: a small single-discipline renovation needs one or two
  extractors; a full hospital tower needs one per discipline present, sized dynamically from
  `build_map.py`'s `disciplines` list — never a fixed roster.
- Every scope/travel/equipment-mapping judgment call must be traceable to either a document citation
  or a logged decision in the assumptions memo — nothing should be "just picked" silently.

## Dependencies
```
pip install -r "<skill>/requirements.txt"
```
`openpyxl` (workbook read/write), `python-docx` (proposal rewrite), `pypdf` (map/section
extraction), `pyyaml` (config), `pytest` (tests).

**Agents (bundled in this plugin — no other SES plugin required):**
- `cx-reviewer` — reads the Cx spec sections / Division 01 to determine commissioned scope.
- `cxalloy-extractor` — per-discipline equipment extraction (Qty / #Types / new-vs-existing, source-cited).
Both ship in this repo's `agents/`. If either is unavailable in a given install, the pipeline falls
back to `general-purpose` with the extraction contract baked into the Phase-1 dispatch (degraded
specialization, not breakage).
