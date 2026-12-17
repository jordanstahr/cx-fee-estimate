# Workbook mechanics — how the SES Cx Estimate computes the fee

The estimate is a fixed-format workbook (`templates/SES_Cx_Estimate_master.xlsx`) with three sheets
that matter to the pipeline: **Equipment Summary**, **WBS**, **Unit Costs**, and **Summary**. This
file documents the formula chain `populate_workbook.py` writes into and `recompute_fee.py` mirrors,
so a change to either script (or a template edit) can be checked against the real math.

## 1. Equipment Summary → row totals

Each data row (6–134; rows with no value in column I are section headers, not data) represents one
commissioning equipment line item, one row per `equipment_map.yaml` key:

| Col | Meaning |
|---|---|
| C | Qty |
| D | #Types |
| E–I | per-unit factors (surveillance hrs, FPT hrs, startup hrs, report-review hrs, testing factor) baked into the template per row |
| L | sampling factor (defaults to 1; some rows — e.g. existing RTUs — sample at 0.5) |
| Q | unused - leave blank. Never write notes or comments into the workbook; audit notes go in the assumptions memo |

`populate_workbook.py` writes **only C, D, L, and Q** per row from the matched extraction data; every
other column is baked into the master and never touched. Before writing, it zeroes C and D on every
data row so a prior run's values (or template dev leftovers) can't leak into a new project — a
mapped key that legitimately has zero quantity this run must still be written as `0`, not omitted.

The five row-level formulas that roll every equipment row up into five column totals:
```
J = E*D            (except row 43, which is E*D*L — plumbing fixtures use the sampling factor here)
K = F*D
M = G*C*L
N = H*D
O = I*C*L
```
Summed over all data rows, these land in the totals row:

**J138, K138, N138, O138** (Equipment Summary row 138) — plus **M138**, which is **informational
only**: it is not consumed downstream by the WBS or Summary chain, so a wrong M-column input never
throws off the fee — don't spend QA effort chasing an M138 discrepancy the way you would for J/K/N/O.

## 2. Equipment Summary totals → WBS

The four consumed totals feed specific WBS detail-row cells, replacing what would otherwise be a
manual hour entry for that line item:

| Equipment Summary total | WBS cell | WBS section |
|---|---|---|
| J138 | WBS!E55 | 3.2 |
| K138 | WBS!E62 | 3.9 |
| N138 | WBS!E63 | 3.10 |
| O138 | WBS!E100 | 5.4.2 |

`recompute_fee.py` encodes this as `linked = {(55,5):J, (62,5):K, (63,5):N, (100,5):O}` — column 5
is column E (PM/manual hours) in the WBS detail rows.

Every other WBS detail-row hour value comes from `config/wbs_defaults.yaml`'s `manual_hours` map
(cell → hours), applied by project-size band and bumped by `missing_div01_bump` when the scope gate
confirms Div 01 General Cx Requirements is absent (so the Cx Plan, OPR-BoD, and Systems Manual line
items still get priced even without a spec section to anchor them). `wbs_overrides` in
`populate_input.json` applies last, on top of the defaults.

## 3. WBS → Summary (labor, software, expenses)

**Labor.** Each WBS detail row multiplies its hour columns (D–I, one column per labor category — PM,
CxA, Sr. CxA, Engineer, Technician, Admin) by that category's hourly rate from **Unit Costs** (`B6`
through `B11`), summed across every detail row in every WBS section. The four linked cells above are
folded into this sum like any other detail-row value once they're written into their WBS cell.

**Software.** `WBS!C148` (months of team software access, set from `software_months` — default 8
from `wbs_defaults.yaml`) × Unit Costs `B18` monthly rate, plus a flat `WBS!D149` add if present.

**Expenses.** WBS rows 137–143 are the seven trip-summary rows (one per WBS section: 3.1–3.x
surveillance, 4.x, 5.x FPT, etc.). Each section's `C137:C143` cell is itself a formula
(`=C38`, `=C50`, `=C65`, `=C87`, `=C106`, `=C119`, `=C133`) pointing at that section's own trip-count
subtotal row — `recompute_fee.py` can't read a formula result from `openpyxl` (see §4), so it
re-derives every trip count directly by summing the section's detail rows (`trip_sections` map in
the script) rather than trusting the formula cell.

For each of the seven rows, hotel/per-diem/mileage/airfare/rental/parking are computed from Unit
Costs rates (`B15` hotel, `B16` per-diem, `B22` airfare, `B24` mileage, `B25` rental, `B26` parking)
against that row's trip count, night count, mileage, and flight count. **Known limitation:** the
workbook's real `K137:K143` formula applies the per-diem rate (`B16`) to **site-days (column H)
only**, with **travel-days (column G)** priced at a separate, row-varying rate (`B17` or one of
`B22`–`B27` depending on the row). `recompute_fee.py`'s mirror groups `(G+H)` under `B16` for
simplicity — this is currently harmless because **every populated project row carries `G = 0`**, but
it means the QA prediction is silently wrong (both a spurious `G*B16` charge and a missing
`G*row-rate` charge) the moment a project needs nonzero travel-days pricing. If a project's travel
plan ever populates a `G` value, treat `recompute_fee.py`'s expense figure as unreliable for that run
and defer to Excel's own recalculation instead of the Python mirror.

Printing: `WBS!C152` (months) × Unit Costs `B29` printing rate.

**Contract total** = labor + software + expenses + printing. **Contingency** (informational, shown
alongside, not added into the contract total) = 10% of labor.

## 4. The openpyxl-can't-recalc gotcha

`openpyxl` reads and writes cell **values**, not formula results — after `populate_workbook.py`
writes new inputs, every formula cell in the workbook (J138, the WBS trip-count formulas, the
Summary sheet's contract-total cell, etc.) still shows whatever value was cached the last time
someone opened it in real Excel — which, for a fresh copy of the master, is usually `0` or stale.
There are two consequences:

1. **`populate_workbook.py` sets `wb.calculation.fullCalcOnLoad = True` and `calcId = 0`** on save.
   This is what makes Excel do a full recalculation the next time a human opens the delivered file —
   without it, the workbook would silently display stale cached numbers until someone manually
   forces Excel to recalc (F9 / Ctrl+Alt+F9).
2. **`recompute_fee.py` exists because the pipeline needs a predicted fee *before* that first human
   open of Excel** (for the Phase 5 QA step). It re-implements the formula chain above in pure
   Python, reading only raw input cells (`data_only=False`, ignoring any stale cached formula
   values) and computing J/K/M/N/O, labor, software, expenses, and the contract total itself. Treat
   its output as a **prediction to catch gross errors before delivery** (wrong equipment row, wildly
   off total) — the authoritative number is still whatever Excel computes when the delivered
   workbook is opened, and any mismatch between the two should be investigated as either a mapping
   bug or a script/template drift, not dismissed.
