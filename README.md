# cx-fee-estimate

A Claude Code plugin that turns a project's **CD drawing set + Project Manual (specs)** into a
complete SES commissioning fee package:

- a **populated Cx fee-estimate workbook** (`.xlsx`) — Equipment Summary, WBS, metrics, and a
  dedicated **Alternates** fee sheet,
- a **project-specific proposal letter** (`.docx`) — same SES letterhead/format, only the
  project-specific content rewritten,
- a **draft RFI / scope-clarification email**, an **assumptions & decisions memo**, and
  **per-discipline extraction tables** for defensibility.

Works from **drawings + specs alone** (submittals optional), for **any project** and **any equipment
type**.

## How it works

An orchestrating skill runs the pipeline; the judgment/vision steps run as subagents, and the exact
mechanics (cell population, fee math, format-preserving proposal edits) are bundled, tested Python
driven by YAML config so the output is reproducible.

1. **Map** the drawing index + spec sections and detect which disciplines are present.
2. **Extract** — one `cxalloy-extractor` subagent per discipline + `cx-reviewer` for Cx scope +
   a metadata pass. Each returns source-cited Qty / #Types / new-vs-existing.
3. **Match** extracted equipment to the estimate's rows (semantic mapping; no-match routes to a
   section catch-all and is flagged).
4. **Scope gate** — prompts only on real gaps (a drawn system with no Cx spec section; a missing
   Division 01 General Commissioning Requirements section) and genuinely ambiguous inputs.
5. **Travel** — defaults to the Omaha office; prompts when another office is materially closer or the
   drive/fly call (distance + airport proximity) affects the fee.
6. **Populate** the workbook, **QA** the predicted fee (Excel recalculates on open), **rewrite** the
   proposal, and generate the **extras**.

## Install

```
/plugin marketplace add jordanstahr/cx-fee-estimate
/plugin install cx-fee-estimate@cx-fee-estimate
```

Then invoke it by asking for a "Cx fee estimate" / "commissioning proposal" for a project and
pointing it at the CD set PDF and Project Manual PDF.

## Bundled agents

Self-contained — ships its own `cx-reviewer` (Cx scope reading) and `cxalloy-extractor` (per-discipline
equipment extraction) agents, so no other SES plugin is required.

## Templates

The estimate and proposal are **fixed-format templates** (`skills/cx-fee-estimate/templates/`). Update
those files when the SES template revises; the pipeline copies and fills them and never changes their
structure. Point at a newer template with the scripts' `--template` argument if needed.

## Development

```
pip install -r requirements.txt
pytest tests/ -v
```

The test suite includes a **golden regression** that reproduces a known reference project end-to-end
(labor $31,500; the populated Equipment Summary rows; the 13-item proposal systems list; alternate
fee). See `docs/specs/` and `docs/plans/` for the design and implementation plan.

## Notes / backlog

- Bundled config lives in `skills/cx-fee-estimate/config/` (`equipment_map`, `offices`, `wbs_defaults`,
  `proposal_map`). Rates and expense unit costs come from the workbook's `Unit Costs` sheet.
- Known follow-ups: the expense mirror is documented as approximate for projects with nonzero
  travel-days; travel thresholds and the "materially closer" mileage are module constants that could
  move to `offices.yaml`.

© Jordan Stahr. See `LICENSE`.
