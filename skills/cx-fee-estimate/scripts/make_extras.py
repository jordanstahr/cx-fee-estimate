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
    eq_notes = inp.get("equipment_notes", [])
    if eq_notes:
        memo.append("\n## Equipment notes")
        for e in eq_notes: memo.append(f"- {e}")
    travel = inp.get("travel_basis")
    if travel:
        memo.append("\n## Travel basis")
        memo.append(f"- {travel}")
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
