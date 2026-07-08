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
