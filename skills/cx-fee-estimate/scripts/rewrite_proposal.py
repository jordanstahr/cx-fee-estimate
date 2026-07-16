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
    simple = ["date","recipient_company","recipient_addr1","recipient_addr2","recipient_attn",
              "salutation","project_name","ses_number","opening","description",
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
