"""Format-preserving rewrite of the SES proposal letter, driven by proposal_map.yaml.

Kenny-format aware: fills the quantified Commissioned-Systems list (sampling shown),
Exclusions, per-Alternate lines, and the lump-sum fee (labor+software) with expenses
stated separately. Exclusions and Services-by-Owner carry standard boilerplate defaults
in the master template; the input only needs to override them when a project differs.
"""
import argparse, json, copy
import docx
from docx.text.paragraph import Paragraph
import cfg

# Fields replaced by a single anchored paragraph (run-0 text only, styles preserved).
SIMPLE = ["date", "recipient_company", "recipient_addr1", "recipient_addr2",
          "recipient_attn", "salutation", "project_name", "ses_number", "opening",
          "description", "software_months", "site_obs", "meetings", "integrated_test",
          "fee", "expenses"]
KEYMAP = {"fee": "fee_text", "expenses": "expenses_text"}


def _set_text(p, text):
    if not p.runs:
        p.add_run(text); return
    p.runs[0].text = text
    for r in p.runs[1:]:
        r.text = ""


def _find(paras, anchor, index=None):
    if index is not None and not anchor:
        return paras[index]
    return next(p for p in paras if anchor in p.text)


def _list_items_after(header):
    """Contiguous List Paragraphs immediately following `header`."""
    body = header._parent
    items = []
    el = header._p.getnext()
    while el is not None and el.tag.endswith('}p'):
        para = Paragraph(el, body)
        if para.style.name != "List Paragraph":
            break
        items.append(para); el = el.getnext()
    return items


def _fill_list(paras, anchor, items):
    """Grow/trim/retext the List Paragraphs after `anchor` to exactly `items`.
    An empty `items` removes them all (e.g. alternates: none this project)."""
    header = _find(paras, anchor)
    body = header._parent
    existing = _list_items_after(header)
    if not existing:
        return
    for i, para in enumerate(existing):
        if i < len(items):
            _set_text(para, items[i])
    if items:
        last = existing[min(len(existing), len(items)) - 1]
        for extra in items[len(existing):]:
            new_el = copy.deepcopy(existing[-1]._p)
            last._p.addnext(new_el); last = Paragraph(new_el, body); _set_text(last, extra)
    for para in existing[len(items):]:
        para._p.getparent().remove(para._p)


def rewrite(template_path, inp, out_path):
    d = docx.Document(template_path)
    fields = cfg.load("proposal_map")["fields"]
    P = d.paragraphs

    for f in SIMPLE:
        if f not in fields:
            continue
        spec = fields[f]; val = inp.get(KEYMAP.get(f, f))
        if val is None:
            continue
        _set_text(_find(P, spec.get("anchor", ""), spec.get("index")), val)

    # Kenny-format lists (input-driven; absent → keep master boilerplate, except
    # alternates which clear to "none" when not supplied).
    _fill_list(P, fields["systems_list"]["anchor"], inp["systems"])
    if "exclusions" in inp:
        _fill_list(P, fields["exclusions_list"]["anchor"], inp["exclusions"])
    _fill_list(P, fields["alternates_list"]["anchor"], inp.get("alternates", []))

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
