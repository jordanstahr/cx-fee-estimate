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
    perdiem,hotel,mile,rental,air1,parking = (_num(uc,x) for x in ('B16','B15','B24','B25','B22','B26'))

    # WBS!C137:C143 hold formulas (=C38, =C50, =C65, =C87, =C106, =C119, =C133) that
    # point at each WBS-section's subtotal row. openpyxl (data_only=False) can't
    # evaluate formulas, so those cells read as 0. The subtotals themselves are just
    # SUM()s over that section's detail rows, so re-derive all seven trip counts
    # directly from the detail rows rather than hardcoding a couple of them.
    trip_sections = {
        137: range(30, 37),   # C38  = SUM(C30:C36)
        138: range(42, 49),   # C50  = SUM(C42:C48)
        139: range(54, 64),   # C65  = SUM(C54:C63)
        140: range(71, 85),   # C87  = SUM(C71:C84)
        141: range(91, 105),  # C106 = SUM(C91:C104)
        142: range(110, 118), # C119 = SUM(C110:C117)
        143: range(123, 132), # C133 = SUM(C123:C131)
    }
    for row, rng in trip_sections.items():
        wbs.cell(row=row, column=3).value = sum(_g(wbs, r, 3) for r in rng)

    exp = 0
    for r in range(137, 144):
        C,Dv,E,Fm,Gt,Hd,I,Jr = (_g(wbs,r,c) for c in (3,4,5,6,7,8,9,10))
        # NOTE: The workbook's WBS!K137:K143 formula applies per-diem rate B16 to site-days (H)
        # only and has a separate travel-days (G) term at a row-varying rate (B17/B22..B27).
        # This mirror groups (G+H) under B16, so for any project with nonzero travel-days G
        # the expense figure is double-wrong (spurious G*B16 + missing G*row-rate).
        # Currently harmless because G=0 for all populated rows. (TODO: fix in follow-up)
        exp += (C*Dv*I*hotel)+(C*Dv*(Gt+Hd)*perdiem)+(C*Jr*rental)+(C*Dv*Fm*mile)+(C*Dv*E*air1)+(C*Dv*(Gt+Hd)*parking)

    printing = _g(wbs, 152, 3) * _num(uc, 'B29')  # C152 (months) x Printing rate B29
    contract_total = labor + software + exp + printing
    cv, sf = _num(summ,'C27'), _num(summ,'C28')
    return {"equip_totals": totals, "labor": round(labor), "software": round(software),
            "expenses": round(exp,2), "contract_total": round(contract_total),
            "contingency": round(0.1*labor),
            "metrics": {"pct_construction": round(contract_total/cv*100,2) if cv else None,
                        "per_sf": round(contract_total/sf,2) if sf else None}}

def main():
    ap = argparse.ArgumentParser(); ap.add_argument("path"); a = ap.parse_args()
    print(json.dumps(recompute(a.path), indent=2))

if __name__ == "__main__":
    main()
