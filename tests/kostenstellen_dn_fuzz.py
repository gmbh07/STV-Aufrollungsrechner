# Zufallstest Kostenstellenliste jährlich: python3 tests/kostenstellen_dn_fuzz.py liste.xlsx
import tempfile, sys, random, warnings, openpyxl, traceback
from pathlib import Path
warnings.filterwarnings("ignore"); sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
from oegk import kostenstellen_dn as K
rnd = random.Random(5); fails = 0
for i in range(150):
    wb = openpyxl.load_workbook(sys.argv[1]); L, S = wb.worksheets[0], wb.worksheets[1]
    ops = []
    for _ in range(rnd.randint(1, 5)):
        op = rnd.choice(["sach_new", "sach_del", "list_del_item", "strnum", "dup"]); ops.append(op)
        rows = [r for r in range(7, S.max_row + 1) if S.cell(r, 1).value not in (None, "")]
        if op in ("sach_new", "dup"):
            rs = max(rows) + 1 if rows else 7
            S.insert_rows(rs)
            if op == "dup" and rows:
                vals = [S.cell(rnd.choice(rows), c).value for c in range(1, 6)]
            else:
                vals = [rnd.choice([2, 4, 8, 777]), "Neu", 6810, str(rnd.choice([9001, 15001, 55555, 2351])), round(rnd.uniform(1, 99), 2)]
            for c, v in enumerate(vals, 1): S.cell(rs, c).value = v
        elif op == "sach_del" and rows:
            S.delete_rows(rnd.choice(rows))
        elif op == "list_del_item":
            items = [r for r in range(5, L.max_row + 1) if L.cell(r, 2).value not in (None, "")]
            r = rnd.choice(items); dn = L.cell(r, 1).value
            if sum(1 for x in items if L.cell(x, 1).value == dn) > 1:
                L.delete_rows(r)
        elif op == "strnum":
            for r in rows: S.cell(r, 1).value = str(int(S.cell(r, 1).value))
    rows = [r for r in range(7, S.max_row + 1) if S.cell(r, 1).value not in (None, "")]
    last = max(rows) if rows else 6
    S.cell(last + 1, 1).value = ""; S.cell(last + 1, 5).value = round(sum(S.cell(r, 5).value for r in rows), 2)
    p = Path(tempfile.gettempdir()) / f"ksl_dn_fuzz_{i}.xlsx"; wb.save(p)
    try:
        z = [{"dn": "8", "name": "x", "kst": rnd.choice(["2351", "4444"]), "bu": 5, "fr": 1}] if rnd.random() < .5 else []
        kr = [{"dn": "9", "kst": "9001", "betrag": 1}] if rnd.random() < .5 else []
        e = K.ergaenzen(p, p.with_name(p.stem + "_o.xlsx"), p.with_suffix(".pdf"), zusatz=z, korrektur=kr)
        posten, _, _ = K._lies_sachbezug(wb.worksheets[1])
        assert abs(e.sachbezug_auto - sum(x["betrag"] for x in posten)) < 0.005
        v = openpyxl.load_workbook(p.with_name(p.stem + "_o.xlsx"), data_only=True).worksheets[0]
        for d in e.dienstnehmer:
            s = sum(v.cell(q.zeile, 3).value or 0 for q in d.posten)
            assert abs(s - (v.cell(d.summen_zeile, 3).value or 0)) < 0.005, ("dnsum", d.dn)
            for q in d.posten: assert str(v.cell(q.zeile, 1).value) == q.kst and abs((v.cell(q.zeile, 3).value or 0) + (v.cell(q.zeile, 4).value or 0) - v.cell(q.zeile, 5).value) < 0.005, (d.dn, q.kst)
    except Exception as ex:
        fails += 1; print("FAIL", i, ops, repr(ex)); traceback.print_exc(limit=3)
print("fails", fails)
