from pathlib import Path
# Zufallstest Kostenstellenliste: python3 tests/kostenstellen_fuzz.py <seed> <anzahl> liste1.xlsx [liste2.xlsx ...]
# Wandelt echte Listen ab (neue/ausgeschiedene DN, neue Kostenstellen, doppelte Posten, ...) und prüft Summen.
import tempfile, sys, random, traceback, warnings, openpyxl

warnings.filterwarnings("ignore")
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
from oegk import kostenstellen as K

def blocks(ws):
    # (nr_row, kopf_row, first_dn, sum_row)
    out=[]; r=1
    while r<=ws.max_row:
        v=ws.cell(r,1).value
        if isinstance(v,str) and v.startswith("Kostenstellen-Name:"):
            k=r+1; s=k+1
            while ws.cell(s,1).value not in (None,"") : s+=1
            out.append((r-1,k,k+1,s))
            r=s
        r+=1
    return out

def sach_rows(ws):
    rows=[r for r in range(7,ws.max_row+1) if ws.cell(r,1).value not in (None,"")]
    return rows

def mutate(src, dst, rnd):
    wb=openpyxl.load_workbook(src); L,S=wb.worksheets[0],wb.worksheets[1]
    for m in list(L.merged_cells.ranges): L.merged_cells.remove(m)
    from openpyxl.cell.cell import MergedCell
    for pos in [p for p,z in L._cells.items() if isinstance(z,MergedCell)]: del L._cells[pos]
    keep=True
    bl=blocks(L); kst=[str(int(L.cell(b[0],1).value)) for b in bl]
    ops=[]
    for _ in range(rnd.randint(1,6)):
        op=rnd.choice(["newdn_exist","newdn_newkst","dup","del_dn_list","del_sach","del_block_rows","strnum","kst_int","no_merges","empty_sach"])
        ops.append(op)
        srows=sach_rows(S)
        if op in("newdn_exist","newdn_newkst","dup"):
            # insert a sachbezug row before the sum row
            sumr=max(srows)+1 if srows else 7
            S.insert_rows(sumr)
            dn=rnd.choice([rnd.randint(100,999), 5, 55])
            k=rnd.choice(kst) if op!="newdn_newkst" else str(rnd.randint(30000,39999))
            if op=="dup" and srows:
                src_r=rnd.choice(srows); vals=[S.cell(src_r,c).value for c in range(1,6)]
            else:
                vals=[dn,f"Neu {dn}",6810,k,round(rnd.uniform(1,50),2)]
            for c,v in enumerate(vals,1): S.cell(sumr,c).value=v
            S.cell(sumr+1,5).value=round(sum(S.cell(r,5).value or 0 for r in range(7,sumr+1) if S.cell(r,1).value not in(None,"")),2)
        elif op=="del_sach" and srows:
            r=rnd.choice(srows); S.delete_rows(r)
            last=max(sach_rows(S) or [6]); S.cell(last+1,5).value=round(sum(S.cell(x,5).value or 0 for x in sach_rows(S)),2)
        elif op=="del_dn_list" and bl:
            b=rnd.choice(blocks(L))
            if b[3]-b[2]>1:
                r=rnd.randrange(b[2],b[3]); L.delete_rows(r)
                b2=[x for x in blocks(L) if x[2]<=r<=x[3]+1][0]
                L.cell(b2[3],3).value=round(sum(L.cell(x,3).value or 0 for x in range(b2[2],b2[3])),2)
        elif op=="del_block_rows":
            bb=blocks(L)
            if len(bb)>2:
                b=rnd.choice(bb); L.delete_rows(b[0],b[3]-b[0]+2)
        elif op=="strnum":
            for r in sach_rows(S): S.cell(r,1).value=str(S.cell(r,1).value).replace(".0","")
        elif op=="kst_int":
            for r in sach_rows(S):
                try: S.cell(r,4).value=int(S.cell(r,4).value)
                except: pass
        elif op=="no_merges":
            keep=False
        elif op=="empty_sach":
            for r in sach_rows(S): S.delete_rows(r) if False else None
            rs=sach_rows(S)
            if rs: S.delete_rows(min(rs),len(rs)); S.cell(7,5).value=0
    if keep:
        for b in blocks(L):
            L.merge_cells(start_row=b[0],start_column=1,end_row=b[0],end_column=3)
            L.merge_cells(start_row=b[0]+1,start_column=1,end_row=b[0]+1,end_column=3)
    wb.save(dst); return ops

def check(p):
    out=p.with_name(p.stem+"_o.xlsx")
    e=K.ergaenzen(p,out,p.with_suffix(".pdf"))
    # Sachbezug-Summe = Summe aller Posten des Blatts
    posten,_,_=K._lies_sachbezug(K._finde_blaetter(openpyxl.load_workbook(p))[1])
    assert abs(e.sachbezug-sum(x["betrag"] for x in posten))<0.005, ("sach",e.sachbezug)
    v=openpyxl.load_workbook(out,data_only=True).worksheets[0]
    # jede DN-Zeile E=C+D, je Block Summe stimmt
    for k in e.kostenstellen:
        sc=sd=0
        for d in k.dn:
            c,dd,ee=(v.cell(d.zeile,i).value for i in (3,4,5))
            assert abs((c or 0)+(dd or 0)-ee)<0.005,(k.nr,d.dn)
            assert str(v.cell(d.zeile,1).value).replace(".0","")==d.dn,(k.nr,d.dn,v.cell(d.zeile,1).value)
            sc+=c or 0; sd+=dd or 0
        assert abs(v.cell(k.summen_zeile,4).value-sd)<0.005 and abs(v.cell(k.summen_zeile,3).value-sc)<0.005,(k.nr,"sum")
    return e

rnd=random.Random(int(sys.argv[1]) if len(sys.argv)>1 else 1)
fails=0
for i in range(int(sys.argv[2]) if len(sys.argv)>2 else 60):
    src=rnd.choice([*sys.argv[3:]])
    p=Path(tempfile.gettempdir())/f"ksl_fuzz_{i}.xlsx"
    ops=mutate(src,p,rnd)
    try: check(p)
    except Exception as ex:
        fails+=1; print("FAIL",i,src[-12:],ops,repr(ex)); traceback.print_exc(limit=2)
print("fails",fails)
