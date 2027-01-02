"""Read real synthetic OOXML packages; model only the inspected C# scope/reference contract."""
from collections import Counter
from datetime import date, datetime
from fractions import Fraction
from hashlib import sha256
from itertools import product
from pathlib import Path
from tempfile import TemporaryDirectory
import json
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent
D = lambda n: date(2026, 1, n)
TRADE = ["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額",
         "受渡日","原本の金額欄","備考","出典PDF","PDF頁"]
BAL = ["基準日","銘柄","通貨","期末数量（原本）","前期末数量","当期買付数量","当期売付数量"]
OLD = "selection.Start<=reference.LastCheckpoint && (ZeroReference"
NEW = "selection.Start<=reference.LastCheckpoint && selection.End<=reference.LastCheckpoint && (ZeroReference"
def source_model_gate():
    passed = (ROOT/"passed/desktop/Mmf.Core/Scope.cs").read_text()
    for lane in ("dedicated", "formal"):
        new = (ROOT/lane/"desktop/Mmf.Core/Scope.cs").read_text()
        assert passed.count(OLD)==1 and new.count(NEW)==1
        assert "return new(key,points[^1].Day,first)" in passed and "return new(key,points[^1].Day,first)" in new
        direct = (ROOT/lane/"desktop/Mmf.Core/ReferenceCalculation.cs").read_text()
        assert "if(reqs.Any(x=>x.ReferenceTotal==null))" in direct
    ledger = (ROOT/"passed/desktop/Mmf.Core/Ledger.cs").read_text()
    exchange = (ROOT/"passed/desktop/Mmf.Core/LedgerExchange.cs").read_text()
    assert "points=checkpoints.Where(x=>x.Key==key).ToArray()" in ledger
    assert "Scope.Reconcile(key,trades,points.Where(p=>p.Key==key))" in exchange
    assert "covered.SetEquals(expected.SourcePaths)" in exchange
    assert "return new(trades,issues)" in exchange
    assert "p.Trades.Max(t=>t.Date)" in passed

def dt(d):
    return datetime.combine(d, datetime.min.time())

def workbook(path, cutoff, b_cutoff, currencies, a_account, has_z, missing):
    wb=Workbook()
    wb.remove(wb.active)
    ccy = dict(A=currencies[0],B=currencies[1],Z=currencies[0])
    sides = {"A":a_account,"B":"一般口座" if a_account=="特定口座" else "特定口座"}
    specs={"A":[(6,False,2,40,6000),(7,True,1,25,3750)],
           "B":[(6,False,2,60,9000),(10,False,1,40,6000)]}
    if has_z:specs["Z"]=[]
    for key,rows in specs.items():
        ws=wb.create_sheet(key)
        ws["A2"]="synthetic｜"+ccy[key]
        for col,h in enumerate(TRADE,1):ws.cell(5,col,h)
        for r,(day,sell,qty,fx,yen) in enumerate(rows,6):
            for col,value in {1:dt(D(day)),2:"売付" if sell else "買付",
                              5 if sell else 3:qty,6:fx,7:yen,8:dt(D(day)),10:sides[key],
                              11:"synthetic.pdf",12:r}.items():
                ws.cell(r,col,value)
    bal=wb.create_sheet("残高照合")
    for col,h in enumerate(BAL,1):bal.cell(5,col,h)
    points=[] if missing else [("A",D(cutoff),0,2,1,1)]
    points += [("B",D(b_cutoff),0,3,0,3)]
    if has_z:points += [("Z",date(2026,12,31),5,0,0,5)]
    for row,(key,day,prior,buy,sell,close) in enumerate(points,6):
        for col,value in enumerate((dt(day),key,ccy[key],close,prior,buy,sell),1):
            bal.cell(row,col,value)
    wb.save(path);wb.close()

def load(path):
    wb=load_workbook(path,data_only=True,read_only=True)
    try:
        trades=[];keys=[]
        for ws in wb:
            if ws.title=="残高照合":continue
            assert [ws.cell(5,i).value for i in range(1,13)]==TRADE
            ccy=ws["A2"].value.split("｜")[1];assert ccy in ("USD","AUD")
            key=ws.title;keys.append(key)
            for row in ws.iter_rows(min_row=6,max_col=12,values_only=True):
                if not any(v is not None for v in row):continue
                day,kind,buy,_,sell,foreign,yen,receipt,_,account,source,page=row
                assert day==receipt and foreign>0 and yen>0 and bool(buy)!=bool(sell)
                trades.append((key,day.date(),account,-sell if sell else buy,Fraction(foreign),Fraction(yen)))
        refs={}
        bal=wb["残高照合"]
        assert [bal.cell(5,i).value for i in range(1,8)]==BAL
        for day,key,ccy,closing,prior,buys,sells in bal.iter_rows(min_row=6,max_col=7,values_only=True):
            day=day.date();assert key in keys and key not in refs
            source=[t for t in trades if t[0]==key]
            assert all(t[1]<=day for t in source)
            assert sum(t[3] for t in source if t[3]>0)==buys
            assert -sum(t[3] for t in source if t[3]<0)==sells
            assert prior+buys-sells==closing
            no_trade=not source
            if no_trade:assert day==date(day.year,12,31) and prior==closing and buys==sells==0
            refs[key]=(day,prior,no_trade)
        return trades,refs
    finally:wb.close()

def calc(trades,refs,keys,start,end,new):
    available=[t for t in trades if t[0] in keys and start<=t[1]<=end]
    global_min=min(t[1] for t in trades);global_max=max(t[1] for t in trades)
    zero={k for k,r in refs.items() if r[2]}
    assert start>=global_min and end<=global_max
    if not available and any(k not in zero for k in keys):return ("selection_hold",)
    if any(k not in refs or start>refs[k][0] or (new and end>refs[k][0])
           or (k in zero and (start.year!=refs[k][0].year or end.year!=refs[k][0].year))
           for k in keys):
        return ("reference_hold",)
    # Known synthetic opening allocations; derive preselection holdings from
    # actual preceding rows using exact rational moving average.
    ledger={}
    for k in keys:
        for acct in ("一般口座","特定口座"):
            ledger[(k,acct)]=[Fraction(0)]*3
        if k=="Z":
            ledger[(k,"一般口座")]=[Fraction(2),Fraction(20),Fraction(3000)]
            ledger[(k,"特定口座")]=[Fraction(3),Fraction(30),Fraction(4500)]
    for k,d,acct,q,foreign,yen in sorted(trades,key=lambda t:t[1]):
        if k not in keys or d>end:continue
        state=ledger[(k,acct)]
        if q>0:
            state[0]+=q;state[1]+=foreign;state[2]+=yen
        else:
            costf=state[1]*(-q)/state[0];costy=state[2]*(-q)/state[0]
            state[0]+=q;state[1]-=costf;state[2]-=costy
    return ("ready",tuple((k,acct,*(str(x) for x in ledger[(k,acct)]))
                           for k in keys for acct in ("一般口座","特定口座")))

def main():
    source_model_gate()
    records=[];files=0
    with TemporaryDirectory() as td:
        for cutoff,b_cutoff,ccys,acct,has_z,missing in product(
                (8,10,12),(10,12),(("USD","AUD"),("AUD","USD")),
                ("一般口座","特定口座"),(False,True),(False,True)):
            path=Path(td)/f"fiction-{files}.xlsx";files+=1
            workbook(path,cutoff,b_cutoff,ccys,acct,has_z,missing)
            before=sha256(path.read_bytes()).hexdigest();trades,refs=load(path)
            cases=[(("A",),D(6),D(8)),(("A",),D(6),D(10)),
                   (("A","B"),D(6),D(8)),(("A","B"),D(6),D(10)),
                   (("B",),D(6),D(10)),(("A","B"),D(8),D(10)),
                   (("A",),D(8),D(10))]
            if has_z:cases +=[(("A","Z"),D(6),D(10)),(("B","Z"),D(6),D(10)),(("Z",),D(6),D(10))]
            for keys,start,end in cases:
                old=calc(trades,refs,keys,start,end,False);new=calc(trades,refs,keys,start,end,True)
                independent_covered = all(k in refs and refs[k][0]>=end for k in keys)
                # Independent oracle: no per-security actual coverage past its source checkpoint.
                assert new[0]!="ready" or independent_covered
                if old[0]=="ready" and independent_covered:assert new==old
                elif old[0]=="ready" and not independent_covered:assert new==("reference_hold",)
                if old[0]!="ready":assert new==old
                records.append(dict(file=files,cutoff=cutoff,b_cutoff=b_cutoff,ccys=ccys,account=acct,
                                    has_z=has_z,missing=missing,keys=keys,start=str(start),end=str(end),
                                    old=old,new=new,physical_xlsx_sha256=before))
            assert before==sha256(path.read_bytes()).hexdigest()
    counts=Counter((r['old'][0],r['new'][0])for r in records)
    outcome={"physical_xlsx_files":files,"selection_cases":len(records),
             "outcomes":{f"{a}->{b}":k for (a,b),k in counts.items()},
             "old_ready_with_missing_selected_tail":counts[("ready","reference_hold")],
             "new_ready_with_missing_selected_tail":0,
             "valid_ready_preserved":counts[("ready","ready")],
             "prior_rejection_preserved":sum(k for (a,b),k in counts.items() if a==b and a!="ready"),
             "source_bytes_preserved":files,"native_CSharp":"NOT_RUN","windows":"NOT_RUN"}
    print(json.dumps(outcome,indent=2))
    (ROOT/"MODEL.json").write_text(json.dumps(records,ensure_ascii=False,indent=2)+"\n")
    (ROOT/"SUMMARY.json").write_text(json.dumps(outcome,indent=2)+"\n")

if __name__=="__main__":main()
