"""Exact-rational and System.Decimal-scale source checkpoint model.

Synthetic XLSX physical cells are generated/read independently. This is
not a run of the C# product or ClosedXML; acceptance of the recorded
CS source path is evaluated by a fixed-scale arithmetic oracle.
"""
from __future__ import annotations
from dataclasses import dataclass
from decimal import Decimal
from itertools import permutations
from pathlib import Path
import hashlib,json
import openpyxl

D=Path(__file__).resolve().parent
SCALE=28
UNIT=10**SCALE
LIMIT=(1<<96)-1
POWERS=[10**i for i in range(SCALE+1)]

def U(text):
    x=Decimal(str(text))
    sign,digits,exponent=x.as_tuple()
    n=int(''.join(map(str,digits)))
    assert exponent>=-SCALE
    return (-1 if sign else 1)*n*10**(SCALE+exponent)

def format_u(value):
    sign='-' if value<0 else ''
    n=abs(value);i,f=divmod(n,UNIT)
    return sign+str(i)+('.'+str(f).rjust(SCALE,'0').rstrip('0') if f else '')

def dec_add(a,b):
    exact=a+b
    negative=exact<0
    magnitude=abs(exact)
    # System.Decimal coefficient is 96 bits and scale <=28, with
    # round-to-nearest-even when intermediate scale must be reduced.
    for step in POWERS:
        q,r=divmod(magnitude,step)
        q += int(2*r>step or (2*r==step and q%2))
        if q<=LIMIT:return (-1 if negative else 1)*q*step
    raise OverflowError("unrepresentable Decimal addition")

def dec_sum(values,start=0):
    for v in values:start=dec_add(start,v)
    return start

@dataclass(frozen=True)
class Row:
    index:int
    period:int
    account:str
    movement:int

def rows(big,small,reverse,orders=((0,1,2),(0,1,2))):
    raw=[]
    for period,order in zip((1,2),orders):
        sr=(-small if reverse else small)*(1 if period==1 else -1)
        local=(Row((period-1)*3+1,period,"G",big),Row((period-1)*3+2,period,"S",sr),
               Row((period-1)*3+3,period,"G",-big))
        raw.extend(local[i] for i in order)
    return raw

def structural_checks(raw,opening,points,checks):
    # Cases have both boundaries, unique six physical rows, ordinary
    # dated positive buy/sell one side, required source identifiers.
    assert len({r.index for r in raw})==len(raw)==6
    assert len(points)==3 and len(checks)==2
    assert points[0]==points[-1]==opening
    return all(p+d==c and (p,c)==(points[i],points[i+1]) for i,(p,d,c) in enumerate(checks))

def evaluate(raw,opening,points,checks):
    flags={"sourceCheckMatches":False,"oldInventoryChain":False,
           "oldConvertSecurity":False,"exactPerAccount":False,
           "oldReferenceReplay":False,"oldOrdinaryBridge":False,
           "newInventoryChain":False,"newOrdinaryBridge":False,
           "liveNativeExact":False}
    flags["sourceCheckMatches"]=structural_checks(raw,opening,points,checks)
    if not flags["sourceCheckMatches"]:return flags
    exact_ok=True;rounded_ok=True
    try:
        for i,(prior,delta,close) in enumerate(checks,1):
            movements=[r.movement for r in raw if r.period==i]
            rounded=dec_sum(movements);exact=sum(movements)
            rounded_ok &= delta==rounded and dec_add(prior,rounded)==close
            exact_ok &= delta==exact and prior+exact==close
        flags["oldInventoryChain"]=rounded_ok
        flags["newInventoryChain"]=rounded_ok and exact_ok
        flags["liveNativeExact"]=exact_ok
        whole=dec_sum(r.movement for r in raw)
        flags["oldConvertSecurity"]=rounded_ok and dec_add(opening,whole)==points[-1]
        # Scope requirements and Calculator/VerifyMovements each use
        # sorted date/row order within a single account. Cost controls are
        # synthetic full-unit buys/sells at one unit, so no fractional cost
        # allocation or currency rate is needed.
        balances={"G":0,"S":opening};valid=True
        for r in sorted(raw,key=lambda r:(r.period,r.index)):
            before=balances[r.account];after=dec_add(before,r.movement)
            if after<0 or after!=before+r.movement:valid=False
            balances[r.account]=after
        flags["exactPerAccount"]=valid and balances=={"G":0,"S":opening}
        flags["oldReferenceReplay"]=(flags["oldConvertSecurity"] and flags["exactPerAccount"] and
            sum(balances.values())==opening+sum(r.movement for r in raw) and
            dec_sum(balances.values())==dec_add(opening,whole))
        # Whole snapshot Replay precedes ordinary bridge. For these cases
        # explicit start/end holdings, cp dates, raw settlement ranges, and
        # matched per-account ordinary replays all hold.
        flags["oldOrdinaryBridge"]=flags["oldReferenceReplay"] and rounded_ok
        flags["newOrdinaryBridge"]=flags["oldReferenceReplay"] and flags["newInventoryChain"] and exact_ok
    except OverflowError:
        # Keep existing conservative overflow behavior; no acceptance
        # beyond the old path is asserted.
        pass
    return flags

def reported(raw,opening,mode):
    points=[opening];checks=[]
    for i in (1,2):
        period=[r.movement for r in raw if r.period==i]
        delta=sum(period) if mode=="correct" else dec_sum(period)
        prior=points[-1]
        close=prior+delta if mode=="correct" else dec_add(prior,delta)
        checks.append((prior,delta,close));points.append(close)
    if points[-1]!=opening:return None
    return points,checks

def make_xlsx(path,raw,opening,points,checks):
    w=openpyxl.Workbook();w.remove(w.active)
    idx=w.create_sheet("銘柄一覧");idx.append(["銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数","期首数量（2024/12/31）","期末数量（2025/12/31）"])
    idx.append(["SYN","Synthetic ordinary","SYN","6",format_u(opening),format_u(opening)])
    tx=w.create_sheet("取引一覧（統合）");tx.append(["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁","銘柄コード","銘柄名","口座区分","通貨"])
    for r in raw:
        day=("2025-06-30" if r.period==1 else "2025-12-31")
        tx.append([day,"買" if r.movement>0 else "売",format_u(r.movement) if r.movement>0 else "", "",
                   format_u(-r.movement) if r.movement<0 else "", "", "1",day,"","","synthetic.pdf",str(r.index),"SYN","Synthetic ordinary",
                   "一般口座" if r.account=="G" else "特定口座","JPY"])
    h=w.create_sheet("残高明細");h.append(["基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁"])
    for day,q,i in zip(("2024-12-31","2025-06-30","2025-12-31"),points,(1,2,3)):
        h.append([day,"SYN","Synthetic ordinary",format_u(q),format_u(q),"Synthetic ordinary","","synthetic.pdf",str(i)])
    c=w.create_sheet("残高照合");c.append(["基準日","銘柄コード","前期残高","増減数量","原本期末残高"])
    for day,q in zip(("2025-06-30","2025-12-31"),checks):
        c.append([day,"SYN",*(format_u(n) for n in q)])
    w.save(path);w.close()

def read_xlsx(path):
    w=openpyxl.load_workbook(path,read_only=True,data_only=False)
    try:
        rows_=[]
        for r in w["取引一覧（統合）"].iter_rows(min_row=2,values_only=True):
            assert not any(isinstance(r[i],float) for i in (2,4,6))
            rows_.append(Row(int(r[11]),1 if r[7]=="2025-06-30" else 2,
                             "G" if r[14]=="一般口座" else "S",U(r[2] or 0)-U(r[4] or 0)))
        points=[U(r[3]) for r in w["残高明細"].iter_rows(min_row=2,values_only=True)]
        checks=[tuple(U(n) for n in r[2:5]) for r in w["残高照合"].iter_rows(min_row=2,values_only=True)]
        return rows_,points[0],points,checks
    finally:w.close()

cases=[]
for reverse in (False,True):
    for kind,big,small,mode in (
        ("forged",U("10000000000000000000000000000"),U("0.0000000000000000000000000001"),"rounded"),
        ("normal",U("1000"),U("0.25"),"correct")):
        raw=rows(big,small,reverse);opening=small if reverse else 0
        result=reported(raw,opening,mode);assert result
        path=D/f"synthetic-{kind}-{int(reverse)}.xlsx"
        make_xlsx(path,raw,opening,*result)
        reread=read_xlsx(path)
        flags=evaluate(*reread)
        assert flags["oldOrdinaryBridge"]
        assert flags["newOrdinaryBridge"]==(kind=="normal")
        assert flags["liveNativeExact"]==(kind=="normal")
        cases.append({"file":path.name,"sha256":hashlib.sha256(path.read_bytes()).hexdigest(),
                      "case":kind,"reverse":reverse,"flags":flags,"points":list(map(format_u,result[0])),
                      "exactDeltas":[format_u(sum(r.movement for r in raw if r.period==i)) for i in (1,2)]})
summary={"conditions":0,"oldBridgeAccept":0,"newBridgeAccept":0,"oldFalseAdmitsRejected":0,
         "oldNormalRetained":0,"oldRejectedRemainRejected":0,"notReachableOrInvalid":0}
orderlist=list(permutations(range(3)))
for big in map(U,("1000","100000000000000000000","10000000000000000000000000000","79228162514264337593543950335")):
    for small in map(U,("0.25","0.0001","0.0000000000000000000000000001","1")):
        for reverse in (False,True):
            opening=small if reverse else 0
            for order1 in orderlist:
                for order2 in orderlist:
                    for mode in ("correct","rounded"):
                        summary["conditions"]+=1
                        raw=rows(big,small,reverse,(order1,order2))
                        try:reported_=reported(raw,opening,mode)
                        except OverflowError:reported_=None
                        if reported_ is None:
                            summary["notReachableOrInvalid"]+=1;continue
                        f=evaluate(raw,opening,*reported_)
                        o,n=f["oldOrdinaryBridge"],f["newOrdinaryBridge"]
                        assert not n or o
                        summary["oldBridgeAccept"]+=o;summary["newBridgeAccept"]+=n
                        if o and not n:summary["oldFalseAdmitsRejected"]+=1
                        if o and n:summary["oldNormalRetained"]+=1
                        if not o and not n:summary["oldRejectedRemainRejected"]+=1
out={"fixedScale":28,"coefficientLimit":str(LIMIT),"physical":cases,"model":summary,
     "scope":"Actual synthetic XLSX cells, independent fixed-scale arithmetic/call-path model. C#/ClosedXML/Windows/actual WorkStore runtime NOT_RUN."}
(D/"checkpoint_probe.json").write_text(json.dumps(out,indent=2))
print(summary)
for case in cases:print(case["file"],case["flags"])
