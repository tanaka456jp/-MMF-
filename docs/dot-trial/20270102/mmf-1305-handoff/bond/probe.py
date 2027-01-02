"""Independent actual synthetic OOXML + source-contract model; C# NOT_RUN."""
from pathlib import Path
from fractions import Fraction as Q
from datetime import date
from collections import Counter
from itertools import product
import hashlib,json,zipfile
from openpyxl import Workbook,load_workbook

INDEX="銘柄一覧";TRADE="取引一覧（統合）";HOLD="残高明細";CHECK="残高照合"
NAME="Synthetic foreign bond";OTHER="Synthetic unrelated bond"
D0=date(2025,1,1);D1=date(2025,12,31)
BAD_NAMES=[OTHER,NAME.upper(),"Synthetic  foreign bond","Ｓynthetic foreign bond",NAME+" series 2",NAME+"（名称未照合）"]
SLOTS=[(INDEX,2,2),(TRADE,2,14),(TRADE,3,14),(HOLD,2,3),(HOLD,3,3)]
def make(path,account,changes,clear=False):
    w=Workbook();ix=w.active;ix.title=INDEX;t=w.create_sheet(TRADE);h=w.create_sheet(HOLD);c=w.create_sheet(CHECK)
    ix.append(["銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数","期首数量（2025/1/1）","期末数量（2025/12/31）"])
    ix.append(["B",NAME,"B","2","0","0"]);ix.append(["X",OTHER,"X","1","1","2"])
    t.append(["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁","銘柄コード","銘柄名","口座区分","通貨"])
    t.append(["2025-01-06","募集","1000","98","","985","","2025-01-08","","","synthetic-bond.pdf","1","B",NAME,account,"USD"])
    t.append(["","償還","","","1000","1000","","2025-12-15","","","synthetic-bond.pdf","2","B",NAME,account,"USD"])
    t.append(["2025-06-01","買付","1","100","","100","","2025-06-02","","","synthetic-peer.pdf","1","X",OTHER,account,"USD"])
    h.append(["基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁"])
    h.append(["2025-01-01","B",NAME,"0","0","Old documented issue label","","synthetic-bond.pdf","3"])
    h.append(["2025-12-31","B",NAME,"0","0",NAME,"","synthetic-bond.pdf","4"])
    h.append(["2025-01-01","X",OTHER,"1","1",OTHER,"","synthetic-peer.pdf","2"])
    h.append(["2025-12-31","X",OTHER,"2","2",OTHER,"","synthetic-peer.pdf","3"])
    c.append(["基準日","銘柄コード","前期残高","増減数量","原本期末残高"])
    c.append(["2025-12-31","B","0","0","0"]);c.append(["2025-12-31","X","1","1","2"])
    if clear:h.delete_rows(2,2)
    for sheet,r,c,v in changes:w[sheet].cell(r,c).value=v
    w.save(path);w.close()
def required(raw):
    if raw is None or not isinstance(raw,str) or not raw.strip():raise ValueError("required")
    return raw.strip()
def optional(raw):return "" if raw is None else str(raw).strip()
def num(raw):
    return Q(0) if raw in ("",None) else Q(required(raw))
def read_model(path):
    """Mirror only admitted fixture domain, not complete NativeLedger/CLR validation."""
    before=hashlib.sha256(path.read_bytes()).hexdigest()
    try:
        w=load_workbook(path,read_only=True,data_only=False)
        try:
            rows={k:list(w[k].values)[1:] for k in (INDEX,TRADE,HOLD,CHECK)}
            data={required(r[0]):{"name":required(r[1]),"count":num(r[3]),"open":num(r[4]),"close":num(r[5])} for r in rows[INDEX]}
            trans=[]
            for i,r in enumerate(rows[TRADE],2):
                if not any(v is not None for v in r):continue
                buy, sell = num(r[2]),num(r[4])
                day=date.fromisoformat(required(r[7]));contract=date.fromisoformat(required(r[0])) if optional(r[0]) else None
                trans.append(dict(id=i,code=required(r[12]),name=required(r[13]),account=required(r[14]),kind=required(r[1]),currency=required(r[15]),settle=day,
                                 day=contract,buy=buy,sell=sell,original=num(r[5]),src=required(r[10]),page=required(r[11])))
            hs=[(date.fromisoformat(required(r[0])),required(r[1]),required(r[2]),num(r[3]),optional(r[5])) for r in rows[HOLD] if any(v is not None for v in r)]
            xs={ (date.fromisoformat(required(r[0])),required(r[1])):tuple(num(v) for v in r[2:5]) for r in rows[CHECK]}
            # Fixture contains exactly two observed dates and per-code quantities.
            assert sorted({h[0] for h in hs})==[D0,D1]
            for code,rec in data.items():
                t=[x for x in trans if x["code"]==code]
                hh={day:qty for day,co,_,qty,_ in hs if co==code}
                start,finish=hh.get(D0,Q(0)),hh.get(D1,Q(0))
                movement=sum((x["buy"]-x["sell"] for x in t),Q(0))
                if not (len(t)==rec["count"] and start==rec["open"] and finish==rec["close"] and
                        start+movement==finish and xs[D1,code]==(start,movement,finish)):
                    raise ValueError("quantity/check")
                if any(not (D0<x["settle"]<=D1) or x["buy"]<0 or x["sell"]<0 for x in t):
                    raise ValueError("date/quantity")
            s=data["B"];selected=[t for t in trans if t["code"]=="B"];held=[h for h in hs if h[1]=="B"]
            if ("mmf" in s["name"].casefold() or any("mmf" in t["name"].casefold() for t in selected) or
                 len(selected)!=2 or any(t["currency"]!="USD" or t["account"] not in ("一般口座","特定口座") for t in selected)):
                raise ValueError("existing bond")
            old=[]
            # Explicit manually supplied acquisition basis and redemption
            # consideration, not inferred from raw foreign/nominal prices.
            for t,paid in zip(selected,(Q(980),Q(1000))):
                if t["kind"]=="募集":
                    assert t["day"] and t["buy"]>0 and t["sell"]==0
                    kind="BUY"
                elif t["kind"]=="償還":
                    assert t["buy"]==0 and t["sell"]>0 and t["day"] is None
                    kind="SELL"
                else:raise ValueError("kind")
                qty=t["buy"] if kind=="BUY" else t["sell"]
                old.append([s["name"]+" [B]",t["account"],kind,str(qty),str(paid),str(t["original"]),t["src"],t["page"]])
            identity=all(t["name"]==s["name"] for t in selected) and all(h[2]==s["name"] for h in held)
            outcome={"legacy":"REFERENCE","new":"REFERENCE" if identity else "HOLD",
                     "legacy_projection":old,"new_projection":old if identity else [],
                     "selected_names":[s["name"],*[t["name"] for t in selected],*[h[2] for h in held]],
                     "verbatim_raw_names":[h[4] for h in held]}
        finally:w.close()
    except ValueError as e:
        outcome={"legacy":"HOLD","new":"HOLD","old_gate":str(e)}
    after=hashlib.sha256(path.read_bytes()).hexdigest()
    assert before==after
    outcome["file_sha256"]=before
    with zipfile.ZipFile(path) as z:
        assert "xl/worksheets/sheet2.xml" in z.namelist()
        assert "<f>" not in z.read("xl/worksheets/sheet2.xml").decode()
    return outcome

def run():
    out=Path("synthetic");out.mkdir(exist_ok=True)
    results={}
    controls={
        "normal":([],False),
        "trimmed":([(TRADE,2,14,"  "+NAME+"  ")],False),
        "raw_name":([(HOLD,2,6,"another historical label")],False),
        "other_trade":([(TRADE,4,14,"unrelated conflicting name")],False),
        "other_holding":([(HOLD,4,3,"unrelated conflicting balance")],False),
        "absent_zero":([],True),
        "consistent_rename":([(*s,"Synthetic consistently documented rename") for s in SLOTS],False),
    }
    rejects={
        "old_mmf_index": [(*SLOTS[0],"Synthetic MMF")],
        "old_mmf_trade": [(*SLOTS[1],"Synthetic MMF")],
        "old_blank_trade": [(*SLOTS[2],"")],
        "old_blank_index": [(*SLOTS[0],"")],
        "old_bad_count": [(INDEX,2,4,"3")],
        "old_bad_quantity": [(CHECK,2,4,"1")],
    }
    for aid,account in enumerate(("一般口座","特定口座")):
        scenarios={}
        for i,slot in enumerate(SLOTS):
            for j,name in enumerate(BAD_NAMES):
                scenarios[f"mismatch-{i}-{j}"]=([(*slot,name)],False,"fixed")
        scenarios["holding-mmf"]=([(*SLOTS[3],"Synthetic MMF")],False,"fixed")
        scenarios.update({k:(v[0],v[1],"normal") for k,v in controls.items()})
        scenarios.update({k:(v,False,"oldhold") for k,v in rejects.items()})
        for label,(changes,clear,expect) in scenarios.items():
            p=out/f"account-{aid}-{label}.xlsx";make(p,account,changes,clear)
            r=read_model(p)
            expected={"fixed":("REFERENCE","HOLD"),"normal":("REFERENCE","REFERENCE"),"oldhold":("HOLD","HOLD")}[expect]
            assert (r["legacy"],r["new"])==expected,(label,r)
            if expect=="normal":assert r["legacy_projection"]==r["new_projection"]
            r["category"]=expect;results[f"{aid}/{label}"]=r
    return {"actual_synthetic_xlsx":len(results),"result_counts":dict(Counter(r["category"] for r in results.values())),
            "input_mutations":0,"source_model_only":"C# NativeLedger/BondPreparation NOT_RUN","results":results}
if __name__=="__main__":print(json.dumps(run(),ensure_ascii=False,indent=2,sort_keys=True))
