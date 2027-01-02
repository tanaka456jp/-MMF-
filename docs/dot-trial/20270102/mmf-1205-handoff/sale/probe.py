"""Independent rational/96-bit decimal reference model, synthetic data only.

C# not executed. Exact source-level Calculator formula and declared input-domain
gates are modeled; no claim of full CLR, WorkStore or product acceptance.
"""
from fractions import Fraction as F
from pathlib import Path
import hashlib,json,sqlite3,zipfile
from openpyxl import Workbook,load_workbook
from itertools import product
from datetime import date,timedelta
from collections import Counter
MAX=(1<<96)-1
QUANTUM=F(1,10**28)
TINY=F(1,10**12)
SOLD=F(1,10**6)
HUGE=F(10**11)
HIGH=F(200000)

def fx(text):
    return F(str(text))
def round_even(x):
    n,r=divmod(x.numerator,x.denominator)
    return n+(2*r>x.denominator or (2*r==x.denominator and n%2==1))
def clr(x):
    """Model numerical representability and nearest-even reduction to Decimal.
    Only exact/near-boundary cases within magnitude tested; not runtime implementation."""
    if x<0:return -clr(-x)
    for scale in range(28,-1,-1):
        n=round_even(x*10**scale)
        if n<=MAX:
            return F(n,10**scale)
    raise OverflowError("exceeds 96-bit decimal")
def txt(f):
    f=F(f);neg=f<0;f=abs(f)
    n=f.numerator;d=f.denominator
    scale=0
    while d!=1 and scale<=28:
        if d%2 and d%5:raise ValueError("nonterminating")
        scale+=1; d=F(f*10**scale).denominator
    assert d==1
    z=int(f*10**scale)
    raw=str(z).zfill(scale+1)
    out=raw[:-scale]+'.'+raw[-scale:] if scale else raw
    return ('-' if neg else '')+out
def amount(x):return 0<=x<=10**12 and (x*10**12).denominator==1
def axis(before,q,sold):
    exact=before*sold/q
    allocated=before if q==sold else clr(clr(before*sold)/q)
    after=clr(before-allocated)
    assert exact>0
    # Independent observation domain; no fabricated precision or value inference.
    return {'basis':before,'exact':exact,'allocated':allocated,'after':after,
            'old_endpoint_ok':amount(after) and (after==0 if q==sold else after>0),
            'new_axis_ok':allocated>0 and amount(after) and (after==0 if q==sold else after>0)}
def packing(a):return {k:(str(v) if isinstance(v,F) else v) for k,v in a.items()}
def native_file(path,code,name,bond,given,costs,kind):
    """Actual OOXML files with four production-named worksheets and exact text values."""
    w=Workbook();a=w.active;a.title="銘柄一覧";b=w.create_sheet("取引一覧（統合）");h=w.create_sheet("残高明細");c=w.create_sheet("残高照合")
    first,last=given
    d0,d1=date(2026,1,4),date(2026,1,9)
    a.append(["銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数",f"期首数量（{d0:%Y/%m/%d}）",f"期末数量（{d1:%Y/%m/%d}）"])
    a.append([code,name,"fixture","1",txt(first),txt(last)])
    b.append(["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁","銘柄コード","銘柄名","口座区分","通貨"])
    f=SOLD/(100 if bond else 1)
    b.append(["2026-01-06","売",None,None,txt(SOLD),txt(f),"1","2026-01-07",txt(f),"","TRADE SOURCE R","7",code,name,kind,"USD"])
    h.append(["基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁"])
    for dd,qty,doc,page in [(d0,first,"TRANSFER SOURCE Q","2"),(d1,last,"ORDINARY SOURCE T","2")]:
        raw=f"額面 USD {txt(qty)}" if bond else f"{txt(qty)} 株"
        h.append([dd.isoformat(),code,name,txt(qty),raw,name,"",doc,page])
    c.append(["基準日","銘柄コード","前期残高","増減数量","原本期末残高"])
    c.append([d1.isoformat(),code,txt(first),txt(last-first),txt(last)])
    w.save(path);w.close()
    # Source bytes actually saved and decoded, not a fabricated parser result.
    wb=load_workbook(path,read_only=True,data_only=False)
    rr=list(wb[b.title].values)[1];cx=list(wb[c.title].values)[1];ax=list(wb[a.title].values)[1]
    assert F(rr[4])==SOLD and F(rr[5])==f and F(rr[6])==1
    assert F(ax[4])==F(cx[2])==first and F(ax[5])==F(cx[4])==last and F(cx[3])==-SOLD
    assert wb[b.title]["E2"].data_type=="s" and wb[b.title]["F2"].data_type=="s"
    wb.close()
    with zipfile.ZipFile(path) as z:
        xml=z.read("xl/worksheets/sheet2.xml").decode()
        assert "0.000001" in xml and txt(f) in xml
    return hashlib.sha256(path.read_bytes()).hexdigest()
def core():
    paths=Path("synthetic");paths.mkdir(exist_ok=True)
    conn=sqlite3.connect(paths/"MODEL-records.sqlite")
    conn.executescript("DROP TABLE IF EXISTS evidence; CREATE TABLE evidence(id TEXT PRIMARY KEY, body TEXT NOT NULL) WITHOUT ROWID")
    res=[]
    for bond,sp,low_f,low_y in product((False,True),repeat=4):
        before_f=2*TINY if low_f else HIGH
        before_y=2*TINY if low_y else HIGH
        ar=axis(before_f,HUGE,SOLD);br=axis(before_y,HUGE,SOLD)
        assert ar['allocated']==(0 if low_f else 2*TINY)
        assert br['allocated']==(0 if low_y else 2*TINY)
        carry_f=TINY if low_f else F(1);carry_y=TINY if low_y else F(1)
        after_g=(F(2),10+carry_f,20+carry_y) if sp else (HUGE,before_f,before_y)
        after_s=(HUGE,before_f,before_y) if sp else (F(1),F(10),F(20))
        before_g=tuple(a-b for a,b in zip(after_g,(F(1),carry_f,carry_y)))
        before_s=tuple(a+b for a,b in zip(after_s,(F(1),carry_f,carry_y)))
        assert all(amount(v) and v>0 for s in (before_g,before_s,after_g,after_s) for v in s)
        assert tuple(a+b for a,b in zip(before_g,before_s))==tuple(a+b for a,b in zip(after_g,after_s))
        old_close=(HUGE-SOLD,ar["after"],br["after"])
        close_g=after_g if sp else old_close
        close_s=old_close if sp else after_s
        assert all(amount(v) and v>0 for s in (close_g,close_s) for v in s)
        ident=f"bond{int(bond)}-specific{int(sp)}-lowF{int(low_f)}-lowY{int(low_y)}"
        src=paths/(ident+".xlsx")
        ordinary_sha=native_file(src,"SYNQ","Synthetic precision bond" if bond else "Synthetic precision stock",bond,
            (after_g[0]+after_s[0],close_g[0]+close_s[0]),(before_f,before_y),"特定口座" if sp else "一般口座")
        body=dict(id=ident,prior=tuple(map(txt,before_g)),prior_specific=tuple(map(txt,before_s)),
                  transfer=(txt(F(1)),txt(carry_f),txt(carry_y)),after_general=tuple(map(txt,after_g)),
                  after_specific=tuple(map(txt,after_s)),ending_general=tuple(map(txt,close_g)),
                  ending_specific=tuple(map(txt,close_s)),doc_sha256=ordinary_sha,
                  foreign=packing(ar),yen=packing(br),legacy_model_status="REFERENCE",
                  candidate_model_status="HOLD" if low_f or low_y else "REFERENCE")
        conn.execute("INSERT INTO evidence VALUES(?,?)",(ident,json.dumps(body,sort_keys=True)));res.append(body)
    conn.commit()
    before=hashlib.sha256("".join(conn.iterdump()).encode()).hexdigest();conn.close()
    # All fixture observations are read literally and stay immutable. This is
    # a separate evidence-model DB, not C# WorkStore schema or execution.
    conn=sqlite3.connect(f"file:{paths/'MODEL-records.sqlite'}?mode=ro",uri=True)
    for ident,raw in conn.execute("SELECT * FROM evidence ORDER BY id"):
        body=json.loads(raw);expected="HOLD" if F(body["foreign"]["allocated"])==0 or F(body["yen"]["allocated"])==0 else "REFERENCE"
        assert body["candidate_model_status"]==expected
    after=hashlib.sha256("".join(conn.iterdump()).encode()).hexdigest();conn.close()
    assert before==after
    return {"rows":res,"actual_ooXML":len(res),"sqlite_evidence_digest":before,"mutation":0,
            "legacy_reference":len(res),"new_hold":sum(x["candidate_model_status"]=="HOLD" for x in res),
            "positive_unchanged":sum(x["candidate_model_status"]=="REFERENCE" for x in res)}
def grid():
    qs=list(map(fx,[1,10,1000,10**6,10**9,10**10,2*10**10,5*10**10,10**11,2*10**11,5*10**11,999999999998]))
    solds=list(map(fx,["0.000001","0.000002","0.000003","0.00001","0.001",1,2,1000]))
    bases=list(map(fx,["0.000000000002","0.000000000005","0.000000000006","0.00000000001","0.00000001",1,2,1000,200000,10**6,10**12]))
    counts=Counter();zero_examples=[];ties=0
    for q in qs:
        for sold in sorted(set(solds+[q])):
            if not (0<sold<=q and sold<=10**8 and (sold*10**6).denominator==1):continue
            axes=[axis(b,q,sold) for b in bases]
            ties+=sum(2*a['exact']==QUANTUM for a in axes)
            for a,b in product(axes,repeat=2):
                assert bool(a['allocated'])==(a['allocated']>0)
                old=a['old_endpoint_ok'] and b['old_endpoint_ok']
                new=a['new_axis_ok'] and b['new_axis_ok']
                assert not new or old
                if old and not new and len(zero_examples)<12:
                    zero_examples.append([str(q),str(sold),packing(a),packing(b)])
                k="fixed_zero" if old and not new else "normal_unchanged" if old else "prior_hold_unchanged"
                counts[k]+=1
    return {"axis_pair_domain":sum(counts.values()),"counts":dict(counts),"exact_half_quantum_axis_cases":ties,
            "examples":zero_examples}
if __name__=="__main__":
    report={"core":core(),"fraction_grid":grid(),"CLR":"NOT_RUN","scope":"independent numeric/fixture model only"}
    print(json.dumps(report,ensure_ascii=False,sort_keys=True,indent=2))
