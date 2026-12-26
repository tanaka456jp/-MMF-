"""Synthetic source-bound SQLite/head and input verification model. This does not run .NET, WPF, Excel or Windows."""
import argparse, json, re, sqlite3
from fractions import Fraction
from uuid import UUID
from itertools import product
from pathlib import Path
from hashlib import sha1,sha256

def git_blob(b):return sha1(f"blob {len(b)}\0".encode()+b).hexdigest()
def receipt(pin,g):
    if not re.fullmatch(r"(?:[1-9]|[1-9][0-9]|1[01][0-9]|12[0-8]):[0-9A-F]{64}",pin):return False
    return bool(re.fullmatch(r"[a-fA-F0-9]{8}(-[a-fA-F0-9]{4}){3}-[a-fA-F0-9]{12}",g) and UUID(g).int)
def model(rows,proof):
    if not rows or len(rows)>4096 or len(proof)>4096 or any(i<=0 for i,_ in rows):return "invalid"
    if len(set(i for i,_ in rows))!=len(rows) or len(set(i for i,_ in proof))!=len(proof):return "invalid"
    a=dict(rows);b=dict(proof)
    return sorted(set(a)-set(b)),sorted(set(b)-set(a)),sorted(i for i in a.keys()&b.keys() if a[i]!=b[i])

def test(root,checkout=None):
    product_path=(checkout if checkout is not None else root/"candidate")/"desktop/Mmf.Core/FxSingleTransferIntake.cs"
    b=product_path.read_bytes();assert git_blob(b)=="135f3361d81c8cff9ff91ad36120c829fd9a952b";src=b.decode()
    path=(checkout if checkout is not None else root/"base")/"desktop/Mmf.Core/ManualFxReviewStore.cs"
    src2=path.read_bytes()
    assert git_blob(src2)=="93d66b22dd7fcc6d0f289b471c38a5367cd4fb4c";parent=src2.decode()
    ddl=re.search(r'const string FxHeadSql="(CREATE TABLE [^"]+)";',parent)[1]
    sql=re.search(r'"(INSERT INTO fx_review_head_v1[^"\n]+ON CONFLICT[^"\n]+)"',parent)[1]
    assert "FxNeed(r.GetString(0)==ledger" in parent
    changes,rowsread=0,0
    for raw in ("01","02","03"):
        c=sqlite3.connect(":memory:");c.execute(ddl)
        dto=lambda u,code,l,r,d,pr,pd:dict(u=u,c=code,l=l,r=r,d=d,pr=pr,pd=pd)
        A="A"+raw;B="B"+raw
        assert c.execute(sql,dto("SYNOWNER","SYNX",A,1,"pinA",0,"")).rowcount==1
        # Existing same-owner/code head cannot be reused under a second ledger even with a correct prior.
        assert c.execute(sql,dto("SYNOWNER","SYNX",B,2,"pinB",1,"pinA")).rowcount==0
        assert c.execute("select ledger,revision,digest from fx_review_head_v1").fetchall()==[(A,1,"pinA")]
        assert c.execute(sql,dto("SYNOWNER","SYNX",A,2,"pinC",1,"pinA")).rowcount==1
        assert c.execute(sql,dto("SYNOWNER","SYNX",A,3,"pinD",1,"pinA")).rowcount==0
        assert c.execute(sql,dto("SYNOTHER","SYNX",B,1,"pinO",0,"")).rowcount==1
        assert c.execute(sql,dto("SYNOWNER","SYNY",B,1,"pinP",0,"")).rowcount==1
        changes+=7;c.close()
    u="12345678-1111-1111-1111-111122223333";cases=0;allowed=0
    for rev,h,i in product(["1","2","127","128","0","01","129","-1","+1"," 1","１"],
        ["A"*64,"0"*64,"a"*64,"A"*63,"G"*64], [u,u.upper()," "+u,u.replace("-",""),"00000000-0000-0000-0000-000000000000"]):
        result=receipt(rev+":"+h,i);want=rev in {"1","2","127","128"} and h in {"A"*64,"0"*64} and i.upper()==u.upper()
        assert result==want;cases+=1;allowed+=int(result)
    for n in range(1,20):
        rows=[(j+90,(j*10+1,j*20+3)) for j in range(n)]
        assert model(rows,rows)==([],[],[]);rowsread+=1
        for k in range(n):
            pos=90+k;modified=rows[:k]+[(pos,(-1,rows[k][1][1]))]+rows[k+1:]
            assert model(rows,modified)==([],[],[pos])
            assert model(rows,rows[:k]+rows[k+1:])==([pos],[],[])
            assert model(rows,rows+[(pos,rows[k][1])])=="invalid"
            assert model(rows,rows[:k]+[(6000,rows[k][1])]+rows[k+1:])==([pos],[6000],[])
            rowsread+=4
    assert Fraction(200,2)==100 and Fraction(200,200)==1 and Fraction(2000,12)==Fraction(500,3)
    # Numerator and denominator are independent of the source reader and of string rendering.
    normal=wrong=0
    for units in [1,100]:
        for kind in ("buy","sell"):
            for quantity,quote in product(range(1,8),[1,2,25,100]):
                q=quantity*units;total=Fraction(q*quote,units)
                def ok(buy,sell,kind0,p,actual):
                    if kind0 not in {"buy","sell"}:return False
                    used,other=(buy,sell) if kind0=="buy" else (sell,buy)
                    return other==0 and used==q and Fraction(used*p,units)==actual
                buy,sell=(q,0) if kind=="buy" else (0,q)
                assert ok(buy,sell,kind,quote,total);normal+=1
                for z in [(sell,buy,kind,quote,total),(q,q,kind,quote,total),(buy,sell,kind,quote+1,total),
                    (buy,sell,"dividend",quote,total),(buy,sell,kind,quote,total+1)]:
                    assert not ok(*z);wrong+=1
    def bal(q,f,y):
        return all(0<=v<=10**12 for v in (q,f,y)) and ((q==0 and f==0 and y==0) or(q>0 and f>0 and y>0))
    good=bad=0
    for vals in product([-1,0,1,10**12,10**12+1,2**96-1],repeat=3):
        q,f,y=vals
        exp= ((q,f,y)==(0,0,0) or all(z in {1,10**12} for z in vals))
        assert bal(q,f,y)==exp
        if exp:good+=1
        else:bad+=1
    req=["Balance(c.General)&&Balance(c.Specific)","FxProductPeriodReplay.SingleEntryCutMatches(c)","ReferenceEquals(t.Original,x.Mixed)","t.Header!=x.Product.TransferHeader","t.Before.Scope!=s",
        "t.After.Scope!=s","x.Product.Scope!=s","x.Opening.Scope!=s","x.Closing.Scope!=s","BothOriginalOwnersAndCustodiansChecked",
        "AllIndependentSettlementsChecked","CompleteIndependentMoveInventoryChecked","inv.Count!=1","FxProductPeriodReplay.CheckHeader",
        "FxProductPeriodReplay.CheckOriginalCutoffs","f.ConfirmationScope!=s","FxProductPeriodReplay.SingleEntryFillMatches(r,f,s,x.Product","_=ReadFill(row,fill,scope,product",
        "Id(fill.ConfirmationSource)","InspectFxReviewForEdit","probe.Head!=head","state!.Active.Count!=1","!state.Active.ContainsKey(id)",
        "using(lease)","FxMixedPeriodPreview.FromOriginals","expected.Except(provided)","provided.Except(expected)"]
    for s in req: assert s in src,s
    for s in ["AppendFxReview(","AppendPinnedFxReview(","FxReviewCursor.Empty","new WorkStore(","DefaultPath","FxReviewChange.","File.Write","SaveAs("]:assert s not in src,s
    assert src.index("var missing=MissingOrConflictingInputs(x)")<src.index("InspectFxReviewForEdit(")<src.index("FxMixedPeriodPreview.FromOriginals(")
    print(json.dumps(dict(case="one verified slice, no product or financial acceptance",actual_synthetic_sqlite_assertions=changes,external_receipt_cases=cases,syntactically_valid=allowed,
        synthetic_settlement_checks=rowsread,normal_directions=normal,rejected_directions_prices=wrong,source_guards=len(req),cutoff_accepted=good,cutoff_rejected=bad,CSharp="NOT_RUN",Windows="NOT_RUN",WPF="NOT_WIRED"),sort_keys=True))
if __name__=="__main__":
    ap=argparse.ArgumentParser();ap.add_argument("--checkout",type=Path,help="root of the fixed product checkout")
    test(Path(__file__).resolve().parent,ap.parse_args().checkout)
