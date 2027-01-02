"""Source-bound independent model of the review-only whole-journal gate.
No C#, Windows, actual user records, or external source authentication.
Use: python d_review.py <candidate_directory> <output_json>
"""
from pathlib import Path
import itertools, json, sqlite3, hashlib, sys, unicodedata, collections, re, tempfile, subprocess, shutil
from dataclasses import dataclass,replace
root=Path(sys.argv[1]); outcome=Path(sys.argv[2]); src=root/'candidate/desktop/Mmf.Core/FxWholeJournalManifest.cs'; s=src.read_text()
def sha(p):
    b=p.read_bytes();return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
assert sha(src)=='a466747597c921a7012c2c9c28b608a76b89dfd0'
assert hashlib.sha256((root/'candidate.patch').read_bytes()).hexdigest()=='094fc7f27263e3fd4d5267f15c2564eab3a0a840c266b4da90f2e57c144657df'
assert sha(root/'candidate/desktop/Mmf.Tests/FxWholeJournalManifestFixture.cs')=='0f00c2dd64626bc0f15e436b31742a51d3cd680b'
assert sha(root/'candidate/desktop/Mmf.Tests/FxMixedProductPeriodTests.cs')=='27cd05f6d57fad09020ccc463a3af87f3953fe1b'
assert all(x in s for x in ['actual.Rows.Last(z=>z.Request.TransferId==receipt.TransferId)','effective.Request.OperationId==receipt.OperationId','effective.Cursor==receipt.Operation','effective.Request.Change==receipt.Change','actual.Live.Keys.ToHashSet().SetEquals','e.Basis.Date==m.Date','e.Basis.Units==m.Units','e.Basis.ForeignProof.Carried==m.ForeignCarry','e.Basis.Yen==m.YenCarry','r==l+1','e.Begin==cuts[l].Cut&&e.End==cuts[r].Cut','FxLedger(s.OwnerKey,s.Code,x.TransferOriginal,true,out var p)','ReplayProductTransfers(this,p,s,h,cuts,x.Product,true)'])
assert 'FxOpen(true)' not in s and 'AppendFx' not in s
assert s.index('using var guard')<s.index('FxScan(db,tx')<s.index('ReplayProductTransfers(this')
fixed=json.loads((root/'AUTHOR.json').read_text())['fixed_blobs']
assert all(sha(root/'fixed'/path)==pin for path,pin in fixed.items())
with tempfile.TemporaryDirectory() as d:
    t=Path(d)/'tree';shutil.copytree(root/'base',t)
    subprocess.run(['git','apply','--check',str((root/'candidate.patch').resolve())],cwd=t,check=True)
    subprocess.run(['git','apply',str((root/'candidate.patch').resolve())],cwd=t,check=True)
    assert all((t/f.relative_to(root/'candidate')).read_bytes()==f.read_bytes() for f in (root/'candidate').rglob('*.cs'))
db=sqlite3.connect(':memory:')
db.executescript('CREATE TABLE journal(seq INTEGER PRIMARY KEY,tid TEXT,op TEXT UNIQUE,kind TEXT,head TEXT,prior TEXT);')
histories=[
 [('A','R'),('B','R')],[('A','R'),('B','R'),('A','C')],
 [('A','R'),('B','R'),('A','C'),('A','X'),('D','R')],
 [('B','R'),('A','R'),('D','R'),('B','C')],
]
groups=collections.defaultdict(collections.Counter)
def ck(group,actual,expected):
    g=groups[group];g['cases']+=1;g['accepted']+=actual;g['mismatches']+=actual!=expected
    assert actual==expected,(group,actual,expected)
for history in histories:
    db.execute('DELETE FROM journal');head=''; authoritative={}
    for ix,(tid,kind) in enumerate(history,1):
        op=f'OP-{ix}';new=hashlib.sha256(repr((head,ix,tid,op,kind)).encode()).hexdigest().upper()
        db.execute('INSERT INTO journal VALUES(?,?,?,?,?,?)',(ix,tid,op,kind,new,head));head=new
        if kind=='X':del authoritative[tid]
        else:authoritative[tid]=(ix,tid,op,kind,new)
    rows=db.execute('SELECT seq,tid,op,kind,head FROM journal').fetchall()
    effective=db.execute('SELECT j.seq,j.tid,j.op,j.kind,j.head FROM journal j JOIN (SELECT tid,MAX(seq) AS m FROM journal GROUP BY tid) m ON j.tid=m.tid AND j.seq=m.m WHERE j.kind<>\'X\'').fetchall()
    n=len(effective);active={x[1]:x for x in effective};assert active==authoritative
    for receipts in itertools.product(rows,repeat=n):
        for ids in itertools.product(list(active)+['STALE'],repeat=n):
            for global_match,checked,source_match in [(True,True,True),(False,True,True),(True,False,True),(True,True,False)]:
                got=global_match and checked and source_match and len(set(ids))==n and set(ids)==set(active) and len({x[1] for x in receipts})==n and len({x[2] for x in receipts})==n and len({x[0] for x in receipts})==n and all(x[3] in ('R','C') and active.get(x[1])==x for x in receipts)
                expected=global_match and checked and source_match and sorted(ids)==sorted(authoritative) and sorted(receipts)==sorted(authoritative.values())
                ck('sqlite-receipt-global-head-active-inventory',got,expected)
# Numeric, scope and date exact-match model; perturb every independently stored field.
@dataclass(frozen=True)
class Move:
    id:str; day:int; qty:int; foreign:int; yen:int; owner:str='owner'; code:str='code'; currency:str='USD'; bank:str='bank'; unit:str='share'
for n in (2,3,4):
    moves=tuple(Move(str(i),2*i+1,i+1,(i+1)*11,(i+1)*105) for i in range(n))
    for m in moves:
        for field,offset in [('day',1),('qty',1),('foreign',1),('yen',1),('owner','wrong'),('code','wrong'),('currency','CAD'),('bank','other'),('unit','face')]:
            v=getattr(m,field);bad=replace(m,**{field:v+offset if isinstance(v,int) else offset})
            ck('independent-inventory-fields',bad==m,False)
        ck('independent-inventory-fields',m==m,True)
    points=list(range(0,2*n+1,2))
    for lo,hi in itertools.product(points,repeat=2):
        pos={date:i for i,date in enumerate(points)}
        ck('adjacent-cut-dates',pos[hi]==pos[lo]+1,hi-lo==2)
# Three-axis independent ledger reconstruction with separate cut values.
for q,f,y in itertools.product((1,2,3),repeat=3):
    g=(10,110,1000);specific=(20,220,3000);v=(q,f,y)
    expected_end=(tuple(a+b for a,b in zip(g,v)),tuple(a-b for a,b in zip(specific,v)))
    for field in range(6):
        for delta in (-1,0,1):
            alleged=[list(x) for x in expected_end];alleged[field//3][field%3]+=delta
            got=all(tuple(observed)==actual for observed,actual in zip(alleged,expected_end))
            ck('three-axis-cut-model',got,delta==0)
# Counterexample: current CheckOriginalCutoffs uses un-compacted Id for source pair,
# then candidate's docNames silently coalesces compact aliases.
def identity(v):return ' '.join(unicodedata.normalize('NFKC',v).strip().upper().split())
def compact(v):return ''.join(c for c in identity(v) if c.isalnum())
holdings=[('2025-01-01','Synthetic-Whole Native Ledger','1'),('2025-01-04','Synthetic Whole Native Ledger','1'),('2025-01-07','Synthetic Whole Native Ledger','2')]
old_distinct=len(set((identity(doc),identity(page)) for _,doc,page in holdings))==len(holdings)
canonical_distinct=len(set((compact(doc),page) for _,doc,page in holdings))==len(holdings)
pages_ok=all(re.fullmatch('[1-9][0-9]{0,7}',page) for _,doc,page in holdings)
assert old_distinct and pages_ok and not canonical_distinct
assert 'rawHoldings.Select(z=>(Key(z.Source),z.Page)).Distinct().Count()==rawHoldings.Length' in s
fixture=(root/'candidate/desktop/Mmf.Tests/FxWholeJournalManifestFixture.cs').read_text()
assert all(x in fixture for x in ['aliasStore.AppendFxReview(owner,code,alias,a1','aliasStore.AppendFxReview(owner,code,alias,a2','TransferOriginal=alias,GlobalHead=bHead','Receipt','Inventory=[I(a1.TransferId,e1','aliasBefore==Convert.ToHexString','Page="1"'])
families=[['Synthetic Whole Native Ledger','Synthetic-Whole Native Ledger','synthetic whole native ledger','Synthetic  Whole  Native Ledger','Ｓｙｎｔｈｅｔｉｃ Whole Native Ledger'],['a b','a-b','a.b','ＡＢ','AB'],['独立 原本','独立-原本','独立原本'],['Section A','Section-A','Section.B']]
for family in families:
 for l,r in itertools.product(family,repeat=2):
  for lp,rp in itertools.product(['1','2','01','p.1','１２','99999999','100000000'],repeat=2):
   # Compare canonical doc and exact positive ASCII page; never assume a prefixed/printed physical page.
   expected=bool(re.fullmatch('[1-9][0-9]{0,7}',lp) and re.fullmatch('[1-9][0-9]{0,7}',rp) and (compact(l)!=compact(r) or lp!=rp))
   got=all(1<=len(p)<=8 and p[0]!='0' and p.isascii() and p.isdigit() for p in (lp,rp)) and len(set([(compact(l),lp),(compact(r),rp)]))==2
   ck('V2-canonical-doc-page',got,expected)
for l,r,lp,rp in [('Doc A','Doc B','1','1'),('Doc A','Doc-A','1','2'),('Doc A','Doc-A','1','1')]:
 ck('V2-distinct-document-page-positive-controls',len(set([(compact(l),lp),(compact(r),rp)]))==2,True if (l=='Doc A' and (r=='Doc B' or rp=='2')) else False)

roles=['separate receipt A','P.1','Whole Native Ledger p1','01']
docs=set(compact(doc) for _,doc,page in holdings);rawpages={p for _,doc,p in holdings};seen=set()
role_checks=[]
for role in roles:
    k=compact(role);ok=bool(k and not any(d in k for d in docs) and k not in rawpages and k not in seen);seen.add(k)
    role_checks.append({'role':role,'accepted_by_textual_guard':ok})
report={'parent':'2c099a90542f3dbd2b29c272ae6f928b2796c4f6','product_blob':sha(src),'fixed_blob_match':True,'cold_patch_exact':True,'groups':groups,
'counterexample':{'raw_holdings':holdings,'existing_identity_pairs_distinct':old_distinct,'candidate_physical_page_gate':pages_ok,'canonical_pairs_distinct':canonical_distinct,'source_role_aliases_still_unverified':role_checks,'V1_counterexample_rejected_by_V2':not canonical_distinct},
'judgment':'REVIEWED_BOUNDED_CANONICAL_CUTOFF_GATE_ONLY; EXTERNAL_PROVENANCE_AND_PRODUCT_ADOPTION_HOLD','CSharp':'NOT_RUN','Windows':'NOT_RUN','authenticity':'NOT_VERIFIED','product_connection':'NOT_WIRED'}
outcome.write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n');print(json.dumps(report,ensure_ascii=False))
