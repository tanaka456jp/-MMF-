from pathlib import Path
import sqlite3,itertools,hashlib,json,subprocess,tempfile,shutil
r=Path(__file__).resolve().parent
s=(r/'candidate/desktop/Mmf.Core/FxWholeJournalManifest.cs').read_text()
old=(r/'fixed/ManualFxReviewStore.cs').read_text()
assert all(x in s for x in ['actual.Rows.Last(z=>z.Request.TransferId==receipt.TransferId)','effective.Request.OperationId==receipt.OperationId','effective.Cursor==receipt.Operation','actual.Live.Keys.ToHashSet().SetEquals','FxLedger(s.OwnerKey,s.Code,x.TransferOriginal,true,out var p)','FileShare.Read,128','ReplayProductTransfers(this,p,s,h,cuts,x.Product,true)','p.Rows.Any(r=>r.Code==s.Code)','e.Begin==cuts[l].Cut&&e.End==cuts[r].Cut','r==l+1'])
assert s.index('using var guard')<s.index('FxScan(db,tx')<s.index('ReplayProductTransfers(this')
assert 'AppendFx' not in s and 'FxOpen(true)' not in s
assert 'FxNeed(r.GetString(0)==ledger' in old and 'cursor==head' in old and 'f.Request.Previous==cursor' in old
db=sqlite3.connect(':memory:')
db.executescript('CREATE TABLE events(rev INTEGER PRIMARY KEY,move TEXT,op TEXT UNIQUE,kind TEXT,receipt TEXT,previous TEXT);')
chain=[('A','o1','register'),('B','o2','register'),('A','o3','correct'),('A','o4','cancel'),('C','o5','register')]
head='';cases=accepted=0
for i,(m,op,kind) in enumerate(chain,1):
 h=hashlib.sha256(f'{head}:{m}:{op}:{kind}'.encode()).hexdigest()
 db.execute('INSERT INTO events VALUES(?,?,?,?,?,?)',(i,m,op,kind,h,head));head=h
 rows=db.execute('SELECT move,op,kind,rev,receipt FROM events ORDER BY rev').fetchall()
 active={z[0]:z for z in rows}
 active={k:z for k,z in active.items() if z[2]!='cancel'}
 if len(active)<2:continue
 expected=sorted(active.values())
 for books,inv,globalpin,attest,fingerprint in itertools.product(itertools.product(rows,repeat=len(active)),itertools.product(list(active)+['X'],repeat=len(active)),[h,'old'],[False,True],[False,True]):
  got=(globalpin==h and attest and fingerprint and len(set(inv))==len(inv) and set(inv)==set(active) and
       len({z[0] for z in books})==len(books) and {z[0] for z in books}==set(active) and
       all(active[z[0]]==z for z in books))
  exp=(globalpin==h and attest and fingerprint and sorted(books)==expected and sorted(inv)==sorted(active))
  assert got==exp
  cases+=1;accepted+=int(got)
print('source-bound receipt manifest / in-memory SQLite model',cases,accepted,cases-accepted)
# Source-bound normalization model for raw page uniqueness. Unicode normalization
# is an approximation of the C# locator helper, not native text processing.
import unicodedata
assert "rawHoldings.Select(z=>(Key(z.Source),z.Page)).Distinct().Count()==rawHoldings.Length" in s
def compact(n):return ''.join(c for c in unicodedata.normalize("NFKC",n).upper() if c.isalnum())
names=["Synthetic Whole Native Ledger","Synthetic-Whole Native Ledger","Ｓｙｎｔｈｅｔｉｃ Whole Native Ledger","Other report"]
row_cases=row_holds=row_accepted=0
for aa,bb,ap,bp in itertools.product(names,names,["1","2","01"],["1","2","01"]):
 rows=[(aa,ap),(bb,bp)]
 got=len({(compact(a),b) for a,b in rows})==2 and all(v=="1" or v=="2" for a,v in rows)
 expected=(ap in ("1","2") and bp in ("1","2") and (compact(aa)!=compact(bb) or ap!=bp))
 assert got==expected
 row_cases+=1;row_accepted+=int(got);row_holds+=int(not got)
assert compact(names[0])==compact(names[1])
assert (names[0],"1")!=(names[1],"1")
print("raw cutoff locator model",row_cases,row_accepted,row_holds)

patch=subprocess.run(['git','diff','--no-index','--','base/desktop','candidate/desktop'],cwd=r,capture_output=True)
assert patch.returncode==1
p=patch.stdout.replace(b'a/base/desktop/',b'a/desktop/').replace(b'a/candidate/desktop/',b'a/desktop/').replace(b'b/candidate/desktop/',b'b/desktop/')
(r/'candidate.patch').write_bytes(p)
with tempfile.TemporaryDirectory(dir=r) as t:
 d=Path(t)/'tree';shutil.copytree(r/'base',d)
 subprocess.run(['git','apply','--check',str(r/'candidate.patch')],cwd=d,check=True)
 subprocess.run(['git','apply',str(r/'candidate.patch')],cwd=d,check=True)
 for f in (r/'candidate').rglob('*.cs'):assert (d/f.relative_to(r/'candidate')).read_bytes()==f.read_bytes()
dx=lambda p:hashlib.sha1(b'blob '+str(len(p)).encode()+b'\0'+p).hexdigest()
pins={str(f.relative_to(r/'candidate')):dx(f.read_bytes()) for f in (r/'candidate').rglob('*.cs')}
data={'parent':'2c099a90542f3dbd2b29c272ae6f928b2796c4f6','raw_locator_cases':row_cases,'raw_locator_accepted':row_accepted,'raw_locator_held':row_holds,'receipt_model_cases':cases,'accepted':accepted,'held':cases-accepted,'patch_sha256':hashlib.sha256(p).hexdigest(),'blobs':pins,'fixed_blobs':{f.name:dx(f.read_bytes()) for f in (r/'fixed').glob('*.cs')},'CSharp':'NOT_RUN','Windows':'NOT_RUN','product_connection':'NOT_WIRED','external_authenticity':'NOT_VERIFIED'}
(r/'AUTHOR.json').write_text(json.dumps(data,indent=2)+'\n')
print(data)
