import hashlib,itertools,json,os,re,sqlite3,tempfile
from pathlib import Path,PureWindowsPath as Win
from collections import Counter
root=Path(__file__).resolve().parent.parent
src=root/'mmf-single-db-multi-20261224'
prior=root/'mmf-multi-intake-20261224-1105/candidate/desktop'
def read(path,pin):
 b=path.read_bytes(); assert hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()==pin; return b.decode()
base=read(src/'base/desktop/Mmf.Core/FxMultipleTransferIntake.cs','026908dd6ca3b20c25c3354f487a3d4385c11b8c')
new=read(src/'candidate/desktop/Mmf.Core/FxMultipleTransferIntake.cs','8dc7cc7fda81d72711f0a66d15cb521a72a9ccec')
fixture=read(src/'candidate/desktop/Mmf.Tests/FxMultipleTransferIntakeTests.cs','318492281585287e2d306bd894f8123e6f6c2d19')
read(src/'base/desktop/Mmf.Tests/FxMultipleTransferIntakeTests.cs','fd3e2fcc7b646352e2fae3532874bc288da52082')
ws=read(prior/'Mmf.Core/WorkStore.cs','66c3b9dcc096c9bc6c28d2e1486bb879beefa063')
single=read(prior/'Mmf.Core/FxSingleTransferIntake.cs','eb3e256a160558bc8d925066b21a4009f458d73a')
store=read(root/'mmf-pinned-capture-20261224/old_ManualFxReviewStore.cs','c0afdafd810d995d0654f547399615e0dfd0bbc4')
mixed=read(prior/'Mmf.Core/FxMixedProductPeriod.cs','6a76ab32e0a10e6966051ed305060a8036b22eea')
caller=read(prior/'Mmf.Tests/FxMixedProductPeriodTests.cs','53cc8f0d1a00068c8aafad14e5c1b84a8a33dd6a')
assert hashlib.sha256((src/'candidate.patch').read_bytes()).hexdigest()=='08fd52e0b4db7ba2098c8ababfc398a8e1034d4929a474b41d03699d5f0ce939'
assert 'this.path=Path.GetFullPath(path)' in ws and 'path=name;this.memoryConnectionString=memoryConnectionString' in ws
assert 'HashSet<string>(StringComparer.OrdinalIgnoreCase)' in new and 'memoryConnectionString==null&&selectedPaths.Add(path)' in new
assert 'Receipt(t,out var head,out var id)&&heads.Add(head!)&&moves.Remove(id' in new
assert 'public sealed record FxReviewCursor(int Revision,string Digest)' in store
assert 'a[0]!=rev.ToString(CultureInfo.InvariantCulture)' in single and 'a[1].Length!=64' in single and "or >= 'A' and <= 'F'" in single
assert 'snapshot.Active.Count==1&&snapshot.Active.ContainsKey(z.ActiveId)' in mixed and 'z.TransferOriginal,true,z.PinnedHead).Head==z.PinnedHead' in mixed
for s in [base,new]:
 assert s.index('var (x,slices)=Prepare(input)')<s.index('foreach(var z in slices)z.Store.AcquireFxReferenceRead')<s.index('return FxMixedPeriodPreview.FromOriginals')
assert base[base.index('    public static FxMixedPeriodPreview ReadVerified'):base.index('public sealed partial class WorkStore')]==new[new.index('    public static FxMixedPeriodPreview ReadVerified'):new.index('public sealed partial class WorkStore')]
assert base[base.index('    internal void AcquireFxReferenceRead'):]==new[new.index('    internal void AcquireFxReferenceRead'):]
assert 'var left=Add("first.db"' in caller and 'var right=Add("second.db"' in caller
assert all(s in fixture for s in ['Store=a.Store','"FIRST.DB"','ExternalPin=a.Transfer.ExternalPin','"not-an-opened-journal"'])
# Compare a mathematical pairwise identity specification to streaming set semantics.
# ASCII absolute paths only: no pretend equivalence to Win32 file identity.
import ntpath
def canonical(s): return ntpath.normpath(s).upper()
ref={'a':(1,'A'*64),'b':(1,'B'*64),'c':(2,'A'*64)}
def row(k):return (k, 'C:/docs/'+str(k)+'/e.db',ref[chr(96+k)],True)
def alg(v):
 ps=set();rs=set();ids=set()
 for i,path,receipt,filebacked in v:
  if not filebacked or canonical(path) in ps or receipt in rs or i in ids:return False
  ps.add(canonical(path));rs.add(receipt);ids.add(i)
 return ids=={1,2,3}
def oracle(v):
 return all(x[3] for x in v) and sorted(x[0] for x in v)==[1,2,3] and all(canonical(a[1])!=canonical(b[1]) and a[2]!=b[2] for a,b in itertools.combinations(v,2))
counts=Counter()
valid=[row(k) for k in (1,2,3)]
for shuffled in itertools.permutations(valid):
 for k,path,r,fb in itertools.product((0,1,2,3,4),('C:/docs/1/e.db','C:/docs/1/../2/e.db','c:/DOCS/2/./e.db','C:/docs/3/e.db','D:/docs/1/e.db'),ref.values(),(True,False)):
  triple=(*shuffled[:2],(k,path,r,fb));out=alg(triple);assert out==oracle(triple);counts['accepted' if out else 'refused']+=1
# Execute actual SQL literals in isolated in-memory SQLite (not C#).
ddl=re.search(r'const string FxHeadSql="([^"]+)',store)[1]
sql=re.search(r'"(INSERT INTO fx_review_head_v1\(customer,code,ledger,revision,digest\)[^"]+)"',store)[1]
with sqlite3.connect(':memory:') as db:
 db.execute(ddl)
 def attempt(ledger,r,d,pr,pd):
  return db.execute(sql,dict(u='synthetic',c='BOND',l=ledger,r=r,d=d,pr=pr,pd=pd)).rowcount
 assert attempt('A',1,'1',0,'')==1
 for rev in range(1,128):
  for ledger,pr,pd in itertools.product(('A','B'),(rev-1,rev),(str(rev),'wrong')):
   if (ledger,pr,pd)==('A',rev,str(rev)):continue
   assert not attempt(ledger,rev+1,str(rev+1),pr,pd);counts['CAS_rejected']+=1
  assert attempt('A',rev+1,str(rev+1),rev,str(rev))==1;counts['CAS_advanced']+=1
# Counterexample to "distinct path => distinct physical file": Linux hard links ONLY,
# simulates separate path strings and a distinct claimed pin. No real customer source.
with tempfile.TemporaryDirectory() as td:
 a,b=(Path(td)/i for i in ('a','b'));a.write_bytes(b'synthetic');os.link(a,b);assert not a==b and a.samefile(b)
 assert alg([(1,str(a),ref['a'],True),(2,str(b),ref['b'],True),valid[2]])
counts['physical_identity_not_proved']=1
print(json.dumps(dict(counts),sort_keys=True))
