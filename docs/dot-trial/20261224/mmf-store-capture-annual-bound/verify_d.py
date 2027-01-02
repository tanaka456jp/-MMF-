"""Independent semantic model for exact captured payload and loader parity.
Real sqlite3 synthetic data only; not .NET serializer/replay."""
from itertools import product
from collections import Counter
from pathlib import Path
from dataclasses import dataclass
import sqlite3,hashlib,json
root=Path(__file__).parent
def payload(v):return json.dumps(v,separators=(',',':'),ensure_ascii=False).encode()
def digest(b):return hashlib.sha256(b).hexdigest()
def decode(b):return json.loads(b)
def replay(x):
 # Model only invariant of stored native replays: raw data and calculated
 # result must agree, normalized customer and metadata typed.
 if type(x)!=dict or set(x)!=set(('customer','start','end','raw','result')):raise ValueError
 if x['customer']!='SYN' or x['start']>x['end']:raise ValueError
 if not all(type(a)==int for a in x['raw']+x['result']):raise ValueError
 # deterministic reference result representing actual Replay
 if [x*2 for x in x['raw']]!=x['result']:raise ValueError
 return (x['customer'],x['start'],x['end'],len(x['result']))
def write(db,route,meta,b):
 db.execute("insert into saved(route,customer,start,end,n,body,sha) values(?,?,?,?,?,?,?)",(route,*meta,b,digest(b)))
def load_one(db,route):
 m=db.execute("select customer,start,end,n,body,sha from saved where route=?",(route,)).fetchone()
 if m is None:raise ValueError
 if digest(m[4])!=m[5]:raise ValueError
 if replay(decode(m[4]))!=tuple(m[:4]):raise ValueError
 return True
def accepted(db,route):
 try:return load_one(db,route)
 except (ValueError,TypeError,KeyError):return False
def base(n):
 return dict(customer='SYN',start=1,end=2,raw=list(range(n)),result=[2*j for j in range(n)])
stats=Counter()
# Previous implementation modeled as separate views: source replay, bytes
# serialized later, metadata from original object or old replay.
for route,replay_n,serialize_n,metadata_n,bad_flags,client_mut,range_mut in product(
 ['ordinary','external','internal'],range(0,5),range(0,5),range(0,5),[0,1],[0,1],[0,1]):
 db=sqlite3.connect(':memory:')
 db.execute("create table saved(route,customer,start,end,n,body,sha)")
 # Valid source during original Replay.
 orig=base(replay_n);old_meta=replay(orig)
 saved=base(serialize_n)
 if bad_flags:saved['result']=saved['result']+[99]
 if client_mut:saved['customer']='OTHER'
 if range_mut:saved['end']=0
 b=payload(saved)
 # For ordinary/internal metadata read original collection length, external
 # prior validated result length; model both.
 meta=old_meta[:3]+((metadata_n if route!='external' else replay_n),)
 write(db,route,meta,b)
 oldok=accepted(db,route)
 if not oldok:stats['old_persisted_unloadable']+=1
 db.execute('delete from saved')
 try:
  m=replay(decode(b));write(db,route,m,b);stats['new_saved']+=1
  assert accepted(db,route)
 except (ValueError,TypeError,KeyError):
  assert db.execute('select count(*) from saved').fetchone()[0]==0
  stats['new_rejected_before_write']+=1
 stats['route_cases']+=1
 db.close()
# Parent length and cycle check. Existing Load limit 100 remains; new Save
# must count new child, so parent verify limit is 99.
def walk(edges,head,limit):
 seen={head}
 while head in edges:
  head=edges[head]
  if head in seen:return False
  seen.add(head)
  if len(seen)>limit:return False
 return True
for n,cycle in product(range(1,132),[0,1]):
 edges={j:j-1 for j in range(1,n)}
 if cycle:edges[0]=n-1
 expected=(not cycle and n<=100)
 assert walk(edges,n-1,100)==expected
 incoming=walk(edges,n-1,99)
 with_child=dict(edges);with_child[n]=n-1
 assert incoming==walk(with_child,n,100)
 if not cycle and n==99:assert incoming and walk(with_child,n,100)
 if not cycle and n==100:assert expected and not incoming
 stats['parent_cases']+=1
print(dict(stats))
(root/'MODEL.json').write_text(json.dumps(stats,indent=2)+'\n')
# Fixed candidate source review plus cold replay of exactly the six changed files.
import subprocess,shutil,tempfile
src=root.parent/'mmf-store-capture-root-20261224/combined/desktop'
old=root.parent/'mmf-save-detach-20261224/base/desktop'
names=['Mmf.Core/WorkStore.cs','Mmf.Core/ExternalStore.cs','Mmf.Core/InternalStore.cs','Mmf.Tests/Program.cs','Mmf.Tests/WorkStoreCaptureFixture.cs','Mmf.Tests/WorkStoreAnnualBoundTests.cs']
def blob(data):return hashlib.sha1(f'blob {len(data)}\0'.encode()+data).hexdigest()
pins={n:blob((src/n).read_bytes()) for n in names}
want=['5dbb0bf2c31f406c57e13b14d006412ba8148e0b','f0f11657168a65b75584cbd95dbb1a81186b6122','07e9bd3384d3d0621c717ef44004a0e6eb1f5385','b3731bf243161c1e08ed7b3f9ff5c28463037652','99afa6cc9b46c4873e56340a34816b36d8970d37','4be1a48f7052786437d279cae2c004935aacb909']
assert all(pins[n].startswith(v) for n,v in zip(names,want)),pins
assert blob((old/names[0]).read_bytes())=='66c3b9dcc096c9bc6c28d2e1486bb879beefa063'
for other in ['Mmf.Core/InternalHistory.cs','Mmf.Core/ExternalHistory.cs','Mmf.Core/SpecialAnnualStore.cs']:
 assert (old/other).read_bytes()==(src/other).read_bytes()
# Only capture placement changes in all three Save methods, existing SQL bindings and
# exact payload/hash/metadata semantics retained. Loaders use same generic type.
work=(src/names[0]).read_text();base=(old/names[0]).read_text()
helper=work.split('static (byte[] Payload,T Snapshot) CapturePayload<T>',1)[1].split('public SavedWork Save(',1)[0]
assert helper.index('JsonSerializer.SerializeToUtf8Bytes(value)')<helper.index('if(payload.Length>MaxPayload)')<helper.index('JsonSerializer.Deserialize<T>(payload)')<helper.index('return (payload,captured)')
for n,method,loadmethod,typ in [(names[0],'Save','LoadOne','WorkSnapshot'),(names[1],'SaveExternal','LoadExternal','ExternalSnapshot'),(names[2],'SaveInternal','LoadInternal','InternalSnapshot')]:
 new=(src/n).read_text();prior=(old/n).read_text()
 section=new.split(' '+method+'('+typ+' snapshot)',1)[1].split('    public IReadOnlyList',1)[0]
 assert section.index('CapturePayload(snapshot,')<section.index('snapshot=captured;')<section.index('snapshot.Replay()')<section.index('using var db=Open()')
 assert 'JsonSerializer.SerializeToUtf8Bytes(snapshot)' not in section and 'Value=payload' in section and 'SHA256.HashData(payload)' in section
 prev=prior.split(' '+method+'('+typ+' snapshot)',1)[1].split('    public IReadOnlyList',1)[0]
 assert section.split('var item=',1)[1]==prev.split('var item=',1)[1]
 # Loader body stays byte-equivalent for all 3; WorkStore.LoadOne is private,
 # public max-limit wrapper changes separately.
 marker=(' '+loadmethod+'(Guid id,string customer)')
 assert new.split(marker,1)[1]==prior.split(marker,1)[1]
 assert 'JsonSerializer.Deserialize<'+typ+'>(bytes)' in new
 assert 'SHA256.HashData(bytes)' in new
assert 'const int MaxAnnualChain=100;' in work and 'LoadChain(id,customer,MaxAnnualChain)' in work and 'LoadChain(parent,snapshot.CustomerCode,MaxAnnualChain-1)' in work
assert '!seen.Add(parent)||seen.Count>maximum' in work and 'AnnualContinuation.Verify(prior,current)' in work
# Fixture registration and valid/rejected capture routes.
prog=(src/names[3]).read_text();fixt=(src/names[4]).read_text();ann=(src/names[5]).read_text()
for x in ['WorkStoreCaptureFixture.Ordinary(snapshot);','WorkStoreCaptureFixture.External(extSnapshot);','WorkStoreCaptureFixture.Internal(moveSnapshot);','WorkStoreAnnualBoundTests.Run(Check);','WorkStoreCaptureFixture.Parent(oldSnapshot,child,changed);']:assert x in prog
for x in ['new StackTrace().GetFrames().Any','typeof(JsonSerializer).Assembly','CaptureReads>0&&split.LiveReads==0','reverse.CaptureReads>0&&reverse.LiveReads==0','!File.Exists(path)','SHA256.HashData(expected)','Mode=SqliteOpenMode.ReadOnly','SequenceEqual(expected)']:assert x in fixt
assert fixt.count('VerifyBytes(path,')==3
assert 'new SplitView<Trade>(valid,[])' in fixt and fixt.count('new SplitView<NativeTrade>(valid,[])')==2
for x in ['()=>Array.Copy(altered.Openings,openings,openings.Length)','_=captured.Replay();','AnnualContinuation.Verify(prior,captured)','annual captured parent mismatch does not change existing history','annual valid parent and child still roundtrip']:assert x in fixt
for x in ['NoTradeYear=year,ExplicitOpeningQuantity=true','store.Save(Year(1900,null))','year<=1998','store.List().Count==99','store.Save(Year(1999,cursor))','store.List().Count==100','store.Save(Year(2000,hundred.Id))','store.List().SequenceEqual(before)']:assert x in ann
# Cold replay: use exact source directory as baseline, produce patch only in
# review dir. Unchanged files above verified separately.
with tempfile.TemporaryDirectory(dir=root) as d:
 stage=Path(d);shutil.copytree(old,stage/'base/desktop')
 shutil.copytree(old,stage/'candidate/desktop')
 for n in names:
  dest=stage/'candidate/desktop'/n;dest.parent.mkdir(parents=True,exist_ok=True);shutil.copy2(src/n,dest)
 result=subprocess.run(['git','diff','--no-index','--','base/desktop','candidate/desktop'],cwd=stage,capture_output=True)
 assert result.returncode==1
 patch=result.stdout.replace(b'a/base/desktop/',b'a/desktop/').replace(b'b/candidate/desktop/',b'b/desktop/').replace(b'a/candidate/desktop/',b'a/desktop/')
 out=root/'INDEPENDENT_REPLAY.patch';out.write_bytes(patch)
 subprocess.run(['git','apply','--check',out.resolve()],cwd=stage/'base',check=True);subprocess.run(['git','apply',out.resolve()],cwd=stage/'base',check=True)
 for n in names:assert (stage/'base/desktop'/n).read_bytes()==(src/n).read_bytes()
evidence=dict(review='REVIEWED_LIMITED_CAPTURE_AND_ANNUAL_BOUND',fixed_parent='6ab3a954bfd96aeaab406061f85958a28fd12ca1',pins=pins,independent_patch_sha256=hashlib.sha256(patch).hexdigest(),model_counts=dict(stats),reviewed_scope='All three Save APIs use exact serialized bytes deserialized to concrete Load-compatible type; replay and parent validation from detached snapshot before insertion; metadata and SHA tied to same capture. Ordinary new parent chain max99, existing Load max100, same cycle handling. Source fixture definitions assessed, not executed.',limitations=['Actual C#/.NET JsonSerializer and SQLite provider fixtures NOT_RUN','Serializer-stack and property-order fault-injection source checked; actual JIT/runtime behavior not proven; fixture explicitly probes captured parent state','No atomic synchronized multi-collection capture/authentication or hostile DB write protection','MaxPayload enforced after serialization as prior code; no bounded allocation/portable canonical guarantee','Other saves (manual transfer receipts/special annual) unchanged; no PC, Windows, actual data or external writes'])
(root/'D_FINAL.json').write_text(json.dumps(evidence,indent=2)+'\n');print(json.dumps(evidence))
