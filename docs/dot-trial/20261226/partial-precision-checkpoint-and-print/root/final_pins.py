from pathlib import Path
import json,difflib,hashlib
r=Path(__file__).resolve().parent;prior=r/'../../mmf-20261226-1105/root'
def h(k,b):return hashlib.sha1(k.encode()+b' '+str(len(b)).encode()+b'\0'+b).hexdigest()
def patch(a,b,paths,dest):
    out=[]
    for p in sorted(paths):
        f=a/p;g=b/p;before=f.read_bytes() if f.exists() else b'';after=g.read_bytes()
        out.extend(difflib.unified_diff(before.decode('utf-8').splitlines(keepends=True),after.decode('utf-8').splitlines(keepends=True),fromfile='a/'+p if f.exists() else '/dev/null',tofile='b/'+p))
    dest.write_text(''.join(out),encoding='utf-8',newline='')
def treeid(files):
    d={}
    for p,(m,o) in files.items():
        q=d
        for n in p.split('/')[:-1]:q=q.setdefault(n,{})
        q[p.split('/')[-1]]=(m,o)
    def rec(q):
        rows=[]
        for n,v in q.items():
            z=isinstance(v,dict);m,o=('40000',rec(v)) if z else v
            rows.append((n.encode()+(b'/' if z else b''),m.encode()+b' '+n.encode()+b'\0'+bytes.fromhex(o)))
        return h('tree',b''.join(v for _,v in sorted(rows)))
    return rec(d)
t={p:[m,o] for p,m,o in json.loads((prior/'official_tree.json').read_text())}
assert treeid(t)=='06d3aa18c1a9f9b0b048ac08029f175349fb91ff'
paths={p for p,_,_ in json.loads((prior/'CANDIDATE_PINS_V3.json').read_text())['base_paths']}|{'desktop/Mmf.Core/NativeLedger.cs','desktop/Mmf.Tests/PrintFixture.cs'}
bc=r/'combined-bc';a=r/'official-base';out=[]
for p in sorted(paths):
    old=t.get(p,['100644',None]);f=a/p;g=bc/p
    assert (old[1] and f.exists() and h('blob',f.read_bytes())==old[1]) or (not old[1] and not f.exists()),p
    v=h('blob',g.read_bytes());t[p]=[old[0],v];out.append([p,old[1],v])
bc_tree=treeid(t)
patch(a,bc,paths,r/'OPTIONAL_BC_FINAL.patch')
(r/'OPTIONAL_BC_FINAL_PINS.json').write_text(json.dumps({'official_base':'4ea8022','candidate_tree':bc_tree,'paths':out,'native':'NOT_RUN'},indent=2)+'\n')
# Optional A V2 on BC, after B & C, not selected; original Ledger exists in exact official fixed tree.
ledger='desktop/Mmf.Core/Ledger.cs';program='desktop/Mmf.Tests/Program.cs'
src=r/'a-v2-base'
src.mkdir(exist_ok=True)
import shutil
for p in (ledger,program):
    q=src/p;q.parent.mkdir(parents=True,exist_ok=True)
    shutil.copyfile((r/'../a/v2/base1/Ledger.cs') if p==ledger else bc/p,q)
assert h('blob',(src/ledger).read_bytes())=='8659be8e73ea2197b94ec32e79cc089bb2764d55'
oldA=t[program][1]
newA=r/'review-a-v2';patch(src,newA,[ledger,program],r/'A_V2_NATIVE_FIXTURE_FINAL.patch')
for p in (ledger,program):t[p]=[t[p][0],h('blob',(newA/p).read_bytes())]
(r/'OPTIONAL_A_FINAL_PINS.json').write_text(json.dumps({'parent_bc_tree':bc_tree,'candidate_tree':treeid(t),'paths':[[ledger,'8659be8e73ea2197b94ec32e79cc089bb2764d55',t[ledger][1]],[program,oldA,t[program][1]]],'native':'NOT_RUN','review_only':True},indent=2)+'\n')
# Actual dedicated B product + test change only; do not modify arithmetic/print product.
ded=r/'ded-base'
for p,f in [('desktop/Mmf.Core/NativeLedger.cs',r/'../b/NativeLedger.before.cs'),(program,r/'../../mmf-native-handoff-20261225-1605/a/desktop/Mmf.Tests/Program.cs')]:
    q=ded/p;q.parent.mkdir(parents=True,exist_ok=True);shutil.copyfile(f,q)
patch(ded,r/'dedicated',['desktop/Mmf.Core/NativeLedger.cs',program],r/'B_DEDICATED_FINAL.patch')
print('BC',bc_tree,'A optional',treeid(t))
