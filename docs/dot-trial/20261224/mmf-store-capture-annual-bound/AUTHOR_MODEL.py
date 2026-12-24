"""Source-order and synthetic SQLite differential model; NOT a CLR or MMFReplay run."""
from pathlib import Path
import hashlib, json, copy, sqlite3, subprocess, itertools
root=Path(__file__).resolve().parent
paths=("desktop/Mmf.Core/WorkStore.cs","desktop/Mmf.Core/ExternalStore.cs","desktop/Mmf.Core/InternalStore.cs")
pins={
"desktop/Mmf.Core/WorkStore.cs":("66c3b9dcc096c9bc6c28d2e1486bb879beefa063","e7d19788e88e837077a3c91ea0845c047db4ccc9"),
"desktop/Mmf.Core/ExternalStore.cs":("e766e56af86a666ce6250291254c6bd8facf49af","f0f11657168a65b75584cbd95dbb1a81186b6122"),
"desktop/Mmf.Core/InternalStore.cs":("9dd529e72736bc3b3bb62a9fd009ad261ebe1ba8","07e9bd3384d3d0621c717ef44004a0e6eb1f5385"),
"desktop/Mmf.Tests/Program.cs":("b19d03e71ef6c2d4dbf721b6feb551b801f44331","64823c38941333c8dffc9e9267e77abcf421368c"),
"desktop/Mmf.Tests/WorkStoreCaptureFixture.cs":(None,"99afa6cc9b46c4873e56340a34816b36d8970d37"),
}
def blob(p):
    b=p.read_bytes();return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
for path,(old,new) in pins.items():
    if old is not None:assert blob(root/'base'/path)==old
    assert blob(root/'candidate'/path)==new
def block(s,start,end):return s[s.index(start):s.index(end,s.index(start))]
for path,sig in zip(paths,('public SavedWork Save(','public SavedExternal SaveExternal(','public SavedWork SaveInternal(')):
    old=(root/'base'/path).read_text();new=(root/'candidate'/path).read_text()
    old_save=block(old,sig,'public IReadOnlyList<');new_save=block(new,sig,'public IReadOnlyList<')
    assert old_save.index('snapshot.Replay()') < old_save.index('JsonSerializer.SerializeToUtf8Bytes(snapshot)') < old_save.index('using var db=Open()')
    assert new_save.index('CapturePayload(snapshot') < new_save.index('snapshot=captured;') < new_save.index('snapshot.Replay()') < new_save.index('using var db=Open()')
    assert new_save.count('CapturePayload(')==1 and 'SerializeToUtf8Bytes' not in new_save
    assert 'SHA256.HashData(payload)' in new_save and 'SqliteType.Blob).Value=payload' in new_save
    assert old_save[old_save.index('var item='):]==new_save[new_save.index('var item='):]
    assert old[old.index('public IReadOnlyList<',old.index(sig)):]==new[new.index('public IReadOnlyList<',new.index(sig)):]
    if path.endswith('/WorkStore.cs'):
        assert new_save.index('snapshot.Replay()')<new_save.index('AnnualContinuation.Verify(Load(parent,snapshot.CustomerCode),snapshot)')<new_save.index('var item=')
        capture=block(new,'static (byte[] Payload,T Snapshot) CapturePayload','public SavedWork Save(')
        assert capture.count('JsonSerializer.SerializeToUtf8Bytes(value)')==1
        assert capture.index('SerializeToUtf8Bytes')<capture.index('payload.Length>MaxPayload')<capture.index('Deserialize<T>(payload)')<capture.index('return (payload,captured)')
        assert 'const int MaxPayload=40_000_000;' in new
for t in ('Ordinary(snapshot)','Parent(oldSnapshot,child,changed)','External(extSnapshot)','Internal(moveSnapshot)'):
    assert (root/'candidate/desktop/Mmf.Tests/Program.cs').read_text().count('WorkStoreCaptureFixture.'+t)==1

def encode(x):return json.dumps(x,sort_keys=True,separators=(',',':')).encode()
def meta(x):
    return (x['customer'],x['start'],x['end'],len(x['audit']))
def replay(x,kind):
    # Intentionally small independent model: valid opening, ledger quantity/cost
    # and equal replay evidence. This is not the financial C# algorithm.
    if x['customer']!='SYN' or not 0<=x['opening'] or x['start']>x['end']:raise ValueError('bad capture')
    q=x['opening'];audit=[]
    for delta in x['rows']:
        q+=delta
        if q<0:raise ValueError('quantity')
        audit.append(q)
    if audit!=x['audit']:raise ValueError('replay mismatch')
    return meta(x)
def parent_check(x,kind):
    if kind=='Ordinary' and x.get('parent') and x['opening']!=10:raise ValueError('prior opening mismatch')
def run(kind,version,live,capture,meta_after,limit=100000):
    with sqlite3.connect(':memory:') as db:
        db.execute('CREATE TABLE history(customer TEXT, start INTEGER,end INTEGER,trade_count INTEGER,payload BLOB,digest TEXT)')
        try:
            if version=='old':
                derived=replay(live,kind);parent_check(live,kind)
                payload=encode(capture)
                if len(payload)>limit:raise ValueError('size')
                # ordinary metadata from live object; native external metadata from computed replay.
                # internal uses replay dates and caller detail array count.
                if kind=='External':sqlmeta=derived
                elif kind=='Internal':sqlmeta=derived[:3]+(len(meta_after['audit']),)
                else:sqlmeta=meta(meta_after)
            else:
                payload=encode(capture)
                if len(payload)>limit:raise ValueError('size')
                snap=json.loads(payload)
                sqlmeta=replay(snap,kind);parent_check(snap,kind)
            db.execute('INSERT INTO history VALUES (?,?,?,?,?,?)',sqlmeta+(payload,hashlib.sha256(payload).hexdigest()))
            db.commit()
        except ValueError:
            assert db.execute('SELECT COUNT(*) FROM history').fetchone()[0]==0
            return 'REJECT',None
        row=db.execute('SELECT * FROM history').fetchone();assert row[5]==hashlib.sha256(row[4]).hexdigest()
        try:
            stored=json.loads(row[4]);got=replay(stored,kind);parent_check(stored,kind)
            if got!=row[:4]:raise ValueError('metadata')
            return 'LOAD_OK',row
        except ValueError:return 'INSERTED_UNREADABLE',row

base={'customer':'SYN','start':1,'end':5,'opening':10,'rows':[2,-1],'audit':[12,11],'parent':True}
counts={};old_bad=0;new_bad=0;normal=0;both=0;variant=0
for kind,n,delta,mode in itertools.product(('Ordinary','External','Internal'),range(1,17),(-1,1,4),
    ('stable','captured_empty_bad','captured_audit_bad','captured_good_meta_bad','reverse_good','parent_inconsistent','alternate_valid')):
    old=copy.deepcopy(base);old['rows']=[delta]*n;old['opening']=100 if kind!='Ordinary' else 10
    if kind!='Ordinary':old['parent']=False
    if old['opening']+n*delta<0:continue
    old['audit']=[old['opening']+delta*i for i in range(1,n+1)]
    cap=copy.deepcopy(old);after=copy.deepcopy(old)
    if mode=='captured_empty_bad':cap['rows']=[]
    elif mode=='captured_audit_bad':cap['audit']=[999]*n
    elif mode=='captured_good_meta_bad':
        cap['rows'].append(2);cap['audit'].append(cap['audit'][-1]+2)
    elif mode=='reverse_good':old['rows']=[];after=copy.deepcopy(cap)
    elif mode=='parent_inconsistent':
        cap['opening']+=1;cap['audit']=[a+1 for a in cap['audit']]
        if kind!='Ordinary':continue
    elif mode=='alternate_valid':
        cap['rows']=[d+1 for d in cap['rows']];cap['audit']=[cap['opening']+(delta+1)*i for i in range(1,n+1)]
    a,ar=run(kind,'old',old,cap,after);b,br=run(kind,'new',old,cap,after)
    counts[(kind,mode,a,b)]=counts.get((kind,mode,a,b),0)+1
    old_bad+=a=='INSERTED_UNREADABLE';new_bad+=b=='INSERTED_UNREADABLE'
    if mode=='stable':
        assert a==b=='LOAD_OK' and ar==br;normal+=1
    if mode in ('captured_empty_bad','captured_audit_bad','parent_inconsistent','captured_good_meta_bad'):
        assert a=='INSERTED_UNREADABLE' and (b=='REJECT' if mode!='captured_good_meta_bad' else b=='LOAD_OK')
        variant+=1
    if mode in ('reverse_good','alternate_valid'):
        assert b=='LOAD_OK'
    if a==b=='LOAD_OK':both+=1
assert new_bad==0
# Bounded toy capacity comparison; production numeric 40MB was source-checked.
p=encode(base)
for kind,off in itertools.product(('Ordinary','External','Internal'),(-1,0,1)):
    a,ar=run(kind,'old',base,base,base,len(p)+off);b,br=run(kind,'new',base,base,base,len(p)+off)
    assert a==b==('REJECT' if off==-1 else 'LOAD_OK') and ar==br
out={'scope':'SOURCE_ORDER + INDEPENDENT_SYNTHETIC_SQLITE_MODEL_ONLY; C# NOT_RUN',
    'base':'6ab3a954bfd96aeaab406061f85958a28fd12ca1','pins':pins,
    'cases':sum(counts.values()),'stable_bytes_metadata_digest_equal':normal,
    'old_inserted_unreadable':old_bad,'new_inserted_unreadable':new_bad,
    'discriminating_variants':variant,'both_load_ok':both,'toy_capacity_bound_cases':9,
    'rows':[{'kind':k[0],'mode':k[1],'old':k[2],'new':k[3],'count':v} for k,v in sorted(counts.items())]}
(root/'AUTHOR_RESULT.json').write_text(json.dumps(out,indent=2)+'\n')
print(json.dumps({k:v for k,v in out.items() if k not in ('rows','pins')},indent=2))
