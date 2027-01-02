import sqlite3, tempfile, json
from pathlib import Path
from itertools import product
from datetime import date
ROOT=Path(__file__).parent
A=ROOT.parent/'mmf-jan2-1705-a'
for ref,sha in [('dedicated','ee9144c5'),('formal','69f6922e')]:
    src=(A/ref/'desktop/Mmf.Core/Scope.cs').read_text()
    assert 'selection.Start<=reference.LastCheckpoint && selection.End<=reference.LastCheckpoint' in src
def check(db,keys,start,end,strong):
    rows=db.execute('SELECT k,day,delta FROM trades ORDER BY day').fetchall()
    refs={k:(day,q,zero) for k,day,q,zero in db.execute('SELECT k,day,q,zero FROM refs')}
    if not keys or start>end or start<min(x[1] for x in rows) or end>max(x[1] for x in rows):return 'SELECT_HOLD'
    selected=[x for x in rows if x[0] in keys and start<=x[1]<=end]
    if not selected and any(x[0] in keys for x in rows):return 'SELECT_HOLD'
    req={}
    for k in keys:
        if k not in refs: req[k]=None;continue
        day,q,zero=refs[k]
        eligibility=start<=day and (not strong or end<=day)
        if zero:
            eligibility=eligibility and start[:4]==str(zero)==end[:4]
        else:
            eligibility=eligibility and start>=min(x[1] for x in rows)
        req[k]=q+sum(x[2] for x in rows if x[0]==k and x[1]<start) if eligibility else None
    return req
counts={}
def tally(label,old,new,expect):
    status=lambda x:'HOLD' if isinstance(x,str) or None in x.values() else 'READY'
    assert (status(old),status(new))==expect,(label,old,new)
    if expect[0]==expect[1]:assert old==new
    counts[label]=counts.get(label,0)+1
with tempfile.TemporaryDirectory() as temp:
    for i,(young,late,init,qty,currency) in enumerate(product(['2026-02-28','2026-03-31','2026-06-30'],['2026-10-31','2026-12-31'],[0,110],[3,17],['USD','JPY'])):
        p=Path(temp)/f'{i}.db'
        with sqlite3.connect(p) as db:
            db.executescript('CREATE TABLE trades(k text, day text, delta integer); CREATE TABLE refs(k text,day text,q integer,zero integer);')
            db.executemany('INSERT INTO trades values(?,?,?)',[('A','2026-01-05',qty),('A',young,qty),('B','2026-01-05',qty),('B',late,qty),('C',late,qty)])
            db.executemany('INSERT INTO refs values(?,?,?,?)',[('A',young,init,None),('B',late,init,None),('Z','2026-12-31',init,2026)])
        persisted=p.read_bytes()
        with sqlite3.connect('file:'+str(p)+'?mode=ro',uri=True) as db:
            for kind,keys,end,expect in [
              ('A-only-unknown-tail',['A'],late,('READY','HOLD')),
              ('A+B-unknown-tail',['A','B'],late,('READY','HOLD')),
              ('A-Z-unknown-tail',['A','Z'],late,('READY','HOLD')),
              ('A-through-exact-cut',['A'],young,('READY','READY')),
              ('A+B-through-cut',['A','B'],young,('READY','READY')),
              ('B-alone-full',['B'],late,('READY','READY')),
              ('B+zero-year',['B','Z'],late,('READY','READY')),
              ('B+missing-reference',['B','C'],late,('HOLD','HOLD')),
            ]:
                old=check(db,keys,'2026-01-05',end,False);new=check(db,keys,'2026-01-05',end,True)
                tally(kind,old,new,expect)
                if kind.startswith('A') and expect[1]=='HOLD':
                    assert old['A']==init and new['A'] is None
                    if 'B' in keys:assert new['B']==old['B']==init
        assert p.read_bytes()==persisted
print(counts,'cases',sum(counts.values()))
(ROOT/'SCOPE_END_MODEL.json').write_text(json.dumps(counts,indent=2))
