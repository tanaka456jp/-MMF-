# Independent synthetic replay contract model. Not CLR or actual WorkStore execution.
from itertools import product
from collections import Counter
import hashlib, json, sqlite3

# (day, currency, tts, ttb, ttm)
a=(1,'USD',151,149,150); b=(2,'USD',161,159,160)
entries=(a,b,(3,'USD',171,169,170),(1,'AUD',101,99,100),
         (1,'USD',152,149,150),(1,'USD',0,149,150))
# Trade mode p uses public, m explicit manual (same key may be public on a sibling), k original yen.
cases=[(),((1,'USD','p'),),((1,'USD','m'),),((1,'USD','k'),),
       ((1,'JPY','p'),),((1,'USD','p'),(1,'USD','m')),
       ((1,'USD','p'),(2,'USD','p')),((1,'USD','k'),(2,'USD','p')),
       ((1,'USD','m'),(2,'USD','k')),((1,'USD','p'),(1,'USD','p'))]
conn=sqlite3.connect(':memory:');conn.execute('create table history(v int, trades text, quotes text, digest text)')
counts=Counter()
def old_resolve(trades,quotes):
    d={}
    for q in quotes:
        key=q[:2]
        if min(q[2:])<=0 or not q[2]>=q[4]>=q[3] or key in d and d[key]!=q:return None
        d[key]=q
    result=[]
    for t in trades:
        key=t[:2]
        if t[2]=='k':result.append(700)
        elif t[1]=='JPY':result.append(1)
        elif t[2]=='m':result.append(145)
        elif key in d:result.append(d[key][3])
        else:return None
    return tuple(result)
def expected(trades,quotes):
    keycounts=Counter(q[:2] for q in quotes)
    public={t[:2] for t in trades if t[2]=='p' and t[1]!='JPY'}
    return all(n==1 for n in keycounts.values()) and set(keycounts)==public
for version,trades in product(range(1,8),cases):
    baseline=old_resolve(trades,[q for q in (a,b) if q[:2] in {t[:2] for t in trades if t[2]=='p' and t[1]!='JPY'}])
    for length in range(5):
        for quotes in product(entries,repeat=length):
            old=old_resolve(trades,quotes)==baseline
            required={t[:2] for t in trades if t[2]=='p' and t[1]!='JPY'}
            new=old and len(quotes)==len(required) and {q[:2] for q in quotes}==required
            assert new==(old and expected(trades,quotes))
            counts['total']+=1
            counts['normal' if new else 'old_false' if old else 'prior_hold']+=1
            # Retain read-only historical payload: model validation never rewrites body or digest.
            if old and not new and counts['old_false']%103==0:
                payload=json.dumps([trades,quotes],separators=(',',':'))
                h=hashlib.sha256(payload.encode()).hexdigest()
                conn.execute('insert into history values(?,?,?,?)',(version,json.dumps(trades),payload,h))
for v,t,p,h in conn.execute('select * from history'):
    assert hashlib.sha256(p.encode()).hexdigest()==h
    pairs,quotes=json.loads(p);trades=tuple(tuple(x) for x in pairs);quotes=tuple(tuple(x) for x in quotes)
    assert not expected(trades,quotes)
print(dict(counts), 'digest-consistent damaged payload samples retained',conn.execute('select count(*) from history').fetchone()[0])
