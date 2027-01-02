"""Synthetic evidence-join model; does not run C# or certify Windows/Excel."""
from dataclasses import dataclass, replace
from io import BytesIO
from decimal import Decimal as D
from random import Random
from statistics import median
from time import perf_counter_ns
from openpyxl import Workbook, load_workbook

@dataclass(frozen=True)
class Trade:
    security: str
    currency: str
    account: str
    day: int
    kind: str
    qty: D
    foreign: D
    yen: D|None
    rate: D|None
    source: str
    row: int
    @property
    def key(self): return self.source,self.row
@dataclass(frozen=True)
class Rate:
    t: Trade
    kind: str
    value: D|None
    yen: D|None
    evidence: str
    issue: str|None=None
def sample(n,seed):
    rates=[]
    for i in range(n):
        currency=['USD','AUD','JPY','EUR'][i%4]
        typ=['buy','sell','reinvest'][i%3]
        amt=D(i+1)*D('7.2')
        raw=D(i+13) if i%4 in (0,2) else None
        v=None if raw else D('109.125')
        y=raw if raw is not None else amt*v
        t=Trade('SYN',currency,('G','S')[i%2],1+i%20,typ,D((i+21)%31+1),amt,raw,None,'資料'+str(i%7),1+i//7)
        rates.append(Rate(t,('TTB','TTS')[i%2],v,y,'evidence-'+str(i)))
    events=[replace(r.t,yen=r.yen) for r in rates]
    Random(seed).shuffle(events);Random(seed+10).shuffle(rates)
    return events,rates

def old(events,rates):
    out=[]
    for t in events:
        hits=[r for r in rates if r.t.row==t.row and r.t.source==t.source]
        if len(hits)!=1: raise ValueError
        out.append(hits[0])
    return out
def new(events,rates):
    ix={}
    for r in rates:
        if not r.t.source.strip() or r.t.row<=0 or r.issue is not None or r.yen is None or r.yen<=0 or (r.t.yen is not None and r.t.yen!=r.yen) or r.t.key in ix: raise ValueError
        ix[r.t.key]=r
    seen=set()
    for t in events:
        r=ix.get(t.key)
        if t.key in seen or r is None or replace(r.t,yen=r.yen)!=t: raise ValueError
        seen.add(t.key)
    if len(seen)!=len(ix):raise ValueError
    return [ix[t.key] for t in events]
def proj(events,rates,matcher):
    return [(t.source,t.row,t.currency,t.kind,str(t.qty),str(r.yen),str(t.foreign),r.kind,'—' if r.value is None else str(r.value),r.evidence) for t,r in zip(events,matcher(events,rates),strict=True)]
def canonical(rows):
    data=BytesIO();book=Workbook();ws=book.active;ws.append(('原本','行','通貨','区分','数量','円貨','外貨','為替区分','レート','出典'))
    for row in rows:ws.append(row)
    book.save(data);data.seek(0);copy=load_workbook(data,read_only=True);out=list(copy.active.values);copy.close();return out
def ok(fn):
    try:fn();return True
    except ValueError:return False
def main():
    nrows=0;books=0
    for n in (0,1,7,37,211,498):
        for seed in (7,18):
            ev,rs=sample(n,seed)
            a=proj(ev,rs,old);b=proj(ev,rs,new)
            assert a==b and canonical(a)==canonical(b)
            nrows+=n;books+=2
    failures=admit=0
    for seed in range(12):
        ev,rs=sample(9,seed);r=rs[0];t=r.t
        muts=[(ev,rs[1:]),(ev[:-1],rs),(ev,rs+[r]),(ev+[ev[0]],rs)]
        for changes in [{'security':'ALT'},{'currency':'XXX'},{'account':'alt'},{'day':99},{'kind':'alt'},{'qty':t.qty+1},{'foreign':t.foreign+1},{'yen':r.yen+1},{'rate':D(77)},{'source':t.source+' '},{'row':-2}]:
            muts.append((ev,[replace(r,t=replace(t,**changes))]+rs[1:]))
        for changes in [{'yen':None},{'yen':D(0)},{'yen':r.yen+1},{'issue':'unresolved'}]:
            muts.append((ev,[replace(r,**changes)]+rs[1:]))
        for e,rr in muts:
            failures+=1;admit+=ok(lambda:old(e,rr));assert not ok(lambda:new(e,rr))
    print('Synthetic OOXML workbooks / equal projected transaction rows:',books,nrows)
    print('Invalid modeled perturbations rejected / old key-only accepted:',failures,admit)
    for n in (40,200,498,998):
        e,rs=sample(n,34); freq={}
        for fn in (old,new):
            samples=[]
            for _ in range(5):
                start=perf_counter_ns();fn(e,rs);samples.append((perf_counter_ns()-start)/1e6)
            freq[fn.__name__]=round(median(samples),3)
        print('n',n,'old predicate visits',n*n,'new build/check/display visits',3*n,'Python median ms',freq)
if __name__=='__main__': main()
