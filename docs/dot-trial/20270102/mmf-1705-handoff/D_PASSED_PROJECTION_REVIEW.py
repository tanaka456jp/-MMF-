import json
from pathlib import Path
from itertools import permutations,product
from collections import defaultdict
from datetime import date
from decimal import Decimal
ROOT=Path(__file__).parent
passed=(ROOT/'fixed/afa08ff/PrimarySummaryProjection.cs').read_text()
guard=(ROOT/'fixed/f71b75be/PrimarySummaryProjection.cs').read_text()
assert 'item.Date<last.Value' in passed and 'lastRow' not in passed
assert 'x.Fx.Trade.Source,x.Fx.Trade.Row' in guard and 'x.Fx.Trade.Row<lastRow' in guard
assert all('g.Quantity!=general.Quantity' in s and 's.YenCost!=specific.YenCost' in s for s in (passed,guard))
def e(a,d,source,row,q,fc,yc,k='買付'):
    return dict(a=a,d=d,source=source,row=row,bal=[q,fc,yc],k=k)
def attempt(events,expected,strong):
    if any(not '2024-01-01'<=x['d']<='2025-12-31' for x in events):return 'HOLD_RANGE'
    if strong and any(x['a'] not in ('G','S') for x in events):return 'HOLD_ACCOUNT'
    if strong and len({(x['source'],x['row']) for x in events})!=len(events):return 'HOLD_IDENTITY'
    by=defaultdict(list)
    for x in events:by[x['a']].append(x)
    for rows in by.values():
        keys=[(x['d'],x['row']) if strong else x['d'] for x in rows]
        if keys!=sorted(keys):return 'HOLD_LOCAL_ORDER'
    b={'G':[0,0,0],'S':[0,0,0]}
    rows=[];pending=[];year='2024'
    def flush():
        if pending:
            rows.append(('buy',pending[0],pending[-1],sum(z[0] for z in b.values()),b['G'][2]/b['G'][0] if b['G'][0] else None))
            pending.clear()
    for x in sorted(events,key=lambda x:x['d']):
        if x['d'][:4]!=year:
            flush();rows.append(('year',year,b['G'],b['S']));year=x['d'][:4]
        if x['a'] not in b:return 'HOLD_ACCOUNT'
        if x['k']!='買付':flush()
        b[x['a']]=x['bal']
        if x['k']=='買付':pending.append(x['d'])
        else:rows.append((x['k'],x['d'],b['G'],b['S']))
    if b!=expected:return 'HOLD_FINAL'
    flush();rows.append(('end',b['G'],b['S']))
    return rows
def hold(r):return isinstance(r,str) and r.startswith('HOLD')
cases=[]
def run(tag,events,expected,old_should_hold,new_should_hold):
    # Serialized synthetic input, then actual reload; no CLR or parser claims.
    payload=json.dumps(dict(events=events,expected=expected),ensure_ascii=False)
    data=json.loads(payload)
    old=attempt(data['events'],data['expected'],False)
    new=attempt(data['events'],data['expected'],True)
    assert hold(old)==old_should_hold and hold(new)==new_should_hold,(tag,old,new)
    if not old_should_hold and not new_should_hold:assert old==new
    cases.append(dict(tag=tag,events=events,expected=expected,passed_model=old,strong_model=new))
# Fixed real-pass fixture exactly same on both fixed refs.
fixture=[e('G','2024-01-01','SYNBUY',12,300,300,45000), e('G','2025-09-30','SYNSELL',14,200,200,30000,'売却'),e('S','2024-01-01','SYNSPEC',13,50,50,8000)]
run('fixed-fixture',fixture,{'G':[200,200,30000],'S':[50,50,8000]},False,False)
# Direct malformed ReferenceResult API inputs, upstream normal producer already guards uniqueness and sorting.
for qty,cost,row in product([2,7,31],[97,150],[5,18]):
    g1=e('G','2024-06-03','a',row,qty,qty,qty*cost)
    g2=e('G','2024-06-03','a',row+1,2*qty,2*qty,2*qty*cost)
    g3=e('G','2025-01-01','a',row+2,3*qty,3*qty,3*qty*cost)
    s1=e('S','2024-05-01','b',row,qty,qty,qty*cost)
    eend={'G':g3['bal'],'S':s1['bal']}
    run('canonical', [g1,g2,g3,s1],eend,False,False)
    # Same-day inversion, final next-date correct snapshot can mask it.
    run('same-day-invert', [g2,g1,g3,s1],eend,False,True)
    # Exact duplicate event is no net balance change; final guard does not detect it.
    run('same-account-repeat', [g1,g1,g2,g3,s1],eend,False,True)
    run('cross-account-source-row-alias', [g1,g2,g3,dict(s1,source='a',row=row)],eend,False,True)
    run('distinct-source-same-row', [g1,g2,g3,s1],eend,False,False)
    run('cross-day-invert', [g3,g2,g1,s1],eend,True,True)
    run('wrong-final', [g1,g2,s1],eend,True,True)
    run('unknown-account', [g1,g2,g3,dict(s1,a='UNKNOWN')],eend,True,True)
    run('out-of-period', [g1,g2,g3,dict(s1,d='2026-01-01')],eend,True,True)
summary=defaultdict(int)
for x in cases:summary[x['tag']]+=1
print(json.dumps(summary,ensure_ascii=False),f'cases={len(cases)}')
(ROOT/'PASSED_PROJECTION_MODEL.json').write_text(json.dumps(dict(counts=summary,cases=cases),ensure_ascii=False,indent=2))
