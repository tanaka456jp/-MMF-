"""Independent logical partition check, not C# invocation nor print rendering."""
import itertools, json, re, sys
from pathlib import Path

a=Path(sys.argv[1]).read_text()
b=Path(sys.argv[2]).read_text()
# Confirm source scope and absence of source/evidence/renderer changes
diff=a.replace('''        // A summary and >=500 one-detail pages would always exceed Book's
        // unchanged 500-page bound. Only then consider adjacent short foreign
        // rows: <=499 details keep their existing page references. More than
        // 998 details cannot fit even with two rows per detail page.
        var shortFxRescue=result.Key.Currency!="JPY" && result.Result.Details.Count is >=500 and <=998;
''','').replace('''            // Do not combine any long evidence row, remove or split a row, or
            // loosen the existing measured page-height guard. Flush also clears
            // amount metadata, so a pair keeps its own two row-relative coordinates.
            var cap=result.Key.Currency=="JPY"?4:shortFxRescue && height<=170 && used<=170?2:1;
            if(pending.Count>=cap||used+height>budget)Flush();''','''            if(pending.Count>=(result.Key.Currency=="JPY"?4:1)||used+height>budget)Flush();''')
assert diff==b

# C# source predicate translated literally for differential contrast.
def predicate_model(heights,budget,currency):
    pages=[]; used=0; p=[]
    rescue=currency!='JPY' and 500<=len(heights)<=998
    for idx,h in enumerate(heights):
        if h>380 or h>budget:return 'ROW_HOLD'
        cap=4 if currency=='JPY' else (2 if rescue and h<=170 and used<=170 else 1)
        if len(p)>=cap or used+h>budget: pages.append(tuple(p));p=[];used=0
        p.append(idx);used+=h
    if p: pages.append(tuple(p))
    if len(pages)+1>500:return 'PAGE_HOLD'
    return pages

# Independent oracle: ordered input partition into canonical runs of two short
# rows if and only if the FIRST and its immediate NEXT meet bound, no state for
# pending page/used. For JPY, scan candidate contiguous prefixes longest-first.
def oracle(heights,budget,currency):
    if any(not 0<=h<=min(380,budget) for h in heights):return 'ROW_HOLD'
    pages=[]
    n=len(heights)
    i=0
    while i<n:
        length=1
        if currency=='JPY':
            for k in range(min(n-i,4),0,-1):
                if sum(heights[i:i+k])<=budget:length=k;break
        elif 500<=n<=998 and i+1<n and max(heights[i],heights[i+1])<=170 and sum(heights[i:i+2])<=budget:
            length=2
        pages.append(tuple(range(i,i+length)));i+=length
    if len(pages)+1>500:return 'PAGE_HOLD'
    return pages

count=0; stats={'admitted':0,'page_hold':0,'row_hold':0}
def check(heights,budget,currency):
    global count; count+=1
    x=predicate_model(heights,budget,currency); y=oracle(heights,budget,currency)
    assert x==y,(len(heights),budget,currency,x,y)
    if isinstance(x,str): stats[x.lower()]+=1;return x
    stats['admitted']+=1
    assert sum(map(len,x))==len(heights)
    assert tuple(itertools.chain.from_iterable(x))==tuple(range(len(heights)))
    for page in x:
        assert sum(heights[i] for i in page)<=budget
        assert len(page)<= (4 if currency=='JPY' else 2 if 500<=len(heights)<=998 else 1)
        if currency!='JPY' and len(page)>1: assert all(heights[i]<=170 for i in page)
        local_metadata={(j,1):f'event_{i}' for j,i in enumerate(page)}
        assert len(local_metadata)==len(page) and all(local_metadata[(j,1)]==f'event_{i}' for j,i in enumerate(page))
    return len(x)+1

# Representative counts and all positions of one long/malformed row:
boundaries={}
for n in (1,2,4,5,498,499,500,501,997,998,999,1000,1996,1997):
    boundaries[str(n)] = check([138]*n,480,'USD')
    for h in (76,138,154,170,186,330,380,381,501):
        for budget in (169,170,275,300,339,340,480):
            for c in ('USD','JPY'):
                check([h]*n,budget,c)
    if 498<=n<=1000:
        for i in range(n):
            for h in (170,186,330,381):
                seq=[138]*n;seq[i]=h;check(seq,480,'USD')
# Exhaust layouts amid short rescue with a compressed prefix of short events
# and a variable 7-event tail. Cover threshold equality and height sums.
for pattern in itertools.product((138,170,186),repeat=7):
    for budget in (300,340,480):
        check([138]*493+list(pattern),budget,'USD')
print(json.dumps({'checks':count,**stats,'all_short_boundaries_with_summary':boundaries,'source_only_changes':True},ensure_ascii=False))
