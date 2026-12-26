"""Source-level mirror, not native CLR. Selected ordinary holdings gate.
Fixed Core.NativeCalculation old accepts all Check.Matches and total arithmetic.
Candidate gating should use existing InventoryChain for actual selected per-date raw holdings.
"""
from itertools import product
from collections import Counter

def old(opening,closing,trades,holdings,checks):
    return len(trades)>0 and opening>=0 and closing>=0 and all(a+b==c for _,a,b,c in checks) and opening+sum(delta for _,delta in trades)==closing

def chain(opening,closing,trades,holdings,checks):
    dates=(0,1,2,3)
    if len({i for i,_ in holdings})!=len(holdings) or any(v<0 for _,v in holdings):return False
    if len({i for i,*_ in checks})!=len(checks) or any(i not in dates[1:] or a+b!=c for i,a,b,c in checks):return False
    raw=dict(holdings); idx={i:(a,b,c) for i,a,b,c in checks}
    if raw.get(0,0)!=opening:return False
    prior=opening
    for i in dates[1:]:
        rowdelta=[d for j,d in trades if j==i]
        delta=sum(rowdelta); end=raw.get(i,0)
        if prior+delta!=end:return False
        if i in idx:
            if idx[i]!=(prior,delta,end):return False
        elif prior!=0 or end!=0 or rowdelta:return False
        prior=end
    return closing==prior

summary=Counter()
for opening,d1,d2,d3 in product(range(4),range(-2,3),range(-2,3),range(-2,3)):
    prior=opening; h=[(0,opening)]; c=[]; tr=[]
    for i,delta in enumerate((d1,d2,d3),1):
        if delta:tr.append((i,delta))
        close=prior+delta
        if close<0:break
        h.append((i,close));c.append((i,prior,delta,close));prior=close
    else:
        if not tr:continue
        assert old(opening,prior,tr,h,c) and chain(opening,prior,tr,h,c)
        summary['ordinary_valid']+=1
        for i in (1,2):
            muts=([(j,v+1 if j==i else v) for j,v in h],c),([r for r in h if r[0]!=i] + [(i, h[i][1]+1)],c),(h,c+[c[i-1]]),(h,[r for r in c if r[0]!=i])
            for hh,cc in muts:
                if chain(opening,prior,tr,hh,cc):
                    summary['legitimate_sparse_zero_no_activity']+=1
                else:
                    assert old(opening,prior,tr,hh,cc)
                    summary['old_accepts_contradictory_intermediate']+=1
print(dict(summary))
