from itertools import product
from decimal import Decimal as D
from collections import Counter
# independent numerical oracle: same reported facts as the native check, exactly one selected code, selected closing day and both original endpoint observations
def same(row):
    code,day,p,d,c,rp,rd,rc=row
    return p+d==c and (p,d,c)==(rp,rd,rc)
def old(rows):
    return all(map(same,rows))
def new(rows,qty_before,qty_after,day):
    if not old(rows):return False
    selected=[r for r in rows if r[0]=='T']
    return len(selected)==1 and selected[0][1:5]==(day,qty_before,qty_after-qty_before,qty_after)
def oracle(rows,qty_before,qty_after,day):
    return old(rows) and sum(r[0]=='T' for r in rows)==1 and ('T',day,qty_before,qty_after-qty_before,qty_after,qty_before,qty_after-qty_before,qty_after) in rows
stats=Counter()
for before,after in product(map(D,['0','0.125','1','100','99999999999.999']),repeat=2):
    good=('T',31,before,after-before,after,before,after-before,after)
    for code,dte,pa,ca,reported,duplicate,peer_count in product(['T','PEER'],[30,31,32],map(D,['-1','0','1']),map(D,['-1','0','1']),[0,1],[0,1,2],[0,1,2]):
        p,c=before+pa,after+ca
        row=(code,dte,p,c-p,c,p,c-p,c+D(reported))
        peers=[('P'+str(i),31,D(5),D(1),D(6),D(5),D(1),D(6)) for i in range(peer_count)]
        rows=[row]*duplicate+peers
        observed=new(rows,before,after,31)
        assert observed==oracle(rows,before,after,31)
        stats['valid_preserved' if observed else 'old_false_ready' if old(rows) else 'old_rejected']+=1
    assert new([good],before,after,31)
print(dict(stats), 'total',sum(stats.values()))
# Note: model only, not CLR. Proof is preflight condition, not final replay or tax acceptance.
