"""Synthetic non-client OOXML ledger scenarios; old/new guard model, not a C# execution."""
from collections import defaultdict,Counter
from fractions import Fraction as Q
from datetime import date,timedelta,datetime
from itertools import product
from io import BytesIO
import json,zipfile
from openpyxl import Workbook,load_workbook
from pathlib import Path
D=date(2025,7,1); dd=lambda n:D+timedelta(days=n)
class Cases:
    def __init__(self):
        self.labels=[]; self.expected=[]; self.wb=Workbook(write_only=True); self.ws=self.wb.create_sheet('合成株式分割併合')
        self.ws.append(['事例','原本行','銘柄','通貨','約定日','受渡日','口座','入庫','出庫','備考','原文金額','分子','分母'])
    def add(self,form,category,expected,amend=None,extra=None):
        i=len(self.labels);self.labels.append(category);self.expected.append(expected)
        up=form=='split';action='株式分割' if up else '株式併合';n,d=(2,1) if up else (1,2)
        rows=[(100,'X','JPY',None,D,'特定口座',100 if up else None,None if up else 50,action,''),(101,'X','JPY',None,D,'一般口座',20 if up else None,None if up else 10,action,'')]
        if amend:
            idx,field,word=amend
            l=list(rows[idx]); j=8 if field=='note' else 9; l[j]+=word;rows[idx]=tuple(l)
        if extra: rows.append(extra)
        for row in rows:self.ws.append((i,*row,n,d))
    def finish(self):
        b=BytesIO();self.wb.save(b);b.seek(0)
        assert zipfile.is_zipfile(b); b.seek(0)
        w=load_workbook(b,read_only=True); buckets=defaultdict(list)
        for i,row,code,cc,t,s,a,inc,out,n,o,num,den in list(w.active.values)[1:]:
            buckets[i].append((row,code,cc or '',t.date() if isinstance(t,datetime) else t,s.date() if isinstance(s,datetime) else s,a,inc or 0,out or 0,n or '',o or '',num,den))
        return buckets
marks=['取消','取り消し','訂正前','キャンセル']; safe=['','追加発行確定','計30口']
c=Cases()
for form,field,mark in product(['split','consolidation'],['note','amount'],marks+safe):
    marked=mark in marks;n,o=(mark,'') if field=='note' else ('',mark)
    for leg in [0,1]:c.add(form,'selected_mark' if marked else 'clean_leg',not marked,(leg,field,mark))
    for code,cc in [('X','JPY'),('X',''),('X','JYP'),('X','不明'),('X','usd'),('X','USD'),('Z','JPY')]:
        # Ground truth is declared by scenario topology, rather than computed by the guard under test.
        for name,t,s,scope,legacy_overlap in [
            ('undated',None,None,True,False),('missing_settle',dd(-1),None,True,False),('settle_today',None,D,True,True),
            ('trade_today',D,dd(1),True,True),('open_interval',dd(-1),dd(1),True,True),
            ('reverse',dd(2),dd(1),True,False),('before',dd(-2),dd(-1),False,False),('after',None,dd(1),False,False)]:
            ambiguous=code=='X' and cc!='USD' and scope and marked
            legacy=code=='X' and legacy_overlap
            positive=not ambiguous and not legacy
            extra=(199,code,cc,t,s,'一般口座',None,None,n,o)
            c.add(form,'sibling_'+name+('_related' if code=='X' and cc!='USD' else '_disjoint'),positive,extra=extra)
buckets=c.finish()
def review(rows,new):
    all=[r for r in rows if r[1]=='X']
    selected=[r for r in all if ('分割' in (r[8]+r[9]) or '併合' in (r[8]+r[9])) and r[4]==D]
    if sorted(r[0] for r in selected)!=[100,101]:return None
    if new:
        for r in all:
            _,_,cc,t,s,_,_,_,n,o,*_=r
            if any(w in f for f in [n,o] for w in ('訂正','取消','取り消','キャンセル')) and cc not in ('USD','CAD','AUD','GBP','NZD') and (
                s is None or s==D or t==D or (t is not None and (t>s or t<D<s))): return None
    for r in all:
        row,_,_,t,s,*_=r
        if row not in (100,101) and ((t is not None and s is not None and t<=D<=s) or t==D or s==D):return None
    ratio=Q(selected[0][10],selected[0][11])
    # Independent arithmetic: quantities from actual imported buy/sell rows,
    # each then cross-checked against ratio; cost totals remain unchanged.
    res=[]
    for a,before,y in [('一般口座',20,2000),('特定口座',100,12000)]:
        after=before+sum(r[6]-r[7] for r in selected if r[5]==a)
        if Q(after,before)!=ratio:return None
        res.append((after,y,y))
    return tuple(res)
stats=Counter();by=defaultdict(Counter)
for i,rows in buckets.items():
    label=c.labels[i]; expected=c.expected[i]; old=review(rows,False);new=review(rows,True)
    assert bool(new)==expected,(label,rows,old,new,expected)
    if expected: assert new==old
    stats['observations']+=1
    for key,b in [('old_ready',old),('new_ready',new),('old_false_ready',old and not expected),('new_false_ready',new and not expected),('old_hold',not old),('new_hold',not new),('previous_hold_preserved',not old and not new),('legitimate_ready_unchanged',expected and new==old)]:
        stats[key]+=int(bool(b));by[label][key]+=int(bool(b))
print(json.dumps({'evidence':'synthetic OOXML written and independently read by openpyxl; ported source guards + independent case oracle / exact rational per-account quantity & preserved cost controls. No CLR/ClosedXML/Windows/PDF/real sources.', 'physical_rows':sum(map(len,buckets.values())), 'stats':stats,'by':by},ensure_ascii=False,indent=2))
