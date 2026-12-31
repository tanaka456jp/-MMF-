import re,json
from fractions import Fraction as F
from itertools import product
from io import BytesIO
from openpyxl import Workbook,load_workbook
# The metadata fields alone vary. Native / external / internal sale references
# have independently computed balances; cancellation effects are not guessed.
markers=('取消','取消し','取り消し','取り消された','訂正前','訂正後','キャンセル')
benign=('','1,000','確定額','利金・分配金等からの振替')
core=('移管','振替','分割','併合','交換','現物','出庫','入庫','資本払戻','元本払戻')
old=core+('訂正','取消')
balance=core+('お預り','お引出し','訂正','取消')
correction=('取消','取り消','訂正','キャンセル')
paths=('native','external','internal','balance')
def ordinary(path,kind,note,amount,new):
    if path=='balance':
        vals=[i.replace(benign[-1],'') if kind in ('再投資','累投') else i for i in [note,amount]]
        return not any(w in x for x in vals for w in (balance+correction if new else balance))
    n=note.replace(benign[-1],'')
    return not (any(w in n for w in old) or new and any(w in x for w in correction for x in [note,amount]))
wb=Workbook(); ws=wb.active; ws.append(['route','kind','note','original amount','should allow','q','f','y'])
for route,kind,marker,isnote,prefix in product(paths,['買付','売','再投資','累投'],markers+benign,[True,False],['','確認：']):
    if marker==benign[-1] and (prefix or kind in ['買付','売']): continue
    n=(prefix+marker) if isnote else '';a=(prefix+marker) if not isnote else ''
    qty,foreign,yen=F(20),F(200),F(24000)
    if kind=='売': qty,foreign,yen=qty-5,foreign*F(15,20),yen*F(15,20)
    else: qty,foreign,yen=qty+5,foreign+60,yen+8100
    ws.append([route,kind,n,a,marker not in markers,int(qty),int(foreign),int(yen)])
b=BytesIO();wb.save(b);b.seek(0);r=load_workbook(b,read_only=True);counts={p:{'bad_old':0,'bad_new':0,'positive_old':0,'positive_new':0} for p in paths}
for route,kind,n,a,positive,q,f,y in list(r.active.values)[1:]:
    n=n or '';a=a or ''
    was=ordinary(route,kind,n,a,False);now=ordinary(route,kind,n,a,True)
    assert now==positive
    c=counts[route];key='positive' if positive else 'bad';c[key+'_old']+=was;c[key+'_new']+=now
    assert (q,f,y)==((15,150,18000) if kind=='売' else (25,260,32100))
print(json.dumps({'scope':'real synthetic XLSX roundtrip plus exact Fraction arithmetic and old/new source-guard models; no CLR, Windows, or actual evidence', 'conditions':r.active.max_row-1,'results':counts},ensure_ascii=False,indent=2))
