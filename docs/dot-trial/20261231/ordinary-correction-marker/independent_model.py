"""Independent ordinary trade correction marker admission model (not CLR)."""
from itertools import product
from collections import Counter
from pathlib import Path
markers=['取消','取消し','取り消し','取り消','訂正','訂正済','キャンセル','取消料なし']
normal=['','利金・分配金等からの振替','10,000','1,000.00','USD100','元本額','取引明細','買付','売却']
prior=['移管','振替','分割','併合','交換','現物','出庫','入庫','訂正','取消','資本払戻','元本払戻']
extra=['取消','取り消','訂正','キャンセル']
def clean(n):return n.replace('利金・分配金等からの振替','')
def old(n):return any(m in clean(n) for m in prior)
def new(n,o):return old(n) or any(m in n or m in o for m in extra)
cnt=Counter()
for route,kind,field,m in product(('native','external','internal'),('buy','sell','reinvest'),('note','original'),markers):
 n,o=(m,'10000') if field=='note' else ('',m)
 assert new(n,o)
 cnt['targeted']+=1;cnt['old_miss']+=not old(n);cnt['old_hold']+=old(n);cnt['new_hold']+=new(n,o)
for route,kind,n,o in product(('native','external','internal'),('buy','sell','reinvest'),normal,normal):
 assert new(n,o)==old(n)
 cnt['benign_controls']+=1
for route,kind,m in product(('native','external','internal'),('buy','sell','reinvest'),[v for v in prior if v not in extra]):
 assert new(m,'10000') and old(m)
 cnt['existing_special_hold']+=1
for stage,kind,field,m in product(('balance-raw-trade','balance-holding'),('buy','sell','reinvest'),('note','original'),markers):
 n,o=(m,'10000') if field=='note' else ('',m)
 previous=old(n) or old(o)
 assert new(n,o)
 cnt['existing_balance_scope_target']+=1;cnt['balance_old_miss']+=not previous
print(dict(cnt))
print('Known strings only; literal substrings. Corrected transaction may be valid after separate original review; never reconstruct or discard.')

