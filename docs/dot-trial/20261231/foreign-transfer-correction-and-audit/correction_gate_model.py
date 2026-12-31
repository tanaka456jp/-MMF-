from dataclasses import dataclass,replace
from itertools import product
from collections import Counter
from openpyxl import Workbook,load_workbook
from pathlib import Path
from tempfile import TemporaryDirectory
import hashlib,json
@dataclass(frozen=True)
class Leg:
    row:int;code:str;currency:str;date:int|None;account:str;kind:str;amount:int;note:str;original:str
def flagged(l):return any(word in l.note or word in l.original for word in ['取消','取り消','訂正','キャンセル'])
def gate(l,rows):
    return not any(flagged(r) and (r.row==l.row or (r.code==l.code and r.currency==l.currency and (r.date is None or r.date==l.date))) for r in rows)
def independent(l,rows):
    denied=[r for r in rows if flagged(r)]
    if any(r.row==l.row for r in denied):return False
    return all((l.code,l.currency)!=(r.code,r.currency) or (r.date is not None and l.date!=r.date) for r in denied)
out=Leg(100,'X','JPY',5,'specific','out',40,'','')
inc=Leg(101,'X','JPY',5,'general','in',40,'','')
stats=Counter()
p=Path('mmf-31-1305-root')
with TemporaryDirectory() as td:
 wb=Workbook();ws=wb.active;ws.title='synthetic'
 ws.append(['case','row','code','currency','date','account','kind','amount','note','original'])
 cases={}
 for marker,field,code,ccy,day,which in product(['取消','取消し','取り消し','訂正前明細','訂正後','キャンセル','取消手数料なし'],['note','original'],['X','Y'],['JPY','USD'],[5,7,None],['peer','out','in']):
   cid=len(cases)+1
   base={'peer':replace(out,row=777),'out':out,'in':inc}[which]
   marked=replace(base,code=code,currency=ccy,date=day,**{field:marker})
   rows=([out,inc,marked] if which=='peer' else [marked,inc] if which=='out' else [out,marked])
   cases[cid]=rows
   for r in rows:ws.append([cid,*r.__dict__.values()])
 f=Path(td)/'synthetic.xlsx';wb.save(f);before=hashlib.sha256(f.read_bytes()).hexdigest();wb.close()
 wb=load_workbook(f,read_only=True,data_only=True);seen={}
 for cid,row,code,ccy,day,account,kind,amount,note,original in list(wb['synthetic'].values)[1:]:
   x=Leg(row,code,ccy,day,account,kind,amount,note or '',original or '')
   seen.setdefault(cid,[]).append(x)
 wb.close()
 assert before==hashlib.sha256(f.read_bytes()).hexdigest()
 assert seen==cases
 for rows in seen.values():
   for l in rows:
     result=gate(l,rows)
     assert result==independent(l,rows)
     stats['rows_held' if not result else 'rows_preserved']+=1
     if flagged(l):assert not result
   stats['scenarios']+=1
print(json.dumps(dict(stats),sort_keys=True))
