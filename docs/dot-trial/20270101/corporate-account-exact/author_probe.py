"""Independent model + actual synthetic XLSX for globally balanced account misbindings.
No product/C# execution or market/real ledger facts.
"""
import io,itertools,json,zipfile,xml.etree.ElementTree as ET
from fractions import Fraction as F
from openpyxl import Workbook,load_workbook
LIMIT=2**96-1; SCALE=10**28
G="一般口座"; S="特定口座"
def units(x):
 q=F(x)*SCALE; assert q.denominator==1
 return q.numerator
def text(x):
 n=units(x); neg=n<0;w,f=divmod(abs(n),SCALE)
 z=str(f).rjust(28,'0').rstrip('0')
 return ('-' if neg else '')+str(w)+(('.'+z) if z else '')
def rounded(x):
 for scale in range(28,-1,-1):
  n=round(x*10**scale)
  if abs(n)<=LIMIT:return F(n,10**scale)
 raise OverflowError()
def old(before,after,rows):
 for account in (G,S):
  try:
   ins=outs=F(0)
   for a,q in rows:
    if a==account:
     ins=rounded(ins+max(q,0));outs=rounded(outs+max(-q,0))
   if rounded(rounded(before+ins)-outs)!=after:return False
   if ins>0 and outs>0 and not(outs==before and ins==after):return False
  except OverflowError:return False
 return True
def new(before,after,rows):
 for account in (G,S):
  ins=sum(units(max(q,0)) for a,q in rows if a==account)
  outs=sum(units(max(-q,0)) for a,q in rows if a==account)
  if units(before)+ins-outs!=units(after):return False
  if ins>0 and outs>0 and not(outs==units(before) and ins==units(after)):return False
 return True
def independent(before,after,rows):
 return all(
  before+sum(x for a,x in rows if a==acct)==after and
  (not(any(x>0 for a,x in rows if a==acct) and any(x<0 for a,x in rows if a==acct))
   or (sum(x for a,x in rows if a==acct and x>0)==after and -sum(x for a,x in rows if a==acct and x<0)==before))
  for acct in (G,S))
def xlsx(before,after,rows):
 b=Workbook();idx=b.active;idx.title='銘柄一覧'
 idx.append(['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/6/30）','期末数量（2025/7/2）'])
 idx.append(['X','Synthetic equity','X',str(len(rows)),text(2*before),text(2*after)])
 title='株式分割' if after>before else '株式併合'
 t=b.create_sheet('取引一覧（統合）')
 t.append(['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'])
 for i,(a,q) in enumerate(rows,1):
  t.append([None,'お預り' if q>0 else 'お引出し',text(q) if q>0 else None,None,text(-q) if q<0 else None,None,None,'2025-07-01',None,title,'synthetic.pdf',str(i),'X','Synthetic equity',a,'JPY'])
 h=b.create_sheet('残高明細');h.append(['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'])
 h.append(['2025-06-30','X','Synthetic equity',text(2*before),text(2*before),'Synthetic equity',None,'synthetic.pdf','1'])
 h.append(['2025-07-02','X','Synthetic equity',text(2*after),text(2*after),'Synthetic equity',None,'synthetic.pdf','2'])
 c=b.create_sheet('残高照合');c.append(['基準日','銘柄コード','前期残高','増減数量','原本期末残高']);c.append(['2025-07-02','X',text(2*before),text(2*(after-before)),text(2*after)])
 stream=io.BytesIO();b.save(stream);b.close()
 ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
 with zipfile.ZipFile(io.BytesIO(stream.getvalue())) as z:
  xml=ET.fromstring(z.read('xl/worksheets/sheet2.xml'))
  for i,(_,q) in enumerate(rows,2):
   assert xml.find(f".//s:c[@r='{('C' if q>0 else 'E')}{i}']",ns).attrib['t']=='inlineStr'
 q=load_workbook(io.BytesIO(stream.getvalue()),data_only=False,read_only=True)
 try:
  ref=q['残高照合']
  before=F(ref['C2'].value)/2;after=F(ref['E2'].value)/2
  actual=[(r[14],F(r[2] or 0)-F(r[4] or 0)) for r in q['取引一覧（統合）'].iter_rows(min_row=2,values_only=True)]
  aggregate=F(ref['D2'].value)
  assert sum(x for a,x in actual)==aggregate==2*(after-before)
  return before,after,actual
 finally:q.close()
cnt={}
for big,e,split,swap,reverse in itertools.product((1000,10**8,10**12,10**27),(F(1,10**28),F(1,10**20),F(1,10**10),F(1,100),F(1,2)),(True,False),(True,False),(True,False)):
 big=F(big);before=big if split else 2*big;after=2*big if split else big;sgn=1 if split else -1
 a,b=(G,S) if not swap else (S,G)
 variants={
  'clean':[(a,sgn*(big-1)),(a,F(sgn)),(b,sgn*big)],
  'misbound':[(a,sgn*big),(a,sgn*e),(b,sgn*(big-1)),(b,sgn*(1-e))],
  'full-transfer':[(a,-before),(a,after),(b,-before),(b,after)],
  'false-full-transfer':[(a,-before),(a,-e),(a,after),(a,e),(b,-before),(b,after)]}
 for name,rows in variants.items():
  if reverse:rows=rows[::-1]
  raw=xlsx(before,after,rows);assert raw==(before,after,rows)
  a1=old(*raw);a2=new(*raw);assert a2==independent(*raw)==(name in ('clean','full-transfer'))
  s=cnt.setdefault(name,[0,0,0]);s[0]+=1;s[1]+=a1;s[2]+=a2
print(json.dumps({'xlsx_fixtures':sum(s[0] for s in cnt.values()),'type_count_old_accepted_new_accepted':cnt,'old_false_accept':sum(cnt[k][1] for k in ('misbound','false-full-transfer')),'new_false_accept':sum(cnt[k][2] for k in ('misbound','false-full-transfer')),'CLR':'NOT_RUN','Windows':'NOT_RUN'}))
