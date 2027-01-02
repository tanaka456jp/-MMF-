"""Actual synthetic XLSX IO + independent rational-vs-rounded-decimal model.
No CLR/ClosedXML/product execution claim, no inputs outside generated fixtures.
"""
import io,json,zipfile,xml.etree.ElementTree as ET,itertools
from fractions import Fraction as F
from openpyxl import Workbook,load_workbook
LIMIT=(1<<96)-1
SCALE=10**28
TINY=F(1,SCALE); BIG=10**28
def units(x):
 q=x*SCALE
 assert q.denominator==1
 return q.numerator
def fits(x):
 z=abs(units(x));scale=28
 while scale and z%10==0:z//=10;scale-=1
 return z<=LIMIT
def text(x):
 u=units(x);negative=u<0;u=abs(u);whole,fraction=divmod(u,SCALE)
 tail=str(fraction).rjust(28,'0').rstrip('0') if fraction else ''
 return ('-' if negative else '')+str(whole)+('.'+tail if tail else '')
def rounded(x):
 # Illustrative Decimal coefficient/scale model; not execution of CLR.
 for scale in range(28,-1,-1):
  coeff=round(x*10**scale)
  if abs(coeff)<=LIMIT:return F(coeff,10**scale)
 raise OverflowError()
def old(prior,moves,closing,reported):
 try:
  movement=F(0)
  for q in moves:
   movement=rounded(movement+max(q,0))
   movement=rounded(movement-max(-q,0))
  difference=rounded(rounded(prior+movement)-closing)
  return movement==reported and difference==0
 except OverflowError:return False
def new_units(prior,moves,closing,reported):
 d=sum(units(x) for x in moves);exact=F(d,SCALE)
 difference=F(units(prior)+d-units(closing),SCALE)
 return fits(exact) and fits(difference) and d==units(reported) and units(prior)+d==units(closing)
def independent(prior,moves,closing,reported):
 d=sum(moves,F(0));diff=prior+d-closing
 def representable(x):
  # Independent rational test using lowest denominator factors and coefficient.
  den=x.denominator;a=b=0
  while den%2==0:den//=2;a+=1
  while den%5==0:den//=5;b+=1
  scale=max(a,b)
  if den!=1 or scale>28:return False
  c=x*10**scale
  return c.denominator==1 and abs(c.numerator)<=LIMIT
 return representable(d) and representable(diff) and d==reported and diff==0
def workbook(prior,moves,closing,reported):
 b=Workbook();ix=b.active;ix.title='銘柄一覧';ix.append(['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/1/1）','期末数量（2025/12/31）']);ix.append(['A','Synthetic A','A',str(len(moves)),text(prior),text(closing)])
 tx=b.create_sheet('取引一覧（統合）');tx.append(['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'])
 for n,x in enumerate(moves,1):
  tx.append(['2025-01-06','買' if x>=0 else '売',text(x) if x>=0 else None,None,text(-x) if x<0 else None,None,None,'2025-01-08',None,None,'synthetic.pdf',str(n),'A','Synthetic A','一般口座','USD'])
 h=b.create_sheet('残高明細');h.append(['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'])
 h.append(['2025-01-01','A','Synthetic A',text(prior),text(prior),'Synthetic A',None,'synthetic.pdf','1']);h.append(['2025-12-31','A','Synthetic A',text(closing),text(closing),'Synthetic A',None,'synthetic.pdf','2'])
 c=b.create_sheet('残高照合');c.append(['基準日','銘柄コード','前期残高','増減数量','原本期末残高']);c.append(['2025-12-31','A',text(prior),text(reported),text(closing)])
 bio=io.BytesIO();b.save(bio);b.close()
 # Verify exact numeric evidence is deliberately Excel TEXT in the serialized OOXML,
 # not a host floating-point value; inspect raw XML for the actual text cells.
 with zipfile.ZipFile(io.BytesIO(bio.getvalue())) as z:
  ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
  for i,refs in ((1,['E2','F2']),(3,['D2','D3']),(4,['C2','D2','E2'])):
   xml=ET.fromstring(z.read(f'xl/worksheets/sheet{i}.xml'))
   for ref in refs:assert xml.find(f".//s:c[@r='{ref}']",ns).attrib['t']=='inlineStr'
  xml=ET.fromstring(z.read('xl/worksheets/sheet2.xml'))
  for n,x in enumerate(moves,2):
   ref=f'C{n}' if x>=0 else f'E{n}';assert xml.find(f".//s:c[@r='{ref}']",ns).attrib['t']=='inlineStr'
 q=load_workbook(io.BytesIO(bio.getvalue()),data_only=False,read_only=True)
 try:
  ws=q['取引一覧（統合）'];actual=[]
  for row in ws.iter_rows(min_row=2,values_only=True):actual.append(F(row[2] or '0')-F(row[4] or '0'))
  r=q['残高照合']
  return F(r['C2'].value),actual,F(r['E2'].value),F(r['D2'].value)
 finally:q.close()
cases=[]
def case(label,prior,moves,closing,reported):
 prior,closing,reported=map(F,(prior,closing,reported));moves=list(map(F,moves))
 assert all(fits(x) for x in [prior,closing,reported,*moves])
 cases.append((label,prior,moves,closing,reported))
for big in (1000,10**16,BIG,LIMIT):
 for eps in (TINY,F(1,10**20),F(1,10**8),F(1)):
  for sign in (1,-1):
   d=sign*eps
   case('direct discrepancy',big,[d],big,d)
   if fits(big+d) and big+d>=0:
    case('direct normal',big,[d],big+d,d)
  # All economically nonnegative sequence examples: before sales, a positive balance exists.
  for moves in ([big,eps,-big],[eps,big,-big],[big,-big,eps]):
   case('rounded withdrawal mismatch',0,moves,0,0)
   case('correct epsilon',0,moves,eps,eps)
   case('exact cancellation',0,[*moves,-eps],0,0)
  if not fits(F(big)+eps):
   case('unrepresentable delta',0,[big,eps],big,big)
   case('unrepresentable difference',big,[eps],0,eps)
case('ordinary',100,[2,-1],101,1)
types={};old_pass=new_pass=false_accept=old_false_reject=0
for label,prior,moves,closing,reported in cases:
 raw=workbook(prior,moves,closing,reported)
 assert raw==(prior,moves,closing,reported)
 a=old(*raw);b=new_units(*raw);assert b==independent(*raw)
 old_pass+=a;new_pass+=b;false_accept+=a and not b;old_false_reject+=b and not a
 stat=types.setdefault(label,[0,0,0,0]);stat[0]+=1;stat[1]+=a;stat[2]+=b;stat[3]+=a and not b
# Exhaust 3-term signed representations and permutations separate from XLSX IO.
roots=[F(-BIG),F(BIG),-TINY,TINY,F(-1),F(0),F(1)]
exhaust=0
for move in itertools.product(roots,repeat=3):
 for prior in [F(0),F(BIG),F(LIMIT),TINY]:
  for closing in [F(0),F(BIG),F(LIMIT),TINY]:
   for reported in [F(-BIG),F(0),TINY,F(BIG)]:
    assert new_units(prior,move,closing,reported)==independent(prior,move,closing,reported)
    exhaust+=1
print(json.dumps({'xlsx_fixtures':len(cases),'old_model_pass':old_pass,'candidate_model_pass':new_pass,'old_false_accept':false_accept,'old_false_reject':old_false_reject,'types_count_oldpass_newpass_falseaccept':types,'independent_fraction_axis':exhaust,'CLR':'NOT_RUN','ClosedXML':'NOT_RUN','Windows':'NOT_RUN'}))
