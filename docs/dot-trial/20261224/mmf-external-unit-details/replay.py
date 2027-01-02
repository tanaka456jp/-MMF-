"""Independent offline arithmetic/layout model driven by extracted C# balance cell; not C#/Windows."""
import re,subprocess,json,hashlib,shutil
from pathlib import Path
from decimal import Decimal as D, localcontext, ROUND_HALF_EVEN
from fractions import Fraction as F
from itertools import product
r=Path('work'); p='desktop/Mmf.Core/ReferenceReports.cs'
base=subprocess.check_output(['git','-C',r,'show','HEAD:'+p]).decode()
patch=Path('EXTERNAL_UNIT_DETAILS.patch').read_bytes()
new=(r/p).read_text()
def segment(s): return s.split('    public static ReportBook BuildExternal(')[1].split('    public static ReportBook BuildInternal(')[0]
a,b=segment(base),segment(new)
assert base.split(a)==new.split(b)
assert all(x in b for x in ['if(balance.Quantity==0)return N(null);','var value=balance.YenCost/balance.Quantity;', 'return value==0&&balance.YenCost>0?"表示精度未満":N(value);','catch(OverflowException){return "表示範囲超過";}','["1数量単位あたり参考単価（円）",Unit(g),Unit(s)]','used+height>budget','if(height>budget)throw','var result=snapshot.Replay()','Flush();','pending.Add(row);used+=height;'])
def getexpr(s,ccy):
 line=next(v for v in s.splitlines() if 'N(x.General.Quantity)' in v and 'evidence' in v)
 body=line.split(',amount,')[1].split(',evidence')[0]
 body=re.sub(r'\(result.Key.Currency=="JPY"\?"":("[^"]*"\+N\(x\.(General|Specific)\.ForeignCost\))\)',lambda m:'""' if ccy=='JPY' else m[1],body)
 atom=re.compile(r'"[^"]*"|N\(x\.(?:(General|Specific)\.(Quantity|YenCost|ForeignCost)|(SaleCost|Gain))\)|Unit\(x\.(General|Specific)\)')
 toks=atom.findall(body)
 actual=[m[0] for m in atom.finditer(body)]
 assert '+'.join(actual)==body
 return actual
def n(v):
 if v is None:return '—'
 z=format(D(v),',f')
 return z.rstrip('0').rstrip('.') if '.' in z else z
MAX=79228162514264337593543950335
def shown(q,y):
 if not q:return '—'
 f=F(y)/F(q)
 if f>MAX:return '表示範囲超過'
 if f<=F(1,2*10**28):return '表示精度未満'
 with localcontext() as c:
  c.prec=80; val=D(f.numerator)/D(f.denominator)
  assert val.as_integer_ratio()==(f.numerator,f.denominator)
 return n(val)
def cell(toks,ac):
 out=[]
 for t in toks:
  if t[0]=='"':out.append(json.loads(t));continue
  if t.startswith('Unit'):
   acc=t[7:-1];q,foreign,y=ac[acc];out.append(shown(q,y));continue
  path=t[4:-1].split('.')
  if len(path)==1:out.append(n(None if path[0]=='SaleCost' else D('-1234.125')));continue
  out.append(n(ac[path[0]][['Quantity','ForeignCost','YenCost'].index(path[1])]))
 return ''.join(out)
rows=[('0','0','0','—'),('3','5','12','4'),('8.25','18.75','10314.15','1,250.2'),('0.125','999','0.015625','0.125'),('1','1','0.0000000000000000000000000001','0.0000000000000000000000000001'),('2','2','0.0000000000000000000000000001','表示精度未満'),('0.1','0.1',str(MAX),'表示範囲超過'),('1','1',str(MAX),'79,228,162,514,264,337,593,543,950,335')]
cases=0
for ccy in ['JPY','USD']:
 old,newt=getexpr(a,ccy),getexpr(b,ccy)
 for g,s in product(rows,repeat=2):
  ac={k:list(map(D,v[:3])) for k,v in [('General',g),('Specific',s)]}
  if ccy=='JPY':
   for entry in ac.values():entry[1]=entry[2]
  sold=cell(old,ac).splitlines(); snew=cell(newt,ac).splitlines()
  assert snew.count('一般円単価 '+g[3])==snew.count('特定円単価 '+s[3])==1
  assert [v for v in snew if not v.startswith(('一般円単価 ','特定円単価 '))]==sold
  cases+=1
def H(v,w,font,m):
 cap=max(4,int(w*.72*10/font)); z=max(m,sum(max(1,(sum(1 if ord(ch)<=127 else 2 for ch in l)+cap-1)//cap) for l in v.split('\n'))*(font+5)+10)
 if z>380: raise ValueError
 return z
scope=re.search(r'const string scope="([^"]+)"',b)[1];heading='外部入出庫・取引明細';mode=re.search(r'mode="([^"]+)"',b)[1]; assert '円単価は表示精度内の近似を含む' in mode;hdr=['取引日・口座','取引数量・金額','残高・参考損益','原本・確認根拠'];w=[22,23,27,24]
def budget(name,ccy):
 return 700-sum([H('検証用・申告不可 | '+heading,96,15,30),H('顧客：SYN / 2025-01-01 ～ 2025-12-31',96,11,34),H(name+' / '+ccy,96,11,40),H(mode+' / '+scope,96,11,40),max(H(t,u,11,25) for t,u in zip(hdr,w)),28])
cases2=0; accepted=0; held=0; pages=0;rowcount=0;peak=0
for ccy,k,length,securitylen in product(['JPY','USD'],[1,2,3,4,17],[2,15,35,80,150,600],[1,20,75]):
 cases2+=1;lim=budget('銘'*securitylen,ccy);out=[];pg=[];used=0;toks=getexpr(b,ccy)
 try:
  for i in range(k):
   spec=rows[(i+2)%len(rows)];gen=rows[i%len(rows)]
   unit=cell(toks,{'General':list(map(D,gen[:3])),'Specific':list(map(D,spec[:3]))})
   evidence=('出典'+str(i)+'源'*length)
   row=['2025-01-03\n外部入庫 / 一般口座\n行 '+str(i),'数量 40\n引継円貨 4,000',unit,evidence]
   h=max(H(t,u,11,76) for t,u in zip(row,w))
   if h>lim:raise ValueError
   if len(pg)>=(4 if ccy=='JPY' else 1) or used+h>lim:out.append((pg,used));pg=[];used=0
   pg.append((i,evidence));used+=h
  if pg:out.append((pg,used))
 except ValueError: held+=1;continue
 assert [x for pg,_ in out for x in pg]==[(i,'出典'+str(i)+'源'*length) for i in range(k)]
 assert all(v<=lim and 1<=len(pg)<=(4 if ccy=='JPY' else 1) for pg,v in out)
 pages+=len(out);rowcount+=k;peak=max(peak,max(700-lim+v for pg,v in out));accepted+=1
result={'base_commit':'7982a6d802d8754838842173506fccae0c642d8d','patch_sha256':hashlib.sha256(patch).hexdigest(),'program_scope':'BuildExternal only, no change to other report kinds, source-bound checker and synthetic oracle; not native execution','rendered_old_new_cell_cases':cases,'layout_model_cases':cases2,'layout_models_accepted':accepted,'layout_models_refused_long_evidence':held,'accepted_model_pages':pages,'accepted_model_rows':rowcount,'peak_model_height_pts':peak,'native_csharp': 'NOT_RUN','wpf_excel_print_pdf_actual':'NOT_RUN','linux_dotnet_available':bool(shutil.which('dotnet'))}
print(json.dumps(result,ensure_ascii=False,indent=2))
