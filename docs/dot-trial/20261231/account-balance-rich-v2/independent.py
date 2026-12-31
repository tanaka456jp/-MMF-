"""Local independent model, no .NET/WPF/Windows or actual product OOXML.
Bind every tested expression to current exact reviewed source; surrogate OOXML only.
"""
import pathlib,hashlib,re,io,itertools,zipfile,json
from decimal import Decimal,localcontext
from xml.etree import ElementTree as E
import xlsxwriter
from model import *
P=pathlib.Path(__file__).parent.parent/'mmf-31-1405-balance-b'
def git_hash(p):
 b=p.read_bytes()
 return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
source=(P/'ReportBalanceCell.cs').read_text();ref=(P/'ReferenceReports.cs').read_text();printsrc=(P/'ReportPrint.cs').read_text()
assert 'if(balance!=null)balances.Add(pending.Count,balance);' in ref
assert ref.count('balances.Add(pending.Count,balance);')==2 and ref.count('balances.Clear()')==2
assert ref.count('Math.Max(previousHeight,row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max())')==2
assert 'page.Amounts?.ContainsKey((r,2))==true' in ref and 'page.Rows[r][2]!=balance.Text' in ref
assert 'role==BalanceTextRole.Foreign?InlineReportAmount.SecondaryPoints:InlineReportAmount.PrimaryPoints' in source
assert 'SetBold(role==BalanceTextRole.Yen)' in source
assert 'role==BalanceTextRole.Foreign?InlineReportAmount.SecondaryPoints*96/72:' in printsrc
assert "var lines=text.Split('\\n');" in printsrc and 'new LineBreak()' in printsrc
def exprs(block):
 a=[]
 for ex,role in re.findall(r'yield return \((.*?),BalanceTextRole\.(\w+)\);',block):
  ex=re.sub(r'N\(a\.(Quantity|ForeignCost|YenCost)\)',r'a["\1"]',ex)
  ex=ex.replace('ReferenceReports.PerQuantityYen(a)','a["Unit"]').replace('N(SaleCost)','sale').replace('N(Gain)','gain')
  code=compile(ex.strip(),'<exact-restricted-source-line>','eval');assert set(code.co_names)<={'a','label','sale','gain'}
  a.append((code,role))
 return a
extpart=source.split('if(External)',1)[1].split('else',1)[0]
intpart=source.split('if(External)',1)[1].split('else',1)[1].split('yield return ("売却取得費',1)[0]
suffix=source.split('yield return ("売却取得費',1)[1];post=exprs('yield return ("売却取得費'+suffix)[0]
def candidate_parts(ext,g,s,sale='—',gain='—'):
 expr=exprs(extpart if ext else intpart)
 ex=[]
 for label,a in [('一般',g),('特定',s)]:
  for code,role in expr:
   ex.append((eval(code,{'__builtins__':{}},{'a':a,'label':label,'sale':sale,'gain':gain}),role))
 ex.append((eval(post[0],{'__builtins__':{}},{'sale':sale,'gain':gain}),post[1]))
 return ex
def text(parts):return ''.join(x for x,_ in parts)
def old(ext,g,s,sale='—',gain='—'):
 rows=[]
 for label,a in [('一般',g),('特定',s)]:
  if ext: rows += [label+' '+a['Quantity']+' / '+a['YenCost'],'外貨簿価 '+a['ForeignCost'],label+'円単価 '+a['Unit']]
  else:rows += [label+'数量 '+a['Quantity'],'外貨簿価 '+a['ForeignCost'],'円簿価 '+a['YenCost']]
 return '\n'.join(rows+['売却取得費 '+sale,'損益 '+gain])
def expected(ext,g,s,sale='—',gain='—'):
 rows=[]
 for label,a in [('一般',g),('特定',s)]:
  if ext: rows += [(label+' ('+a['ForeignCost']+')','Foreign'),('数量'+a['Quantity']+' /¥'+a['YenCost'],'Yen'),(label+'円単価 '+a['Unit'],'Context')]
  else:rows += [(label+'数量 '+a['Quantity'],'Context'),('('+a['ForeignCost']+')','Foreign'),('円簿価 '+a['YenCost'],'Yen')]
 return '\n'.join([x for x,_ in rows]+['売却取得費 '+sale,'損益 '+gain])
def acc(q,f,y,u):return dict(zip(['Quantity','ForeignCost','YenCost','Unit'],[q,f,y,u]))
controls=[acc('0','0','0','—'),acc('1','1','100','100'),acc('12,345,678','1','123,456,780,000','10,000'),acc('1,000','1','100,000','100'),acc('1','0.0000000000000000000000000001','79,228,162,514,264,337,593,543,950,335','79,228,162,514,264,337,593,543,950,335'),acc('3','1','1','0.3333333333333333333333333333'),acc('0.1','0.000001','79,228,162,514,264,337,593,543,950,335','表示範囲超過')]
# Logical WPF splitter independently from joining runs.
def from_wpf(parts):
 ops=[]
 for part,role in parts:
  for j,line in enumerate(part.split('\n')):
   if j:ops.append(('\n','break'))
   if line:ops.append((line,role))
 return ops
cases=0;shape=[]
for ext,g,s,gain in itertools.product([True,False],controls,controls,['—','-0.01','100,000','-79,228,162,514,264,337,593,543,950,335']):
 sale='—' if gain=='—' else '0.0000000000000000000000000001'
 parts=candidate_parts(ext,g,s,sale,gain)
 exact=expected(ext,g,s,sale,gain);assert text(parts)==exact and text(from_wpf(parts))==exact
 assert exact.count('\n')==7
 fr=[x for x,r in parts if r=='Foreign'];yen=[x for x,r in parts if r=='Yen']
 assert fr==['('+g['ForeignCost']+')','('+s['ForeignCost']+')']
 assert yen==[(('¥' if ext else '円簿価 ')+a['YenCost']) for a in (g,s)]
 assert h(exact,27)<=h(old(ext,g,s,sale,gain),27)
 cases+=1
 if gain=='—':shape.append(parts)
def f(b):
 return text(candidate_parts(True,acc(fmt(b),fmt(b),fmt(b*100),'100'),controls[0]))
for n,p in [(499,500),(500,251),(501,252),(997,500),(998,500),(999,'BOOK_HOLD')]:
 old_result,g=pack(rows(n),n);result,gr=pack(rows(n,f),n)
 assert (old_result,result)==(p,p) and g==gr
for n,target in [(500,252),(998,'BOOK_HOLD')]:
 old_result,g=pack(rows(n,source_fn=lambda i:'根'*96 if i==1 else 'S'),n);result,gr=pack(rows(n,f,lambda i:'根'*96 if i==1 else 'S'),n)
 assert (old_result,result)==(target,target) and g==gr
assert pack(rows(500,f,lambda i:'根'*96),500)[0]=='BOOK_HOLD'
assert h(text(candidate_parts(True,controls[2],controls[3])),27)==170
# Real surrogate OOXML package; production uses ClosedXML rather than xlsxwriter.
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'};stream=io.BytesIO()
with xlsxwriter.Workbook(stream,{'in_memory':True}) as wb:
 sh=wb.add_worksheet('SYN')
 styles={role:wb.add_format({'font_size':8 if role=='Foreign' else 11,'bold':role=='Yen'}) for role in ('Context','Foreign','Yen')}
 wrap=wb.add_format({'text_wrap':True,'shrink':False})
 for i,parts in enumerate(shape):
  sh.write_string(i,0,'transaction-'+str(i))
  args=[a for t,r in parts for a in (styles[r],t)]
  assert sh.write_rich_string(i,2,*args,wrap)==0
with zipfile.ZipFile(stream) as z:
 sr=E.fromstring(z.read('xl/sharedStrings.xml'));sheet=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
 rs=sheet.findall('.//m:row',ns);assert len(rs)==len(shape)
 for i,(row,parts) in enumerate(zip(rs,shape),1):
  cs=row.findall('m:c',ns);assert len(cs)==2 and cs[1].get('r')=='C'+str(i)
  si=sr[int(cs[1].findtext('m:v',namespaces=ns))]
  runs=si.findall('m:r',ns);assert len(runs)==len(parts)
  for run,(t,r) in zip(runs,parts):
   assert run.findtext('m:t',namespaces=ns)==t
   assert run.find('m:rPr/m:sz',ns).get('val')== ('8' if r=='Foreign' else '11')
   assert (run.find('m:rPr/m:b',ns) is not None)==(r=='Yen')
print(json.dumps({'source_hashes':{x.name:git_hash(x) for x in P.glob('*.cs')},'independent_exact_layout_roles_cases':cases,'surrogate_xlsx_rows':len(shape),'packing_boundary_sequences':9,'legacy170_witness_preserved':True},indent=2))
