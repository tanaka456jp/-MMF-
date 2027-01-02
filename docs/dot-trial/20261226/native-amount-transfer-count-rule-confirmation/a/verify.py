"""Synthetic gate model, not executing .NET / SQLite or validating tax. Run from any directory."""
import hashlib,itertools,json,re,unicodedata
from collections import Counter
from decimal import Decimal
from pathlib import Path
d=Path(__file__).parent
src='desktop/Mmf.Core/FxProductPeriodReplay.cs'; reg='desktop/Mmf.Tests/FxProductPeriodTests.cs'
def blob(p):
 x=p.read_bytes(); return hashlib.sha1(b'blob '+str(len(x)).encode()+b'\0'+x).hexdigest()
assert blob(d/'base'/src)=='439b49b777bb58cbb5efd8be36087210baef75a0'
assert blob(d/'base'/reg)=='cc668c79833da817951947d77e26f352ab94bcb7'
old=(d/'base'/src).read_text(); new=(d/'candidate'/src).read_text()
assert 'CheckSequentialConfirmationPages' not in old
fn=new.split('    // A holding observation')[1].split('    // Prior period:')[0]
for needle in ["Id(s).Split('/').Select(part=>part.Trim())",'pages.Add(page)','role!=doc&&!role.StartsWith(doc+"/",StringComparison.Ordinal)','page!=null&&!pages.Contains(null)&&!pages.Contains(page)','Locator(f.ConfirmationSource)']:
 assert needle in fn
assert new[:new.index('    // A holding observation')]+new[new.index('    // Prior period:'):].replace('        CheckSequentialConfirmationPages(prior.Holdings.Where(x=>x.Code==scope.Code).Concat(h),fills);\n','')==old
assert 'FxSequentialConfirmationPageTests.Run(prior,ordinary,doc' in (d/'candidate'/reg).read_text()
n=lambda s:' '.join(unicodedata.normalize('NFKC',s).upper().split())
def loc(s):return '/'.join(p.strip() for p in n(s).split('/'))
def folio(s):
 if s.startswith('P.'): s=s[2:]
 elif s.startswith('P'): s=s[1:]
 s=s.lstrip(' ')
 return s.lstrip('0') or None if len(s)<=32 and s.isascii() and s.isdigit() else None
assert list(map(folio,['P.02','P 5','0','A','04/row 1']))==['2','5',None,None,None]
SHEET='残高明細'
def new_gate(records,role):
 # Exactly the new selector's normalized document-prefix / page rule.
 groups={}
 for doc,page in records:
  for name in [loc(doc),loc(SHEET)+'/'+loc(doc)]:
   groups.setdefault(name,set()).add(folio(loc(page)))
 role=loc(role)
 for doc,pages in groups.items():
  if role!=doc and not role.startswith(doc+'/'):continue
  p=folio(role[len(doc)+1:] if len(role)>len(doc) else '')
  if not p or None in pages or p in pages:return False
 return True
def old_gate(role):
 # Active fixed-fixture IDs and its raw ledger sources predate this change.
 used={'INDEPENDENT PRODUCT TERMS','PRIOR ACCOUNT HEADER','NEXT ACCOUNT HEADER','CREDIT 0','GENERAL COST 4','ROW-SOURCE','P9','ROW-SOURCE / P.P9 / ROW 101'}
 return n(role) not in used
def check_all(records,role,expected,cat):
 before=old_gate(role);after=before and new_gate(records,role)
 assert after==expected,(records,role,after,expected)
 key=('old_false_ready_fixed' if before and not expected else 'unchanged_valid' if expected else 'unchanged_existing_hold')
 counts[key]+=1;categories[cat]+=1
counts=Counter();categories=Counter()
for product,perq in [('stock',1),('bond',100)]:
 # Independently recompute the same fixture's balanced costs without any FX price or estimated accounting basis.
 g,s=[[40*perq,400,48000],[60*perq,600,72000]]
 s=[s[0]+10*perq,s[1]+200,s[2]+30000]
 frac=Decimal(10*perq)/g[0]
 g=[g[0]-10*perq,g[1]*(1-frac),g[2]*(1-frac)]
 if product=='stock':g=[g[0]+10*perq,g[1]+120,g[2]+18000]
 assert (g,s)==(([40,420,54000],[70,800,102000]) if product=='stock' else ([3000,300,36000],[7000,800,102000]))
 for same in [False,True]:
  prior='SYN-Holdings'; nextdoc=prior if same else 'SYN-Archive'
  records=[(prior,'101'),(prior,'105'),(prior,'109'),(prior,'109'),(nextdoc,'121')]
  for selected_row in range(2 if product=='bond' else 3):
   for doc,page in sorted(set(records)):
    for sheet,space,tag,zeros,suffix in itertools.product(['',SHEET+'/'],[' / ','/'],['','p.','P','Ｐ．'],['','00'],['','/row 12','/field']):
     check_all(records,sheet+doc+space+tag+zeros+page+suffix,False,'selected_holding_page')
    for bad in [doc,SHEET+'/'+doc,doc+'/folio ?'+page,doc+'/p.999/../'+page]:
     check_all(records,bad,False,'ambiguous_same_document')
    for independent in [doc+'/p.333','separate / p.'+page,doc+'Extra / p.'+page,'independent broker confirmation']:
     check_all(records,independent,True,'independent_controls')
   # No cross-product/label collapse; only target ledger's observations supplied, as in C# Where(...).
   check_all(records,'ignored unrelated security / p.101',True,'unrelated_security')
   for duplicate in ['credit 0','row-source / p.p9 / row 101','general cost 4']:
    check_all(records,duplicate,False,'preexisting_holds')
   check_all([('X','A-1')],'X / p.3',False,'unresolved_printed_folio')
   check_all([('X','A-1')],'other / p.3',True,'unrelated_to_unresolved_folio')
print(json.dumps({'result':'PASS','assertion_cases':sum(counts.values()),'outcomes':counts,'categories':categories,'pins':{p:blob(d/'candidate'/p) for p in (src,reg,'desktop/Mmf.Tests/FxSequentialConfirmationPageTests.cs')},'scope':'Python source-bound synthetic gate and independent fixture arithmetic; C# CLR, Windows, customer materials NOT_RUN'},indent=2))
