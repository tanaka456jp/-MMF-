import pathlib
SOURCE=pathlib.Path("FxMixedProductPeriod.cs").read_text(encoding="utf-8")
import re,unicodedata,itertools
from collections import Counter
for clause in ("Need(PhysicalPage(x.Page)", "Need(PhysicalPage(r.Page)", "rawPages.Contains(MixedKey(r.Source)", "parts.Length!=2", "!PhysicalPage(token[2..])||known.Contains(token[2..])", "Need(!ids.Any(HoldingCollision)"):
 assert clause in SOURCE,clause
def ident(s): return ' '.join(unicodedata.normalize('NFKC',s).strip().upper().split())
def mk(s): return ''.join(x for x in ident(s) if x.isalnum())
def phy(s): return s.isascii() and s.isdecimal() and 1<=len(s)<=8 and s[0]!='0'
docs={'FIRSTTRANSFERRECORDS':{'1','2'},'TRADES':{'10','11'}}
roles=set(docs)|set.union(*docs.values());locations=set()
for doc,pages in list(docs.items())[:1]:
 for page in pages:
  for pf in ['', 'p.']:
   for sf in ['', '残高明細 / ']:
    v=mk(sf+doc+' / '+pf+page);locations.add(v);roles.add(v)
def rejected(s):
 k=mk(s); 
 if k in roles or any(k.startswith(a+'ROW') and k[len(a)+3:].isascii() and k[len(a)+3:].isdigit() for a in locations):return True
 for doc,known in docs.items():
  if doc not in k:continue
  u=ident(s).split('/')
  if len(u)!=2 or not u[0].strip() or mk(u[0])!=doc:return True
  t=u[1].strip()
  if not t.startswith('P.') or not phy(t[2:]) or t[2:] in known:return True
 return False
c=Counter()
for doc,occupied in docs.items():
 for num,pf,sep,suffix in itertools.product(('1','2','10','11','18','01','0','000000001','1LINE8','第1頁','１'),('p.','','page '),(' / ','/'),('',' / row 8',' / 8',' / any field')):
  citation=doc+sep+pf+num+suffix
  number=unicodedata.normalize('NFKC',num)
  expected_block=not (pf=='p.' and not suffix and bool(re.fullmatch(r'[1-9][0-9]{0,7}',number)) and number not in occupied)
  assert rejected(citation)==expected_block,(citation,expected_block)
  c['role_reject' if expected_block else 'role_other_page']+=1
for num in ['1','2','10','18','01','p.1','0','99999999','999999999','１','1LINE8']:
 expected_reject = num in ['1','2','01','p.1','0','999999999','１','1LINE8']
 assert ((not phy(num)) or num in docs['FIRSTTRANSFERRECORDS'])==expected_reject
 c['row_reject' if expected_reject else 'row_other_page']+=1
print(dict(c))
