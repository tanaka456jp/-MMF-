import sqlite3,json,re,unicodedata,collections,itertools
from pathlib import Path
ROOT=Path(__file__).resolve().parent
base=ROOT.parent/'mmf-jan2-1905-a'
old=(base/'dedicated/desktop/Mmf.Core/FxMixedProductPeriod.cs').read_text()
new=(base/'dedicated-candidate/desktop/Mmf.Core/FxMixedProductPeriod.cs').read_text()
assert new==(base/'formal-candidate/desktop/Mmf.Core/FxMixedProductPeriod.cs').read_text()
assert old==(base/'formal/desktop/Mmf.Core/FxMixedProductPeriod.cs').read_text()
assert 'explicitRolePages' not in old and 'Need(explicitRolePages.Add((document,page))' in new
def norm(x):
 return ' '.join(unicodedata.normalize('NFKC',x).strip().upper().split())
def compact(x):return ''.join(c for c in norm(x) if c.isalnum())
def folio(x):
 n=x[2:] if x.startswith('P.') else (x[1:] if x.startswith('P') else x)
 n=n.lstrip(' ')
 return (n.lstrip('0') or None) if re.fullmatch('[0-9]{1,32}',n) else None
def pair(x):
 p=[i.strip() for i in norm(x).split('/')]
 if len(p)!=2:return None
 doc=compact(p[0]);page=folio(p[1])
 return (doc,page) if doc and page else None
def gate(locators,new):
 ids=set();compact_ids=set();pages=set()
 for raw in locators:
  id=norm(raw);key=compact(raw)
  if not key or id in ids or key in compact_ids:return 'prior_hold'
  ids.add(id);compact_ids.add(key)
  if new and (p:=pair(raw)):
   if p in pages:return 'new_hold'
   pages.add(p)
 return 'pass'
roles=['terms','ordinary_header','opening_evidence','opening_general_cost','opening_specific_cost','closing_evidence','closing_general_cost','closing_specific_cost','move1_inventory','move1_basis','move1_debit','move1_credit','move1_continuity','move2_inventory','move2_basis','move2_debit','move2_credit','move2_continuity','fill1','fill2']
default={x: 'independent source '+x for x in roles}
cases=[]
for i,(a,b) in enumerate(itertools.combinations(roles,2)):
 doc='Synthetic evidence '+str(i)
 normaldoc=doc+' separate'
 for x,y,k in [(doc+' / p.21',doc+'／Ｐ０２１','alias'),
               (doc+' / P.021',doc+' / 21','alias'),
               (doc+' / p.21',doc+' / P.22','control'),
               (doc+' / p.21',normaldoc+' / P.021','control'),
               (doc+' / p.21 / row 6',doc+' / P.021 / row 7','control'),
               (doc+' sep alpha',doc+' sep beta','control'),
               (doc+' / P21',doc+' / p.21','prior_hold')]:
  row=default.copy();row[a]=x;row[b]=y
  cases.append((a,b,k,row))
file=ROOT/'a_mixed_independent.sqlite';file.unlink(missing_ok=True)
conn=sqlite3.connect(file);conn.execute('create table source_roles(case_id int, role text, locator text, quantity text, usd text, yen text)')
for idx,(_,_,_,r) in enumerate(cases):
 for role,loc in r.items():
  conn.execute('insert into source_roles values(?,?,?,?,?,?)',(idx,role,loc,'1.25','22.75','3000'))
conn.commit();conn.close();original=file.read_bytes()
conn=sqlite3.connect('file:'+str(file)+'?mode=ro',uri=True)
results=[]
for idx,(a,b,k,_) in enumerate(cases):
 rows=conn.execute('select locator,quantity,usd,yen from source_roles where case_id=? order by rowid',(idx,)).fetchall();l=[x[0] for x in rows]
 old=gate(l,False);new=gate(l,True)
 assert old==('prior_hold' if k=='prior_hold' else 'pass') and new==('new_hold' if k=='alias' else old),(a,b,k,old,new)
 assert all(x[1:]==('1.25','22.75','3000') for x in rows)
 results.append(dict(a=a,b=b,kind=k,old=old,new=new))
conn.close();assert original==file.read_bytes()
(ROOT/'a_mixed_independent.json').write_text(json.dumps(results))
print(len(results),collections.Counter((x['kind'],x['old'],x['new']) for x in results))
