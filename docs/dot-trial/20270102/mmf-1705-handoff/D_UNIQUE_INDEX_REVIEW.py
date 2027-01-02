import sqlite3,tempfile,shutil,json
from pathlib import Path
from itertools import product
ROOT=Path(__file__).parent
for lane in ['dedicated','formal']:
 src=(ROOT.parent/'mmf-jan2-1705-b'/lane/'desktop/Mmf.Core/WorkStore.cs').read_text()
 assert 'PRAGMA main.index_list(' in src and 'indexRows.GetInt32(2)!=0 && indexRows.GetString(3)!="pk"' in src
ROOTDDL='(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)'
EXTDDL='(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, security TEXT NOT NULL, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)'
ANNDDL='(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, end_day TEXT NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)'
OWN={'work':ROOTDDL,'internal_work':ROOTDDL,'external_work':EXTDDL,'special_annual':ANNDDL}
def mk(db,table):
 db.execute('CREATE TABLE IF NOT EXISTS '+table+OWN[table]);db.execute('CREATE INDEX IF NOT EXISTS '+table+'_customer ON '+table+'(customer,saved_at)')
def row(db,t,id,customer):
 fields={'id':id,'customer':customer,'saved_at':'2027-01-02T00:00:00Z','start_day':'2026-01-01','end_day':'2026-12-31','trade_count':1,'payload':b'fake','digest':'F'*64,'security':'SYN'}
 columns=[x[1] for x in db.execute(f'PRAGMA table_info({t})')]
 db.execute('INSERT INTO '+t+' VALUES('+','.join('?' for _ in columns)+')',[fields[k] for k in columns])
def check(db,strong):
 db.execute('BEGIN')
 expected=dict(OWN)
 for typ,name,sql in db.execute("SELECT type,name,sql FROM sqlite_schema WHERE name COLLATE NOCASE IN ('work','internal_work','external_work','special_annual')"):
  if typ!='table' or name not in expected or sql!='CREATE TABLE '+name+expected.pop(name):db.rollback();return False
 if 'work' in expected:db.rollback();return False
 names={t+'_customer':t for t in OWN}
 for typ,name,owner,sql in db.execute("SELECT type,name,tbl_name,sql FROM sqlite_schema WHERE name COLLATE NOCASE IN ('work_customer','internal_work_customer','external_work_customer','special_annual_customer') OR (type='trigger' AND tbl_name COLLATE NOCASE IN ('work','internal_work','external_work','special_annual'))"):
  if typ!='index' or name not in names or owner!=names.pop(name) or sql!='CREATE INDEX '+name+' ON '+owner+'(customer,saved_at)':db.rollback();return False
 if strong:
  for t in OWN:
   if any(x[2] and x[3]!='pk' for x in db.execute('PRAGMA main.index_list('+t+')')):db.rollback();return False
 for t in OWN:mk(db,t)
 db.commit()
 return True
cases=[];counts={}
with tempfile.TemporaryDirectory() as td:
 root=Path(td)
 for idx,(table,kind) in enumerate(product(OWN,['unique-customer-collation','unique-expression','unique-partial','unique-saved-at','redundant-id','nonunique','nonunique-partial','unrelated-unique','missing-optional','plain'])):
  src=root/f'{idx}.db'
  with sqlite3.connect(src) as db:
   mk(db,'work')
   if kind!='missing-optional':mk(db,table)
   db.execute('PRAGMA user_version=1')
   if kind=='unique-customer-collation':db.execute(f'CREATE UNIQUE INDEX alternate_customer ON {table}(customer COLLATE NOCASE)')
   elif kind=='unique-expression':db.execute(f'CREATE UNIQUE INDEX alternate_expression ON {table}(lower(customer))')
   elif kind=='unique-partial':db.execute(f"CREATE UNIQUE INDEX alternate_partial ON {table}(customer) WHERE customer LIKE 'SYN%'")
   elif kind=='unique-saved-at':db.execute(f'CREATE UNIQUE INDEX alternate_timestamp ON {table}(customer,saved_at)')
   elif kind=='redundant-id':db.execute(f'CREATE UNIQUE INDEX alternate_id ON {table}(id)')
   elif kind=='nonunique':db.execute(f'CREATE INDEX alternate_customer ON {table}(customer DESC)')
   elif kind=='nonunique-partial':db.execute(f"CREATE INDEX alternate_partial ON {table}(customer) WHERE customer LIKE 'SYN%'")
   elif kind=='unrelated-unique':
    db.execute('CREATE TABLE unrelated(k text)');db.execute('CREATE UNIQUE INDEX alternate_unique ON unrelated(k)')
   # one existing row and distinct new id, same customer.
   if kind!='missing-optional':row(db,table,'SYN-001','SYN-CUST')
  original=src.read_bytes()
  outcomes=[]
  for strong in (False,True):
   f=root/f'{idx}-{strong}.db';shutil.copy2(src,f)
   try:
    with sqlite3.connect(f) as db:
     accepted=check(db,strong);saved=None
     if accepted:
      if kind=='missing-optional':row(db,table,'SYN-001','SYN-CUST')
      try:row(db,table,'SYN-002','SYN-CUST');db.commit();saved=True
      except sqlite3.IntegrityError:db.rollback();saved=False
    if not accepted:assert f.read_bytes()==original
   except Exception as ex:raise RuntimeError((table,kind,strong)) from ex
   outcomes.append((accepted,saved))
  assert outcomes[0]==(True,not kind.startswith('unique-'))
  expect=(False,None) if kind.startswith('unique-') or kind=='redundant-id' else (True,True)
  assert outcomes[1]==expect,(table,kind,outcomes)
  assert src.read_bytes()==original
  counts[kind]=counts.get(kind,0)+1
  cases.append(dict(table=table,kind=kind,old=outcomes[0],new=outcomes[1]))
print(counts,'pairs',len(cases))
(ROOT/'UNIQUE_INDEX_MODEL.json').write_text(json.dumps(dict(counts=counts,cases=cases),indent=2))
