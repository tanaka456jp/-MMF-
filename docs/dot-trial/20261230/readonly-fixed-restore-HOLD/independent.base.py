from pathlib import Path
import sqlite3 as s, tempfile, itertools, json
from contextlib import closing,contextmanager
from collections import Counter
T='work internal_work external_work special_annual'.split()
def cols(t):
 c='id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, '
 if t=='external_work': c+='security TEXT NOT NULL, '
 c+='saved_at TEXT NOT NULL, '
 if t!='special_annual': c+='start_day TEXT NOT NULL, '
 c+='end_day TEXT NOT NULL, '
 if t!='special_annual': c+='trade_count INTEGER NOT NULL, '
 return c+'payload BLOB NOT NULL, digest TEXT NOT NULL'
def sql(t): return 'CREATE TABLE '+t+'('+cols(t)+')'
def ix(t): return 'CREATE INDEX '+t+'_customer ON '+t+'(customer,saved_at)'
def make(p,tables,wal=False,enc='UTF-8'):
 with closing(s.connect(p)) as c:
  c.execute("PRAGMA encoding='%s'"%enc);c.execute('PRAGMA user_version=1')
  for t in tables:
   c.execute(sql(t));c.execute(ix(t));v=['key','owner']+(['FX'] if t=='external_work' else [])+['2026-12-10']+([] if t=='special_annual' else ['2026-01-01'])+['2026-12-01']+([] if t=='special_annual' else [2])+[b'fixture','mock']
   c.execute('INSERT INTO '+t+' VALUES ('+','.join('?'*len(v))+')',v)
  c.commit()
  if wal:c.execute('PRAGMA journal_mode=WAL').fetchone()
def connect(p):return s.connect(p.as_uri()+'?mode=ro',uri=True,timeout=0,isolation_level=None)
def read(c,t):
 c.execute('BEGIN DEFERRED')
 try:
  if c.execute('PRAGMA main.user_version').fetchone()[0]!=1:return False
  names=T+[t+'_customer' for t in T]; tables=set();indexes=set()
  for typ,n,ddl in c.execute('SELECT type,name,sql FROM main.sqlite_schema WHERE name COLLATE NOCASE IN ('+','.join('?'*len(names))+')',names):
   if typ=='table' and n in T and ddl==sql(n):tables.add(n)
   elif typ=='index' and n.endswith('_customer') and n[:-9] in T and ddl==ix(n[:-9]):indexes.add(n[:-9])
   else:return False
  if not ('work' in tables and t in tables and tables==indexes):return False
  return c.execute('SELECT payload FROM '+t+' WHERE id=? AND customer=?',('key','owner')).fetchone()==(b'fixture',)
 finally:c.rollback()
def r(p,t):
 try:
  with closing(connect(p)) as c:return read(c,t)
 except s.Error:return False
def snap(d):return {f.name:f.read_bytes() for f in d.iterdir() if f.is_file()}
counts=Counter(); note={}
with tempfile.TemporaryDirectory() as tmp:
 d=Path(tmp)
 for regime,t in itertools.product([d/'absent'/'work',d/'work'],T):
  assert not r(regime,t) and not regime.exists() and not (d/'absent').exists();counts['missing_path_no_creation']+=1
 for enc,mask in itertools.product(['UTF-8','UTF-16le','UTF-16be'],range(16)):
  p=d/'w';ts=[t for i,t in enumerate(T) if mask&(1<<i)];make(p,ts,enc=enc);before=snap(d)
  for t in T:
   expect='work' in ts and t in ts
   assert r(p,t)==expect and snap(d)==before;counts['compatible' if expect else 'schema_hold']+=1
  p.unlink()
 for kind in ('missing_index','wrong_index','wrong_version','uppercase_ddl','extra_spacing_ddl','other_table'):
  p=d/'w';make(p,T)
  with closing(s.connect(p)) as c:
   if kind=='missing_index':c.execute('drop index internal_work_customer')
   elif kind=='wrong_index':c.executescript('drop index external_work_customer;create index external_work_customer on external_work(customer)')
   elif kind=='wrong_version':c.execute('pragma user_version=2')
   elif kind in ('uppercase_ddl','extra_spacing_ddl'):
    c.execute('drop index work_customer')
    c.execute('CREATE INDEX work_customer ON work(CUSTOMER,saved_at)' if kind=='uppercase_ddl' else 'CREATE INDEX work_customer ON work (customer, saved_at)')
   else:c.execute('create table extension(n text)')
   c.commit()
  before=snap(d)
  for t in T:assert r(p,t)==(kind=='other_table') and snap(d)==before;counts[kind]+=1
  p.unlink()
 p=d/'w';make(p,T)
 with closing(s.connect(p)) as w:
  w.execute('begin immediate');w.execute('update work set payload=?',(b'new',))
  before=snap(d)
  for t in T:assert r(p,t) and snap(d)==before;counts['rollback_writer_existing_snapshot']+=1
  w.rollback()
 p.unlink()
 make(p,T,wal=True);before=snap(d)
 assert list(before)==['w']
 with closing(connect(p)) as c:
  assert all(read(c,t) for t in T);note['closed_wal_while_reading']=sorted(snap(d))
 note['closed_wal_after_reader']=sorted(snap(d))
 assert p.read_bytes()==before['w']
 print(json.dumps({'sqlite':s.sqlite_version,'counts':counts,'wal':note},sort_keys=True))
