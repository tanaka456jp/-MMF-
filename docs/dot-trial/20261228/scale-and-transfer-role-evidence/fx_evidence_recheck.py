"""Narrow independent SQL transaction witness for new evidence guard. Not .NET."""
from pathlib import Path
from tempfile import TemporaryDirectory
from contextlib import closing
import sqlite3,unicodedata,json,hashlib,itertools
roles=('basis','debit','credit','continuity','purchase')
refs=['SOURCE-ONE','3','SOURCE-ONE / p.3','取引一覧（統合） / SOURCE-ONE / p.3','SOURCE-ONE / p.3 / row 8','取引一覧（統合） / SOURCE-ONE / p.3 / row 8','SOURCE-ONE / 3 / 8']
def key(s): return ' '.join(unicodedata.normalize('NFKC',s).strip().upper().split())
def full(s):return ''.join(chr(ord(c)+0xfee0) if '!'<=c<='~' else '\u3000' if c==' ' else c for c in s)
aliases=refs+[full(refs[4]),'  source-one   /   p.3  / row 8  ']
safe=['SOURCE-ONE / p.3 / row 80 / distinct','SOURCE-TWO / p.3 / row 8','SOURCE-ONE / p.31','separate note','SOURCE-ONE original statement']
base=dict(zip(roles,safe))
def write(db,op,evidence,expected,gate=True):
 try:
  db.execute('BEGIN IMMEDIATE')
  db.execute('CREATE TABLE IF NOT EXISTS log (rev INTEGER PRIMARY KEY, op TEXT UNIQUE, body TEXT NOT NULL)')
  data=json.dumps(evidence,sort_keys=True,ensure_ascii=False)
  prior=db.execute('SELECT rev,body FROM log WHERE op=?',(op,)).fetchone()
  now=db.execute('SELECT coalesce(MAX(rev),0) FROM log').fetchone()[0]
  if prior:
   if prior[1]!=data:raise ValueError
   db.commit();return 'already'
  if now!=expected:raise ValueError
  if gate and evidence and set(map(key,evidence.values())) & set(map(key,refs)):raise ValueError
  db.execute('INSERT INTO log VALUES(?,?,?)',(now+1,op,data));db.commit();return 'ok'
 except ValueError:
  db.rollback();return 'reject'
with TemporaryDirectory() as d:
 with closing(sqlite3.connect(Path(d)/'synthetic.sqlite',isolation_level=None)) as db:
  db.execute('CREATE TABLE original_work(id INTEGER)')
  cases=0
  for role,alias in itertools.product(roles,aliases):
   assert write(db,'x',{**base,role:alias},0)=='reject'
   assert db.execute("SELECT COUNT(*) FROM sqlite_schema WHERE name='log'").fetchone()[0]==0
   cases+=1
  assert write(db,'base',base,0)=='ok'
  old=db.execute('SELECT * FROM log').fetchall()
  for role,alias in itertools.product(roles,aliases):
   assert write(db,'x',{**base,role:alias},1)=='reject'
   assert db.execute('SELECT * FROM log').fetchall()==old
   cases+=1
  revision=1
  for role in roles:
   bad={**base,role:refs[-1]}
   # Model historical entry from former product; later no mutation upon idempotent retry.
   assert write(db,'legacy-'+role,bad,revision,gate=False)=='ok';revision+=1
   old=db.execute('SELECT * FROM log').fetchall()
   assert write(db,'legacy-'+role,bad,revision)=='already'
   assert db.execute('SELECT * FROM log').fetchall()==old
   assert write(db,'legacy-'+role,base,revision)=='reject'
   assert write(db,'repair-'+role,base if role!='purchase' else None,revision)=='ok';revision+=1
  assert revision==11
print(json.dumps({'actualSQLite':True,'roles':len(roles),'aliases':len(aliases),'newRejectInvariance':cases,'legacyOperations':5,'recoveryModes':'correct/cancel','fullProductCSharp':False}))
