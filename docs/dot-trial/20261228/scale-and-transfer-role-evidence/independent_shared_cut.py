"""Independent sqlite transaction model for shared-cut recovery limitation.
Only source predicates used: FxScan old state, FxChange reservation, DraftBook shared-day,
and new V3 incoming alias gate. No C# / product schema / original input."""
import sqlite3,json,unicodedata
from contextlib import closing
BAD='source-1 / p.1 / row 8';GOOD='independently signed end of day 4'
def key(s):return ' '.join(unicodedata.normalize('NFKC',s).upper().split())
def write(db,who,kind,cuts,guard=True):
 try:
  db.execute('BEGIN IMMEDIATE')
  active=dict((i,json.loads(c)) for i,c in db.execute('SELECT id,cuts FROM active'))
  if guard and cuts and any(key(c[3])==key(BAD) for c in cuts):raise ValueError
  if kind=='register':
   if db.execute('SELECT count(*) FROM used WHERE id=? OR period=?',(who,str([c[0] for c in cuts]))).fetchone()[0]:raise ValueError
   db.execute('INSERT INTO used VALUES(?,?)',(who,str([c[0] for c in cuts])))
   db.execute('INSERT INTO active VALUES(?,?)',(who,json.dumps(cuts)));active[who]=cuts
  elif kind=='correct':
   db.execute('UPDATE active SET cuts=? WHERE id=?',(json.dumps(cuts),who));active[who]=cuts
  else:
   db.execute('DELETE FROM active WHERE id=?',(who,));active.pop(who)
  if 'B' in active and 'A' not in active:raise ValueError # dependent purchase requires prior active transfer
  if set(active)=={'A','B'}:
   a,b=active['A'][1],active['B'][0];assert a[0]==b[0]
   if a[1:3]!=b[1:3] or key(a[3])!=key(b[3]):raise ValueError
  db.commit();return True
 except ValueError:
  db.rollback();return False
def open_db():
 db=sqlite3.connect(':memory:',isolation_level=None);db.executescript('CREATE TABLE active(id TEXT PRIMARY KEY,cuts TEXT);CREATE TABLE used(id TEXT PRIMARY KEY,period TEXT UNIQUE);')
 return db
oldA=[[0,4,8,'first original'],[4,6,6,BAD]];oldB=[[4,6,6,BAD],[9,7,7,'last original']]
newA=[oldA[0],[4,6,6,GOOD]];newB=[[4,6,6,GOOD],oldB[1]]
for guard in [False,True]:
 with closing(open_db()) as db:
  assert write(db,'A','register',oldA,False) and write(db,'B','register',oldB,False)
  before=db.execute('SELECT * FROM active ORDER BY id').fetchall()
  assert not write(db,'A','correct',newA,guard)
  assert not write(db,'B','correct',newB,guard)
  assert not write(db,'A','cancel',None,guard) # B dependent; no mutation
  assert db.execute('SELECT * FROM active ORDER BY id').fetchall()==before
  assert write(db,'B','cancel',None,guard)
  assert write(db,'A','correct',newA,guard)
  assert not write(db,'B','register',newB,guard) # old ID reserved
  assert not write(db,'C','register',newB,guard) # old interval reserved
with closing(open_db()) as db:
 assert not write(db,'A','register',oldA,True)
 assert db.execute('SELECT count(*) FROM active').fetchone()[0]==0
 assert write(db,'A','register',newA,True) and write(db,'B','register',newB,True)
 assert db.execute('SELECT count(*) FROM active').fetchone()[0]==2
print(json.dumps({'model':'shared-cut pair','old_pair_single_role_repair':'HOLD before and after V3','dependent_cancel':'HOLD before and after V3','correct_cancelled_interval_rewrite':'HOLD before and after V3','fresh_bad_pair':'rejected now','fresh_good_shared_pair':'accepted','actualSQLite':True,'productClr':False}))
