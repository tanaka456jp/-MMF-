"""Physical SQLite protocol differential, synthetic special-year dependencies; not C# replay."""
import sqlite3,tempfile,hashlib,json,re
from pathlib import Path
r=Path(__file__).parent
cases=('normal','noop_open','peer_rollback','after_lock','previous_change','next_delete','ancestor_change','second_pair_change','aba','unrelated','prior_missing')
def ident(n):return f'00000000-0000-0000-0000-{n:012d}'
def packed(n):
 b=json.dumps({'synthetic':n}).encode();return b,hashlib.sha256(b).hexdigest().upper()
def insert(db,table,i,n):
 b,d=packed(n)
 if table=='special_annual':db.execute('INSERT INTO special_annual VALUES(?,?,?,?,?,?)',(ident(i),'Synthetic','2027-01-01T00:00:00.0000000+00:00','2027-12-31',b,d))
 else:db.execute('INSERT INTO work VALUES(?,?,?,?,?,?,?,?)',(ident(i),'Synthetic','2027-01-01T00:00:00.0000000+00:00','2027-01-01','2027-12-31',1,b,d))
def update(db,table,i,n):
 b,d=packed(n);db.execute(f'UPDATE {table} SET payload=?,digest=? WHERE id=?',(b,d,ident(i)))
def state(db):
 return {t:list(db.execute('SELECT * FROM '+t+' ORDER BY id')) for t in ('work','special_annual')}
def revision(c):return c.execute('PRAGMA data_version').fetchone()[0]
def replay(c,batch):
 dependencies=[('work',1,1),('work',2,2),('special_annual',3,3)]
 if batch:dependencies += [('work',4,4),('work',5,5)]
 return all(c.execute(f'SELECT payload,digest FROM {t} WHERE id=?',(ident(i),)).fetchone()==packed(n) for t,i,n in dependencies)
def run(path,work,version,journal,batch,case):
 ddl=re.search(r'cmd.CommandText="(CREATE TABLE work.*?PRAGMA user_version=1;)";',work).group(1)
 optional=re.findall(r'cmd.CommandText="(CREATE TABLE IF NOT EXISTS (?:external_work|internal_work|special_annual).*?)";',work);assert len(optional)==3
 def open_db():
  c=sqlite3.connect(path,isolation_level=None,timeout=0);c.execute('BEGIN IMMEDIATE')
  for group in optional:
   for cmd in group.split(';'):
    if cmd.strip():c.execute(cmd)
  c.commit();return c
 c=sqlite3.connect(path,isolation_level=None)
 assert c.execute('PRAGMA journal_mode='+journal).fetchone()[0]==journal
 c.executescript(ddl)
 for group in optional:c.executescript(group)
 for i in (1,2,4,5):insert(c,'work',i,i)
 insert(c,'special_annual',3,3)
 if case=='prior_missing':c.execute('DELETE FROM work WHERE id=?',(ident(1),))
 c.close()
 anchor=open_db() if version=='new' else None
 before=revision(anchor) if anchor else None
 read=open_db();valid=replay(read,batch);read.close()
 if not valid:
  if anchor:anchor.close()
  return {'decision':'prior_hold','inserted':0}
 peer=sqlite3.connect(path,isolation_level=None,timeout=0)
 if case=='previous_change':update(peer,'work',1,101)
 if case=='next_delete':peer.execute('DELETE FROM work WHERE id=?',(ident(2),))
 if case=='ancestor_change':update(peer,'special_annual',3,103)
 if case=='second_pair_change':update(peer,'work',5,105)
 if case=='aba':update(peer,'work',1,101);update(peer,'work',1,1)
 if case=='unrelated':insert(peer,'work',9,9)
 if case=='peer_rollback':peer.execute('BEGIN IMMEDIATE');update(peer,'work',1,101);peer.rollback()
 if case=='noop_open':z=open_db();z.close()
 if anchor is None:anchor=open_db()
 prior=state(anchor);anchor.execute('BEGIN IMMEDIATE');after=revision(anchor)
 if case=='after_lock':
  try:update(peer,'work',1,101);raise AssertionError('unexpected unlocked writer')
  except sqlite3.OperationalError as exc:assert 'lock' in str(exc).lower()
 if version=='new' and before!=after:
  anchor.rollback();decision='hold';assert state(anchor)==prior;inserted=0
 else:
  for i in range(10,12 if batch else 11):insert(anchor,'special_annual',i,100+i)
  anchor.commit();decision='saved';inserted=2 if batch else 1
 actual=state(anchor);valid_after=replay(anchor,batch)
 assert actual['work']==prior['work']
 assert [v for v in actual['special_annual'] if v[0] not in {ident(10),ident(11)}]==prior['special_annual']
 peer.close();anchor.close()
 check=sqlite3.connect(path);assert state(check)==actual;check.close()
 return {'decision':decision,'inserted':inserted,'valid_after':valid_after}
rows=[]
for lane in ('dedicated','formal'):
 old=(r/lane/'base/desktop/Mmf.Core/SpecialAnnualStore.cs').read_text()
 new=(r/lane/'candidate/desktop/Mmf.Core/SpecialAnnualStore.cs').read_text()
 work=(r/lane/'base/desktop/Mmf.Core/WorkStore.cs').read_text()
 assert 'PRAGMA data_version' in work
 for name,end in [('SaveSpecialAnnual(', 'static SavedSpecialAnnual InsertSpecialAnnual'),('SaveSpecialAnnualBatch(', 'SpecialSource ReadAnnualSource')]:
  section=new[new.index('public SavedSpecialAnnual'+('[] ' if 'Batch' in name else ' ')+name):new.index(end)]
  assert section.index('WorkDataVersion(db)')<section.index('var plan=' if 'Batch' not in name else 'var items=')<section.index('BeginTransaction(deferred:false)')<section.index('RequireUnchangedWorkDataVersion(db,tx,revision)')<section.index('InsertSpecialAnnual(db,tx')
 with tempfile.TemporaryDirectory() as tmp:
  for journal in ('delete','wal'):
   for batch in (False,True):
    for case in cases:
     if not batch and case=='second_pair_change':continue
     a,b=[run(Path(tmp)/f'{journal}-{batch}-{case}-{v}.sqlite',work,v,journal,batch,case) for v in ('old','new')]
     if case in ('previous_change','next_delete','ancestor_change','second_pair_change'):assert a['decision']=='saved' and not a['valid_after'] and b['decision']=='hold' and b['inserted']==0
     elif case in ('aba','unrelated'):assert a['decision']=='saved' and a['valid_after'] and b['decision']=='hold'
     else:assert a==b,(case,a,b)
     rows.append({'lane':lane,'journal':journal,'batch':batch,'case':case,'old':a,'new':b})
summary={'paired':len(rows),'physical_db_files':2*len(rows),'old_stale_link_batches':sum(x['old']['decision']=='saved' and not x['old'].get('valid_after',True) for x in rows),'new_stale_link_batches':sum(x['new']['decision']=='saved' and not x['new'].get('valid_after',True) for x in rows),'old_stale_links':sum(x['old']['inserted'] for x in rows if x['old']['decision']=='saved' and not x['old'].get('valid_after',True)),'conservative_holds':sum(x['old']['decision']=='saved' and x['old'].get('valid_after',False) and x['new']['decision']=='hold' for x in rows),'normal_preserved':sum(x['old']['decision']==x['new']['decision']=='saved' for x in rows),'prior_hold_preserved':sum(x['old']['decision']==x['new']['decision']=='prior_hold' for x in rows)}
(r/'RESULT.json').write_text(json.dumps({'summary':summary,'rows':rows},indent=2)+'\n');print(summary)
