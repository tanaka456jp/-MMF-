import sqlite3,tempfile,json,collections
from pathlib import Path
ROOT=Path(__file__).resolve().parent
def conn(p):return sqlite3.connect(p,isolation_level=None,timeout=.03)
def version(c):return c.execute('pragma data_version').fetchone()[0]
def test(p,journal,change,guard,batch):
 root=conn(p);root.execute('pragma journal_mode='+journal)
 root.executescript("create table work(id text primary key,value int);create table external_work(id text primary key,value int);create table internal_work(id text primary key,value int);create table special_annual(id text primary key,value int);create table irrelevant(id int);insert into work values('ordinary',11);insert into external_work values('external',22);insert into internal_work values('internal',33);insert into special_annual values('parent',44)")
 anchor=conn(p);reader=conn(p);peer=conn(p);before=version(anchor)
 for table in ('work','external_work','internal_work','special_annual'):
  # Simulate real source readers using initialized existing-schema Open.
  reader.execute('begin immediate');reader.execute(f'create table if not exists {table}(id text primary key,value int)');reader.execute('commit')
  assert reader.execute(f'select count(*) from {table}').fetchone()[0]==1
 if change in ('work','external_work','internal_work','special_annual'):peer.execute(f'update {change} set value=999')
 if change=='delete':peer.execute("delete from special_annual where id='parent'")
 if change=='aba':
  peer.execute('update special_annual set value=999');peer.execute('update special_annual set value=44')
 if change=='unrelated':peer.execute('insert into irrelevant values(1)')
 if change=='rollback':
  peer.execute('begin immediate');peer.execute('update external_work set value=999');peer.execute('rollback')
 if change=='noop':
  peer.execute('begin immediate');peer.execute('create table if not exists irrelevant(id int)');peer.execute('commit')
 anchor.execute('begin immediate')
 if change=='late':
  try:peer.execute('update work set value=999');raise AssertionError('peer mutation during lock')
  except sqlite3.OperationalError:pass
 after=version(anchor)
 if guard and before!=after:anchor.execute('rollback');result='HOLD'
 else:
  anchor.execute("insert into special_annual values('child-1',110)")
  if batch:anchor.execute("insert into special_annual values('child-2',120)")
  anchor.execute('commit');result='PASS'
 actual=root.execute("select id,value from special_annual where id like 'child-%' order by id").fetchall()
 assert len(actual)==(0 if result=='HOLD' else 2 if batch else 1)
 for x in (root,anchor,reader,peer):x.close()
 return result
r=[]
with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
 root=Path(tmp)
 for j in ('DELETE','WAL'):
  for batch in (False,True):
   for change in ('work','external_work','internal_work','special_annual','delete','aba','unrelated','rollback','noop','late','normal'):
    old=test(root/f'{len(r)}-old.sqlite',j,change,False,batch);new=test(root/f'{len(r)}-new.sqlite',j,change,True,batch)
    assert old=='PASS' and new==('HOLD' if change in ('work','external_work','internal_work','special_annual','delete','aba','unrelated') else 'PASS')
    r.append(dict(mode=j,batch=batch,change=change,old=old,new=new))
(ROOT/'b_special_annual_independent.json').write_text(json.dumps(r))
print(len(r),collections.Counter((x['old'],x['new'])for x in r))
