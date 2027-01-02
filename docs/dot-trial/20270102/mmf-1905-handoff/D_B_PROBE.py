import sqlite3,tempfile,json,hashlib,collections
from pathlib import Path
ROOT=Path(__file__).resolve().parent
base=ROOT.parent/'mmf-jan2-1905-b'
for lane in ('dedicated','formal'):
 old=(base/lane/'base/desktop/Mmf.Core/WorkStore.cs').read_text()
 new=(base/lane/'candidate/desktop/Mmf.Core/WorkStore.cs').read_text()
 assert 'WorkDataVersion' not in old and 'parentRevision=WorkDataVersion(db);' in new and new.index('parentRevision=WorkDataVersion(db);')<new.index('AnnualContinuation.Verify(LoadChain(parent')
 assert new.index('using var tx=db.BeginTransaction(deferred:false);',new.index('parentRevision=WorkDataVersion(db);'))<new.index('RequireUnchangedWorkDataVersion(db,tx,revision);')<new.index('INSERT INTO work(id',new.index('parentRevision=WorkDataVersion(db);'))
def connect(p):return sqlite3.connect(p,isolation_level=None,timeout=.025)
def version(c):return c.execute('pragma data_version').fetchone()[0]
def test(p,mode,case,guard):
 db=connect(p);db.execute('pragma journal_mode='+mode);db.executescript("create table work(id text primary key, seq integer not null, amount integer not null);create index work_seq on work(seq);insert into work values('parent',1,1200);insert into work values('grandparent',0,1000);create table auxiliary(note text);")
 anchor=connect(p); loader=connect(p);peer=connect(p)
 v=version(anchor)
 # Simulate LoadChain's Open() transaction and no-op optional existing tables.
 for _ in range(3):
  loader.execute('begin immediate')
  loader.execute('create table if not exists work(id text primary key, seq integer not null, amount integer not null)')
  loader.execute('create index if not exists work_seq on work(seq)')
  loader.execute('commit')
  assert loader.execute('select seq,amount from work where id="parent"').fetchone()==(1,1200)
 verified=loader.execute('select id,seq,amount from work order by seq').fetchall()
 assert verified==[('grandparent',0,1000),('parent',1,1200)]
 if case=='parent_change':peer.execute("update work set amount=999 where id='parent'")
 if case=='parent_delete':peer.execute("delete from work where id='parent'")
 if case=='ancestor_change':peer.execute("update work set amount=999 where id='grandparent'")
 if case=='aba_restore':
  peer.execute("update work set amount=999 where id='parent'")
  peer.execute("update work set amount=1200 where id='parent'")
 if case=='unrelated':peer.execute("insert into auxiliary values('ordinary')")
 if case=='rollback':
  peer.execute('begin immediate');peer.execute("delete from work where id='parent'");peer.execute('rollback')
 if case=='read':peer.execute('select count(*) from work').fetchone()
 if case=='own_noop':anchor.execute('begin immediate');anchor.execute('create table if not exists auxiliary(note text)');anchor.execute('commit')
 if case=='other_noop':peer.execute('begin immediate');peer.execute('create table if not exists auxiliary(note text)');peer.execute('commit')
 if case=='other_zero_rows':peer.execute('update work set amount=10 where id="absent"')
 anchor.execute('begin immediate')
 w=version(anchor)
 late_block=None
 if case=='late_peer':
  try:peer.execute("delete from work where id='parent'")
  except sqlite3.OperationalError:late_block=True
  else:late_block=False
  assert late_block
 if guard and w!=v:
  anchor.execute('rollback');result='HOLD'
 else:
  anchor.execute("insert into work values('child',2,1400)");anchor.execute('commit');result='PASS'
 final=db.execute('select id,seq,amount from work order by seq').fetchall()
 for c in (db,anchor,loader,peer):c.close()
 return dict(result=result,changed=w!=v,late_block=late_block,final=final)
results=[]
with tempfile.TemporaryDirectory(dir=ROOT) as td:
 root=Path(td)
 for mode in ['DELETE','WAL']:
  for case in ['parent_change','parent_delete','ancestor_change','aba_restore','unrelated','rollback','read','own_noop','other_noop','other_zero_rows','late_peer','normal']:
   rec=dict(mode=mode,case=case)
   for b in ['old','new']:
    p=root/(mode+case+b+'.sqlite');rec[b]=test(p,mode,case,b=='new')
   expected='HOLD' if case in ('parent_change','parent_delete','ancestor_change','aba_restore','unrelated') else 'PASS'
   assert rec['new']['result']==expected,(case,rec)
   assert rec['old']['result']=='PASS'
   results.append(rec)
(ROOT/'b_annual_independent.json').write_text(json.dumps(results,indent=2))
print(len(results),collections.Counter((r['old']['result'],r['new']['result']) for r in results))
for r in results:print(r)
