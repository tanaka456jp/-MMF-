"""Physical synthetic SQLite revision/lock differential for ordinary Save.
Not CLR replay, not native Microsoft.Data.Sqlite or OS-path security test.
"""
from pathlib import Path
import hashlib,json,re,sqlite3,tempfile
root=Path(__file__).parent
lanes=('dedicated','formal')
cases=('normal','legacy_optional_migration','peer_noop_migration','peer_rollback','peer_after_lock',
       'parent_update','parent_delete','ancestor_update','ancestor_delete','parent_aba_commits',
       'unrelated_commit','preexisting_bad_parent','preexisting_missing_parent',
       'parentless_peer_commit')
def g(n):return f'00000000-0000-0000-0000-{n:012d}'
def pack(amount,parent=None):
    b=json.dumps({'opening':amount,'previous':parent},sort_keys=True).encode()
    return b,hashlib.sha256(b).hexdigest().upper()
def row(n,amount,parent=None):
    b,d=pack(amount,parent)
    return g(n),'Synthetic','2027-01-01T00:00:00.1234567+00:00','2027-01-01','2027-12-31',1,b,d
def version(db):return db.execute('PRAGMA data_version').fetchone()[0]
def read_rows(db):return list(db.execute('SELECT * FROM work ORDER BY id'))
def schema_statements(s):
    root_stmt=re.search(r'cmd.CommandText="(CREATE TABLE work\(.*?PRAGMA user_version=1;)";',s).group(1)
    optional=re.findall(r'cmd.CommandText="(CREATE TABLE IF NOT EXISTS (?:external_work|internal_work|special_annual)\(.*?)";',s)
    assert len(optional)==3
    return root_stmt,optional
def init_open(path,optional):
    db=sqlite3.connect(path,isolation_level=None,timeout=0)
    db.execute('BEGIN IMMEDIATE')
    for statements in optional:
        for sql in statements.split(';'):
            if sql.strip():db.execute(sql)
    db.commit()
    return db
def update(db,n,amount):
    b,d=pack(amount,g(1) if n==2 else None)
    db.execute('UPDATE work SET payload=?,digest=? WHERE id=?',(b,d,g(n)))
def replay_parent(db,expected):
    # Minimal synthetic stand-in for replay's parent dependency, not actual tax formula.
    # Bound payload digest and predecessor chain before verifying opening 200.
    v=db.execute('SELECT payload,digest FROM work WHERE id=?',(g(2),)).fetchone()
    a=db.execute('SELECT payload,digest FROM work WHERE id=?',(g(1),)).fetchone()
    if not v or not a:return False
    if any(hashlib.sha256(b).hexdigest().upper()!=d for b,d in (v,a)):return False
    parent=json.loads(v[0]);anc=json.loads(a[0])
    return parent['opening']==expected and parent['previous']==g(1) and anc['opening']==100
def run(path,source,new,journal,case):
    ddl,optional=schema_statements(source)
    db=sqlite3.connect(path,isolation_level=None)
    assert db.execute('PRAGMA journal_mode='+journal).fetchone()[0]==journal
    db.executescript(ddl)
    db.executemany('INSERT INTO work VALUES(?,?,?,?,?,?,?,?)',[row(1,100),row(2,200,g(1))])
    if case!='legacy_optional_migration':
        for statements in optional:db.executescript(statements)
    if case=='preexisting_bad_parent':db.execute('UPDATE work SET digest=? WHERE id=?',('0'*64,g(2)))
    if case=='preexisting_missing_parent':db.execute('DELETE FROM work WHERE id=?',(g(2),))
    db.close()
    parentless=case=='parentless_peer_commit'
    anchor=None
    if new:
        anchor=init_open(path,optional)
        first=version(anchor) if not parentless else None
    load=init_open(path,optional)
    verified=parentless or replay_parent(load,200);load.close()
    if not verified:
        if anchor:anchor.close()
        return {'decision':'prior_hold','child_count':0,'verified':False}
    peer=sqlite3.connect(path,isolation_level=None,timeout=0)
    if case=='parent_update':update(peer,2,201)
    if case=='parent_delete':peer.execute('DELETE FROM work WHERE id=?',(g(2),))
    if case=='ancestor_update':update(peer,1,101)
    if case=='ancestor_delete':peer.execute('DELETE FROM work WHERE id=?',(g(1),))
    if case=='parent_aba_commits':
        update(peer,2,201);update(peer,2,200)
    if case in ('unrelated_commit','parentless_peer_commit'):peer.execute('INSERT INTO work VALUES(?,?,?,?,?,?,?,?)',row(4,400))
    if case=='peer_rollback':
        peer.execute('BEGIN IMMEDIATE');update(peer,2,201);peer.rollback()
    if case=='peer_noop_migration':
        # Same repeated migration SQL as Open: no schema changes to initialized DB.
        noop=init_open(path,optional);noop.close()
    if not new:anchor=init_open(path,optional);first=None
    initial_rows=read_rows(anchor)
    anchor.execute('BEGIN IMMEDIATE')
    after=version(anchor)
    peer_blocked=None
    if case=='peer_after_lock':
        try:update(peer,2,201);peer_blocked=False
        except sqlite3.OperationalError as e:
            assert 'lock' in str(e).lower();peer_blocked=True
    if new and first is not None and after!=first:
        anchor.rollback()
        assert read_rows(anchor)==initial_rows
        decision='hold'
    else:
        anchor.execute('INSERT INTO work VALUES(?,?,?,?,?,?,?,?)',row(3,200,None if parentless else g(2)))
        anchor.commit();decision='saved'
    rows=read_rows(anchor)
    child_count=sum(r[0]==g(3) for r in rows)
    if decision=='hold':assert child_count==0
    valid_after=parentless or replay_parent(anchor,200)
    assert [r for r in rows if r[0]!=g(3)]==initial_rows
    peer.close();anchor.close()
    # Verify physical reopened DB and independent peer change remains.
    proof=sqlite3.connect(path)
    assert read_rows(proof)==rows;proof.close()
    return {'decision':decision,'child_count':child_count,'verified':True,'valid_after':valid_after,
            'revision_changed':None if first is None else first!=after,'peer_blocked':peer_blocked}
results=[]
for lane in lanes:
 old=(root/lane/'base/desktop/Mmf.Core/WorkStore.cs').read_text()
 new=(root/lane/'candidate/desktop/Mmf.Core/WorkStore.cs').read_text()
 section=lambda s:s[s.index('public SavedWork Save(WorkSnapshot snapshot)'):s.index('// Non-STRICT V1:',s.index('public SavedWork Save(WorkSnapshot snapshot)'))]
 o,n=section(old),section(new)
 assert o.index('AnnualContinuation.Verify(LoadChain')<o.index('using var db=Open()')<o.index('INSERT INTO work')
 assert n.index('using var db=Open()')<n.index('parentRevision=WorkDataVersion(db)')<n.index('AnnualContinuation.Verify(LoadChain')<n.index('BeginTransaction(deferred:false)')<n.index('RequireUnchangedWorkDataVersion(db,tx,revision)')<n.index('INSERT INTO work')
 assert 'PRAGMA data_version' in new and 'WorkDataVersion(db,tx)!=expected' in new
 with tempfile.TemporaryDirectory(prefix='mmf-annual-revision-') as temp:
    for journal in ('delete','wal'):
      for case in cases:
        item={'lane':lane,'journal':journal,'case':case}
        for tag,src in [('old',old),('new',new)]:
            item[tag]=run(Path(temp)/(case+'-'+journal+'-'+tag+'.sqlite'),src,tag=='new',journal,case)
        if case in ('parent_update','parent_delete','ancestor_update','ancestor_delete'):
            assert item['old']['decision']=='saved' and not item['old']['valid_after']
            assert item['new']['decision']=='hold' and item['new']['child_count']==0
        elif case in ('parent_aba_commits','unrelated_commit'):
            assert item['old']['decision']=='saved' and item['old']['valid_after']
            assert item['new']['decision']=='hold'
        elif case.startswith('preexisting'):
            assert item['old']['decision']==item['new']['decision']=='prior_hold'
        else:
            assert item['old']['decision']==item['new']['decision']=='saved'
            assert item['old']['valid_after'] and item['new']['valid_after']
            if case=='peer_after_lock':assert item['old']['peer_blocked'] and item['new']['peer_blocked']
        results.append(item)
summary={
  'sqlite_version':sqlite3.sqlite_version,'paired':len(results),'physical_files':len(results)*2,
  'old_stale_children':sum(x['old']['decision']=='saved' and not x['old'].get('valid_after',True) for x in results),
  'new_stale_children':sum(x['new']['decision']=='saved' and not x['new'].get('valid_after',True) for x in results),
  'conservative_new_hold_on_semantically_restored_or_unrelated':sum(x['old']['decision']=='saved' and x['old'].get('valid_after',False) and x['new']['decision']=='hold' for x in results),
  'normal_saves_preserved':sum(x['old']['decision']==x['new']['decision']=='saved' for x in results),
  'prior_hold_preserved':sum(x['old']['decision']==x['new']['decision']=='prior_hold' for x in results),
  'details':results,
}
(root/'RESULT.json').write_text(json.dumps(summary,indent=2)+'\n')
print(json.dumps({k:v for k,v in summary.items() if k!='details'},indent=2))
