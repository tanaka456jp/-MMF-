"""Synthetic-only SQLite fixture: read-only fixed-ID restore vs legacy implicit create/migrate.
Provider-independent model, not Microsoft.Data.Sqlite or C# acceptance."""
from pathlib import Path
import sqlite3, tempfile, hashlib, json, itertools, os, stat
from contextlib import closing
ROOT=Path(__file__).parent
DDL={"work":"CREATE TABLE work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)","external_work":"CREATE TABLE external_work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, security TEXT NOT NULL, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)","internal_work":"CREATE TABLE internal_work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)","special_annual":"CREATE TABLE special_annual(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, end_day TEXT NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)"}
tables=list(DDL); optional=tables[1:]
fixtures=0; old_mutations=new_mutations=old_missing_created=0; old_locked=new_readable=0
def conn(p,mode):
    return sqlite3.connect(p.as_uri()+'?mode='+mode,uri=True,timeout=0,isolation_level=None)
def signature(path):
    # Include existence of parent, database bytes, journal/WAL/SHM names.
    return(path.parent.exists(), path.exists(),hashlib.sha256(path.read_bytes()).hexdigest() if path.exists() else None,tuple(x.name for x in sorted(path.parent.glob(path.name+'-*'))))
def ensure(c,n):
    c.execute(DDL[n].replace('CREATE TABLE ', 'CREATE TABLE IF NOT EXISTS ',1))
    c.execute('CREATE INDEX IF NOT EXISTS '+n+'_customer ON '+n+'(customer,saved_at)')
def establish(p,labels,encoding):
    p.parent.mkdir(parents=True,exist_ok=True)
    with closing(conn(p,'rwc')) as db:
        db.execute('PRAGMA encoding="'+encoding+'"');db.execute('PRAGMA user_version=1')
        for n in labels:
            ensure(db,n)
            cols=['id','customer','saved_at','end_day','payload','digest']
            vals=['fixed','synthetic','2000','2001',b'fixture','synthetic']
            if n!='special_annual':cols+=['start_day','trade_count'];vals+=['2000',0]
            if n=='external_work':cols+=['security'];vals+=['sample']
            db.execute('INSERT INTO '+n+'('+','.join(cols)+') VALUES('+','.join('?'*len(cols))+')',vals)
def baseline(p,table,owner,key):
    p.parent.mkdir(parents=True,exist_ok=True)
    with closing(conn(p,'rwc')) as db:
        db.execute('BEGIN IMMEDIATE')
        v=db.execute('PRAGMA user_version').fetchone()[0]
        if v==0:
            if db.execute("SELECT COUNT(*) FROM sqlite_master WHERE NAME NOT LIKE 'sqlite_%'").fetchone()[0]:raise ValueError()
            ensure(db,'work');db.execute('PRAGMA user_version=1')
        elif v!=1:raise ValueError()
        for n in optional:ensure(db,n)
        db.commit()
        val=db.execute('SELECT payload FROM '+table+' WHERE id=? AND customer=?',(key,owner)).fetchone()
        return val[0] if val else None
def first_candidate(p,table,owner,key):
    with closing(conn(p,'ro')) as db:
        db.execute('BEGIN DEFERRED')
        if db.execute('PRAGMA main.user_version').fetchone()[0]!=1:raise ValueError()
        names=tuple(tables+[n+'_customer' for n in tables])
        ts=set();idx=set()
        for typ,name,sql in db.execute('SELECT type,name,sql FROM main.sqlite_schema WHERE name COLLATE NOCASE IN ('+','.join('?'*len(names))+')',names):
            if typ=='table' and name in DDL and sql==DDL[name] and name not in ts:ts.add(name);continue
            base=name.removesuffix('_customer')
            if typ=='index' and base in DDL and name==base+'_customer' and sql=='CREATE INDEX '+name+' ON '+base+'(customer,saved_at)' and base not in idx:idx.add(base);continue
            raise ValueError()
        if ts!=idx or 'work' not in ts or table not in ts:raise ValueError()
        val=db.execute('SELECT payload FROM '+table+' WHERE id=? AND customer=?',(key,owner)).fetchone()
        return val[0] if val else None
def v2_candidate(p,table,owner,key):
    with p.open('rb') as guard:
        h=guard.read(100)
        if len(h)!=100 or h[:16]!=b'SQLite format 3\0' or h[18:20]!=bytes([1,1]):raise ValueError()
        if any(Path(str(p)+s).exists() for s in ['-wal','-shm','-journal']):raise ValueError()
        return first_candidate(p,table,owner,key)
def check_namespace(p):
    # Portable model of the reparse/file/ancestor/sidecar checks. Windows
    # DriveType.Fixed, alternate spelling, share flags and kernel behavior
    # require native qualification and are not represented by Linux lstat.
    for directory in reversed(p.parents):
        if not stat.S_ISDIR(directory.lstat().st_mode):raise ValueError()
    if not stat.S_ISREG(p.lstat().st_mode):raise ValueError()
    # lstat semantics: a link itself is present even when its target is missing.
    if any(os.path.lexists(str(p)+s) for s in ['-wal','-shm','-journal']):raise ValueError()
def candidate(p,table,owner,key):
    check_namespace(p)
    with p.open('rb') as guard:
        h=guard.read(100)
        if len(h)!=100 or h[:16]!=b'SQLite format 3\0' or h[18:20]!=bytes([1,1]):raise ValueError()
        check_namespace(p)
        return first_candidate(p,table,owner,key)
def run(f,*args):
    try:return f(*args)
    except (OSError,ValueError, sqlite3.Error):return None
with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
    for encoding in ['UTF-8','UTF-16le','UTF-16be']:
      for mask in range(8):
       labels=['work']+[n for i,n in enumerate(optional) if (1<<i)&mask]
       for table, owner, key in itertools.product(tables,['synthetic','other'],['fixed','absent']):
        fixtures+=1
        for f in [baseline,candidate]:
            p=Path(tmp)/str(fixtures)/f.__name__/'work.sqlite';establish(p,labels,encoding)
            before=signature(p);actual=run(f,p,table,owner,key)
            assert actual==(b'fixture' if table in labels and owner=='synthetic' and key=='fixed' else None)
            changed=before!=signature(p)
            if f is baseline:old_mutations+=changed
            else:new_mutations+=changed;assert not changed
    missing=0
    for table, parent_present in itertools.product(tables,[False,True]):
        missing+=1
        for f in [baseline,candidate]:
            p=Path(tmp)/('missing'+str(missing))/f.__name__/'work.sqlite'
            if parent_present:p.parent.mkdir(parents=True)
            before=signature(p);assert run(f,p,table,'synthetic','fixed') is None
            if f is baseline:old_missing_created+=int(p.exists())
            else:assert signature(p)==before
    # While a normal save owns a writer reservation (rollback journal, uncommitted update),
    # old lookup also requires a writer; new lookup reads committed data without initializing.
    for n in tables:
        p=Path(tmp)/('busy'+n)/'work.sqlite';establish(p,tables,'UTF-8')
        with closing(conn(p,'rw')) as writer:
            writer.execute('BEGIN IMMEDIATE');writer.execute('UPDATE '+n+' SET payload=?',(b'uncommitted',))
            try:baseline(p,n,'synthetic','fixed');raise AssertionError('should have been locked')
            except sqlite3.OperationalError as ex:assert ex.sqlite_errorcode==sqlite3.SQLITE_BUSY;old_locked+=1
            assert run(candidate,p,n,'synthetic','fixed') is None and first_candidate(p,n,'synthetic','fixed')==b'fixture';new_readable+=1
            writer.rollback()
    # A clean WAL header by itself can create SQLite auxiliary files even in mode=ro.
    wal_control=0;v2_wal=0;sidecar_unchanged=0
    for n in tables:
        for f in [first_candidate,candidate]:
            p=Path(tmp)/('wal'+n)/f.__name__/'work.sqlite';establish(p,tables,'UTF-8')
            with closing(conn(p,'rw')) as db:assert db.execute('PRAGMA journal_mode=WAL').fetchone()[0]=='wal'
            before=signature(p);assert not before[-1]
            result=run(f,p,n,'synthetic','fixed')
            if f is first_candidate:
                assert result==b'fixture' and len(signature(p)[-1])==2;wal_control+=1
            else:assert result is None and signature(p)==before;v2_wal+=1
        for suffix in ['-wal','-shm','-journal']:
            p=Path(tmp)/('marker'+n+suffix)/'work.sqlite';establish(p,tables,'UTF-8')
            marker=Path(str(p)+suffix);marker.write_bytes(b'marker')
            before=signature(p);assert run(candidate,p,n,'synthetic','fixed') is None and signature(p)==before and marker.read_bytes()==b'marker';sidecar_unchanged+=1
    # Main-file symlinks have a different name for the source's live journal.
    # Directory aliases also cannot establish a unique source path. Prove the
    # conservative refusal with an actual SQLite transaction and stable controls.
    file_links_old=0; file_links_v3=0; dir_links_v3=0
    direct_journal_held=0; direct_clean_pass=0; stable_alias_v3=0
    hardlink_residual=0; dangling_link_held=0
    for n in tables:
        root=Path(tmp)/('alias'+n);p=root/'original'/'work.sqlite';establish(p,tables,'UTF-8')
        alias=root/'symbolic.sqlite';alias.symlink_to(p)
        directory_alias=root/'parent_symbolic';directory_alias.symlink_to(p.parent,target_is_directory=True)
        through_parent=directory_alias/p.name
        hard=root/'hard.sqlite';os.link(p,hard)
        assert p.stat().st_nlink==2 and hard.stat().st_ino==p.stat().st_ino
        with closing(conn(p,'rw')) as writer:
            writer.execute('BEGIN IMMEDIATE')
            writer.execute('UPDATE '+n+' SET payload=?',(b'pending',))
            journal=Path(str(p)+'-journal');assert journal.is_file()
            state=signature(p);marker=journal.read_bytes()
            assert run(v2_candidate,alias,n,'synthetic','fixed')==b'fixture';file_links_old+=1
            assert run(candidate,alias,n,'synthetic','fixed') is None;file_links_v3+=1
            assert run(candidate,through_parent,n,'synthetic','fixed') is None;dir_links_v3+=1
            assert run(candidate,p,n,'synthetic','fixed') is None;direct_journal_held+=1
            # V3 does not prove that the hardlink path names the unique DB.
            # This actual read only returns committed data with a live writer;
            # it is not evidence against the independent hot-journal failure.
            assert run(candidate,hard,n,'synthetic','fixed')==b'fixture';hardlink_residual+=1
            assert signature(p)==state and journal.read_bytes()==marker
            writer.rollback()
        for x in [alias,through_parent]:
            assert run(candidate,x,n,'synthetic','fixed') is None;stable_alias_v3+=1
        assert run(candidate,p,n,'synthetic','fixed')==b'fixture';direct_clean_pass+=1
        dangling=Path(str(p)+'-journal');dangling.symlink_to(root/'absent')
        assert not dangling.exists() and os.path.lexists(dangling)
        assert run(candidate,p,n,'synthetic','fixed') is None and dangling.is_symlink();dangling_link_held+=1
        dangling.unlink()
    # Malformed/version guard cases in controlled rollback-mode DB: fail closed, untouched.
    invalid=0
    for kind in ['foreign-version','wrong-source-table','missing-index','altered-index','missing-core']:
      for n in tables:
        p=Path(tmp)/(kind+n)/'work.sqlite';establish(p,tables,'UTF-8')
        with closing(conn(p,'rw')) as db:
            if kind=='foreign-version':db.execute('PRAGMA user_version=5')
            elif kind=='wrong-source-table':db.execute('ALTER TABLE '+n+' ADD COLUMN extra TEXT')
            elif kind=='missing-index':db.execute('DROP INDEX '+n+'_customer')
            elif kind=='altered-index':
                db.execute('DROP INDEX '+n+'_customer');db.execute('CREATE INDEX '+n+'_customer ON '+n+'(id)')
            else:db.execute('DROP TABLE work')
        before=signature(p);assert run(candidate,p,n,'synthetic','fixed') is None and signature(p)==before;invalid+=1
assert fixtures==384 and old_mutations==336 and not new_mutations and old_missing_created==8
print(json.dumps(dict(sqlite=sqlite3.sqlite_version,formats=3,valid_layout_route_identity_cases=fixtures,
    existing_valid_originals_changed_old=old_mutations,existing_valid_originals_changed_new=new_mutations,
    missing_inputs=missing,missing_created_old=old_missing_created,missing_created_new=0,
    reserved_writers=4,old_SQLITE_BUSY=old_locked,v2_uncommitted_writer_held=new_readable,unguarded_ro_created_WAL_sidecars=wal_control,v2_clean_wal_held_no_sidecars=v2_wal,v2_existing_markers_held_unchanged=sidecar_unchanged,
    malformed_schemas_held_unchanged=invalid,
    v2_file_symlink_active_journal_admitted=file_links_old,v3_file_symlink_active_held=file_links_v3,
    v3_ancestor_symlink_active_held=dir_links_v3,v3_canonical_active_journal_held=direct_journal_held,
    v3_canonical_clean_pass=direct_clean_pass,v3_stable_symlinks_held=stable_alias_v3,
    v3_dangling_sidecar_held=dangling_link_held,v3_hardlink_active_alias_still_admitted=hardlink_residual),sort_keys=True))
