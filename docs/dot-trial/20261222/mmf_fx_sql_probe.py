"""Exercise the exact DDL and write statements in the 1b5f95c WorkStore/FX candidate.
Synthetic SQLite only; does not claim C# execution, tax acceptance or original authentication.
Usage: python3 sqlite_fx_review_probe.py path/to/desktop
"""
from pathlib import Path
import sqlite3,re,sys,tempfile,hashlib,json
from decimal import Decimal
root=Path(sys.argv[1])
old=(root/'Mmf.Core/WorkStore.cs').read_text()
new=(root/'Mmf.Core/ManualFxReviewStore.cs').read_text()
def quoted(pattern,src=new):
    match=re.search(pattern,src)
    assert match,pattern
    return match.group(1)
heads=quoted(r'const string FxHeadSql="([^"]+)";')
logs=quoted(r'const string FxLogSql="([^"]+)";')
add=quoted(r'FxCmd\(db,tx,"(INSERT INTO fx_review_log_v1[^"]+)"')
move=quoted(r'"(INSERT INTO fx_review_head_v1[^"]+ON CONFLICT[^"]+)"')
cols={x:quoted('const string '+x+'="([^"]+)";') for x in ('workCols','extCols','annualCols')}
base=re.findall(r'cmd.CommandText="(CREATE TABLE (?:IF NOT EXISTS )?[^"]+)";',old)
assert len(base)==4
passes=[]
def ok(label,x):
    assert x,label
    passes.append(label)
def caught(cls,fn):
    try:fn()
    except cls:return True
    return False
def row(db,u='SYN',c='USD-SYN',r=1,o='op-one',prev=0,pd='',reason='fictional'):
    # Deliberate distinct yen vs FX, and exact fractional quantity. Byte-level opacity is intentional.
    payload=('{"foreign":35.500000000001,"yen":4656.000000000001,"qty":30.000000000001,'+
        '"customer":'+json.dumps(u)+',"reason":'+json.dumps(reason)+'}').encode()
    dg=hashlib.sha256(payload).hexdigest().upper()
    a=dict(u=u,c=c,r=r,o=o,b=payload,d=dg,l='SYNTHETIC-SOURCE',pr=prev,pd=pd)
    db.execute(add,a)
    if db.execute(move,a).rowcount!=1:raise ValueError('stale receipt')
    return dg
with tempfile.TemporaryDirectory(prefix='synthetic-fx-sql-') as d:
    path=Path(d)/'isolated.db'
    a=sqlite3.connect(path,isolation_level=None,timeout=0);b=sqlite3.connect(path,isolation_level=None,timeout=0)
    for s in base:a.executescript(s)
    ok('original v1 schema is recognized without modification',all(a.execute('select sql from sqlite_schema where name=?',(name,)).fetchone()[0]=='CREATE TABLE '+name+cols[key] for name,key in [('work','workCols'),('internal_work','workCols'),('external_work','extCols'),('special_annual','annualCols')]))
    a.execute('BEGIN IMMEDIATE');a.execute(heads);a.execute(logs);a.rollback()
    ok('rolled-back first creation leaves no extension',a.execute("select count(*) from sqlite_schema where name like 'fx_review_%'").fetchone()[0]==0)
    a.execute('begin immediate');a.execute(heads);a.execute(logs)
    # Zero real DBs are touched, and the competing writer cannot begin while this tx owns the write slot.
    ok('second independent writer is excluded',caught(sqlite3.OperationalError,lambda:b.execute('begin immediate')))
    one=row(a);a.commit()
    ok('stored DDL equals canonical approved definitions',all(a.execute('select sql from sqlite_schema where name=?',(t,)).fetchone()[0]==s for t,s in [('fx_review_head_v1',heads),('fx_review_log_v1',logs)]))
    u,c,n,blob,dg=b.execute('select customer,code,revision,body,digest from fx_review_log_v1').fetchone()
    exact=json.loads(blob,parse_float=Decimal)
    ok('cross-connection reopen retains BLOB type',type(blob) is bytes and n==1)
    ok('exact currency, yen, quantity decimals survive reopening',all(exact[k]==Decimal(v) for k,v in [('foreign','35.500000000001'),('yen','4656.000000000001'),('qty','30.000000000001')]))
    ok('reopened body matches persisted digest',dg==one==hashlib.sha256(blob).hexdigest().upper())
    ok('duplicate global operation ID rejected',caught(sqlite3.IntegrityError,lambda:row(b,u='SYN-other',r=1,o='op-one')))
    ok('duplicate revision rejected',caught(sqlite3.IntegrityError,lambda:row(b,r=1,o='other')))
    b.execute('BEGIN IMMEDIATE')
    ok('stale writer cannot move verified head',caught(ValueError,lambda:row(b,r=2,o='op-two',prev=1,pd='incorrect parent')))
    b.rollback()
    ok('row insert from failed head compare rolled back',a.execute('select count(*) from fx_review_log_v1').fetchone()==(1,))
    b.execute('BEGIN IMMEDIATE');two=row(b,r=2,o='op-two',prev=1,pd=one,reason='synthetic correction');b.commit()
    ok('correct parent atomic append',a.execute('select revision,digest from fx_review_head_v1').fetchone()==(2,two))
    ok('immutable prior revision bytes preserved',a.execute('select digest from fx_review_log_v1 where revision=1').fetchone()==(one,))
    ok('old DB version remains one',a.execute('pragma user_version').fetchone()==(1,))
    ok('legacy snapshot tables not written',all(a.execute('select count(*) from '+t).fetchone()==(0,) for t in ('work','external_work','internal_work','special_annual')))
    a.close();b.close()
print(f'PASS {len(passes)}/{len(passes)} actual SQLite {sqlite3.sqlite_version}, synthetic SQL only; C# provider/Windows NOT_RUN')
for i,x in enumerate(passes,1):print(i,x)

