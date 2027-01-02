"""Independent actual SQLite DDL+indexed query, synthetic records only.
The C# method is not executed: compare existing scoped scan plus request check
to the proposed per-history operation check using the exact SQL query.
"""
import sqlite3,uuid,json,hashlib,re,itertools,pathlib,tempfile
source=pathlib.Path("mmf-jan2-a/formal/desktop/Mmf.Core/ManualFxReviewStore.cs").read_text()
ddl=re.search(r'const string FxLogSql="([^"]+)"',source).group(1)
head_ddl=re.search(r'const string FxHeadSql="([^"]+)"',source).group(1)
query=re.search(r'FxCmd\(db,tx,"(SELECT count\(\*\) FROM fx_review_log_v1 WHERE operation IN \(\$o,\$u8,\$le,\$be\))"',source).group(1)
def ident(k):return str(uuid.uuid5(uuid.NAMESPACE_OID,k))
def raw(op,kind):
  if kind=='u8':return op.encode('utf8')
  if kind=='u16le':return op.encode('utf-16-le')
  if kind=='u16be':return op.encode('utf-16-be')
  if kind=='upper':return op.upper()
  if kind=='bom':return b'\xef\xbb\xbf'+op.encode()
  if kind=='unrelated_u8':return ident('unrelated').encode()
  if kind=='unrelated_text':return ident('unrelated')
  raise ValueError(kind)
def count(c,op):
  return c.execute(query,dict(o=op,u8=op.encode(),le=op.encode('utf-16-le'),be=op.encode('utf-16-be'))).fetchone()[0]
results=[]
for encoding,sz,which,kind in itertools.product(['UTF-8','UTF-16le','UTF-16be'],[1,2,4],['first','last'],['none','u8','u16le','u16be','upper','bom','unrelated_u8','unrelated_text']):
 with tempfile.TemporaryDirectory() as tmp:
  p=pathlib.Path(tmp)/'scratch.sqlite'
  c=sqlite3.connect(p)
  c.execute('PRAGMA encoding="'+encoding+'"')
  c.execute(ddl);c.execute(head_ddl)
  ops=[ident('local-'+str(i)) for i in range(sz)]
  previous=''
  for i,op in enumerate(ops,1):
   body=json.dumps(dict(owner='local',op=op,previous=previous),sort_keys=True).encode()
   previous=hashlib.sha256(body).hexdigest()
   c.execute("INSERT INTO fx_review_log_v1 VALUES(?,?,?,?,?,?)",('local','synthetic',i,op,body,previous))
  c.execute("INSERT INTO fx_review_head_v1 VALUES(?,?,?,?,?)",('local','synthetic','ledger',sz,previous))
  if kind!='none':
   op=ops[0 if which=='first' else -1]
   c.execute("INSERT INTO fx_review_log_v1 VALUES(?,?,?,?,?,?)",('other','other-code',1,raw(op,kind),b'irrelevant synthetic peer', 'unread'))
  c.commit()
  before=tuple(c.iterdump())
  c.execute('BEGIN')
  own=c.execute("SELECT operation,typeof(operation),code,customer FROM fx_review_log_v1 WHERE customer=? AND code=? ORDER BY revision",('local','synthetic')).fetchall()
  assert [x[0] for x in own]==ops and all(x[1:] == ('text','synthetic','local') for x in own)
  old_restore=True
  old_append=count(c,ident('fresh-operation'))==0
  # Query solely returns global indexed hit counts, no peer body returned.
  counts=[count(c,op) for op in ops]
  new_restore=all(n==1 for n in counts)
  new_append=new_restore and old_append
  c.rollback()
  assert before==tuple(c.iterdump())
  plan=c.execute("EXPLAIN QUERY PLAN "+query,dict(o=ops[0],u8=ops[0].encode(),le=ops[0].encode('utf-16-le'),be=ops[0].encode('utf-16-be'))).fetchall()
  assert any('INDEX' in x[-1] for x in plan),plan
  results.append(dict(encoding=encoding,size=sz,which=which,kind=kind,old_restore=old_restore,old_append=old_append,new_restore=new_restore,new_append=new_append,counts=counts,query_plan=[x[-1] for x in plan]))
  c.close()
print(json.dumps(results,indent=2))
