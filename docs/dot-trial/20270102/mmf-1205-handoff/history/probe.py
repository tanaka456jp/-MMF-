"""Actual synthetic SQLite operation-index differential, not CLR/product replay.
Precondition: selected local journal rows have passed all existing body, scope,
owner, continuity, evidence and stale-view checks. Exercise only the remaining
operation-index consistency check and attempted new-row admission.
"""
import hashlib,sqlite3,tempfile,json,re,uuid,itertools
from pathlib import Path
if not __debug__:raise RuntimeError("require assertions")
r=Path(__file__).resolve().parent
p="desktop/Mmf.Core/ManualFxReviewStore.cs"
def blob(path):
 b=path.read_bytes();return hashlib.sha1(b"blob "+str(len(b)).encode()+b"\x00"+b).hexdigest()
pins={
 "dedicated":("2d3c0d850bddfef305a9360f1f33696055152f0b","0d16ce7124b5c3c36bd623511d211280d2b812f7"),
 "formal":("ac1d73a8ecb5791e2378af71f36dd50f07f092e0","f7079339612a8c3b5588493b8313f655b5ac81bf")}
sqls=[];ddls=[]
for lane,(old,new) in pins.items():
 b=r/lane/"base"/p;c=r/lane/"candidate-final"/p
 assert blob(b)==old and blob(c)==new
 before=b.read_text();after=c.read_text()
 q='SELECT count(*) FROM fx_review_log_v1 WHERE operation IN ($o,$u8,$le,$be)'
 assert before.count(q)==after.count(q)==1
 assert 'foreach(var stored in list)' not in before
 assert 'foreach(var stored in list)' in after and 'FxOperationMultiplicity(db,tx,stored.Request.OperationId.ToString("D"))==1' in after
 assert 'FxScan(db,tx,owner,code,fingerprint,copy,requireUniqueOperations:true)' in after
 assert 'FxScan(db,tx,owner,code,hash,copy,requireUniqueOperations:true)' in after
 assert 'RestoreFxCore(owner,code,original,sourceRechecked,knownHead,requireUniqueOperations:false)' in after
 assert 'RestoreFxCore(owner,code,original,sourceRechecked,knownHead,requireUniqueOperations:true)' in after
 assert 'FxScan(db,tx,owner,code,hash,copy,requireUniqueOperations)' in after
 for name in ('ManualFxReferenceReplay.cs','FxProductPeriodReplay.cs','FxMixedProductPeriod.cs'):
  cpath=r/lane/"candidate-final"/"desktop/Mmf.Core"/name
  bpath=r/lane/"base"/"desktop/Mmf.Core"/name
  assert cpath.read_bytes()==bpath.read_bytes().replace(b'.RestoreFxReview(',b'.RestoreFxReviewForReference(')
  assert cpath.read_bytes().count(b'.RestoreFxReviewForReference(')==2
 assert after.index('FxNeed(cursor==head')<after.index('foreach(var stored in list)')<after.index('FxValidateActive(live,original,code)')
 ddl=[re.search(r'const string '+k+r'="([^"]+)";',after).group(1) for k in ('FxHeadSql','FxLogSql')]
 ddls.append(ddl);sqls.append(q)
assert ddls[0]==ddls[1] and sqls[0]==sqls[1]
sql=sqls[0]
h="A"*64
owner,code="SYN-OWNER","SYN-CODE"
peer,peer_code="OTHER","OTHER-CODE"
def guid(i):return str(uuid.UUID(int=int("0123456789abcdef0123456789ab0000",16)+i))
def bind(op):return dict(o=op,u8=op.encode('utf-8'),le=op.encode('utf-16-le'),be=op.encode('utf-16-be'))
def count(db,op):return db.execute(sql,bind(op)).fetchone()[0]
def put(db,u,c,rev,op):
 db.execute("INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES(?,?,?,?,?,?)",
            (u,c,rev,op,b'opaque synthetic input (post-body-validation model)',h))
def sh(path):return hashlib.sha256(path.read_bytes()).hexdigest()
results=[]
for enc,n in itertools.product(("UTF-8","UTF-16le","UTF-16be"),(1,3,127)):
 for idx in sorted({0,n-1}):
  for kind in ("none","history-UTF8","history-LE","history-BE","history-three","prospective-UTF8","unrelated","uppercase-text","BOM"):
   with tempfile.TemporaryDirectory() as td:
    path=Path(td)/"synthetic.sqlite"
    with sqlite3.connect(path) as db:
     db.execute(f"PRAGMA encoding='{enc}'")
     for ddl in ddls[0]:db.execute(ddl)
     ops=[guid(i+1) for i in range(n)]
     pending=guid(500)
     for i,o in enumerate(ops,1):put(db,owner,code,i,o)
     db.execute("INSERT INTO fx_review_head_v1 VALUES(?,?,?,?,?)",(owner,code,h,n,h))
     chosen=ops[idx]
     aliases={
      "none":[],
      "history-UTF8":[chosen.encode("utf-8")],
      "history-LE":[chosen.encode("utf-16-le")],
      "history-BE":[chosen.encode("utf-16-be")],
      "history-three":[chosen.encode(x) for x in ("utf-8","utf-16-le","utf-16-be")],
      "prospective-UTF8":[pending.encode("utf-8")],
      "unrelated":[guid(900).encode("utf-8")],
      "uppercase-text":[chosen.upper()],
      "BOM":[b'\xef\xbb\xbf'+chosen.encode("utf-8")],
     }[kind]
     for j,k in enumerate(aliases,1):put(db,peer,peer_code,j,k)
     db.commit()
     before=sh(path)
     plan=db.execute("EXPLAIN QUERY PLAN "+sql,bind(chosen)).fetchall()
     assert any("SEARCH" in row[3] and "operation=?" in row[3] for row in plan),plan
     db.execute("BEGIN")
     counts=[count(db,o) for o in ops]
     hist_conflict=kind.startswith("history-")
     assert (not all(k==1 for k in counts))==hist_conflict
     new_receipt=all(k==1 for k in counts)
     # Prior direct local read remains observable only. UI receipt/lease gate
     # old validated its scope, but not operation aliases. New gate rejects.
     old_receipt=True
     assert new_receipt == (not hist_conflict)
     db.rollback()
     assert sh(path)==before
     db.execute("BEGIN IMMEDIATE")
     old_append=count(db,pending)==0
     new_append=old_append and all(count(db,o)==1 for o in ops)
     assert old_append==(kind!="prospective-UTF8")
     assert new_append==(kind!="prospective-UTF8" and not hist_conflict)
     # Actual insert on a permitted gate to distinguish from a theoretical
     # count comparison; rollback even the old erroneously admitted branch.
     if old_append:
      put(db,owner,code,n+1,pending)
      assert db.execute("SELECT count(*) FROM fx_review_log_v1 WHERE customer=? AND code=?",(owner,code)).fetchone()[0]==n+1
     db.rollback()
     if new_append:
      db.execute("BEGIN IMMEDIATE")
      put(db,owner,code,n+1,pending);db.rollback()
     assert sh(path)==before
     results.append(dict(encoding=enc,rows=n,position=idx,peer=kind,old_receipt=old_receipt,new_receipt=new_receipt,
                         old_append=old_append,new_append=new_append,read_only_restore="unchanged",
                         rollback_bytes_equal=True))
summary={
 "classification":"SQLITE_INDEX_DIFFERENTIAL_NOT_CLR",
 "sqlite_version":sqlite3.sqlite_version, "scenarios":len(results),
 "old_false_receipt_now_held":sum(x["old_receipt"] and not x["new_receipt"] for x in results),
 "old_false_newop_admission_now_held":sum(x["old_append"] and not x["new_append"] for x in results),
 "append_already_held":sum(not x["old_append"] for x in results),
 "unchanged_append_allow":sum(x["old_append"] and x["new_append"] for x in results),
 "actual_index_seek_verified":True,
 "direct_local_restore":"UNCHANGED_READ_ONLY",
 "raw_workbook_evidence_or_CLR":"NOT_RUN",
 "scope_note":"Exact canonical D and three BOM-free byte aliases only; uppercase TEXT/BOM BLOB controls outside scope.",
 "cases":results}
print(json.dumps(summary,indent=2))
