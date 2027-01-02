"""Actual synthetic SQLite catalog selection under fixed C# gate queries.
No trigger body executed, product CLR not run. Independent source pins verified.
"""
import hashlib,json,re,sqlite3,tempfile,itertools
from pathlib import Path
r=Path(__file__).resolve().parent
def blob(p):
 b=p.read_bytes();return hashlib.sha1(b"blob "+str(len(b)).encode()+bytes(1)+b).hexdigest()
core="desktop/Mmf.Core/ManualFxReviewStore.cs"
pins={"dedicated":("0d16ce7124b5c3c36bd623511d211280d2b812f7","2deae05fd8d998b8c2b1a3e896e181e681e52edd"),
      "formal":("f7079339612a8c3b5588493b8313f655b5ac81bf","b6570cc9f936baf82823485f9c4a65a7b9adbd7d")}
queries=[]
for lane,(expected_old,expected_new) in pins.items():
 base=r/lane/"base"/core;candidate=r/lane/"candidate-v2"/core
 assert blob(base)==expected_old and blob(candidate)==expected_new
 old,new=base.read_text(),candidate.read_text()
 q=lambda s:re.search(r'FxCmd[(]db,tx,"(SELECT type,name,sql FROM sqlite_schema[^"]+)"',s).group(1)
 old_q,new_q=q(old),q(new)
 assert new_q==old_q.replace("tbl_name IN","tbl_name COLLATE NOCASE IN")
 # Actual row admission guard remains byte-identical.
 guard='r.GetString(0)=="table"&&(n==FxHead||n==FxLog)&&!r.IsDBNull(2)&&\n                r.GetString(2)==(n==FxHead?FxHeadSql:FxLogSql)&&seen.Add(n)'
 assert guard in old and guard in new
 ddls=[re.search(r'const string '+n+r'="([^"]+)";',old).group(1) for n in ("FxHeadSql","FxLogSql")]
 assert all(ddl in new for ddl in ddls)
 queries.append((old_q,new_q,ddls))
assert queries[0]==queries[1]
old_sql,new_sql,ddls=queries[0]
head,log="fx_review_head_v1","fx_review_log_v1"
canonical=dict(zip((head,log),ddls))
variants={
 "plain-canonical":lambda s:s,
 "plain-uppercase":lambda s:s.upper(),
 "plain-title":lambda s:"_".join(t.capitalize() for t in s.split("_")),
 "double-quoted-uppercase":lambda s:'"'+s.upper()+'"',
 "bracket-title":lambda s:"["+"_".join(t.capitalize() for t in s.split("_"))+"]",
 "backtick-uppercase":lambda s:"`"+s.upper()+"`",
}
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def gate(rows):
 seen=set()
 for kind,name,sql in rows:
  if kind!="table" or name not in canonical or sql!=canonical[name] or name in seen:return False
  seen.add(name)
 return seen==set(canonical)
cases=[]
for enc,target,variant,kind in itertools.product(("UTF-8","UTF-16le","UTF-16be"),
                   (head,log,"work"),variants,
                   ("none","anonymous-trigger","prefixed-trigger","anonymous-index")):
 with tempfile.TemporaryDirectory() as temp:
  p=Path(temp)/"synthetic_catalog.sqlite"
  with sqlite3.connect(p) as db:
   db.execute(f"PRAGMA encoding='{enc}'")
   for ddl in ddls:db.execute(ddl)
   db.execute("CREATE TABLE work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)")
   table=variants[variant](target)
   if kind.endswith("trigger"):
    name="fx_review_fixture" if kind=="prefixed-trigger" else "synthetic_unrelated_name"
    db.execute(f"CREATE TRIGGER {name} BEFORE INSERT ON {table} BEGIN SELECT 1; END;")
   elif kind=="anonymous-index":
    name="synthetic_unrelated_name"
    column="id" if target=="work" else "revision"
    db.execute(f"CREATE INDEX {name} ON {table} ({column})")
   db.commit()
  initial=sha(p)
  with sqlite3.connect(p.as_uri()+"?mode=ro",uri=True) as db:
   params={"h":head,"l":log}
   old=gate(db.execute(old_sql,params).fetchall())
   new=gate(db.execute(new_sql,params).fetchall())
   attached=db.execute("SELECT type,name,tbl_name FROM sqlite_schema WHERE name IN ('fx_review_fixture','synthetic_unrelated_name')").fetchall()
  assert sha(p)==initial
  expected=(kind=="none" or target=="work" and kind!="prefixed-trigger")
  # Prefix filter remains conservative even if attached elsewhere.
  assert new==expected,(enc,target,variant,kind,attached,new)
  if new!=old:
   assert old and not new and target in (head,log) and kind=="anonymous-trigger" and variant!="plain-canonical"
  cases.append(dict(encoding=enc,target=target,identifier=variant,object=kind,
                    catalog=attached,old_accept=old,new_accept=new,bytes_unchanged=True))
print(json.dumps({"classification":"ACTUAL_SQLITE_CATALOG_QUERY_NOT_CLR",
 "sqlite_version":sqlite3.sqlite_version,"scenarios":len(cases),
 "old_false_accept_now_rejected":sum(c["old_accept"] and not c["new_accept"] for c in cases),
 "normal_unchanged":sum(c["old_accept"] and c["new_accept"] for c in cases),
 "rejected_unchanged":sum(not c["old_accept"] and not c["new_accept"] for c in cases),
 "actual_triggers_executed":0,"native_product":"NOT_RUN","cases":cases},indent=2))
