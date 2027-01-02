"""Independent actual SQLite schema query with benign no-op test objects.
No object execution, no protected data, no native CLR/DB operation.
"""
import re,sqlite3,itertools,json,tempfile,pathlib
src=(pathlib.Path(__file__).resolve().parents[1]/'mmf-jan2-1305-b/formal/base/desktop/Mmf.Core/ManualFxReviewStore.cs').read_text()
ddl={k:re.search(r'const string '+k+'Sql="([^"]+)"',src)[1] for k in ['FxHead','FxLog']}
old=re.search(r'FxCmd\(db,tx,"(SELECT type,name,sql FROM sqlite_schema WHERE \(name LIKE \'fx_review_%\' OR tbl_name IN \(\$h,\$l\)\) AND name NOT GLOB \'sqlite_autoindex_\*\')',src)[1]
new=old.replace('tbl_name IN','tbl_name COLLATE NOCASE IN')
h='fx_review_head_v1';l='fx_review_log_v1'
records=[]
for enc,table,spelling,object_type in itertools.product(['UTF-8','UTF-16le','UTF-16be'],[h,l,'ordinary_scope'],['canonical','upper','mixed'],['none','trigger','index']):
 with tempfile.TemporaryDirectory(prefix='mmf-schema-noop-') as d:
  c=sqlite3.connect(str(pathlib.Path(d)/'synthetic.sqlite'))
  c.execute('PRAGMA encoding="'+enc+'"')
  for sql in ddl.values():c.execute(sql)
  c.execute('CREATE TABLE ordinary_scope(id INTEGER PRIMARY KEY, payload TEXT)')
  lexical=table if spelling=='canonical' else table.upper() if spelling=='upper' else ''.join(x.upper() if i%2 else x for i,x in enumerate(table))
  if object_type=='trigger':c.execute(f'CREATE TRIGGER synthetic_noop AFTER UPDATE ON "{lexical}" BEGIN SELECT 1; END')
  if object_type=='index':c.execute(f'CREATE INDEX synthetic_extra ON "{lexical}"({ "id" if table=="ordinary_scope" else "code"})')
  c.commit()
  before=tuple(c.iterdump())
  def admit(q):
   rows=c.execute(q,dict(h=h,l=l)).fetchall()
   return all(typ=='table' and name in (h,l) and sql in ddl.values() for typ,name,sql in rows) and len(rows)==2,[tuple(r[:2]) for r in rows]
  old_ok,old_seen=admit(old);new_ok,new_seen=admit(new)
  assert before==tuple(c.iterdump())
  stored=c.execute("SELECT tbl_name FROM sqlite_schema WHERE name IN ('synthetic_noop','synthetic_extra')").fetchone()
  records.append(dict(enc=enc,table=table,spelling=spelling,object=object_type,actual_tbl_name=stored[0] if stored else None,old=old_ok,new=new_ok,old_seen=old_seen,new_seen=new_seen))
  c.close()
print(json.dumps(records,ensure_ascii=False,indent=2))
