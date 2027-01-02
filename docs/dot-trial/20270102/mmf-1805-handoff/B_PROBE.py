"""Source-bound physical SQLite schema-stage differential; no FX evidence replay."""
from pathlib import Path
import json,sqlite3,re,tempfile
r=Path(__file__).parent;allrows=[]
for lane in ('dedicated','formal'):
 old=(r/lane/'base/desktop/Mmf.Core/ManualFxReviewStore.cs').read_text()
 new=(r/lane/'candidate/desktop/Mmf.Core/ManualFxReviewStore.cs').read_text()
 def string(src,name):return re.search(r'const string '+name+r'="([^"]+)";',src)[1]
 base={k:"CREATE TABLE "+k+string(old,v) for k,v in [('work','workCols'),('internal_work','workCols'),('external_work','extCols'),('special_annual','annualCols')]}
 head=string(old,'FxHeadSql');log=string(old,'FxLogSql')
 qbase=re.search(r'baseTable=FxCmd\(db,tx,"([^"]+)"',old)[1]
 qold=re.search(r'schema=FxCmd\(db,tx,"([^"]+)"',old)[1]
 qnew=re.search(r'schema=FxCmd\(db,tx,"([^"]+)"',new)[1]
 assert qnew==qold.replace("name LIKE 'fx_review_%'","substr(name,1,10) COLLATE NOCASE='fx_review_'")
 assert qbase in new and head in new and log in new
 tables={'fx_review_head_v1':head,'fx_review_log_v1':log}
 rootddl=';'.join(base.values())+';'
 fxddl=head+';'+log+';'
 peer="CREATE TABLE unrelated(x TEXT);INSERT INTO unrelated VALUES('synthetic peer');"
 # Existing schema-state coverage, no product evidence values are invented.
 scenarios=[]
 near=[
  ('wildcards_both',"CREATE TABLE fxXreviewYnotes(note TEXT);INSERT INTO fxXreviewYnotes VALUES('synthetic peer');"),
  ('wildcard_first',"CREATE TABLE fxXreview_notes(note TEXT);INSERT INTO fxXreview_notes VALUES('synthetic peer');"),
  ('wildcard_second',"CREATE VIEW fx_reviewXview AS SELECT x FROM unrelated;"),
  ('wildcard_index',"CREATE INDEX fxXreview_index ON unrelated(x);"),
  ('wildcard_trigger',"CREATE TRIGGER fxXreviewYtrigger AFTER INSERT ON unrelated BEGIN SELECT 1; END;"),
  ('wildcards_unicode','CREATE TABLE "fx＿review＿notes"(note TEXT);'),
 ]
 normal=[
  ('canonical',''),
  ('unrelated_index',"CREATE INDEX unrelated_index ON unrelated(x);"),
  ('no_separator',"CREATE TABLE fxreview_notes(x);"),
  ('no_tail_separator',"CREATE TABLE fx_review(x);"),
 ]
 reserved=[
  ('reserved',"CREATE TABLE fx_review_unknown(x);"),
  ('reserved_caps',"CREATE TABLE FX_REVIEW_UNKNOWN(x);"),
  ('reserved_view',"CREATE VIEW Fx_Review_extra AS SELECT x FROM unrelated;"),
  ('reserved_index',"CREATE INDEX fx_review_extra ON unrelated(x);")
 ]
 for stage,existing in [('initialize',False),('restore',True)]:
  for label,ddl in near:scenarios.append((stage,label,rootddl+(fxddl if existing else '')+peer+ddl,'near'))
  for label,ddl in normal:scenarios.append((stage,label,rootddl+(fxddl if existing else '')+peer+ddl,'normal'))
  for label,ddl in reserved:scenarios.append((stage,label,rootddl+(fxddl if existing else '')+peer+ddl,'held'))
 scenarios.extend([
  ('restore','unknown_attached_index',rootddl+fxddl+peer+'CREATE INDEX extra ON fx_review_head_v1(ledger);','held'),
  ('restore','unknown_attached_trigger_case',rootddl+fxddl+peer+'CREATE TRIGGER extra BEFORE INSERT ON FX_REVIEW_LOG_V1 BEGIN SELECT 1; END;','held'),
  ('restore','one_table',rootddl+head+';'+peer,'held'),
  ('restore','bad_fx_ddl',rootddl+'CREATE TABLE fx_review_head_v1(customer text);'+log+';'+peer,'held'),
  ('restore','missing_core',rootddl.replace(base['internal_work']+';','')+fxddl+peer,'held'),
  ('probe_uninitialized','literal_near',rootddl+peer+'CREATE VIEW fx_reviewXview AS SELECT x FROM unrelated;','near'),
  ('probe_uninitialized','canonical_uninitialized',rootddl+peer,'normal'),
 ])
 def schema(path,q,stage):
  db=sqlite3.connect(path,isolation_level=None)
  try:
   before_peer=list(db.execute('SELECT * FROM unrelated'));before_unrelated_schema=list(db.execute("SELECT name,type,tbl_name,sql FROM sqlite_schema WHERE name NOT IN ('fx_review_head_v1','fx_review_log_v1') ORDER BY name"))
   db.execute('BEGIN IMMEDIATE' if stage=='initialize' else 'BEGIN')
   remaining=base.copy()
   if db.execute('PRAGMA user_version').fetchone()[0]!=1:db.rollback();return {'status':'HOLD','stage':'base'}
   for name,sql in db.execute(qbase):
    if remaining.pop(name,None)!=sql:db.rollback();return {'status':'HOLD','stage':'base'}
   if remaining:db.rollback();return {'status':'HOLD','stage':'base'}
   seen=set()
   for typ,name,sql in db.execute(q,{'h':'fx_review_head_v1','l':'fx_review_log_v1'}):
    if typ!='table' or tables.get(name)!=sql or name in seen:db.rollback();return {'status':'HOLD','stage':'schema','object':name}
    seen.add(name)
   if not seen and stage=='initialize':
    db.execute(head);db.execute(log);result='INITIALIZED'
   elif not seen and stage=='probe_uninitialized':result='UNINITIALIZED'
   elif len(seen)==2:result='SCHEMA_VERIFIED'
   else:db.rollback();return {'status':'HOLD','stage':'incomplete'}
   db.commit()
   assert list(db.execute('SELECT * FROM unrelated'))==before_peer
   after_unrelated_schema=list(db.execute("SELECT name,type,tbl_name,sql FROM sqlite_schema WHERE name NOT IN ('fx_review_head_v1','fx_review_log_v1') ORDER BY name"))
   # Only the expected automatic FX UNIQUE index can be added by initialization.
   assert [x for x in after_unrelated_schema if not(x[0].startswith('sqlite_autoindex_fx_review_') and x not in before_unrelated_schema)]==before_unrelated_schema
   return {'status':result,'peer_preserved':True}
  finally:db.close()
 for encoding in ('UTF-8','UTF-16le','UTF-16be'):
  for stage,label,ddl,kind in scenarios:
   with tempfile.TemporaryDirectory() as td:
    src=Path(td)/'src.db';db=sqlite3.connect(src)
    db.execute(f"PRAGMA encoding='{encoding}'");db.execute("PRAGMA user_version=1");db.executescript(ddl);db.commit();db.close();raw=src.read_bytes()
    results=[]
    for tag,q in [('old',qold),('new',qnew)]:
     dest=Path(td)/(tag+'.db');dest.write_bytes(raw);res=schema(dest,q,stage)
     res['byte_preserved']=dest.read_bytes()==raw
     results.append(res)
    a,b=results
    if kind=='near':
     assert a['status']=='HOLD' and a['byte_preserved'] and b['status']!='HOLD',(label,results)
    if kind=='held':assert a['status']==b['status']=='HOLD' and a['byte_preserved'] and b['byte_preserved'],(label,results)
    if kind=='normal':assert a['status']==b['status']!='HOLD',(label,results)
    if stage!='initialize':assert a['byte_preserved'] and b['byte_preserved'],(label,results)
    allrows.append(dict(lane=lane,encoding=encoding,stage=stage,case=label,classification=kind,old=a,new=b))
summary={'paired_cases':len(allrows),'physical_files':3*len(allrows),'false_HOLD_removed':sum(x['classification']=='near' for x in allrows),'false_HOLD_remove_initialization_only':sum(x['classification']=='near' and x['stage']=='initialize' for x in allrows),'false_HOLD_remove_readonly':sum(x['classification']=='near' and x['stage']!='initialize' for x in allrows),'normal_preserved':sum(x['classification']=='normal' for x in allrows),'prior_HOLD_byte_preserved':sum(x['classification']=='held' for x in allrows)}
print(summary);(r/'RESULT.json').write_text(json.dumps({'sqlite':sqlite3.sqlite_version,'summary':summary,'cases':allrows},ensure_ascii=False,indent=2))
