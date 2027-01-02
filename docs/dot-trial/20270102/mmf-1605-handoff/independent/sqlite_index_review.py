from pathlib import Path
import sqlite3,re,tempfile,json
r=Path(__file__).parent
allresults=[]
for lane in ('dedicated','formal'):
 old=(r.parent/'mmf-jan2-1505-b'/lane/'desktop/Mmf.Core/WorkStore.cs').read_text()
 new=(r.parent/'mmf-jan2-1605-b'/lane/'desktop/Mmf.Core/WorkStore.cs').read_text()
 actions=re.findall(r'cmd.CommandText="(CREATE TABLE[^"]+)";',old)
 assert actions==re.findall(r'cmd.CommandText="(CREATE TABLE[^"]+)";',new) and len(actions)==4
 q1=re.search(r'cmd.CommandText="(SELECT type,name,sql FROM sqlite_schema[^"]+)";',old)[1]
 q2=re.search(r'cmd.CommandText="(SELECT type,name,tbl_name,sql FROM sqlite_schema[^"]+)";',new)[1]
 root=re.search(r'const string root="([^"]+)";',old)[1]
 external=re.search(r'const string external="([^"]+)";',old)[1]
 annual=re.search(r'const string annual="([^"]+)";',old)[1]
 canon={n:"CREATE TABLE "+n+ddl for n,ddl in [('work',root),('internal_work',root),('external_work',external),('special_annual',annual)]}
 rootddl=canon['work']+';'
 idx='CREATE INDEX work_customer ON work(customer,saved_at);'
 ext=canon['external_work']+';'
 bad={
 'partial_root':rootddl+idx.replace(';',' WHERE customer IS NOT NULL;'),
 'descending_root':rootddl+idx.replace('saved_at','saved_at DESC'),
 'expression_root':rootddl+idx.replace('customer,saved_at','lower(customer),saved_at'),
 'collation_root':rootddl+idx.replace('customer,saved_at','customer COLLATE NOCASE,saved_at'),
 'case_trigger':rootddl+idx+'CREATE TRIGGER inert_caps AFTER INSERT ON WORK BEGIN SELECT 1; END;',
 'index_name_table':rootddl+idx+'CREATE TABLE special_annual_customer(x);',
 }
 good={
  'genuine_if_not_exists':rootddl+idx.replace('CREATE INDEX','CREATE INDEX IF NOT EXISTS'),
  'missing_root_index':rootddl,
  'unrelated_partial':rootddl+idx+'CREATE INDEX extra ON work(customer) WHERE customer IS NOT NULL;',
  'unrelated_table_trigger':rootddl+idx+'CREATE TABLE unrelated(x);CREATE TRIGGER inert_unrelated AFTER INSERT ON unrelated BEGIN SELECT 1; END;',
 }
 def execute(path,guard):
  db=sqlite3.connect(path,isolation_level=None)
  try:
   db.execute('BEGIN IMMEDIATE')
   remaining=canon.copy()
   for typ,name,sql in db.execute(q1):
    if typ!='table' or remaining.pop(name,None)!=sql:db.rollback();return False,'base'
   if 'work' in remaining:db.rollback();return False,'base'
   if guard:
    indexes={n+'_customer':n for n in canon}
    for typ,name,owner,sql in db.execute(q2):
     if typ!='index' or indexes.pop(name,None)!=owner or sql!='CREATE INDEX '+name+' ON '+owner+'(customer,saved_at)':
      db.rollback();return False,'shape'
   # ONLY schema DDL; NEVER execute row INSERT/UPDATE/DELETE against fixture triggers.
   for action in actions[1:]:
    for stmt in action.split(';'):
     if stmt.strip():db.execute(stmt)
   db.commit();return True,'open'
  except sqlite3.Error:
   db.rollback();return False,'ddl'
  finally:db.close()
 for encoding in ('UTF-8','UTF-16le','UTF-16be'):
  for label,ddl in {**bad,**good}.items():
   with tempfile.TemporaryDirectory() as td:
    src=Path(td)/'src.db';db=sqlite3.connect(src)
    db.execute(f"PRAGMA encoding='{encoding}'");db.execute("PRAGMA user_version=1");db.executescript(ddl);db.commit();db.close();raw=src.read_bytes()
    states=[]
    for guard in (False,True):
     dest=Path(td)/f'{guard}.db';dest.write_bytes(raw)
     ok,stage=execute(dest,guard)
     states.append({'opened':ok,'stage':stage,'preserved':dest.read_bytes()==raw})
    if label in bad:assert not states[1]['opened'] and states[1]['preserved'],(label,states)
    else:assert states[0]['opened'] and states[1]['opened'],(label,states)
    allresults.append({'lane':lane,'encoding':encoding,'case':label,'old':states[0],'new':states[1]})
summary={'total':len(allresults),'old_wrong_mutation_prevented':sum(not x['new']['opened'] and not x['old']['preserved'] for x in allresults),'old_reject_preserved':sum(not x['new']['opened'] and not x['old']['opened'] for x in allresults),'normal_preserved':sum(x['new']['opened'] and x['old']['opened'] for x in allresults)}
print(summary)
(r/'sqlite_index_review.json').write_text(json.dumps({'summary':summary,'cases':allresults},indent=2))
