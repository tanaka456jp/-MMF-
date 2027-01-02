from pathlib import Path
import sqlite3,re,tempfile,json,hashlib,uuid
r=Path(__file__).parent
allresults=[]
sources={}
for lane in ('dedicated','formal'):
 old=(r.parent/'mmf-jan2-1605-b'/lane/'desktop/Mmf.Core/WorkStore.cs').read_text()
 new=(r/lane/'desktop/Mmf.Core/WorkStore.cs').read_text()
 actions=re.findall(r'cmd.CommandText="(CREATE TABLE[^"]+)";',old)
 assert actions==re.findall(r'cmd.CommandText="(CREATE TABLE[^"]+)";',new) and len(actions)==4
 q1=re.search(r'cmd.CommandText="(SELECT type,name,sql FROM sqlite_schema[^"]+)";',old)[1]
 q2=re.search(r'cmd.CommandText="(SELECT type,name,tbl_name,sql FROM sqlite_schema[^"]+)";',old)[1]
 assert q1 in new and q2 in new and 'objects.Close();' in new
 tables=re.search(r'foreach\(var table in new\[\]\{([^\n]+)\}\)',new)[1].replace('"','').split(',')
 assert tables==['work','internal_work','external_work','special_annual']
 assert 'cmd.CommandText="PRAGMA main.index_list("+table+")"' in new
 assert 'if(indexRows.GetInt32(2)!=0 && indexRows.GetString(3)!="pk")' in new
 root=re.search(r'const string root="([^"]+)";',old)[1]
 external=re.search(r'const string external="([^"]+)";',old)[1]
 annual=re.search(r'const string annual="([^"]+)";',old)[1]
 canon={n:"CREATE TABLE "+n+ddl for n,ddl in [('work',root),('internal_work',root),('external_work',external),('special_annual',annual)]}
 stmt={}
 for name,src in [('work',old),('internal_work',(r/'reference'/lane/'InternalStore.cs').read_text()),('external_work',(r/'reference'/lane/'ExternalStore.cs').read_text()),('special_annual',(r/'reference'/lane/'SpecialAnnualStore.cs').read_text())]:
  stmt[name]=re.search(r'cmd.CommandText="(INSERT INTO '+name+r'[^"]+)";',src)[1]
 sources[lane]={'INSERT':stmt,'Q1':q1,'Q2':q2,'DDL':actions,'tables':tables}
 def ddl(name):
  return canon[name]+';'
 rootddl=ddl('work')
 idx='CREATE INDEX work_customer ON work(customer,saved_at);'
 # No real customer data or product payload is used; exercise only the actual SQL
 # save contract and schema gate. Rejecting redundant custom UNIQUE is a
 # conservative known-schema policy, not proof it obstructs saving.
 bad={
  'root_unique_customer':('work',rootddl+idx+'CREATE UNIQUE INDEX custom_customer ON work(customer);'),
  'root_unique_partial':('work',rootddl+idx+'CREATE UNIQUE INDEX custom_partial ON work(customer) WHERE customer IS NOT NULL;'),
  'root_unique_expression':('work',rootddl+idx+'CREATE UNIQUE INDEX custom_expr ON work(lower(customer));'),
  'external_unique':('external_work',rootddl+idx+ddl('external_work')+'CREATE UNIQUE INDEX custom_external ON external_work(customer);'),
  'internal_unique':('internal_work',rootddl+idx+ddl('internal_work')+'CREATE UNIQUE INDEX custom_internal ON internal_work(customer);'),
  'annual_unique_pair':('special_annual',rootddl+idx+ddl('special_annual')+'CREATE UNIQUE INDEX custom_annual ON special_annual(customer,end_day);'),
  'redundant_custom_unique_id':('work',rootddl+idx+'CREATE UNIQUE INDEX custom_redundant ON work(id);'),
 }
 good={
  'root_canonical':('work',rootddl+idx),
  'root_missing_canonical_index':('work',rootddl),
  'root_optional':('external_work',rootddl+idx+ddl('external_work')),
  'canonical_optional_index':('external_work',rootddl+idx+ddl('external_work')+'CREATE INDEX external_work_customer ON external_work(customer,saved_at);'),
  'other_nonunique':('work',rootddl+idx+'CREATE INDEX custom_plain ON work(customer);'),
  'other_partial_nonunique':('work',rootddl+idx+'CREATE INDEX custom_read ON work(saved_at) WHERE customer IS NOT NULL;'),
  'other_expression_nonunique':('work',rootddl+idx+'CREATE INDEX custom_plain_expr ON work(lower(customer));'),
  'unrelated_unique':('work',rootddl+idx+'CREATE TABLE unrelated(x);CREATE UNIQUE INDEX unrelated_unique ON unrelated(x);'),
  'all_canonical':('special_annual',rootddl+idx+ddl('external_work')+'CREATE INDEX external_work_customer ON external_work(customer,saved_at);'+ddl('internal_work')+'CREATE INDEX internal_work_customer ON internal_work(customer,saved_at);'+ddl('special_annual')+'CREATE INDEX special_annual_customer ON special_annual(customer,saved_at);'),
 }
 priorbad={
  'prior_bad_named_order':('work',rootddl+idx.replace('customer,saved_at','saved_at,customer')),
  'prior_named_unique':('work',rootddl+idx.replace('CREATE INDEX','CREATE UNIQUE INDEX')),
  'prior_wrong_index_owner':('work',rootddl+idx+'CREATE TABLE unrelated(x);CREATE INDEX external_work_customer ON unrelated(x);'),
  'prior_bad_table':('work',rootddl+idx+'CREATE TABLE external_work(customer text);'),
  'prior_trigger_inert':('work',rootddl+idx+'CREATE TRIGGER inert AFTER INSERT ON work BEGIN SELECT 1; END;'),
 }
 def write(db,target,i):
  payload=b'purely synthetic storage-shape fixture (not a product WorkSnapshot)'
  params=dict(id=str(uuid.UUID(int=i+1)),customer='Synthetic only',security='SYNTH',saved=f'2027-01-02T00:00:0{i}.0000000+00:00',start='2026-01-01',end='2026-12-31',count=0,data=payload,digest=hashlib.sha256(payload).hexdigest().upper())
  return db.execute(stmt[target],params)
 def execute(path,guard,target,prior):
  db=sqlite3.connect(path,isolation_level=None)
  try:
   db.execute('BEGIN IMMEDIATE')
   remaining=canon.copy()
   for typ,name,sql in db.execute(q1):
    if typ!='table' or remaining.pop(name,None)!=sql:db.rollback();return {'opened':False,'stage':'base'}
   if 'work' in remaining:db.rollback();return {'opened':False,'stage':'base'}
   indexes={n+'_customer':n for n in canon}
   for typ,name,owner,sql in db.execute(q2):
    if typ!='index' or indexes.pop(name,None)!=owner or sql!='CREATE INDEX '+name+' ON '+owner+'(customer,saved_at)':
     db.rollback();return {'opened':False,'stage':'shape'}
   if guard:
    for table in tables:
     for seq,name,unique,origin,partial in db.execute('PRAGMA main.index_list('+table+')'):
      if unique!=0 and origin!='pk':
       db.rollback();return {'opened':False,'stage':'unsupported_unique','index':name,'origin':origin,'partial':partial}
   for action in actions[1:]:
    for sql in action.split(';'):
     if sql.strip():db.execute(sql)
   db.commit()
  except sqlite3.Error as ex:
   db.rollback();db.close();return {'opened':False,'stage':'ddl','kind':type(ex).__name__}
  finally:db.close()
  # Do not execute a row operation on any rejected/inert trigger fixture.
  assert not prior,'prior rejection unexpectedly reached mutation'
  with sqlite3.connect(path) as db:
   count_before=db.execute(f'SELECT count(*) FROM {target}').fetchone()[0]
   if count_before==0:write(db,target,0);db.commit()
   try:
    write(db,target,1);db.commit();second=True
   except sqlite3.IntegrityError:
    db.rollback();second=False
   rows=db.execute(f'SELECT id,customer FROM {target} ORDER BY id').fetchall()
   assert rows[0]==(str(uuid.UUID(int=1)),'Synthetic only')
   return {'opened':True,'stage':'open','second_valid_insert':second,'rows':len(rows)}
 for encoding in ('UTF-8','UTF-16le','UTF-16be'):
  for label,(target,ddlstr) in {**bad,**good,**priorbad}.items():
   with tempfile.TemporaryDirectory() as td:
    src=Path(td)/'src.db';db=sqlite3.connect(src)
    db.execute(f"PRAGMA encoding='{encoding}'");db.execute("PRAGMA user_version=1");db.executescript(ddlstr);db.commit()
    if label not in priorbad and db.execute("SELECT 1 FROM sqlite_schema WHERE type='table' AND name=?",(target,)).fetchone():
     write(db,target,0);db.commit()
    db.close();raw=src.read_bytes()
    states=[]
    for guard in (False,True):
     dest=Path(td)/f'{guard}.db';dest.write_bytes(raw)
     res=execute(dest,guard,target,label in priorbad)
     res['preserved']=dest.read_bytes()==raw
     states.append(res)
    if label in bad:
     assert states[0]['opened'] and not states[1]['opened'] and states[1]['preserved'],(label,states)
     assert states[0]['second_valid_insert']==(label=='redundant_custom_unique_id'),(label,states)
    elif label in priorbad:assert all(not x['opened'] and x['preserved'] for x in states),(label,states)
    else:assert all(x['opened'] and x['second_valid_insert'] and x['rows']==2 for x in states),(label,states)
    allresults.append({'lane':lane,'encoding':encoding,'case':label,'target':target,'old':states[0],'new':states[1]})
summary={'paired_cases':len(allresults),'physical_fixture_files':3*len(allresults),'unsupported_additional_unique_hold':sum(x['old']['opened'] and not x['new']['opened'] for x in allresults),'old_admitted_second_valid_insert_blocked':sum(x['old'].get('second_valid_insert') is False and not x['new']['opened'] for x in allresults),'redundant_unknown_conservative_hold':sum(x['case']=='redundant_custom_unique_id' for x in allresults),'byte_preservation_for_new_unique':sum(x['old']['opened'] and not x['new']['opened'] and x['new']['preserved'] for x in allresults),'prior_hold_preserved':sum(not x['old']['opened'] and not x['new']['opened'] for x in allresults),'normal_preserved':sum(x['new']['opened'] and x['old']['opened'] for x in allresults)}
print(summary)
(r/'RESULT.json').write_text(json.dumps({'sqlite':sqlite3.sqlite_version,'summary':summary,'source_sql':sources,'cases':allresults},indent=2))
