import pathlib,sqlite3,re,hashlib,json,collections,tempfile
root=pathlib.Path(__file__).parent
read=lambda lane,branch:(root.parent/'mmf-jan2-1805-b'/lane/branch/'desktop/Mmf.Core/ManualFxReviewStore.cs').read_text()
old,new=[read('dedicated',lane) for lane in ('base','candidate')]
getquery=lambda s:re.search(r'FxCmd\(db,tx,"(SELECT type,name,sql FROM sqlite_schema[^"]+)"',s).group(1)
oldq,newq=map(getquery,(old,new))
assert 'name LIKE' in oldq and 'substr(name,1,10)' in newq
for lane in ('dedicated','formal'):
 assert [getquery(read(lane,b)) for b in ('base','candidate')]==[oldq,newq]
head,log='fx_review_head_v1','fx_review_log_v1'
ddl={head:re.search(r'FxHeadSql="([^"]+)"',new).group(1),log:re.search(r'FxLogSql="([^"]+)"',new).group(1)}
def gate(conn,sql,state):
 rows=conn.execute(sql,dict(h=head,l=log)).fetchall()
 seen=set()
 for typ,name,statement in rows:
  if typ!='table' or name not in ddl or statement!=ddl[name] or name in seen:return 'HOLD'
  seen.add(name)
 if not seen:return 'EMPTY'
 return 'READY' if seen==set(ddl) else 'HOLD'
def quote(s):return '"'+s.replace('"','""')+'"'
results=[]
with tempfile.TemporaryDirectory(dir=root) as td:
 for mode in ('empty','ready'):
  for kind in ('table','index','trigger','view'):
   for name in ['FX9REVIEWaDATA','fx_review9index','fx8review_名','fx_review_items','Fx_ReViEw_log_EXTRA','fx_review','ordinary-仮','ｆｘ_review_items','fx-review-data']:
    for attach in (False,True):
     if attach and (mode=='empty' or kind not in ('index','trigger')):continue
     true=name.lower().startswith('fx_review_')
     p=pathlib.Path(td)/'sample.sqlite';p.unlink(missing_ok=True)
     db=sqlite3.connect(p);db.execute('create table peer(note text)')
     if mode=='ready':
      for s in ddl.values():db.execute(s)
     obj=quote(name);target=quote(head.upper()) if attach else 'peer';col='customer' if attach else 'note'
     if kind=='table':stmt=f'create table {obj}(note text)'
     elif kind=='index':stmt=f'create index {obj} on {target}({col})'
     elif kind=='trigger':stmt=f'create trigger {obj} before insert on {target} begin select 1; end'
     else:stmt=f'create view {obj} as select note from peer'
     db.execute(stmt);db.commit();db.close()
     before=p.read_bytes()
     db=sqlite3.connect(f'file:{p}?mode=ro',uri=True)
     a,b=gate(db,oldq,mode),gate(db,newq,mode);db.close()
     expected='HOLD' if true or attach else ('READY' if mode=='ready' else 'EMPTY')
     assert b==expected,(kind,name,attach,a,b,expected)
     assert p.read_bytes()==before
     results.append(dict(mode=mode,type=kind,name=name,attached=attach,old=a,new=b))
(root/'b_review.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(len(results),collections.Counter((r['old'],r['new']) for r in results))
