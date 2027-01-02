import sqlite3,unicodedata,re,itertools,collections,json
from pathlib import Path
r=Path(__file__).resolve().parent
base=r.parent/'mmf-jan2-2005-a'
for lane in ('dedicated','formal'):
 old=(base/lane/'desktop/Mmf.Core/FxProductPeriodReplay.cs').read_text();new=(base/(lane+'-candidate')/'desktop/Mmf.Core/FxProductPeriodReplay.cs').read_text()
 assert 'var rolePages=' not in old and 'rolePages.Add((parts[0],page))' in new
def ident(v):return ' '.join(unicodedata.normalize('NFKC',v).strip().upper().split())
def folio(v):
 n=v[2:] if v.startswith('P.') else v[1:] if v.startswith('P') else v
 n=n.lstrip(' ')
 return n.lstrip('0') or None if re.fullmatch('[0-9]{1,32}',n) else None
def key(v):
 p=[x.strip() for x in ident(v).split('/')]
 return (p[0],folio(p[1])) if len(p)==2 and p[0] and folio(p[1]) else None
def gate(roles,new):
 ids=[ident(x) for x in roles.values()]
 if len(set(ids))!=len(ids):return 'prior_hold'
 values=[key(x) for k,x in roles.items() if k.startswith('fill') and key(x)]
 if len(set(values))!=len(values):return 'prior_hold'
 allkeys=[key(x) for x in roles.values() if key(x)]
 if new and len(set(allkeys))!=len(allkeys):return 'new_hold'
 return 'pass'
roles=['terms','transfer_header','ordinary_header','opening_cut','opening_general','opening_specific','middle_cut','middle_general','middle_specific','closing_cut','closing_general','closing_specific','transfer_basis','transfer_debit','transfer_credit','continuity','fill_a','fill_b']
cases=[]
for i,(a,b) in enumerate(itertools.combinations(roles,2)):
 doc='Independent Evidence '+str(i);basevals={x:'fiction source '+x for x in roles}
 for x,y,kind in [(doc+'/p19',doc+'／Ｐ．０１９','alias'),(doc+'/p19',doc+'/P.20','page'),(doc+'/p19',doc+' other/P.019','doc'),(doc+'/p19/row 1',doc+'/P.019/row 2','row'),(doc+' opaque A',doc+' opaque B','opaque')]:
  args=basevals.copy();args[a]=x;args[b]=y;cases.append((a,b,kind,args))
db=r/'fiction_roles.db';db.unlink(missing_ok=True);c=sqlite3.connect(db);c.execute('create table roles(case_id int,role text,locator text,quantity int,yen int)')
for idx,(_,_,_,args) in enumerate(cases):
 for role,value in args.items():c.execute('insert into roles values(?,?,?,?,?)',(idx,role,value,12,2400))
c.commit();c.close();before=db.read_bytes();c=sqlite3.connect('file:'+str(db)+'?mode=ro',uri=True)
out=[]
for i,(a,b,k,_) in enumerate(cases):
 src=c.execute('select role,locator,quantity,yen from roles where case_id=?',(i,)).fetchall()
 args={z[0]:z[1] for z in src};prior,new=gate(args,False),gate(args,True)
 assert all(z[2:]==(12,2400) for z in src)
 assert new==('prior_hold' if k=='alias' and a.startswith('fill') and b.startswith('fill') else 'new_hold' if k=='alias' else 'pass')
 out.append(dict(a=a,b=b,k=k,old=prior,new=new))
c.close();assert before==db.read_bytes()
(r/'a_sequential_independent.json').write_text(json.dumps(out));print(len(out),collections.Counter((x['old'],x['new'])for x in out))
