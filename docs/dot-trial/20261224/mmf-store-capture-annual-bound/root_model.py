"""SQLite protocol model only; does not execute C#, System.Text.Json or product replay."""
import sqlite3,hashlib,json,itertools
MAX=100
def snapshot(k, variant):
    # Different valid histories may have same customer/date/count, so the
    # persisted digest must be tied to the actual replay, not only metadata.
    base={"customer":"A","start":2025,"end":2025,"rows":[10,20],"result":30,"parent":None}
    if variant=='B':base.update(rows=[11,19],result=30)
    if variant=='C':base.update(customer="B",start=2026,end=2026,rows=[30],result=30)
    if variant=='X':base.update(rows=[10,21],result=30)
    if variant=='P':base.update(parent="p",rows=[5],result=5)
    if variant=='Q':base.update(parent="other",rows=[5],result=5)
    return {"kind":k,**base}
def replay(s):
    return sum(s['rows'])==s['result'] and s['parent']!='other'
def serialize(s):
    return json.dumps(s,sort_keys=True,separators=(',',':')).encode()
def metadata(s):
    return s['customer'],s['start'],s['end'],len(s['rows'])
def run(k,a,b,c,new):
    cdb=sqlite3.connect(':memory:')
    cdb.execute('create table work(customer,start,end,count,payload,digest)')
    first,second,third=map(lambda x:snapshot(k,x),(a,b,c))
    if new:
        p=serialize(second); detached=json.loads(p)
        if not replay(detached):return (False,False)
        m=metadata(detached)
        # Load prior chain only from detached parent.
    else:
        if not replay(first):return (False,False)
        p=serialize(second);m=metadata(third)
    cdb.execute('insert into work values(?,?,?,?,?,?)',(*m,p,hashlib.sha256(p).hexdigest()))
    row=cdb.execute('select * from work').fetchone()
    d=json.loads(row[4])
    good=(replay(d) and metadata(d)==row[:4] and hashlib.sha256(row[4]).hexdigest()==row[5])
    cdb.close()
    return (True,good)
N=old_bad=new_bad=old_ok=new_ok=0
for k,a,b,c in itertools.product(['ordinary','external','internal'],['A','B','C','X','P','Q'],['A','B','C','X','P','Q'],['A','B','C','X','P','Q']):
    o=run(k,a,b,c,False);n=run(k,a,b,c,True)
    N+=1;old_bad+=o==(True,False);new_bad+=n==(True,False);old_ok+=o==(True,True);new_ok+=n==(True,True)
    assert n[0]==replay(snapshot(k,b)) and (not n[0] or n[1])
assert not new_bad
print(f'{N} protocol combinations; old accepted invalid row {old_bad}, old reloadable {old_ok}, detached accepted invalid row {new_bad}, detached reloadable {new_ok}')
for depth in range(1,103):
    old_save=depth<=MAX
    new_save=depth<MAX
    new_load=depth+1<=MAX
    assert new_save==new_load
    if depth==100:assert old_save and not new_load
print('102 parent depth cases; parent100→child101 old save/load mismatch; expected gate max99 parent.')
print('SQLite protocol model only; no product C# execution, serializer, native source authenticity or DB filesystem concurrency tested.')
# Actual SQLite row-chain protocol oracle, with the product's bounded walk
# represented as a Python loop; not a test of the product's provider.
db=sqlite3.connect(':memory:')
db.execute('create table annual(id integer primary key,parent integer,year integer,customer text)')
db.executemany('insert into annual values(?,?,?,?)',[(i,i-1 if i>1 else None,1899+i,'A') for i in range(1,101)])
def walk(start,maximum,customer='A'):
    visited=set();curr=start;expected=None
    while curr is not None:
        if curr in visited or len(visited)>=maximum:return False
        visited.add(curr)
        r=db.execute('select parent,year from annual where id=? and customer=?',(curr,customer)).fetchone()
        if not r or expected is not None and r[1]!=expected:return False
        curr,year=r;expected=year-1
    return True
assert walk(99,99) and walk(100,100) and not walk(100,99)
before=db.execute('select * from annual order by id').fetchall()
# New admission rejects 101, old would accept because parent is loadable at 100.
assert walk(100,100) and not walk(100,99)
assert db.execute('select * from annual order by id').fetchall()==before
# Distinct malformed chains remain rejected by both limits.
db.execute('update annual set parent=100 where id=1')
assert not walk(100,100) and not walk(100,99)
db.execute('update annual set parent=null where id=1')
db.execute('update annual set customer="B" where id=50')
assert not walk(100,100) and not walk(100,99)
print('SQLite annual chain protocol: 99/100 normal, old 101 admission bug, new unchanged, cycle/customer mismatch rejected.')
