import sqlite3, ctypes as C, ctypes.util, tempfile, pathlib, re, hashlib, json, collections, subprocess
here=pathlib.Path(__file__).resolve().parent
seq=[('WorkStore','work',5),('ExternalStore','external_work',6),('InternalStore','internal_work',5)]
basepins=['5dbb0bf2c31f406c57e13b14d006412ba8148e0b','f0f11657168a65b75584cbd95dbb1a81186b6122','07e9bd3384d3d0621c717ef44004a0e6eb1f5385']
def src(stage,name):return (here/stage/'desktop/Mmf.Core'/(name+'.cs')).read_text()
def hashfile(f):return subprocess.check_output(['git','hash-object',f],text=True).strip()
for (name,tab,idx),pin in zip(seq,basepins):assert hashfile(here/'base/desktop/Mmf.Core'/(name+'.cs'))==pin
guard=re.search(r'const string StoredTradeCountSql="([^"]+)";',src('candidate','WorkStore'))[1]
def reads(stage,name,t):
 source=src(stage,name)
 if stage=='candidate':source=source.replace('"+StoredTradeCountSql+"',guard)
 qs=[q for q in re.findall(r'cmd.CommandText="(SELECT [^"]+)";',source) if f' FROM {t} ' in q and 'trade_count' in q]
 assert len(qs)==2,(stage,name,qs)
 return qs
lib=C.CDLL(ctypes.util.find_library('sqlite3'))
def reg(name,ret,*a):
 f=getattr(lib,'sqlite3_'+name);f.argtypes=a;f.restype=ret;return f
p=C.c_void_p;i=C.c_int;b=C.c_char_p;ptr=C.POINTER
op=reg('open_v2',i,b,ptr(p),i,b); prep=reg('prepare_v2',i,p,b,i,ptr(p),ptr(b));close=reg('close',i,p);step=reg('step',i,p);col=reg('column_int64',C.c_int64,p,i);typ=reg('column_type',i,p,i);final=reg('finalize',i,p)
c_version=reg('libversion',b)().decode()
def evaluate(path,sql,pos,candidate):
 # Synthetic parameters chosen here only. Each is a fixed test constant.
 sql=sql.replace('$id',"'00000000-0000-0000-0000-000000000001'").replace('$customer',"'SYN'").replace('$max','99999')
 db=p();stm=p();assert op(str(path).encode(),C.byref(db),1,None)==0
 try:
  assert prep(db,sql.encode(),-1,C.byref(stm),None)==0
  assert step(stm)==100
  if typ(stm,pos)==5:return None # C# candidate maps SQL NULL to InvalidDataException
  n=col(stm,pos)
  return n if -2147483648<=n<=2147483647 else None # .NET v10 checked((int)GetInt64)
 finally:
  final(stm);close(db)
counts=collections.Counter();old_bad=collections.Counter()
with tempfile.TemporaryDirectory() as td:
 path=pathlib.Path(td)/'fake.sqlite'; con=sqlite3.connect(path)
 create=re.findall(r'cmd.CommandText="(CREATE TABLE [^"]+)";',src('base','WorkStore'))
 for sql in create:con.executescript(sql)
 ddl={r[0]:r[1] for r in con.execute("SELECT name,sql FROM sqlite_schema WHERE type='table'")}
 assert all(t in ddl for _,t,_ in seq)
 for name,t,idx in seq:
  cols=['id','customer','saved_at','start_day','end_day','trade_count','payload','digest']
  data=['00000000-0000-0000-0000-000000000001','SYN','today','first','last',0,b'synthetic detail count only','']
  data[-1]=hashlib.sha256(data[-2]).hexdigest().upper()
  if t=='external_work':cols.append('security');data.append('SYNTH')
  con.execute('INSERT INTO '+t+'('+','.join(cols)+') VALUES('+','.join('?' for _ in data)+')',data);con.commit()
  old=reads('base',name,t);new=reads('candidate',name,t)
  for n in [0,1,2,7,99,2147483646,2147483647]:
   cases=[('integer',n,True),('integer assigned as text',str(n),True),('integral real affinity',float(n),True),('fractional',n+.5,False),('suffix',str(n)+'tail',False),('bytes',str(n).encode(),False),('mixed text','bad',False),('empty bytes',b'',False),('negative',-1,False),('over',2**31,False),('huge',2**63-1,False),('wrong integer',n+1 if n<2**31-1 else n-1,True)]
   for cat,value,valid in cases:
    con.execute(f'UPDATE {t} SET trade_count=?',(value,));con.commit()
    st,x,pay,digest=con.execute(f'SELECT typeof(trade_count),trade_count,payload,digest FROM {t}').fetchone()
    assert (st=='integer' and 0<=x<=2**31-1)==valid
    for label,qi,ordinal in [('list',0,idx),('load_header',1,3)]:
     a=evaluate(path,old[qi],ordinal,False);z=evaluate(path,new[qi],ordinal,True)
     assert z==(x if valid else None)
     oldok=(a is not None and (qi==0 or a==n));newok=(z is not None and (qi==0 or z==n))
     if not valid and oldok:old_bad[label]+=1
     assert newok==(valid and (qi==0 or x==n))
     counts[label]+=1
    assert hashlib.sha256(pay).hexdigest().upper()==digest==data[7]
   # Wrong customer and id still get no payload. No generic search; leave original bytes untouched.
  assert con.execute(new[1],{'id':data[0],'customer':'WRONG','max':99999}).fetchall()==[]
  assert con.execute(new[1],{'id':'NO-ID','customer':'SYN','max':99999}).fetchall()==[]
  counts['selection_controls']+=2
  # Damaged sibling remains visible (NULL sentinel, not a filtered row) and cannot suppress intact neighbor at SQL level.
  clean=data.copy();clean[0]='00000000-0000-0000-0000-000000000002';clean[5]=5
  con.execute('INSERT INTO '+t+'('+','.join(cols)+') VALUES('+','.join('?' for _ in clean)+')',clean)
  con.execute(f'UPDATE {t} SET trade_count=4.5 WHERE id=?',(data[0],));con.commit()
  rows=con.execute(new[0]).fetchall();assert sorted([(r[0],r[idx]) for r in rows])==[(data[0],None),(clean[0],5)]
  counts['mixed_controls']+=1
 con.close()
pins={f.name:hashfile(f) for folder in ('Mmf.Core','Mmf.Tests') for f in (here/'candidate/desktop'/folder).glob('*.cs')}
print(json.dumps({'scope':'native Linux SQLite DB and C API + pinned C# SQL projection/Int32 model, synthetic; NO CLR/Windows/full snapshot replay','sqlite_for_write_and_controls':sqlite3.sqlite_version,'sqlite_for_C_reads':c_version,'base_commit':'5b5a8c8ddf08966428c3e0a44a855bcafcc2bc89','passed':dict(counts),'total':sum(counts.values()),'old_improper_accepts':dict(old_bad),'new_improper_accepts':0,'candidate_blobs':pins},indent=2))
