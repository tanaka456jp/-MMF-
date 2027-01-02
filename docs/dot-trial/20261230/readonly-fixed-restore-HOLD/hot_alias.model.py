from pathlib import Path
import sqlite3 as s, tempfile, os, sys, subprocess, hashlib
from contextlib import closing
from collections import Counter
exec(Path(__file__).with_name('probe.py').read_text().split('counts=Counter(); note={}')[0])
exec(Path(__file__).with_name('probe_v2.py').read_text().split('def guard(p):')[1].split('counts=Counter();notes={}')[0].join(['def guard(p):','']))
with tempfile.TemporaryDirectory() as tmp:
 d=Path(tmp);p=d/'db';make(p,T)
 with closing(s.connect(p)) as c:
  for t in T:
   c.execute('update '+t+' set payload=?, digest=?',(b'A'*9000,hashlib.sha256(b'A'*9000).hexdigest().upper()))
   c.execute("insert into "+t+" select id||'-new', customer,"+('security,' if t=='external_work' else '')+"saved_at,"+('start_day,' if t!='special_annual' else '')+"end_day,"+('trade_count,' if t!='special_annual' else '')+"payload,digest from "+t)
  c.commit()
 orig=p.read_bytes()
 # Crash only the synthetic subprocess, forcing cache spill into a hot journal.
 code="""import sys,sqlite3,os,hashlib
c=sqlite3.connect(sys.argv[1]); c.execute('pragma cache_size=2'); c.execute('pragma cache_spill=on'); c.execute('begin immediate')
for t in ('work','internal_work','external_work','special_annual'):
 c.execute('update '+t+' set payload=?, digest=?',(b'B'*9000,hashlib.sha256(b'B'*9000).hexdigest().upper()))
os._exit(0)
"""
 subprocess.run([sys.executable,'-c',code,str(p)],check=True)
 hot=Path(str(p)+'-journal')
 assert hot.exists() and p.read_bytes()!=orig
 def read_byte(path,t):
  if not guard(path):return 'GUARD_HOLD'
  try:
   with closing(connect(path)) as c:
    data,sha=c.execute('select payload,digest from '+t+' where id=?',('key',)).fetchone()
    return (data[:1].decode(),hashlib.sha256(data).hexdigest().upper()==sha)
  except s.Error as e:return type(e).__name__+': '+str(e)
 print('real', [read_byte(p,t) for t in T])
 a=d/'symlink';a.symlink_to(p)
 b=d/'hardlink';os.link(p,b)
 print('symlink', [read_byte(a,t) for t in T])
 print('hardlink', [read_byte(b,t) for t in T])
