from pathlib import Path
import sqlite3 as s, tempfile, itertools, json, os
from contextlib import closing
from collections import Counter
# Independent D baseline definitions retained from independent probe.py, not the B implementation.
exec(Path(__file__).with_name('probe.py').read_text().split('counts=Counter(); note={}')[0])
def guard(p):
 try:
  with p.open('rb') as f:
   h=f.read(100)
   if len(h)!=100 or h[:16]!=b'SQLite format 3\x00' or h[18:20]!=b'\x01\x01':return False
   return not any(os.path.lexists(str(p)+k) for k in ('-journal','-wal','-shm'))
 except OSError:return False
def rr(p,t):return guard(p) and r(p,t)
def equal_snapshot(d,b):assert snap(d)==b
counts=Counter();notes={}
with tempfile.TemporaryDirectory() as tmp:
 d=Path(tmp)
 for enc,mask in itertools.product(['UTF-8','UTF-16le','UTF-16be'],range(16)):
  p=d/'w';ts=[t for i,t in enumerate(T) if mask&(1<<i)];make(p,ts,enc=enc);before=snap(d)
  for t in T:
   expect='work' in ts and t in ts
   assert rr(p,t)==expect;equal_snapshot(d,before);counts['compatible' if expect else 'schema_hold']+=1
  p.unlink()
 for p in (d/'absent'/'work', d/'work'):
  for t in T:
   assert not rr(p,t);assert not p.exists() and not (d/'absent').exists();counts['missing_path_no_creation']+=1
 for h in (b'',b'SQLite format 3\x00',b'SQLite format 3\x00'+bytes(84),b'not SQLite'+bytes(246)):
  p=d/'w';p.write_bytes(h);before=snap(d)
  for t in T:assert not rr(p,t);equal_snapshot(d,before);counts['bad_header_hold']+=1
  p.unlink()
 p=d/'w';make(p,T)
 with closing(s.connect(p)) as w:
  w.execute('begin immediate')
  # Reserved lock without an update is not a journal.
  for t in T:
   assert rr(p,t);counts['reserved_clean']+=1
  w.execute('update work set payload=?',(b'new',))
  assert (d/'w-journal').exists();before=snap(d)
  for t in T:
   assert not rr(p,t);equal_snapshot(d,before);counts['active_journal_hold']+=1
  # Sidecar existence check is on literal path. Main file aliases bypass it.
  a=d/'alias';a.symlink_to(p)
  assert guard(a)
  for t in T:
   got=rr(a,t);notes['symlink_active_'+t]=got;counts['symlink_guard_bypass']+=int(got)
  a.unlink()
  b=d/'hard';os.link(p,b)
  assert guard(b)
  for t in T:
   got=rr(b,t);notes['hardlink_active_'+t]=got;counts['hardlink_guard_bypass']+=int(got)
  b.unlink()
  w.rollback()
 p.unlink()
 make(p,T,wal=True);before=snap(d)
 assert list(before)==['w']
 for t in T:assert not rr(p,t);equal_snapshot(d,before);counts['wal_header_hold']+=1
 a=d/'alias';a.symlink_to(p)
 for t in T:assert not rr(a,t);counts['wal_symlink_header_hold']+=1
 a.unlink();p.unlink()
 make(p,T);before=snap(d)
 for tail,kind in itertools.product(('-wal','-shm','-journal'),('file','dir','dangling')):
  sc=Path(str(p)+tail)
  if kind=='file':sc.write_bytes(b'')
  elif kind=='dir':sc.mkdir()
  else:sc.symlink_to(d/'nonexistent')
  for t in T:assert not rr(p,t);counts['sidecar_hold_'+kind]+=1
  if kind=='dir':sc.rmdir()
  else:sc.unlink()
  equal_snapshot(d,before)
 p.unlink()
print(json.dumps({'sqlite':s.sqlite_version,'counts':counts,'observations':notes},sort_keys=True))
