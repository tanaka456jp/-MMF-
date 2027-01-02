"""Independent local synthetic filesystem witness, not .NET/ClosedXML execution."""
from pathlib import Path
import tempfile, os, io, json, hashlib, uuid, threading
from openpyxl import Workbook,load_workbook
ROOT=Path(__file__).resolve().parents[2]/'mmf-01-1305-root/sheets'
def blob(p):
 b=p.read_bytes();return hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()
tree=json.loads((ROOT.parent/'tree.json').read_text())['tree']
files={Path(x['path']).name:x['sha'] for x in tree if x['path'] in ['desktop/Mmf.Core/AcceptanceReadiness.cs','desktop/Mmf.Core/OpeningEvidenceSheet.cs','desktop/Mmf.Core/TransferEvidenceSheet.cs']}
for k,sha in files.items():assert blob(ROOT/k.replace('.cs','.orig.cs'))==sha,(k,sha)
prod={
 'AcceptanceReadiness.cs':'27e53b7f5454ad380fe46bad542e01e86ecae5c1',
 'OpeningEvidenceSheet.cs':'b0a7234022727e4b5c0f98bf6c90bf9da7fe3217',
 'TransferEvidenceSheet.cs':'06688c2b1deee9901ea6e4b172ea4408772a939a',
 'EvidenceSheetPublishFixture.cs':'37360f38808fea838a3d223d3d092189c491161a',
}
for name,sha in prod.items():assert blob(ROOT/name)==sha
old=(ROOT/'AcceptanceReadiness.orig.cs').read_text();new=(ROOT/'AcceptanceReadiness.cs').read_text()
assert old.replace('    static void PublishLocal(Stream bytes,string outputPath)','    internal static void PublishLocal(Stream bytes,string outputPath)')==new
for name in ('OpeningEvidenceSheet','TransferEvidenceSheet'):
 old=(ROOT/(name+'.orig.cs')).read_text();new=(ROOT/(name+'.cs')).read_text()
 before='''        using var bytes=new MemoryStream();wb.SaveAs(bytes);bool created=false;
        try{using var output=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);created=true;bytes.Position=0;bytes.CopyTo(output);}
        catch{if(created)File.Delete(path);throw;}'''
 after='''        using var bytes=new MemoryStream();wb.SaveAs(bytes);
        AcceptanceReadiness.PublishLocal(bytes,path);'''
 assert old.count(before)==1 and old.replace(before,after)==new
publisher=(ROOT/'AcceptanceReadiness.cs').read_text().split('internal static void PublishLocal',1)[1].split('    // Reference only:',1)[0]
assert 'Path.GetDirectoryName(target)' in publisher and 'FileMode.CreateNew' in publisher and 'File.Move(stage,target,overwrite:false)' in publisher
assert 'if(created)File.Delete(stage)' in publisher and 'File.Delete(target)' not in publisher
assert publisher.index('bytes.CopyTo(output)')<publisher.index('File.Move(stage,target,overwrite:false)')

def book(label,ordinal):
 w=Workbook();ws=w.active;ws.title=label;ws.append(['架空データ',ordinal]);out=io.BytesIO();w.save(out);return out.getvalue()

def publish(target,data,after_chunk=lambda _:None,stage=None):
 stage=stage or target.parent/('.mmf-readiness-'+uuid.uuid4().hex+'.tmp');created=False
 try:
  with stage.open('xb') as f:
   created=True;f.write(data[:37]);f.flush();after_chunk(target);f.write(data[37:])
  os.link(stage,target) # no-clobber model only; target appears once full closed bytes exist
  stage.unlink();created=False
 finally:
  if created:stage.unlink()

def direct(target,data,after_chunk):
 created=False
 try:
  with target.open('xb') as f:
   created=True;f.write(data[:37]);f.flush();after_chunk(target);f.write(data[37:])
 except OSError:
  if created:target.unlink(missing_ok=True)
  raise

def expect_fail(fn):
 try:fn()
 except OSError:return
 raise AssertionError('expected synthetic failure')

def assert_book(path,expected):
 assert path.read_bytes()==expected
 with path.open('rb') as f:assert load_workbook(f).active['A1'].value=='架空データ'

def stage_clear(path):assert not list(path.glob('.mmf-readiness-*.tmp'))

rows=[]
with tempfile.TemporaryDirectory(prefix='synthetic-sheet-review-') as tmp:
 p=Path(tmp)
 for idx,kind in enumerate(('opening','transfer')):
  a=book(kind,idx);b=book('peer',idx);c=book('second',idx)
  target=p/'target.xlsx';peer=p/'peer.xlsx';stage=p/'.mmf-readiness-fixed.tmp'
  # Visibility: deterministic callback observes final name in the middle of
  # the initial write, not a statistical poll.
  seen=[]
  publish(target,a,lambda t:seen.append(t.exists()))
  assert seen==[False];assert_book(target,a);target.unlink();stage_clear(p)
  direct(target,a,lambda t:seen.append((t.exists(),t.stat().st_size)))
  assert seen[-1]==(True,37);target.unlink()
  rows.append(dict(kind=kind,case='partial_visibility',old_exposed=True,new_absent_during_copy=True))
  # Real atomic replacement of old direct path while its fd stays open.
  def fault_peer(t):
   peer.write_bytes(b);os.replace(peer,t);raise OSError('copy fault')
  expect_fail(lambda:direct(target,a,fault_peer));assert not target.exists()
  expect_fail(lambda:publish(target,a,fault_peer));assert_book(target,b);target.unlink();stage_clear(p)
  rows.append(dict(kind=kind,case='atomic_peer_replacement_copy_fault',old_peer_lost=True,new_peer_preserved=True))
  # Late, valid destination publish (no malformed workbook exposure).
  def late(t):peer.write_bytes(b);os.replace(peer,t)
  expect_fail(lambda:publish(target,a,late));assert_book(target,b);target.unlink();stage_clear(p)
  rows.append(dict(kind=kind,case='late_atomic_destination',safe=True))
  # Existing ordinary / directory / live symlink / dangling symlink / hardlink,
  # including preservation of target identity and external linked file.
  source=p/'outside.xlsx';source.write_bytes(b)
  for mode in ('regular','dir','link','dangling','hardlink'):
   if mode=='regular':target.write_bytes(b)
   elif mode=='dir':target.mkdir()
   elif mode=='link':target.symlink_to(source)
   elif mode=='dangling':target.symlink_to(p/'uncreated.xlsx')
   else:os.link(source,target)
   ident=target.lstat();expect_fail(lambda:publish(target,a));now=target.lstat()
   assert (ident.st_ino,ident.st_mode)==(now.st_ino,now.st_mode)
   assert_book(source,b)
   if mode in ('regular','hardlink'):assert_book(target,b)
   if mode=='dir':target.rmdir()
   else:target.unlink()
   stage_clear(p);rows.append(dict(kind=kind,case=mode+'_collision',safe=True))
  source.unlink()
  # Forced staging name collision: helper must not delete a file it never
  # successfully created. Deterministic variant of extremely unlikely GUID collision.
  stage.write_bytes(b);expect_fail(lambda:publish(target,a,stage=stage));assert stage.read_bytes()==b and not target.exists();stage.unlink()
  rows.append(dict(kind=kind,case='preexisting_stage',safe=True))
  # Real concurrent writers, staged independently. Exactly one publisher
  # succeeds; loser never removes winner, no stage leftovers.
  barrier=threading.Barrier(2);out=[]
  def writer(data):
   try:publish(target,data,lambda _:barrier.wait(timeout=2));out.append(('ok',data))
   except FileExistsError:out.append(('collision',data))
  ts=[threading.Thread(target=writer,args=(data,)) for data in (a,c)]
  for t in ts:t.start()
  for t in ts:t.join(4);assert not t.is_alive()
  assert len(out)==2 and sorted(x[0] for x in out)==['collision','ok'];winner=next(x[1] for x in out if x[0]=='ok');assert_book(target,winner);target.unlink();stage_clear(p)
  rows.append(dict(kind=kind,case='concurrent_publishers',exactly_one_winner=True))
print(json.dumps({'fixed_blobs':prod,'models':len(rows),'rows':rows,'limit':'actual POSIX no-clobber publication witness; .NET File.Move/Windows/ClosedXML NOT_RUN'},indent=2,ensure_ascii=False))
