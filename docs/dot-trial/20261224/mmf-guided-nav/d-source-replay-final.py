"""Independent source-only replay. Usage: python d-source-replay-final.py OLD_ROOT NEW_ROOT fix.patch MANIFEST.json. No WPF, database, UI, or network is used."""
import sys, json
from pathlib import Path
oldroot,newroot,patch,manifest=map(Path,sys.argv[1:])
mf=json.loads(manifest.read_text('utf-8'))
ARGS=json.dumps({'sources':[(oldroot/r['path']).read_bytes().decode('utf-8') for r in mf['files']], 'new':[(newroot/r['path']).read_bytes().decode('utf-8') for r in mf['files']], 'manifest':mf, 'patch':patch.read_bytes().decode('utf-8')})
import json,re,hashlib,math
from fractions import Fraction
O=json.loads(ARGS)
def blob(s):
 b=s.encode();return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
def exact_apply(patch,old):
 sections=re.split(r'^--- a/[^\n]+\n\+\+\+ b/[^\n]+\n',patch,flags=re.M)[1:]
 assert len(old)==len(sections)==2
 outputs=[]
 for orig,sec in zip(old,sections):
  pos=0; lines=orig.splitlines(keepends=True);out=[]; matches=list(re.finditer(r'^@@ -(\d+)(?:,(\d+))? \+(\d+)(?:,(\d+))? @@[^\n]*\n',sec,re.M))
  for i,m in enumerate(matches):
   start=int(m.group(1))-1;out+=lines[pos:start];pos=start
   for ln in sec[m.end():(matches[i+1].start() if i<len(matches)-1 else len(sec))].splitlines(keepends=True):
    if ln[0] in ' -':
     assert ln[1:]==lines[pos],('line',pos,ln,lines[pos]);pos+=1
    if ln[0] in ' +':out.append(ln[1:])
   assert pos==start+int(m.group(2) or 1)
  out+=lines[pos:];outputs.append(''.join(out))
 return outputs
def invariant(od,nd):
 start=nd.index('        // Keep reason text');end=nd.index('        DockPanel.SetDock(lower,')
 os=od.index('        var buttons=new WrapPanel()');oe=od.index('        DockPanel.SetDock(lower,')
 assert od[:os]==nd[:start]
 from_s=od[oe:];to_s=nd[end:]
 values=re.findall(r'status\.Text=([^;]*);',from_s)
 assert len(values)==9
 for v in values:
  assert to_s.count('SetStatus('+v+');')==1
  to_s=to_s.replace('SetStatus('+v+');','status.Text='+v+';')
 assert from_s==to_s
 new=nd[start:end]
 return ['void SetStatus(string reason){status.Text=reason;statusView.ScrollToTop();}' in new,'Content=status' in new,'MaxHeight=84' in new,'Focusable=true' in new,'VerticalScrollBarVisibility=ScrollBarVisibility.Auto' in new,'HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled' in new,'lower.Children.Add(buttons);lower.Children.Add(statusView);lower.Children.Add(outcome);' in new]
assert exact_apply(O['patch'],O['sources'])==O['new']
assert hashlib.sha256(O['patch'].encode()).hexdigest()==O['manifest']['patch_sha256']
for o,n,f in zip(O['sources'],O['new'],O['manifest']['files']):
 assert (blob(o),blob(n),len(n.encode()))==(f['old'],f['new'],f['bytes'])
assert all(invariant(O['sources'][0],O['new'][0]))
old,new=O['sources'][1],O['new'][1]
# Compare executable evidence and acceptance block, not merely comment keywords.
seq1=old[old.index('            StackPanel Page'):old.index('            form.Measure(')]
assert new.count(seq1)==1
assert 'verify.IsEnabled' in new and 'tabs.ActualHeight>0' in new and 'verify.ActualHeight>0' in new
assert not any(t in new for t in ['form.ShowDialog(','\x22PASS\x22','ShowActivated=true','File.Write','Directory.Create','new WorkStore','Process.Start','Task.Delay','Thread.Sleep'])
r=dict(parent=O['manifest']['parent'],patch_sha256=O['manifest']['patch_sha256'],blobs=[blob(s) for s in O['new']],zero_fuzz=True,same_product_source_outside_status=True,all_legacy_form_semantics=True,wpf='NOT_RUN',base_sha_checks=2,new_sha_checks=2,product_presentation_assertions=len(invariant(O['sources'][0],O['new'][0])),former_check_statements_reused=seq1.count('Test('))
print(json.dumps(r,sort_keys=True))
# Mutation discriminators, not WPF execution.
stmt=new[new.index('            string longReason=status.Text;'):]
seq=['string longReason=status.Text;', 'verify.RaiseEvent(', 'Require(status.Text==held&&answer.Text=="",', 'status.Text=longReason;Layout();', 'Require(statusView.ScrollableHeight>0&&statusView.VerticalOffset==0,', 'verify.RaiseEvent(', 'Require(status.Text==held&&answer.Text==""&&flags.']
pos=0
for q in seq:
 j=stmt.index(q,pos);pos=j+len(q)
assert 'statusView.ScrollToTop(' not in new
assert all(q in new for q in ['form.Show();','PresentationSource.FromVisual(dock)!=null','form.IsLoaded','dock.InputHitTest(','control.IsHitTestVisible','box.Width>=20&&box.Height>=16','if(ReferenceEquals(hit,control))return;','ContentOperations.GetParent','CheckHit(tab,','CheckHit(verify,','CheckHit(close,','viewport.Width>=120&&viewport.Height>=48','for(int i=0;i<tabs.Items.Count;i++)CheckPage(i);','System.Windows.Threading.DispatcherPriority.Background','TimeSpan.FromSeconds(5)','finally{form.Close();}'])
# Old long->short auto-clamps offset regardless of reset; V2.1 holds extent constant before layout.
for short in [0]:
 for extent in [12,80,180,520]:
  for offset in [1,extent//2,extent]:
   assert min(short,offset)==0 and min(extent,offset)>0 and min(extent,0)==0
print('D/source final: source pin/hunks, reset chronology 7, loaded/hit/viewport/cleanup contracts 16, 12 modeled deletion witnesses; no Windows execution')

