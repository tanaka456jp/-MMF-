from pathlib import Path
from itertools import product
from tempfile import TemporaryDirectory
import hashlib,json,subprocess,shutil,sys,re
root=Path(__file__).resolve().parent
src=root.parent/'mmf-multi-guided-20261224'
want=sys.argv[1] if len(sys.argv)>1 else '3d2b7f7c57f4da9067346c36cd0db200e4ae79c701a60ccb99f5204d0f2994f2'
raw=(src/'GUIDED_SOURCE_SCOPE.patch').read_bytes()
assert hashlib.sha256(raw).hexdigest()==want
pins={}
with TemporaryDirectory(dir=root) as d:
 d=Path(d);shutil.copytree(src/'base',d/'clean')
 subprocess.run(['git','apply','--check',src/'GUIDED_SOURCE_SCOPE.patch'],cwd=d/'clean',check=True)
 subprocess.run(['git','apply',src/'GUIDED_SOURCE_SCOPE.patch'],cwd=d/'clean',check=True)
 for f in (d/'clean').rglob('*.cs'):
  k=f.relative_to(d/'clean');v=f.read_bytes()
  assert v==(src/'candidate'/k).read_bytes()
  pins[str(k)]=hashlib.sha1(f'blob {len(v)}\0'.encode()+v).hexdigest()
gf=src/'candidate/desktop/Mmf.App/GuidedFxSingleDialog.cs';g=gf.read_text()
p=(gf.parent/'ManualFxReviewPersistenceDialog.cs').read_text()
pick=g.split('pick.Click+=',1)[1].split('verify.Click+=',1)[0]
cancel=pick.index('if(chosen==null)'); prior=pick[:cancel]; load=pick[cancel:]
order=['return;}','transfer=null','Entry[] reset=','grid.CancelEdit(DataGridEditingUnit.Cell)','grid.CancelEdit(DataGridEditingUnit.Row)','row.DiscardSource();','LocalPath(chosen)','LedgerReader.Read(path,null)','if(closed)return;','transfer=n;Changed();']
start=0
for a in order:
 start=load.index(a,start)+len(a)
assert 'Changed();' in prior and 'foreach(var flag in flags)flag.IsChecked=false;' in g
target=set(re.search(r'Entry\[\] reset=\[(.*?)\];',load).group(1).split(','))
assert target=={'heads[1]','cuts[1]','cuts[2]','inv'} and 'saved=null;Array.Fill(values,"");' in g
assert 'pin.Clear();extId.Clear();Changed();' in load
assert not any(x in g for x in ['IsUndoEnabled','UndoLimit','ClearUndo'])
assert 'if(closed||version!=tick||!ReferenceEquals(captured,transfer)||flags.Any(f=>f.IsChecked!=true))return;' in g
assert p.count('receipt.Text=VerifiedReceipt(q,expected,')==2
for left,guard,right in [('var write=','verified.Head!=expected','receipt.Text=VerifiedReceipt(q,expected,false)'),('reconcile.Click+=','r.Head!=expected','receipt.Text=VerifiedReceipt(q,expected,true)')]:
 region=p.split(left,1)[1].split(right,1)[0]
 assert guard in region and 'FxReviewProbeStatus.ValidActive or FxReviewProbeStatus.ValidEmpty' in region
assert 'q.TransferId.ToString("D")' in p and 'q.Change==FxReviewChange.Cancel?"（取消済み・有効移管として使用不可）"' in p
# independent chronological trace, not author's resulting-state test.
choices=['cancel','local-path-rejected','zip-cancel','read-error','allow-same-path','allow-new-path']
names=['heads[0]','heads[1]','cuts[0]','cuts[1]','cuts[2]','cuts[3]','inv','fills','key']
n=leaks=double=0; kinds={}
for action0,action1,ed,undo1,undo2,esc in product(choices,choices,names,[0,1],[0,1],[0,1]):
 v={k:'original' for k in names};backup={ed:'before-edit'};v[ed]='edited'
 receipt=['pinA','idA']; original=list(receipt);hist=[[],[]];active=True;flags=True;out=True
 for action in [action0,action1]:
  flags=out=False
  if action=='cancel':continue
  active=False
  for k in target:
   backup.pop(k,None);v[k]=''
  for j in [0,1]:
   if receipt[j]:hist[j].append(receipt[j]);receipt[j]=''
  active=action.startswith('allow')
 if esc and ed in backup:v[ed]=backup[ed]
 for j,undo in enumerate([undo1,undo2]):
  if undo and hist[j]:receipt[j]=hist[j].pop()
 replaced=action0!='cancel' or action1!='cancel'
 if replaced:
  assert all(v[k]=='' for k in target)
  if any(receipt):leaks+=1
  if receipt==original:double+=1
 if not replaced:assert receipt==original
 assert not (flags or out)
 assert all(v[k]==('before-edit' if esc and k==ed else 'edited' if k==ed else 'original') for k in set(names)-target)
 kinds[(action0,action1)]=kinds.get((action0,action1),0)+1;n+=1
e=dict(basis='39b91d98e9f1c7b2a67209a9def4dc933904fa8d',patch=want,pins=pins,review='HOLD_CROSS_ORIGINAL_UNDO_HISTORY',independent_two_action_traces=n,traces_restoring_at_least_one_prior_receipt_token=leaks,traces_restoring_both_prior_tokens=double,scope='Source and explicit synthetic event model, not Windows or proof filing can succeed; user Undo, subsequent four rechecks and independent evidence prerequisites distinct.',wpf_runtime='NOT_RUN',actual_DB='NOT_RUN',actual_originals='NOT_ACCESSED',references=['https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Controls/TextBox.cs','https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Controls/Primitives/TextBoxBase.cs'])
(root/'D_V1.json').write_text(json.dumps(e,indent=2)+'\n')
print(n,leaks,double)
