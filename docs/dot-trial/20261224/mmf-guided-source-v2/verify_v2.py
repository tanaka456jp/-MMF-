"""Second reviewer: scoped replay and undo/redo histories. Run only on V2 (not the old V1)."""
import hashlib, tempfile, subprocess, re, shutil, sys, json
from pathlib import Path
from itertools import product
base=Path(__file__).resolve().parent
p=Path(sys.argv[1]).resolve();pin=sys.argv[2]
assert len(pin)==64 and hashlib.sha256(p.read_bytes()).hexdigest()==pin
d=p.parent
with tempfile.TemporaryDirectory(dir=base) as t:
 r=Path(t)/'apply';shutil.copytree(d/'base',r);subprocess.run(['git','apply','--check',p],cwd=r,check=True);subprocess.run(['git','apply',p],cwd=r,check=True)
 pins={}
 for f in sorted(r.rglob('*.cs')):
  rel=f.relative_to(r);b=f.read_bytes();assert b==(d/'candidate'/rel).read_bytes();pins[str(rel)]=hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()

g=(d/'candidate/desktop/Mmf.App/GuidedFxSingleDialog.cs').read_text()
sm=(d/'candidate/desktop/Mmf.App/GuidedFxSingleSmoke.cs').read_text()
r=(d/'candidate/desktop/Mmf.App/ManualFxReviewPersistenceDialog.cs').read_text()
rsm=(d/'candidate/desktop/Mmf.App/ManualFxReviewPersistenceSmoke.cs').read_text()
# All receipt reset is after picker cancellation branch and before any path access.
picker=g.split('pick.Click+=',1)[1].split('verify.Click+=',1)[0]
tokens=['Changed();','if(chosen==null)','return;}','transfer=null;','Entry[] reset=','DiscardReceiptText(pin);DiscardReceiptText(extId);','foreach(var grid in grids)','if(!currentIsSource&&!pendingIsSource)continue;','throw new InputFault','foreach(var row in reset)row.DiscardSource();','Changed();','LocalPath(chosen);','LedgerReader.Read(path,null)','transfer=n;Changed();']
offset=0
for tok in tokens:offset=picker.index(tok,offset)+len(tok)
assert 'bool enabled=field.IsUndoEnabled;' in g and 'field.IsUndoEnabled=false;\n        try{field.Clear();}\n        finally{field.IsUndoEnabled=enabled;}' in g
assert 'if(closed||version!=tick||!ReferenceEquals(captured,transfer)||flags.Any(f=>f.IsChecked!=true))return;' in g
assert 'saved=null;Array.Fill(values,"");' in g
assert 'Label is "移管専用原本" or "移管直前" or "移管直後" or "全件表"' in g
assert 'new Style(typeof(TextBox),DataGridTextColumn.DefaultEditingElementStyle)' in g
assert 'Binding=new Binding(nameof(Entry.TransferSource)),Value=true' in g and 'sourceRow.Setters.Add(new Setter(TextBox.IsUndoEnabledProperty,false))' in g
assert 'Width=145,EditingElementStyle=editStyle' in g
assert 'if(busy)return;Busy(true);' in picker and 'void Busy(bool v){busy=v;tabs.IsEnabled=!v;verify.IsEnabled=!v;close.IsEnabled=!v;}' in g
assert 'editing.IsEditingItem&&(!currentIsSource||!pendingIsSource||!ReferenceEquals(grid.CurrentItem,editing.CurrentEditItem))||' in picker
assert '!grid.CancelEdit(DataGridEditingUnit.Cell)||!grid.CancelEdit(DataGridEditingUnit.Row)||editing.IsEditingItem)' in picker
assert 'がありません' not in picker # no misleading DB success / writes in source picker
assert 'foreach(var flag in flags)flag.IsChecked=false;' in g and 'outcome.Clear()' in g
assert r.count('receipt.Text=VerifiedReceipt(q,expected,')==2 and 'q.OperationId.ToString("D")' in r and 'q.TransferId.ToString("D")' in r and '取消済み・有効移管として使用不可' in r
assert r.index('if(verified.Head!=expected') < r.index('receipt.Text=VerifiedReceipt(q,expected,false)')
assert r.index('if(r.Head!=expected') < r.index('receipt.Text=VerifiedReceipt(q,expected,true)')
for token in ['Require(!editor.CanUndo&&!editor.CanRedo','!pinBox.Undo()&&!idBox.Redo()','cancel retained a usable redo history','source-specific editor undo policy','reselect discards old receipt undo and redo units','grid.CancelEdit(DataGridEditingUnit.Cell)&&grid.CancelEdit(DataGridEditingUnit.Row)']:
 assert token in sm
# No unrelated changes in receipt files after V1.
for name in ['ManualFxReviewPersistenceDialog.cs','ManualFxReviewPersistenceSmoke.cs']:
 assert (d/'candidate/desktop/Mmf.App'/name).read_bytes()==(base.parent/'mmf-multi-guided-20261224/candidate/desktop/Mmf.App'/name).read_bytes()

# Exhaustive source-independent design oracle: new copy operations are explicit; cross-document Ctrl+Z/Y are not.
class Field:
 def __init__(self,value=''):self.value=value;self.undo=[];self.redo=[]
 def write(self,s):
  if self.value!=s:self.undo.append(self.value);self.redo.clear();self.value=s
 def cmd(self,s):
  if s=='z' and self.undo:self.redo.append(self.value);self.value=self.undo.pop()
  if s=='y' and self.redo:self.undo.append(self.value);self.value=self.redo.pop()
 def clear_scope(self):self.value='';self.undo.clear();self.redo.clear()
picked=['cancel','missing','invalid-zip','zip-dismissed','valid-same','valid-new']
actions=['keep','z','y','zy','yz','zz','yy']
counts=dict(traces=0,old_source_survives=0,cancel_history_preserved=0,new_source_blocked_after_replacement=0,valid_user_edits_restorable=0)
for (picker,before,after,newinput,at) in product(picked,actions,actions,[0,1],range(2)):
 fields=[Field('') for _ in range(2)]
 for j,field in enumerate(fields):
  field.write(str(j)+'-old1');field.write(str(j)+'-old2');field.write(str(j)+'-old3');field.cmd('z')
  for a in before:field.cmd(a)
 snapshot=[(field.value,field.undo.copy(),field.redo.copy()) for field in fields]
 if picker!='cancel':
  for field in fields:field.clear_scope()
 else:assert snapshot==[(field.value,field.undo,field.redo) for field in fields]; counts['cancel_history_preserved']+=1
 if picker!='cancel':
  assert all(not f.value and not f.undo and not f.redo for f in fields)
  counts['new_source_blocked_after_replacement']+=1
 if newinput:
  fields[at].write('NEW')
  orig_val=fields[at].value
  fields[at].cmd('z');fields[at].cmd('y')
  assert fields[at].value==orig_val;counts['valid_user_edits_restorable']+=1
 for a in after:fields[at].cmd(a)
 if picker!='cancel':
  assert not any('old' in a for f in fields for a in [f.value,*f.undo,*f.redo])
 counts['traces']+=1

source_rows=('移管専用原本','移管直前','移管直後','全件表')
rows=[None,'混在原本','混在期首','混在期末','原本行 11',*source_rows]
checks={'cases':0,'holds':0,'ordinary_skipped':0,'allowed_source_cancel':0}
for now,pending,editing,cell_ok,row_ok,residual in product(rows,rows,[False,True],[False,True],[False,True],[False,True]):
 flagged=lambda x:x in source_rows
 currentIsSource,pendingIsSource=flagged(now),flagged(pending)
 src=currentIsSource or pendingIsSource
 # Independent fail-closed equivalence: with a pending edit, only the exact
 # same source row may be closed. No unrelated row may be mutated.
 held=src and ((editing and (now!=pending or not(currentIsSource and pendingIsSource))) or not cell_ok or not row_ok or residual)
 if not src:
  assert not held;checks['ordinary_skipped']+=1
 if src and not held:
  assert not residual and cell_ok and row_ok and (not editing or now==pending in source_rows)
  checks['allowed_source_cancel']+=1
 if held:checks['holds']+=1
 checks['cases']+=1
evidence=dict(fixed_parent='39b91d98e9f1c7b2a67209a9def4dc933904fa8d',patch_sha256=pin,pins=pins,review='REVIEWED_LIMITED_SOURCE_SCOPE',undo_redo_model=counts,edit_abort_model=checks,source_contract='Picker ordering, exact four source rows, no source receipt rollback via Undo/Redo, retained sibling inputs, old transfer null before gate, both receipts use exact pending identities and head; ordinary UI product and complete multi WPF not in scope.',limitations=['Source-bound model, not native UI event order', 'C#/.NET Windows WPF/real DB/originals NOT_RUN','Full multiple-transfer WPF NOT_WIRED','No Runner/Actions/GitHub/PC writes or calls'],independent_model_files=['verify_v2.py'])
(base/'D_V2.json').write_text(json.dumps(evidence,ensure_ascii=False,indent=2)+'\n')
print(json.dumps(evidence,ensure_ascii=False))

