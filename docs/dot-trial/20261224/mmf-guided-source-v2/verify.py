"""Source-bound synthetic model; never reads PDFs, DBs, or other workspaces. No CLR or WPF execution."""
from pathlib import Path
import hashlib,re,json,itertools,subprocess,tempfile,shutil
root=Path(__file__).resolve().parent
def read(v,f):return (root/v/'desktop/Mmf.App'/f).read_text()
def blob(p):return hashlib.sha1(b'blob '+str(len(p)).encode()+b'\0'+p).hexdigest()
def sha(p):return hashlib.sha256(p).hexdigest()
g='GuidedFxSingleDialog.cs';p='ManualFxReviewPersistenceDialog.cs'
old=read('base',g);new=read('candidate',g)
sm=read('candidate',g.replace('Dialog','Smoke'));ps=read('candidate',p.replace('Dialog','Smoke'))
oldp=read('base',p);newp=read('candidate',p)
flow=lambda src:src.split('        pick.Click+=',1)[1].split('        verify.Click+=',1)[0]
after=flow(new)
assert 'reads' not in after and 'if(busy)return;Busy(true);' in after
steps=['Changed();','ChooseOriginal(w)','if(chosen==null)','transfer=null;','Entry[] reset=','DiscardReceiptText(pin);DiscardReceiptText(extId);','!grid.CancelEdit(DataGridEditingUnit.Cell)||!grid.CancelEdit(DataGridEditingUnit.Row)||editing.IsEditingItem)','foreach(var row in reset)row.DiscardSource();','Changed();','LocalPath(chosen);','LedgerReader.Read(path,null)','transfer=n;Changed();']
pos=-1
for u in steps: pos=after.index(u,pos+1)
assert 'saved=null;Array.Fill(values,"");PropertyChanged?' in new
assert 'if(saved==null)return;Array.Copy(saved,values,values.Length)' in new
assert 'foreach(var flag in flags)flag.IsChecked=false;' in new and 'outcome.Clear()' in new
assert 'version!=tick' in new and 'ReferenceEquals(captured,transfer)' in new
assert not any(k in after for k in ['Append','Save(','Commit(','ReadVerified','WriteAll','File.Create','File.Delete'])
rows=['key','heads[0]','heads[1]','cuts[0]','cuts[1]','cuts[2]','cuts[3]','inv','fills']
want={'heads[1]','cuts[1]','cuts[2]','inv'}
def reset(src):
 a=re.search(r'Entry\[\] reset=\[(.*?)\];', flow(src)); return set(a.group(1).split(',')) if a else set()
assert reset(new)==want and reset(old)==set()
assert 'if(chosen==null){SetStatus(' in after and after.index('if(chosen==null)') < after.index('transfer=null;')
assert 'new WorkStore(WorkStore.DefaultPath),input' in new and 'FxMultipleTransferIntake' not in new # no claim of wiring
# Enumerate independent edited/pending row snapshots and the outcomes of the file-picker.
# The reset scope and edit-snapshot destruction are bound above to the changed C# source.
tot=0;counts={};oldleak=0
for pick in ['cancel','invalid','valid','same_path_replaced']:
 for rowcount in [1,2,16,64]:
  rr=rows[:-1]+[f'fills:{i}' for i in range(rowcount)]
  for active,dirty,escape,checks,previous_result,old_receipt in itertools.product(rr,[0,1],[0,1],[0,1],[0,1],[0,1]):
   before={x:f'#{x}:edited' if x==active and dirty else f'#{x}' for x in rr}
   pending={active:f'#{active}'} if dirty else {}
   selected=pick!='cancel'
   def image(scope,clears_backup,old=False):
    v=before.copy();q=pending.copy()
    if selected:
     for k in scope:
      if clears_backup:q.pop(k,None)
      v[k]=''
    if escape and active in q:v[active]=q[active]
    return v
   got=image(reset(new),True);exp=image(want,True)
   assert got==exp and all(got[x]=='' for x in want if selected)
   if selected and any(image(reset(old),False)[x]!='' for x in want):oldleak+=1
   assert all(got[x]==(f'#{active}' if x==active and escape and dirty else before[x]) for x in rr if x not in want or not selected)
   # The pre-picker Changed() revokes all prior flags and any displayed outcome;
   # the independently supplied external receipt is cleared only on an accepted selection.
   first_change=after.index("Changed();")<after.index("ChooseOriginal(w)")
   reset_receipt=selected and "DiscardReceiptText(pin);DiscardReceiptText(extId);" in after
   pin,id_=(("1:"+"A"*64,"synthetic-row") if old_receipt else ("",""))
   post=(False if first_change else bool(checks),"" if first_change else ("preview" if previous_result else ""),
         "" if reset_receipt else pin,"" if reset_receipt else id_)
   assert post==(False,"","" if selected else pin,"" if selected else id_)
   counts[pick]=counts.get(pick,0)+1;tot+=1
assert oldleak==tot-counts['cancel']
# Additional model based on the documented TextBox.IsUndoEnabled transition
# (setting false clears undo/redo; clearing while false cannot add a unit).
fn=new.split("static void DiscardReceiptText(TextBox field)",1)[1].split("static Style SourceSafeEditorStyle",1)[0]
parts=["bool enabled=field.IsUndoEnabled;","field.IsUndoEnabled=false;","try{field.Clear();}","finally{field.IsUndoEnabled=enabled;}"]
pos=-1
for part in parts:pos=fn.index(part,pos+1)
assert "Binding=new Binding(nameof(Entry.TransferSource)),Value=true" in new
assert "sourceRow.Setters.Add(new Setter(TextBox.IsUndoEnabledProperty,false));" in new
assert "DataGridTextColumn.DefaultEditingElementStyle" in new and "EditingElementStyle=editStyle" in new
assert 'TransferSource=>Label is "移管専用原本" or "移管直前" or "移管直後" or "全件表"' in new
assert "if(!currentIsSource&&!pendingIsSource)continue;" in after
assert "!ReferenceEquals(grid.CurrentItem,editing.CurrentEditItem)" in after
assert "editing.IsEditingItem&&(!currentIsSource||!pendingIsSource" in after
assert 'throw new InputFault("移管行の編集中の状態を解除できません。' in after
assert after.index("DiscardReceiptText(pin)")<after.index("!grid.CancelEdit(")<after.index("LocalPath(chosen)")
assert all(x in sm for x in ["box.CanUndo","idBox.CanRedo","idBox.Redo()","pinBox.Undo()","editor.IsUndoEnabled!=row.TransferSource","!editor.CanUndo&&!editor.CanRedo"])
receipt_cases=0;v1_old_redo=0;row_cancel_cases=0;row_cancel_held=0
# Different independent history values in each receipt field; verify both states
# across cancellation, failed replacement, and successful replacement.
for choose, histories, enabled, commands in itertools.product([0,1],itertools.product(range(4),repeat=2),itertools.product([0,1],repeat=2),itertools.product(['undo','redo','none'],repeat=2)):
 vals=["text-0","text-1"];old_history=list(histories);result=[]
 for i in range(2):
  # Contract model, not execution of WPF undo stack internals.
  history=0 if choose else old_history[i]
  value="" if choose else vals[i]
  if commands[i]=="undo" and history&1:value="older-"+str(i)
  if commands[i]=="redo" and history&2:value="newer-"+str(i)
  result.append((value,history,enabled[i]))
 if choose:
  assert all(v=="" and h==0 for v,h,e in result)
  v1_old_redo+=sum((cmd=="undo" and h&1>0) or (cmd=="redo" and h&2>0) for cmd,h in zip(commands,histories))
 else:
  assert [h for v,h,e in result]==old_history
 assert [e for v,h,e in result]==list(enabled)
 receipt_cases+=1
# Different pending/current row identities, cancellation failures or retained edits.
# The implemented branch must avoid non-source cancellation and hold before I/O.
for curr,pending,cell,row,retained in itertools.product(['none','source1','source2','mixed'],['none','source1','source2','mixed'],[0,1],[0,1],[0,1]):
 is_source=lambda k:k.startswith('source')
 involves=is_source(curr) or is_source(pending)
 mismatch=pending!='none' and (not is_source(curr) or not is_source(pending) or curr!=pending)
 cancel_attempt=involves and not mismatch
 allow=not involves or not mismatch and cell and row and not retained
 assert not cancel_attempt or pending!='mixed' and is_source(curr)
 if involves and not allow:row_cancel_held+=1
 row_cancel_cases+=1
receipt1=oldp.split('reconcile.Click+=',1)[1].split('who.TextChanged',1)[0]
assert 'q.TransferId' not in receipt1 and '移管ID' not in receipt1
assert newp.count('receipt.Text=VerifiedReceipt(q,expected,false);')==1 and newp.count('receipt.Text=VerifiedReceipt(q,expected,true);')==1
fn=newp.split('internal static string VerifiedReceipt(',1)[1].split('static FxReviewCursor? ParsePin',1)[0]
for t in ['q.OperationId.ToString("D")','q.TransferId.ToString("D")','q.Change==FxReviewChange.Cancel','Environment.NewLine+"固定版："+Pin(expected)']:assert t in fn
assert 'r.Head!=expected' in newp[newp.index('reconcile.Click+='):newp.index('receipt.Text=VerifiedReceipt(q,expected,true);')]
assert 'verified.Head!=expected' in newp[newp.index('commit.Click+='):newp.index('receipt.Text=VerifiedReceipt(q,expected,false);')]
assert all(s in sm for s in ['nextTestChoice=""','allRows.Where','old row edit snapshot','missing original still returns original HOLD'])
assert all(s in ps for s in ['Identity(proposal,moveLabel)==Identity(saved,moveLabel)','保存確認済み','有効移管として使用不可'])
assert 'FxReviewCursor? ParsePin' in newp
pins={str(f.relative_to(root/'base')):{side:blob((root/side/f.relative_to(root/'base')).read_bytes()) for side in ['base','candidate']} for f in sorted((root/'base').rglob('*.cs'))}
patch=subprocess.run(['git','diff','--no-index','--','base/desktop','candidate/desktop'],cwd=root,capture_output=True)
assert patch.returncode==1
raw=patch.stdout.replace(b'a/base/desktop/',b'a/desktop/').replace(b'b/candidate/desktop/',b'b/desktop/')
(root/'GUIDED_SOURCE_SCOPE.patch').write_bytes(raw)
with tempfile.TemporaryDirectory(dir=root) as t:
 shutil.copytree(root/'base',Path(t)/'clean')
 subprocess.run(['git','apply','--check',str(root/'GUIDED_SOURCE_SCOPE.patch')],cwd=Path(t)/'clean',check=True)
 subprocess.run(['git','apply',str(root/'GUIDED_SOURCE_SCOPE.patch')],cwd=Path(t)/'clean',check=True)
 for f in pins:assert (Path(t)/'clean'/f).read_bytes()==(root/'candidate'/f).read_bytes()
data=dict(fixed_sha='39b91d98e9f1c7b2a67209a9def4dc933904fa8d',status='AUTHOR_SOURCE_AND_MODEL_ONLY',source_bound_transition_model=tot,picker_outcomes=counts,prior_non_cancel_source_leak_model=oldleak,scope=list(sorted(want)),receipt_undo_redo_contract_cases=receipt_cases,v1_non_cancel_old_history_restore_opportunities=v1_old_redo,row_editor_gate_cases=row_cancel_cases,row_editor_gate_held=row_cancel_held,official_wpf_undo_contract='https://learn.microsoft.com/en-us/dotnet/api/system.windows.controls.primitives.textboxbase.isundoenabled',official_wpf_cancel_contract='https://learn.microsoft.com/en-us/dotnet/api/system.windows.controls.datagrid.canceledit',patch_sha256=sha(raw),pins=pins,csharp='NOT_RUN',wpf='NOT_RUN',windows='NOT_RUN',xlsx_and_db='NOT_RUN',multi_wpf='NOT_WIRED',independent_review='NOT_RUN_BY_AUTHOR')
(root/'AUTHOR_EVIDENCE.json').write_text(json.dumps(data,ensure_ascii=False,indent=2)+'\n')
print(json.dumps(data,ensure_ascii=False))
