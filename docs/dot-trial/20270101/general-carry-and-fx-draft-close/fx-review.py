"""Read-only source audit and decision-table replay; does not execute the CLR/WPF."""
from pathlib import Path
from itertools import product,combinations
import re, hashlib,json,collections
here=Path(__file__).resolve().parent
root=here.parent/'mmf-01-1105-ui-b'
p=Path('desktop/Mmf.App/ManualForeignTransferDraftDialog.cs')
t=p.with_name('ManualForeignTransferSmoke.cs')
def blob(p):
 b=p.read_bytes()
 return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
assert blob(root/'candidate'/p)=='9d3069e01bd9405986778b8e77dd3c67a08fd53b'
assert blob(root/'candidate'/t)=='23e6d2687e9f3c4248ccb0c147b528f7bfdc92aa'
a=(root/'base'/p).read_text(); b=(root/'candidate'/p).read_text()
def between(s,start,end): return s.split(start,1)[1].split(end,1)[0]
assert between(a,'submit.Click+=','return frame;').strip()==between(b,'submit.Click+=','// Read current values').strip()
assert 'window.Closing' not in a and 'IsCancel=true' in a and 'IsCancel=true' in b
assert b.count('inputs.Add(field)')==1 and b.count('choices.Add(field)')==1
assert b.count('new TextBox{')==1 and b.count('new ComboBox{')==1
assert b.count('new CheckBox{')==2 and b.count('attestations.Add(check)')==1
c=between(b,'ComboBox Origin) Common','Func<ManualStockSide>')
s=between(b,'Func<ManualStockSide> Side','var debit=Side')
tail=between(b,'var debit=Side','submit.Click+=')
def count(x,call):return len(re.findall(r'\b'+call+r'\(',x))
# Count every runtime field from layout construction calls, including collapsed buy pane.
counts={name:count(c,call)*3+count(s,call)*2+count(tail,call) for name,call in [('text','Field'),('choice','Choice'),('attestation','Attestation')]}
counts['optional']=1
assert counts=={'text':43,'choice':14,'attestation':6,'optional':1}, counts
assert 'choices.Any(c=>c.SelectedIndex>=0)' in b and 'inputs.Any(t=>t.Text.Length!=0)' in b and 'attestations.Any(c=>c.IsChecked==true)' in b and 'useBuy.IsChecked==true' in b
guard=between(b,'bool checking=false;', '// Used by the product dialog')
for token in ('if(e.Cancel)return;', 'e.Cancel=true;', 'if(checking)return;', 'checking=true;', 'if(accepted()){e.Cancel=false;return;}', 'var current=state();','finally{checking=false;}'):
 assert token in guard
assert 'MessageBoxResult.No)==MessageBoxResult.Yes' in b
expr=re.search(r'e.Cancel=current\.Busy[^;]*',guard).group().split('=',1)[1]
expr=expr.replace('current.Busy','busy').replace('current.HasInput','dirty').replace('discard()','response()').replace('||',' or ').replace('&&',' and ').replace('!','not ')
def candidate(veto_before,in_prompt,accepted,busy,dirty,answer):
 calls=0
 def response():
  nonlocal calls
  calls+=1
  if answer=='error': raise RuntimeError
  return answer=='yes'
 if veto_before or in_prompt:return True,calls
 if accepted:return False,calls
 try: veto=eval(expr,{'__builtins__':{}},locals())
 except RuntimeError:veto=True
 return veto,calls
n=0; subset=0; old_miss=0
for vb,rec,ok,reading,has,answer in product((False,True), (False,True),(False,True),(False,True),(False,True),('yes','no','error')):
 prompt=not(vb or rec or ok or reading) and has
 allowed=(not vb and not rec) and (ok or not reading and (not has or answer=='yes'))
 assert candidate(vb,rec,ok,reading,has,answer)==(not allowed,int(prompt));n+=1
keys=[kind+str(i) for kind,total in counts.items() for i in range(total)]
for sz in (0,1,2):
 for fields in combinations(keys,sz):
  for answer in ('yes','no','error'):
   veto,calls=candidate(False,False,False,False,bool(fields),answer)
   assert (not veto)==(not fields or answer=='yes') and calls==int(bool(fields)); subset+=1
   old_miss+=int(bool(fields) and answer!='yes')
out=dict(product=blob(root/'candidate'/p),test=blob(root/'candidate'/t),input_counts=counts,decision_matrix=n,zero_single_pair_checks=subset,old_without_guard_would_allow=old_miss,windows_clr_keyboard_and_dpi='NOT_RUN')
(here/'fx_review.json').write_text(json.dumps(out,indent=2)+'\n');print(out)
