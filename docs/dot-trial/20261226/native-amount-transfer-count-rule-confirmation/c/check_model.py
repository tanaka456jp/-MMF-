"""Finite-sequence model of the UI confirmation gate, not C#/WPF execution."""
import hashlib,itertools,json,re
from pathlib import Path
w=Path(__file__).resolve().parent
p='desktop/Mmf.App/Program.cs'
fixed='29609704c88c3af30a4a2506c5e064a453dd2557'
target='0ead28a73163c23216a1559ae194df2f0f9bfac7'
def git(data):
 return hashlib.sha1(f'blob {len(data)}\0'.encode()+data).hexdigest()
signals=['profile.SelectionChanged','quote.SelectionChanged','digits.SelectionChanged','yenMode.SelectionChanged','vbaEvidence.Checked','vbaEvidence.Unchecked']
def extract(which,pin):
 raw=(w/which/p).read_bytes(); assert git(raw)==pin
 s=raw.decode().split('    void BasisComparison(')[1].split('    void GeneralUnitsScreen(')[0]
 assert 'reportResult=null;reportButton.IsEnabled=false;saveBasis.IsEnabled=false;output.Children.Clear()' in s
 assert 'if(confirm.IsChecked!=true||profile.SelectedIndex<0' in s
 assert 'saveBasis.IsEnabled=selection!=null&&confirm.IsChecked==true' in s
 assert 'confirm.IsChecked=true;DisplayBasis(stored.Result());' in s
 assert all(f'confirm.{a}+=(_,_)=>InvalidateComparison();' in s for a in ('Checked','Unchecked'))
 return [re.search(re.escape(sig)+r'\+=\(_,\_\)=>(\w+)\(\);',s)[1]=='ComparisonConditionsChanged' for sig in signals]
before,after=extract('base',fixed),extract('product',target)
assert before==[False]*6 and after==[True]*6
# Input 0..5 = actual change event (not same-value assignment). Reversing a
# value is a second event. 6/7/8/9 = confirm / unconfirm / calculate / no-event.
# Begin immediately after a valid calculation: both confirmation and output exist.
def compare(paths):
 counts=dict(total=0,old_any_unsafe=0,old_recalculation_without_current_confirmation=0,new_any_unsafe=0,old_valid_controls_disagreed=0)
 for seq in paths:
  old=new=(True,True)
  revision=0;ack=0;material=True;badOld=badNew=oldCompute=False
  for ev in seq:
   def update(state,flags):
    checked,result=state
    if ev<6:return (False if flags[ev] else checked,False)
    if ev==6:return (True,False if not checked else result)
    if ev==7:return (False,False)
    if ev==8:return (checked,checked)
    return state
   old=update(old,before);new=update(new,after)
   if ev<6:revision+=1;material=False
   elif ev==6:
    if ack!=revision:material=False
    ack=revision
   elif ev==7:ack=None;material=False
   elif ev==8:material=ack==revision
   expect=(ack==revision,material)
   badOld|=old!=expect;badNew|=new!=expect
   if ev==8 and old[1] and not material:oldCompute=True
   if ev<6 or ack!=revision:continue
   # A previously invalid stale output may already exist; not counted as a
   # positive control. Compare untouched/fully reconfirmed paths separately.
  c=counts;c['total']+=1;c['old_any_unsafe']+=badOld;c['new_any_unsafe']+=badNew;c['old_recalculation_without_current_confirmation']+=oldCompute
  if all(e>=6 for e in seq):c['old_valid_controls_disagreed']+=badOld
 return counts
cases=compare(itertools.product(range(10),repeat=4))
assert cases['total']==10000 and cases['old_recalculation_without_current_confirmation']>0 and cases['new_any_unsafe']==cases['old_valid_controls_disagreed']==0
# Explicit regressions for all six individual signals and reverted/no-op edits.
details={e:compare([[i,8]]) for i,e in enumerate(signals)}
assert all(x['old_recalculation_without_current_confirmation']==1 and x['new_any_unsafe']==0 for x in details.values())
suffix_source=(w/'product'/p).read_text().split('        var stored=savedWork?.BasisComparisons.SingleOrDefault(x=>x.Key==account.Key);',1)[1]
assert 'confirm.IsChecked=true;DisplayBasis(stored.Result());' in suffix_source and 'confirm.IsEnabled=false;saveBasis.IsEnabled=false' in suffix_source
out={'scope':'model only; assumes valid inputs and actual change events, not WPF event dispatch or saved data acceptance','base':fixed,'product':target,'cases':cases,'six_targeted':details,'native_fixture':git((w/'native'/p).read_bytes()),'native':'NOT_RUN'}
print(json.dumps(out,indent=2))
