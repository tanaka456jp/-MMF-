"""Source and independent synthetic selection contracts; not C#/WPF execution."""
from dataclasses import dataclass
from itertools import product, combinations, combinations_with_replacement
from pathlib import Path
from collections import Counter
import hashlib
import re
import json

here=Path(__file__).resolve().parents[1]
app=here/'desktop/Mmf.App'
base=here.parent/'base'
def sha(data):return hashlib.sha1(f'blob {len(data)}\0'.encode()+data).hexdigest()
old=(base/'desktop/Mmf.App/Program.cs').read_text()
new=(app/'Program.cs').read_text()
guide=(app/'CustomerUnitSelectionGuide.cs').read_text()
smoke=(app/'CustomerUnitSelectionGuideSmoke.cs').read_text()
core=(base/'desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
assert sha((base/'desktop/Mmf.App/Program.cs').read_bytes())=='a03e84900db3dcb9ae8e464cc5f534cb4f316622'
assert sha((base/'desktop/Mmf.Core/CustomerGeneralUnits.cs').read_bytes())=='7a03c6769d01620bee31fdfa5c25c6eecfec2580'

def sub(s, start, end):
    return s[s.index(start):s.index(end,s.index(start)+len(start))]
a=sub(old,'    void CustomerUnitsScreen(','    void SpecialAnnualScreen(')
b=sub(new,'    void CustomerUnitsScreen(','    void SpecialAnnualScreen(')
assert old.replace(a,'')[:old.index('    void CustomerUnitsScreen(')]==new.replace(b,'')[:new.index('    void CustomerUnitsScreen(')]
# Outside this screen, only append to its existing prospective smoke block.
before_smoke='        var unitsPanel=(StackPanel)content.Content;'
after_smoke='        ClickLabel("最初に戻る");\n        if(step!=1)throw new InvalidOperationException("customer units home back");'
oldsmoke=sub(old,before_smoke,after_smoke)
newsmoke=sub(new,before_smoke,after_smoke)
assert old.replace(a,'').replace(oldsmoke,'')==new.replace(b,'').replace(newsmoke,'')
# Existing core re-read and selection logic is the independent source of expected choices.
for text in ('selected.Length is <1 or >100','selected.Select(x=>x.Key).Distinct().Count()!=selected.Length',
             'row.Choice.Code!=choice.Code','row.AsOf!=asOf','!row.Choice.Ready',
             '!string.IsNullOrEmpty(row.Choice.Code)&&!codes.Add(row.Choice.Code)',
             'var rows=PrepareCustomerGeneralUnits(customer,asOf,choices);'):
    assert text in core,text
# New source-linked conditions match the stored-row preflight exactly, no false
# alphabetical ordering or code inference.
for text in ('if(day==null)','if(!loaded)','if(availableCount==0)','if(selected.Count==0)',
             'if(selected.Count>100)','selected.Select(r=>r.Choice.Key).Distinct().Count()!=selected.Count',
             'selected.Where(r=>!string.IsNullOrEmpty(r.Choice.Code)).GroupBy(r=>r.Choice.Code,StringComparer.Ordinal).Any(g=>g.Count()>1)',
             'selected.Any(r=>r.AsOf!=day)','selected.Any(r=>!r.Choice.Ready)',
             'return reasons.Count==0'):
    assert text in guide,text
for text in ('selected.Count>100','同じ銘柄の履歴','銘柄コードが重複','基準日が未確認','商品別比較が未完了'):
    assert text in guide
# Core-facing actions, input/confirmation invalidation, and existing export gates
# are preserved verbatim; the UI does not manufacture a calculation.
for start,end in [('                var checkedRows=','            catch(Exception ex)'),
                  ('        report=Action(','        void Clear()'),
                  ('        void Clear()','        async Task Search('),
                  ('        async Task Search(','        search.Click+=')]:
    x=sub(a,start,end);y=sub(b,start,end)
    if start=='                var checkedRows=':
        x=x.replace('("銘柄","Security"),("通貨","Currency")','("銘柄","Security"),("銘柄コード","Choice.Code"),("通貨","Currency")')
    assert x==y,start
for text in ('confirm.IsEnabled=state.CanCheck&&verified!=null;',
             'report.IsEnabled=check.IsEnabled&&verified!=null&&confirm.IsChecked==true;',
             'if(loaded==null||date.SelectedDate==null||!SelectionState().CanCheck)return;',
             'check.IsEnabled=state.CanCheck;',
             'verified=null;output.Children.Clear();inventory.Children.Clear();confirm.IsChecked=false;',
             'customer.TextChanged+=(_,_)=>Clear();date.SelectedDateChanged+=(_,_)=>Clear();candidates.SelectionChanged+=(_,_)=>Reset();',
             '("銘柄","Security"),("銘柄コード","Choice.Code"),("状態","Status"),("基準日","AsOf")',
             'selectionGuide.SetBinding(FrameworkElement.MaxWidthProperty,new Binding(nameof(FrameworkElement.MaxWidth)){Source=candidates,Mode=BindingMode.OneWay});',
             'uniqueNotice.SetBinding(FrameworkElement.MaxWidthProperty,new Binding(nameof(FrameworkElement.MaxWidth)){Source=candidates,Mode=BindingMode.OneWay});'):
    assert text in b,text
assert 'CustomerUnitSelectionGuideSmoke.Check();' in newsmoke
assert len(re.findall(r'^\s*Need\(',smoke,re.M))==18
assert 'WorkStore(' not in smoke
assert 'WorkStore.' not in guide
assert 'candidates.SelectedItems.Count>0' in a

@dataclass(frozen=True)
class R:
    key:tuple[str,str]
    code:str
    asof:int|None
    ready:bool

rows=[
 R(('A','JPY'),'100',1,True),
 R(('A','JPY'),'101',1,True), # Key collision only
 R(('B','USD'),'100',1,True), # Code collision only
 R(('A','USD'),'a',1,True), # different currency and exact code
 R(('C','JPY'),'A',1,True), # exact code case matters
 R(('D','JPY'),'',1,True), # blank code does not collide
 R(('E','JPY'),'',1,True),
 R(('F','JPY'),'400',None,True), # not verified date
 R(('G','JPY'),'500',2,True), # mismatched date
 R(('H','JPY'),'600',1,False), # pending product comparison
 R(('I','JPY'),'700',None,False), # both pending
]

def core_oracle(loaded,day,count,chosen):
    # Model unchanged store selection validation for unchanged displayed records.
    if not loaded or day is None or count==0 or not 1<=len(chosen)<=100:return False
    seen_key=set();seen_code=set()
    for r in chosen:
        if r.key in seen_key or r.asof!=day or not r.ready:return False
        if r.code and r.code in seen_code:return False
        seen_key.add(r.key);seen_code.add(r.code)
    return True

def guide_model(loaded,day,count,chosen):
    if day is None or not loaded or not count or not chosen:return False,()
    flags=[]
    if len(chosen)>100:flags.append('cap')
    if len(set(r.key for r in chosen))!=len(chosen):flags.append('key')
    if any(n>1 for n in Counter(r.code for r in chosen if r.code).values()):flags.append('code')
    if any(r.asof!=day for r in chosen):flags.append('date')
    if any(not r.ready for r in chosen):flags.append('ready')
    return not flags,tuple(flags)

cnt=Counter()
for n in range(6):
    for selection in combinations_with_replacement(rows,n):
        for loaded,day in product((False,True),(None,1,2)):
            # Real grids: all selected rows come from an existing displayed item.
            count=len(rows) if loaded else n
            old_enabled=loaded and day is not None and n>0
            new_enabled,flags=guide_model(loaded,day,count,selection)
            want=core_oracle(loaded,day,count,selection)
            assert new_enabled==want
            cnt['conditions']+=1
            for flag in flags:cnt['flag_'+flag]+=1
            if old_enabled and not want:cnt['old_false_enabled']+=1
            if new_enabled and not want:cnt['new_false_enabled']+=1
            if want:
                assert old_enabled and new_enabled
                cnt['valid_retained']+=1

# Strictly reachable selections: Search filters rows to the requested date or an
# unknown date. A DataGrid cannot select one item twice, but can select distinct
# saved histories with the same SecurityKey or nonempty Code.
for day in (1,2):
    shown=[r for r in rows if r.asof in (day,None)]
    for n in range(len(shown)+1):
        for chosen in combinations(shown,n):
            want=core_oracle(True,day,len(shown),chosen)
            can,flags=guide_model(True,day,len(shown),chosen)
            assert can==want
            cnt['reachable_conditions']+=1
            if n and not want:cnt['reachable_old_false_enabled']+=1
            if can and not want:cnt['reachable_new_false_enabled']+=1
            if want:cnt['reachable_valid_retained']+=1

many=[R((f'S{i}','JPY'),str(i),1,True) for i in range(101)]
for n in (0,1,99,100,101):
    result,_=guide_model(True,1,101,many[:n])
    assert result==core_oracle(True,1,101,many[:n])
    cnt['boundary_controls']+=1
# Explicit multiple simultaneous problems retain all reasons; recovery succeeds.
r=R(('A','JPY'),'100',None,False)
assert set(guide_model(True,1,2,[rows[0],r])[1])=={'key','code','date','ready'}
assert guide_model(True,1,2,[rows[0]])==(True,())
cnt['compound_recovery_controls']=2
# Model confirmation/report projection and the unchanged invalidation sequence.
for can,verified,confirmed,changed in product((False,True),repeat=4):
    if changed:verified=False;confirmed=False
    old_report=can and verified and confirmed
    confirm_enabled=can and verified
    report_enabled=can and verified and confirmed
    assert old_report==report_enabled and (not report_enabled or confirm_enabled)
    if changed:assert not report_enabled and not confirm_enabled
    cnt['state_controls']+=1
for key in ('new_false_enabled','reachable_new_false_enabled'):
    cnt[key]+=0
print(json.dumps(dict(cnt),sort_keys=True,ensure_ascii=False))
print('PASS (source contracts + independent synthetic Python model only; C#/WPF/DB NOT_RUN)')
