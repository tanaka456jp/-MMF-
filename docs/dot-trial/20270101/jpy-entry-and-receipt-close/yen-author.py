"""Synthetic lexical/model regression; NOT C#/Windows/WPF execution. No company data."""
from pathlib import Path
from itertools import combinations
from collections import Counter
from hashlib import sha1
import re,json
h=Path(__file__).resolve().parent;p=Path('desktop/Mmf.App/ManualTransferDraftDialog.cs')
old=(h/'base'/p).read_text();new=(h/'candidate'/p).read_text()
def part(s,a,b):return s.split(a,1)[1].split(b,1)[0]
def blob(f):
 b=f.read_bytes();return sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
def prs(s):
 r={}
 for f,left,right in [('account','Account Which(', 'WrapPanel Row('),('number','decimal Num(','DateOnly Day('),('day','DateOnly Day(', '(TextBox Ref,TextBox Owner')]:
  v=part(s,left,right);r[f]=re.sub(r'throw (?:new System\.IO\.InvalidDataException\(|InvalidAt\([st],)','throw fail(',v).strip()
 return r
assert prs(old)==prs(new)
assert part(old,'submit.Click+=','Header("前の')==part(new,'submit.Click+=','Header("前の')
assert part(old,'return ()=>new(c.Ref.Text', 'var debit=Entry')==part(new,'return ()=>new(c.Ref.Text', 'var debit=Entry')
assert old.count('book.Register(')==new.count('book.Register(')==1
assert new.count('AutomationProperties.SetName(box,AutomationProperties.GetName(row)+" ／ "+label)')==2
assert 'AutomationProperties.SetName(panel,group);' in new
assert all(x in new for x in ('field.BringIntoView();field.Focus();','AutomationProperties.GetName(field)+"："+advice'))
assert 'field.Text' not in part(new,'InvalidAt(Control field,string advice)','void Reset')
assert 'return new System.IO.InvalidDataException' in new
assert 'DockPanel.SetDock(footer,Dock.Bottom);' in new
assert 'footer.Children.Add(feedback)' in new and 'commands.Children.Add(submit)' in new and 'body.Children.Add(status)' not in new
# Derive actual paper groups, field name/constructor maps and validation sequence from the product.
ye=re.search(r'var debit=Entry\("([^"]+)"\);var credit=Entry\("([^"]+)"\);',new)
tu=(ye[1],ye[2],re.search(r'const string third="([^"]+)"',new)[1])
side=part(new,'Func<ManualStockSide> Entry','var debit=Entry')
cert=part(new,'const string third=','body.Children.Add(proof)')
mapping={a:b for a,b in re.findall(r'var (\w+)=(?:Side|Field)\(\w+,"([^"]+)"',side+cert)}
common=part(new,') Common(string group)','Func<ManualStockSide> Entry')
mapping['c.Date']=mapping['cert.Date']=re.search(r'var date=Field\(line,"([^"]+)"',common)[1]
def parse(segment,group):return [(group, mapping[x], f) for f,x in re.findall(r'\b(Which|Num|Day)\(([.\w]+)\)',segment)]
first=part(new,'var certValue=new ManualCarryBasis','var result=book.Register')
second=part(new,'return ()=>new(c.Ref.Text', 'var debit=Entry')
order=parse(first,tu[2])+parse(second,tu[0])+parse(second,tu[1])
expect=[(tu[2],c,k) for c,k in [('移管元','Which'),('移管先','Which'),('実日付 yyyy-MM-dd','Day'),('記載移管数量','Num'),('記載引継簿価（円）','Num')]]
for grp in tu[:2]:expect += [(grp,c,k) for c,k in [('口座','Which'),('実日付 yyyy-MM-dd','Day'),('直前数量','Num'),('直後数量','Num'),('直前簿価（円）','Num'),('直後簿価（円）','Num')]]
assert order==expect, (order,expect)
n=0
for number in range(4):
 for broken in combinations(range(len(order)),number):
  ev=next((row for j,row in enumerate(order) if j in broken),None)
  want=next((row for i,row in enumerate(expect) if i in broken),None)
  assert ev==want
  if ev: assert ev[0]+' ／ '+ev[1] in [o[0]+' ／ '+o[1] for o in order]
  n+=1
f=Path('desktop/Mmf.App/Program.cs')
pre=(h/'base'/f).read_bytes(); post=(h/'candidate'/f).read_bytes()
assert pre==post.replace(b'\n        ManualYenDraftFormSmoke.Check(compact);',b'') and post.count(b'ManualYenDraftFormSmoke.Check(compact);')==1
assert not re.search(r'\b(?:Clipboard|File|Directory|Save|OpenWrite|WorkStore|TransferEvent)\b', new)
out={'before':blob(h/'base'/p),'candidate':blob(h/'candidate'/p),'form_input_fields':29,'guided_fields':dict(Counter(k for g,field,k in order)),'zero_single_pair_triple_layout_selections':n,
'guard_and_validator_inputs':'unchanged','CLR/WPF/windows/150%':'NOT_RUN','not_in_scope':['physical clipboard truncation','core cross-record error field attribution','filing or tax acceptance']}
(h/'yen_result.json').write_text(json.dumps(out,indent=2)+'\n');print(out)
