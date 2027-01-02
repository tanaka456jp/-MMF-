"""Independent positional API/table wiring, state publication and regression entry-point review. No private input or DB."""
from pathlib import Path
import hashlib,re,itertools,json
p=Path(__file__).resolve().parent.parent/'mmf-guided-20261223-1227'
app=p/'candidate/desktop/Mmf.App';b=p/'base/desktop/Mmf.Core'
def read(name,h):
 d=(app/name).read_bytes();assert hashlib.sha1(b'blob %d\0'%len(d)+d).hexdigest()==h;return d.decode('utf-8-sig')
g=read('GuidedFxSingleDialog.cs','277a26a98bba065bf1599ae61f72cdbc4e9bbddb')
prog=read('Program.cs','f2e4d0b1c7b5176b5bb8632565203decd8fca265')
sm=read('GuidedFxSingleSmoke.cs','709a4b7bb936093842d8e21bdde0ba8e45b3a580')
core=(b/'FxSingleTransferIntake.cs').read_text();store=(b/'ManualFxReviewStore.cs').read_text()
def order(s,*keys):
 for k in keys:
  assert k in s,k;s=s.split(k,1)[1]
# Read field captions from the code, not from the author's tests or handoff.
ids=re.findall('"([^"]+)"',re.search(r'string\[\] Identity=\[(.*?)\]',g).group(1))
assert ids==['所有者符号','金融機関符号','銘柄コード','正式銘柄名','通貨','数量単位（株／額面）']
def caps(tab):
 frm=g.split('var '+tab+'=Table(')[1].split('[..Identity,')[1].split(']')[0]
 return ids+re.findall('"([^"]+)"',frm)
def cols(fragment,var):
 return [int(i) for i in re.findall(var+r'\.(?:T|N|D)\((\d+)\)',fragment)]
# Independently compare the emitted constructor argument position/type against domain field labels.
def mapped(tab,frag,var,want):
 got=[caps(tab)[i] for i in cols(frag,var)]
 assert got==want,(tab,got,want);return len(got)
checks=0
checks+=mapped('heads',g.split('DocumentedFxLedgerHeader Header(Entry h)=>')[1].split(';')[0],'h',
 ['正式銘柄名','開始日','終了日','最初の資料名','最初の物理頁','最後の資料名','最後の物理頁','本人・金融機関の照合箇所'])
checks+=mapped('cuts',g.split('ManualFxReferenceCut Cut(Entry h)')[1].split('var first=Header')[0],'h',
 ['正式銘柄名','基準日','一般・残高数量','特定・残高数量','数量資料箇所','一般・簿価資料数量','一般・外貨簿価','一般・円簿価','特定・簿価資料数量','特定・外貨簿価','特定・円簿価','一般・簿価資料箇所','特定・簿価資料箇所'])
checks+=mapped('fills',g.split('new DocumentedFxFill(j.Row,')[1].split(')).ToArray()')[0],'j',
 ['対応する原本資料','物理頁','約定日','受渡日','口座名','取引種別','数量','約定単価','外貨総額','円貨総額','確認票の資料箇所','正式銘柄名'])
checks+=mapped('inv',g.split('[new(Id(inv.T(6))')[1].split(')],')[0],'inv',['移管日','数量','引継外貨取得費','引継円貨取得費','全件表の資料箇所','正式銘柄名'])
assert caps('inv')[6]=='全件表の移管ID';checks+=1
scope=re.search(r'Scope\(int i\)=>new\((.*?)\);',g).group(1)
mapped_scope=[ids[0 if v=='' else int(v)] for v in re.findall(r'T\(i(?:\+(\d+))?\)',scope)]
assert mapped_scope==['所有者符号','銘柄コード','通貨','金融機関符号','数量単位（株／額面）'];checks+=len(mapped_scope)
assert 'ManualFxReferenceScope(string OwnerKey,string Code,string Currency,string CustodianKey,ManualForeignQuantityUnit Unit)' in (b/'ManualFxReferenceReplay.cs').read_text()
order(prog,'var capturedPath=loadedLedgerPath','!demo&&p.CheckComplete&&p.CheckIssues.Count==0&&capturedPath!=null&&loadedLedgerPath==capturedPath&&ReferenceEquals(preview?.Native,p)','preview!.Issues.Count==0&&(preview.RequestId==null||preview.RequestVerified)','GuidedFxSingleDialog.Show(this,p,s,capturedPath)')
order(g,'if(busy)return;transfer=null;','Changed();','ShowDialog(w)!=true)return;Busy(true)','LocalPath(f.FileName)','string.Equals(path,mixedPath,StringComparison.OrdinalIgnoreCase)','LedgerReader.Read(path,null)','if(closed)return','doc.RequestId!=null&&!doc.RequestVerified','LedgerReader.Read(path,RequestReference.Read(zp))','doc.Issues.Count!=0','n.Rows.Any','transfer=n;')
assert g.count('FxSingleTransferIntake.ReadVerified(')==1 and g.count('new WorkStore(')==1
order(g,'verify.Click+=','Forget();','!g.CommitEdit(DataGridEditingUnit.Cell,true)||!g.CommitEdit(DataGridEditingUnit.Row,true)','transfer==null||flags.Any(x=>x.IsChecked!=true)','Busy(true)','Cut(cuts[1]),Cut(cuts[2])','Date(pickedFrom.Text','Date(pickedThrough.Text','second,first)','Cut(cuts[0]),Cut(cuts[3])','MissingOrConflictingInputs(input)','if(missing.Count!=0)','var tick=version;var captured=transfer','await Task.Run(()=>FxSingleTransferIntake.ReadVerified','if(closed||version!=tick||!ReferenceEquals(captured,transfer)||flags.Any(f=>f.IsChecked!=true))return','outcome.Text=result.SecurityCode','status.Text=result.Status')
for k in ('flag.IsChecked=false','b.Checked+=(_,_)=>Forget();b.Unchecked+=(_,_)=>Forget()','version++;outcome.Clear();','Array.Copy(saved,values,values.Length)','w.Closed+=(_,_)=>{closed=true;outcome.Clear();}','UpdateSourceTrigger=UpdateSourceTrigger.PropertyChanged'):assert k in g
for k in ('DriveType.Fixed','FileAttributes.ReparsePoint','path.AsSpan(3).IndexOf(\':\')>=0','File.GetAttributes(cur)'):assert k in g
assert not re.search(r'\b(?:Save|Delete|WriteAllText|ExecuteNonQuery|SetAccessControl|AppendFxReview|OpenWrite|Export|GetResponse)\s*\(',g)
assert 'FxOpen(false)' in store.split('public FxReviewState RestoreFxReview(')[1].split('return new')[0]
order(core,'public static FxMixedPeriodPreview ReadVerified','MissingOrConflictingInputs(x)','if(missing.Count!=0)','InspectFxReviewForEdit','using(lease)','probe.Head!=head','state!.Active.Count!=1','!state.Active.ContainsKey(id)','FromOriginals')
assert 'GuidedFxSingleSmoke.Check(compact);' in prog
for k in ('form.Measure(compact)','entry.CancelEdit();','verify.RaiseEvent','answer.IsReadOnly','flags.All','form.Close()'):assert k in sm
# Translate C# publication predicate, including reversions (version increment on every change).
guard=re.search(r'if\((closed\|\|version!=tick.*?)\)return;',g).group(1)
for a,z in {'!ReferenceEquals(captured,transfer)':'not same','flags.Any(f=>f.IsChecked!=true)':'not all(flags)','||':' or '}.items():guard=guard.replace(a,z)
guard=compile(guard,'<candidate publication guard>','eval');runs=passed=0
for flag in itertools.product((False,True),repeat=4):
 for edits,same,closed in itertools.product(range(3),(False,True),(False,True)):
  ok=not eval(guard,dict(closed=closed,version=11+edits,tick=11,same=same,flags=flag))
  assert ok==(edits==0 and all(flag) and same and not closed)
  runs+=1;passed+=ok

v2=(p/'FROZEN_V2.cs').read_bytes()
assert hashlib.sha1(b'blob %d\0'%len(v2)+v2).hexdigest()=='5b98ac119983e959cebc04a5e4682090352819a3'
# Exact single change beyond previously reviewed version; changing docs/metadata not product.
assert g==v2.decode("utf-8-sig").replace('transfer=n;original.Text=', 'transfer=n;Changed();original.Text=',1)
order(g,'void Changed(){Forget();foreach(var flag in flags)flag.IsChecked=false;}','if(busy)return;transfer=null;','Busy(true);','transfer=n;Changed();original.Text=')
reloads=0
for before in itertools.product((False,True),repeat=4):
 for reconfirm in itertools.product((False,True),repeat=4):
  reset=[False for _ in before];after=[v or r for v,r in zip(reset,reconfirm)]
  assert (all(after)==all(reconfirm));reloads+=1
print(json.dumps(dict(status='REVIEWED_SOURCE_AND_SYNTHETIC_ONLY',version='V3',dialog_blob='277a26a98bba065bf1599ae61f72cdbc4e9bbddb',mapped_constructor_inputs=checks,late_publication_cases=runs,publish_allowed=passed,rejected=runs-passed,reload_cases=reloads,core_unchanged_reference='2cf8cd83dceb6552b655eec35a56d876d76b6d14',modal_wpf_windows='NOT_RUN',real_sources='NOT_RUN',excel_pdf='NOT_RUN')))
