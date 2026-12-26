"""Synthetic state / decimal / wiring checks only. Not a WPF runtime test."""
from __future__ import annotations
import itertools, json, re, sys
from dataclasses import dataclass,replace
from decimal import Decimal
from pathlib import Path

@dataclass(frozen=True)
class S:
    version:int=0
    flags:int=15
    original:int=1
    ready:bool=True
    closed:bool=False

def change(s,op):
    if op=="edit" or op=="undo":return replace(s,version=s.version+1,flags=0,ready=False)
    if op=="pick":return replace(s,version=s.version+1,flags=0,original=s.original+1,ready=False)
    if op=="cancel-source":return replace(s,version=s.version+1,flags=0,original=0,ready=False)
    if op=="close":return replace(s,closed=True,ready=False)
    if op.startswith("on"):
        bit=1<<int(op[-1])
        return replace(s,version=s.version+(not bool(s.flags&bit)),flags=s.flags|bit,ready=False)
    if op.startswith("off"):
        bit=1<<int(op[-1])
        return replace(s,version=s.version+bool(s.flags&bit),flags=s.flags&~bit,ready=False)
    return s

def main(root):
    src=(root/"desktop/Mmf.App/GuidedFxSingleDialog.cs").read_text()
    nav=(root/"desktop/Mmf.App/Program.cs").read_text()
    smoke=(root/"desktop/Mmf.App/GuidedFxSingleSmoke.cs").read_text()
    api=(root/"desktop/Mmf.Core/FxSingleTransferIntake.cs").read_text()
    st=(root/"desktop/Mmf.Core/ManualFxReviewStore.cs").read_text()
    ui=["version++","version!=tick","!ReferenceEquals(captured,transfer)","flags.Any(f=>f.IsChecked!=true)",
        "g.CommitEdit(DataGridEditingUnit.Cell,true)","g.CommitEdit(DataGridEditingUnit.Row,true)",
        "UpdateSourceTrigger=UpdateSourceTrigger.PropertyChanged","IEditableObject","Array.Copy(saved,values,values.Length)",
        "foreach(var flag in flags)flag.IsChecked=false","outcome.Clear()","flags.Any(x=>x.IsChecked!=true)",
        "FxSingleTransferIntake.MissingOrConflictingInputs(input)","FxSingleTransferIntake.ReadVerified(",
        "LedgerReader.Read(path,null)","RequestReference.Read(zp)","n.Rows.Any(v=>v.Code==selected.Code)",
        "DriveType.Fixed","FileAttributes.ReparsePoint","return new(h.Scope(0)","j.Scope(0),j.T(3)","inv.Scope(0),inv.T(3)",
        "Date(pickedFrom.Text","Date(pickedThrough.Text","doc.Issues.Count!=0","catch(InputFault err)"]
    ui+=["x=>x.Code==selected.Code","transfer=null;original.Text="]
    for word in ui: assert word in src,word
    avoid=["AppendFxReview(","AppendPinnedFxReview(","FileMode.Create","File.Write","SaveFileDialog","ReportPrint.",
           "ReportPreview(","SetClipboard","Clipboard.","Environment.Exit","HttpClient","OpenReadWrite","FromOriginals(",
           "Process.Start","SqliteConnection","CheckComplete=true","IsChecked=true","RequestVerified=true"]
    for word in avoid: assert word not in src,word
    assert "GuidedFxSingleSmoke.Check(compact)" in nav
    assert "GuidedFxSingleDialog.Show(this,p,s,capturedPath)" in nav
    assert nav.count("preview!.Issues.Count==0&&(preview.RequestId==null||preview.RequestVerified)")==2
    assert "ReadVerified(" in api and "using(lease)" in api and "FxMixedPeriodPreview.FromOriginals(" in api
    assert "FxOpen(false)" in st and "db.BeginTransaction(deferred:true)" in st and "SqliteOpenMode.ReadOnly" in st
    assert "if(FxTryAttributes(path+tail,out _))return Invalid()" in st
    assert "entry.CancelEdit();" in smoke and 'verify.RaiseEvent(' in smoke
    # Verify every required index maps to the right header; do not infer separate document scopes.
    integer=lambda s:tuple(map(int,re.findall(r'\.(?:T|D|N|Scope)\((\d+)\)',s)))
    h=re.search(r'DocumentedFxLedgerHeader Header.*?;\n',src).group()
    c=re.search(r'ManualFxReferenceCut Cut.*?var first=',src,re.S).group()
    f=re.search(r'new DocumentedFxFill\(.*?\.ToArray',src,re.S).group()
    i=re.search(r'\[new\(Id\(inv.*?\)\)\]',src,re.S).group()
    assert integer(h)==(0,3,6,7,8,9,10,11,12)
    assert integer(c)==(3,0,6,7,8,9,10,11,12,14,15,16,13,17)
    assert integer(f)==(6,7,8,9,10,11,12,13,14,15,16,0,3)
    assert integer(i)==(6,7,8,9,10,11,0,3)
    # Competing UI events after a successful validation cannot re-publish a stale read.
    events=("noop","edit","undo","pick","cancel-source","close","on0","off0","on3","off3")
    accepted=rejected=wrong=total=0
    for length in range(5):
        for seq in itertools.product(events,repeat=length):
            init=S();x=init;invalid=False
            for op in seq:
                # Independent history predicate: a close, source change, edit or changed check invalidates all older results, even if later restored.
                invalid |= op in ("edit","undo","pick","cancel-source","close") or op.startswith("off") and bool(x.flags&(1<<int(op[-1]))) or op.startswith("on") and not bool(x.flags&(1<<int(op[-1])))
                x=change(x,op)
            published=not x.closed and x.version==init.version and x.original==init.original and x.flags==15
            total+=1; accepted+=published; rejected+=not published; wrong+=published==bool(invalid)
    assert wrong==0
    # Fixed-point textual input: no signed zero, scientific notation, silent rounding, culture separator or truncated values.
    pat=re.search(r'Regex.IsMatch\(s,@"\\A(.*?)\\z"',src).group(1);count=0
    for whole in ["0","1","99","9999999999999","01","000","-0","１", "+1","1,000","1e2","9"*14]:
        for frac in ["",".0",".123456789012",".1234567890123",".",".0 ",".１",".-1","..1"]:
            raw=whole+frac;head,*rest=raw.split(".",1);mant=rest[0] if rest else ""
            oracle=bool(head) and head.isascii() and head.isdigit() and (head=="0" or not head.startswith("0")) and len(head)<=13 and (not rest or 1<=len(mant)<=12 and mant.isascii() and mant.isdigit())
            matched=re.fullmatch(pat,raw) is not None;assert matched==oracle
            if matched:assert Decimal(raw)>=0 and len(Decimal(raw).as_tuple().digits)<=25
            count+=1
    # V3: a new transfer workbook completing an asynchronous load is itself an input change.
    # Enumeration includes even programmatic check changes while ordinary mouse/keyboard input is disabled.
    assignment="transfer=n;Changed();original.Text="
    assert src.count(assignment)==1 and src.index(assignment)<src.index("移管専用原本を読みました")
    variants=0;v2_failed=0
    for mask in range(16):
        for result in (False,True):
            during=S(flags=mask,version=1,original=0,ready=result)
            v2_failed+=bool(during.flags or during.ready)
            after=change(during,"pick")
            assert after.flags==0 and not after.ready and after.version>during.version and after.original!=during.original
            variants+=1
    assert variants==32 and v2_failed==31
    print(json.dumps({"ui_source_checks":len(ui),"prohibited_operation_checks":len(avoid),"form_index_maps":4,
        "event_orders":total,"stale_blocked":rejected,"unchanged_allowed":accepted,"disagreements":wrong,"decimal_inputs":count,"source_load_completions":variants,"v2_stale_flags_or_output_injected":v2_failed,
        "scope":"Python state model and fixed C# source only; Windows/WPF/actual SQLite provider NOT_RUN"},ensure_ascii=False,indent=2))
if __name__=="__main__":main(Path(sys.argv[1]) if len(sys.argv)>1 else Path(__file__).resolve().parents[4])
