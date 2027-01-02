"""Fixed source comparison, not Windows/CLR."""
import sys,re
from pathlib import Path
base,new=map(Path,sys.argv[1:3])
p="desktop/Mmf.App/GuidedFxSingleDialog.cs"
old=(base/p).read_text(); now=(new/p).read_text()
def segment(s,a,b): return s[s.index(a):s.index(b,s.index(a))]
for a,b in [
 ("static string Required(","static ManualForeignQuantityUnit Unit("),
 ("void Forget(){","var editStyle=SourceSafeEditorStyle();"),
 ("var last=Page(","w.Closed+="),
 ("pick.Click+=async","verify.Click+=async"),
 ("if(busy)return;Forget();","var s=key.Scope(0);"),
 ("var missing=FxSingleTransferIntake.","outcome.Text=")]:
    x=segment(old,a,b);y=segment(now,a,b)
    if a=="var missing=FxSingleTransferIntake.":
        x=x.split("static string Line(")[0].rstrip()
        y=y.rstrip()
    assert x==y,a
assert "new Entry(k.label,k.row,captions,Changed)" in now
assert "string Field(int i)=>Label+\"：\"+captions[i]" in now
assert "Header=captions[i],MinWidth=145,Width=DataGridLength.SizeToHeader" in now
assert "grid.FrozenColumnCount=1" in now
assert "FormatAccounts(DisplayLine.From(result.General),DisplayLine.From(result.Specific))" in now
props=["AccountLabel","Quantity","ForeignBasis","YenBasis","YenPerSingleUnit"]
for name in props: assert name+":"+ "l."+name in now
# Representative preserved strings (existing Core display contract, not numeric recomputation).
for label in ("数量","外貨取得費","円貨取得費","円貨単価"):assert f'\"{label}：\"' in now
print("fixed source comparison: six unchanged validation/confirmation/selection intervals; same captions, bounds policy and five display strings by name; no CLR execution")
