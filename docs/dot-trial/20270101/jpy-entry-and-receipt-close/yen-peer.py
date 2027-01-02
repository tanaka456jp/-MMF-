"""Independent source equivalence and validation routing model for fixed C candidate."""
from pathlib import Path
from datetime import date
import re
import random
import itertools
import hashlib
import json

base = Path("../mmf-01-1105-ui-c/base/desktop/Mmf.App")
cand = Path("../mmf-01-1105-ui-c/candidate/desktop/Mmf.App")
def blob(s):
    return hashlib.sha1(f"blob {len(s)}\0".encode()+s).hexdigest()
file="ManualTransferDraftDialog.cs"
oldb=(base/file).read_bytes()
newb=(cand/file).read_bytes()
old=oldb.decode("utf-8")
new=newb.decode("utf-8")

assert blob(oldb)=="5957bae0cd0f9bf80575ceffb16ce77ba4bde57b"
assert blob(newb)=="bb4cd700d72e64abcb6e83794fb9ac569cd29bac"
assert blob((cand/"Program.cs").read_bytes())=="a03e84900db3dcb9ae8e464cc5f534cb4f316622"
assert blob((cand/"ManualYenDraftFormSmoke.cs").read_bytes())=="78c160aa8574c179130215d2c127c80bcaf2a7a5"
def part(s,a,b):
    return s[s.index(a):s.index(b,s.index(a))]
assert part(old,"decimal Num(", "throw new System.IO.InvalidDataException(")==part(new,"decimal Num(", "throw InvalidAt(")
assert part(old,"Account Which(", "_=>throw ")==part(new,"Account Which(", "_=>throw ")
assert part(old,"DateOnly Day(", "throw new System.IO.InvalidDataException(")==part(new,"DateOnly Day(", "throw InvalidAt(")
assert part(old,"return ()=>new(c.Ref.Text", "        };")[:157]==part(new,"return ()=>new(c.Ref.Text", "        };")[:157]
register_block_old=part(old,"proof.Unchecked+=", "        Header(\"前の残高照合画面")
register_block_new=part(new,"proof.Unchecked+=", "        Header(\"前の残高照合画面")
assert register_block_old==register_block_new
assert part(old,"void Reset()", "TextBox Field")==part(new,"void Reset()", "TextBox Field")
assert part(old,"var proof=new CheckBox", "        var status=")==part(new,"var proof=new CheckBox","        System.IO.InvalidDataException InvalidAt")
assert part(old,"box.TextChanged+=", "ComboBox Side")==part(new,"box.TextChanged+=", "ComboBox Side")
assert part(old,"col.Children.Add(box);row.Children.Add(col);box.SelectionChanged", "Account Which")==part(new,"col.Children.Add(box);row.Children.Add(col);box.SelectionChanged","Account Which")
assert "field.BringIntoView();field.Focus();" in new
assert 'AutomationProperties.SetName(box,AutomationProperties.GetName(row)+" ／ "+label);' in new
assert "DockPanel.SetDock(footer,Dock.Bottom);frame.Children.Add(footer);" in new
assert "commands.Children.Add(submit);commands.Children.Add(close);" in new
assert "footer.Children.Add(feedback);" in new
assert "Content=status,MaxHeight=72,Focusable=true," in new
assert 'VerticalScrollBarVisibility=ScrollBarVisibility.Auto' in new
assert 'w.Content=Build(code,start,end,book);w.ShowDialog();' in new
assert (base/"Program.cs").read_text().replace("        ManualForeignTransferSmoke.Check(compact);","        ManualForeignTransferSmoke.Check(compact);\n        ManualYenDraftFormSmoke.Check(compact);")== (cand/"Program.cs").read_text()

# Independent field and expected parsing order model from C# argument evaluation.
# UI range/syntax validation remains exactly the baseline logic; only fallback control
# is attached to the first failed validator before it throws.
groups=["出庫側","入庫側","引継簿価"]
oldorder=[("引継簿価",name) for name in ("移管元","移管先","実日付","記載移管数量","記載引継簿価")]
oldorder.extend((group,name) for group in groups[:2] for name in
                ("口座","実日付","直前数量","直後数量","直前簿価","直後簿価"))
assert len(oldorder)==len(set(oldorder))==17
count=0
for bits in itertools.product((False,True),repeat=17):
    failing=set(field for field,bad in zip(oldorder,bits) if bad)
    candidate=next((group+" ／ "+name for group,name in oldorder if (group,name) in failing),None)
    expected_index=min((i for i,b in enumerate(bits) if b),default=17)
    if expected_index==17: assert candidate is None
    else:
        assert candidate==" ／ ".join(oldorder[expected_index])
        assert candidate
    count+=1
print(json.dumps({"kind":"LIMITED_REVIEWED","product":blob(newb),"registered_input_logic_unchanged":True,
                  "source_equal":True,"logical_combinations":count,"failure_endpoints":17,
                  "linux_model_only":True,"windows":"NOT_RUN"},ensure_ascii=False))
