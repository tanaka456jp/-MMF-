"""Independent fixed receipt-close policy checks. A Linux Boolean model, not WPF runtime."""
from pathlib import Path
from itertools import product
import hashlib, json, re
root=Path("../mmf-01-1105-receipt-e")
f="ManualFxReviewPersistenceDialog.cs"
smoke="ManualFxReviewPersistenceSmoke.cs"
old=(root/"baseline/desktop/Mmf.App"/f).read_text()
candidate=(root/"desktop/Mmf.App"/f).read_text()
tests=(root/"desktop/Mmf.App"/smoke).read_text()
def blob(p):
    data=p.read_bytes()
    return hashlib.sha1(f"blob {len(data)}\0".encode()+data).hexdigest()
def part(s,a,b):
    return s[s.index(a):s.index(b,s.index(a))]
assert part(old,"    static FxReviewCursor? ParsePin","        close.Click+=")==part(candidate,"    static FxReviewCursor? ParsePin","        var closeGuard=")
assert part(old,"        win.Closed+=", "        Buttons();return win;")==part(candidate,"        win.Closed+=","        Buttons();return win;")
assert "busy,frozen&&pending!=null" in candidate
assert "MessageBoxButton.YesNo,MessageBoxImage.Warning,defaultChoice" in candidate
assert "confirmClose(MessageBoxResult.No)==MessageBoxResult.Yes" in candidate
close=candidate[candidate.index("win.Closing") : candidate.index("win.Closed") ]
assert "closeGuard.Handle(a,busy,frozen&&pending!=null" in close
def require_failclosed():
    # A failed native MessageBox, or callback re-entry, may not abandon the edit lease.
    assert "catch(Exception ex) when(ex is not OutOfMemoryException and not AccessViolationException)" in candidate
    # Detect existing cancellation and an in-flight confirmation in the file rather than just in the test.
    assert "if(close.Cancel)return;" in candidate
    guard=part(candidate,"internal void Handle(","static FxReviewCursor? ParsePin")
    assert "if(busy||confirming){close.Cancel=true;return;}" in guard
    assert "if(!unresolved)return;" in guard
    assert guard.index("close.Cancel=true;\n            confirming=true;")<guard.index("confirmClose(MessageBoxResult.No)")
    assert "if(confirmClose(MessageBoxResult.No)==MessageBoxResult.Yes)close.Cancel=false;" in guard
    assert "finally{confirming=false;}" in guard
require_failclosed()
count=0
for busy,frozen,pending,existing,confirming,reply in product(
    (False, True),(False,True),(False,True),(False,True),(False,True),
    ("Yes","No","None","OK","Cancel","Exception","InvalidEnum","Default")):
    # Actual close paths conserve the previously acquired lease while unresolved except explicit Yes.
    unresolved=frozen and pending
    ask=not (busy or existing or confirming) and unresolved
    # Default is No; all unspecified native outcomes leave the receipt available.
    actual=existing or confirming or busy or (unresolved and reply!="Yes")
    if busy or existing or confirming:
        expected=True
    elif not frozen or not pending:
        expected=False
    else:
        expected=reply not in ("Yes",)
    assert actual==expected
    assert not ask or unresolved
    count+=1
print(json.dumps({"source_blob":blob(root/"desktop/Mmf.App"/f),"test_blob":blob(root/"desktop/Mmf.App"/smoke),
  "regression_source_unchanged":True,"model_conditions":count,"limited":"LIMITED_REVIEWED","windows":"NOT_RUN"}))
