"""Source-bound managed lock ordering model, not a C# or Windows run."""
from pathlib import Path
from itertools import permutations
import hashlib, json
p=Path(__file__).parent
old=(p/"base/ManualFxReviewStore.cs").read_text()
new=(p/"candidate/ManualFxReviewStore.cs").read_text()
def blob(s):
 b=s.encode("utf-8");return hashlib.sha1(b"blob "+str(len(b)).encode()+b"\0"+b).hexdigest()
assert blob(old)=="93d66b22dd7fcc6d0f289b471c38a5367cd4fb4c"
assert blob(new)=="c0afdafd810d995d0654f547399615e0dfd0bbc4"
assert "public void Dispose(){handle?.Dispose();handle=null;}" in old
assert "lock(SyncRoot)" in new and "lock(lease!.SyncRoot)" in new
assert new.index("lock(lease!.SyncRoot)")<new.index("FxNeed(lease.Open")<new.index("return new(false,AppendFxCore")
# Enumerate all logically ordered check/append/finalize and close actions.
# An operating lease is a necessary prerequisite, never sufficient authority
# for actual storage; this model isolates disposal synchronization only.
rows=[]
for seq in permutations(("check","append","return","dispose")):
 if not seq.index("check")<seq.index("append")<seq.index("return"):continue
 opened=True;accepted=False;unsafe=False
 for e in seq:
  if e=="check":accepted=opened
  elif e=="dispose":
   if accepted and seq.index("dispose")<seq.index("return"):unsafe=True
   opened=False
  elif e=="append" and accepted and not opened:unsafe=True
 # Under the candidate lock dispose cannot interleave while append owns it.
 feasible=not seq.index("check")<seq.index("dispose")<seq.index("return")
 rows.append({"order":seq,"old_unsafe":unsafe,"new_feasible":feasible,
              "new_unsafe":unsafe and feasible})
assert sum(r["old_unsafe"] for r in rows)==2
assert not any(r["new_unsafe"] for r in rows)
print(json.dumps(rows))
