import json, hashlib, difflib
from pathlib import Path
if not __debug__:raise SystemExit("Requires assertions")
home=Path(__file__).resolve().parent
base={p:[m,h] for p,m,h in json.loads((home/"official_tree.json").read_text())}
def h(kind,b):return hashlib.sha1(kind.encode()+b" "+str(len(b)).encode()+b"\0"+b).hexdigest()
def treeid(files):
 root={}
 for path,(mode,oid) in files.items():
  node=root
  for name in path.split("/")[:-1]:node=node.setdefault(name,{})
  node[path.split("/")[-1]]=(mode,oid)
 def rec(tree):
  rows=[]
  for name,v in tree.items():
   d=isinstance(v,dict);mode,oid=("40000",rec(v)) if d else v
   rows.append((name.encode()+(b"/" if d else b""),mode.encode()+b" "+name.encode()+b"\0"+bytes.fromhex(oid)))
  return h("tree",b"".join(val for _,val in sorted(rows)))
 return rec(root)
assert len(base)==493 and treeid(base)=="06d3aa18c1a9f9b0b048ac08029f175349fb91ff"
paths=["desktop/Mmf.Core/OfflineAudit.cs","desktop/Mmf.Tests/Program.cs",
       "desktop/Mmf.Tests/InlineAmountRoundTripRegression.cs","desktop/parity/review_stacked_amount.py",
       "desktop/parity/test_review_stacked_amount_exact.py","desktop/Mmf.Core/ReferenceReports.cs","desktop/Mmf.Core/PublicFxIntegration.cs"]
def info(folder):
 t={p:v[:] for p,v in base.items()};changes=[]
 for p in paths:
  f=home/folder/p
  if not f.exists():continue
  oid=h("blob",f.read_bytes())
  old=base.get(p,[None,None])
  if oid!=old[1]:
   t[p]=[old[0] or "100644",oid];changes.append([p,old[1],oid])
 return t,changes
a,ap=info("cold");b,bp=info("overlay")
a_expected={"desktop/Mmf.Core/PublicFxIntegration.cs":"cfd253b85ed2da756e92c8f818ec077084c17122","desktop/Mmf.Core/OfflineAudit.cs":"0a501893d444151c24ebb2322d13bd7c7ad67c5c",
"desktop/Mmf.Tests/Program.cs":"259f47fcc8fcc585c29a61e8cc00c7e69f44676b",
"desktop/Mmf.Tests/InlineAmountRoundTripRegression.cs":"73296b1b92d628367947a8c60c9c5fa5850725fa",
"desktop/parity/review_stacked_amount.py":"fd2b4a58bb8a048eaf681ae6af010a50e6d68b56",
"desktop/parity/test_review_stacked_amount_exact.py":"8214a8ec6e926e1e667ac60cd8b4b5630f91e086"}
assert {p:o for p,_,o in ap}==a_expected
assert set(p for p in b if a.get(p)!=b[p])=={"desktop/Mmf.Core/ReferenceReports.cs","desktop/Mmf.Tests/Program.cs"}
assert len(ap)==6 and len(bp)==7
print(json.dumps({"official_tree":treeid(base),"base_blobs":len(base),"native_and_layout_candidate":treeid(a),
 "optional_signed_candidate":treeid(b),"new_blobs":len(a),"base_paths":ap,"overlay_paths":bp,"native":"NOT_RUN"},indent=2))
