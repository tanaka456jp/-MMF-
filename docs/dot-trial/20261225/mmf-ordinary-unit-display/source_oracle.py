"""Synthetic, source-bound rational check. Does not execute the C# or render Excel."""
from fractions import Fraction as Q
from hashlib import sha1
from itertools import product
from pathlib import Path
here=Path(__file__).resolve().parent
base=here.parent/"root"/"final"/"desktop"/"Mmf.Core"/"ReferenceReports.cs"
new=here/"desktop"/"Mmf.Core"/"ReferenceReports.cs"
def product_blob(path):
 b=path.read_bytes(); return sha1(b"blob "+str(len(b)).encode()+b"\0"+b).hexdigest()
assert product_blob(base)=="192d601e07eeac7343339c75eff2e3d9210ce57c"
assert product_blob(new)=="9d5e274b232aa668cfb2d32fe9a48b6129970757"
before=base.read_text();after=new.read_text()
i="public static ReportBook Build(string customer,";j="public static ReportBook BuildComparison"
assert before.split(i)[0]==after.split(i)[0] and before.split(j)[1]==after.split(j)[1]
b=before.split(i)[1].split(j)[0];a=after.split(i)[1].split(j)[0]
assert "g.UnitCost,s.UnitCost" in b and "N(x.UnitCost)" in b
assert all(token in a for token in ["PerQuantityYen(new(g.Quantity","PerQuantityYen(new(s.Quantity","PerQuantityYen(new(x.Quantity"])
M=2**96-1;u=Q(1,10**28)
def old(q,y):
 if not q:return "absent"
 v=y/q
 if v>M:return "overflow"
 return "numeric_zero" if v<=u/2 else "nonzero"
def expected(q,y):
 if q==0:return "absent"
 if y>M*q:return "range_warning"
 if y>0 and 2*(10**28)*y<=q:return "precision_warning"
 return "nonzero"
counts={"absent":0,"range_warning":0,"precision_warning":0,"nonzero":0,"negative_not_an_admitted_balance":0}
for acct,q,y in product((0,1),map(Q,["0",".1","1","2","4","8","16"]),[Q(0),u,2*u,3*u,Q(1),Q(12345),Q(M),Q(-1)]):
 if y<0:counts["negative_not_an_admitted_balance"]+=1;continue
 if (not q)!=(not y):continue
 new_class=expected(q,y);old_class=old(q,y)
 assert old_class=={"absent":"absent","range_warning":"overflow","precision_warning":"numeric_zero","nonzero":"nonzero"}[new_class]
 counts[new_class]+=1
assert counts=={"absent":2,"range_warning":2,"precision_warning":18,"nonzero":52,"negative_not_an_admitted_balance":14}
print(counts)
print("C# / CLR / Excel / PDF: NOT_RUN")
