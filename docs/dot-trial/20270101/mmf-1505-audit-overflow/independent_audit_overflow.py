"""Actual synthetic XLSX string roundtrip, decimal range model, not CLR."""
from decimal import Decimal,localcontext
from pathlib import Path
from openpyxl import Workbook,load_workbook
import json
root=Path(__file__).resolve().parent
MAX=Decimal(2**96-1)
MIN=Decimal(-(2**96-1))
TOL=Decimal("0.00000001")
def raw(v):
 if abs(v)>MAX:raise OverflowError
 return v
def near(a,b):
 return abs(raw(a-b))<=TOL
def old(op,a,b):
 if op=="near":return near(a,b)
 if op=="accumulate":return near(raw(a+b),MAX)
 raise AssertionError
def new(op,a,b):
 try:return old(op,a,b)
 except OverflowError:return False
cases=[]
# exact representable extremes and mismatches; small decimal comparisons retain the old tolerance.
for a in [MIN,Decimal(-(2**96-2)),Decimal(-100),Decimal(0),Decimal(100),Decimal(2**96-2),MAX]:
 for b in [MIN,Decimal(0),MAX]:
  cases.append(("near",str(a),str(b)))
for a,b in [("79228162514264337593543950335","1"),("79228162514264337593543950334","1"),("1","79228162514264337593543950335"),("0","79228162514264337593543950335"),("10","10"),("1.000000001","1.000000000")]:
 cases.append(("accumulate" if a!="1.000000001" else "near",a,b))
book=Workbook();sheet=book.active;sheet.append(["operation","a exact text","b exact text"])
for row in cases:sheet.append(list(row))
p=root/"audit-extreme-synthetic.xlsx";book.save(p);book.close()
book=load_workbook(p,read_only=True,data_only=True);rows=list(book.active.values)[1:];book.close();assert rows==cases
counts={"old_exception":0,"retained_true":0,"retained_false":0}
with localcontext() as ctx:
 ctx.prec=100
 for op,aa,bb in rows:
  a,b=Decimal(aa),Decimal(bb)
  try:v=old(op,a,b)
  except OverflowError:
   assert new(op,a,b) is False;counts["old_exception"]+=1
  else:
   assert new(op,a,b)==v;counts["retained_true" if v else "retained_false"]+=1
print(json.dumps(counts), "actual synthetic workbook rows",len(rows))
(root/"audit-extreme-result.json").write_text(json.dumps(counts,indent=2))
