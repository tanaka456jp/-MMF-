"""Physical synthetic SQLite citation + exact stock/bond three-axis source model.
This is not CLR execution or proof of authentic customer documents.
"""
from pathlib import Path
from tempfile import TemporaryDirectory
import sqlite3, unicodedata, itertools, re, json
from fractions import Fraction
from collections import Counter

def ident(s):return " ".join(unicodedata.normalize("NFKC",s).strip().upper().split())
def compact(s):return "".join(c for c in ident(s) if c.isalnum())
def folio(s):
    if s.startswith("P."):s=s[2:]
    elif s.startswith("P"):s=s[1:]
    s=s.lstrip(" ")
    if not re.fullmatch(r"[0-9]{1,32}",s):return None
    return s.lstrip("0") or None
def explicit(s):
    parts=[x.strip() for x in ident(s).split("/")]
    if len(parts)!=2:return None
    doc="".join(c for c in parts[0] if c.isalnum())
    page=folio(parts[1])
    return (doc,page) if doc and page else None
def prior_and_new(records):
    ids=set();keys=set();pages=set()
    old=True;new=True
    for _,raw in records:
        i,k=ident(raw),compact(raw)
        if not k or i in ids or k in keys:old=False;new=False
        ids.add(i);keys.add(k)
        p=explicit(raw)
        if p is not None:
            if p in pages:new=False
            pages.add(p)
    return old,new

def axes(c,k):
    g=[Fraction(0),Fraction(0),Fraction(0)];s=[Fraction(10*k),Fraction(100),Fraction(1000)]
    for order,kind,q,f,y in c.execute("SELECT * FROM transactions ORDER BY sequence"):
        if kind=="transfer":
            g=[a+b for a,b in zip(g,(q,f,y))]
            s=[a-b for a,b in zip(s,(q,f,y))]
        elif kind=="buy_specific":
            s=[a+b for a,b in zip(s,(q,f,y))]
        elif kind=="sell_general":
            g=[a*(g[0]-q)/g[0] for a in g]
    return [str(x) for x in g+s]

# All these roles are independently protected by actual mixed Add gate;
# test aliases in all cross-role combinations and reverse orientation.
roles=("terms","ordinary_header","opening_cut_quantity","opening_cost_general",
       "opening_cost_specific","closing_cut_quantity","closing_cost_general","closing_cost_specific",
       "transfer1_header","transfer1_before_quantity","transfer1_before_general","transfer1_before_specific",
       "transfer1_after_quantity","transfer1_after_general","transfer1_after_specific",
       "inventory1","debit1","credit1","basis1","continuity1",
       "transfer2_header","transfer2_before_quantity","transfer2_before_general","transfer2_before_specific",
       "transfer2_after_quantity","transfer2_after_general","transfer2_after_specific",
       "inventory2","debit2","credit2","basis2","continuity2","fill1","fill2")

# A broad physical matrix, constrained to observable selected primary documents
# none of which share the synthetic independent source name used here.
pairs=list(itertools.combinations(("terms","closing_cost_general","inventory1","basis2","fill1","fill2"),2))
pairs+= [("debit1","credit2"),("ordinary_header","opening_cost_specific"),("transfer1_header","transfer2_after_quantity")]
cases=[]
doc="fiction independent evidence"
for a,b in pairs:
    for page in (9,12,120):
        spell=(str(page),f"p{page}",f"P.{page:04}",f"{page:05}",
               "ｐ．"+"".join(chr(ord(c)+0xFEE0) for c in f"{page:04}"))
        for x,y in itertools.product(spell,repeat=2):
            cases.append(("same",a,b,doc+" / "+x,"ＦＩＣＴＩＯＮ－ＩＮＤＥＰＥＮＤＥＮＴ－ＥＶＩＤＥＮＣＥ／"+y))
        cases.extend((
            ("distinct page",a,b,doc+f" / p.{page}",doc+f" / p.{page+1}"),
            ("distinct document",a,b,doc+f" / p.{page}",doc+" other"+f" / P.0{page}"),
            ("distinct rows",a,b,doc+f" / p.{page} / row 1",doc+f" / P.0{page} / row 2"),
            ("legacy exact",a,b,doc+f" / p.{page}",doc+f" / p.{page}"),
        ))
# One physical database per scenario/product, preserving each raw citation and
# reading all rows through the same immutable opened source model.
counts=Counter();by_category=Counter()
with TemporaryDirectory() as tmp:
 root=Path(tmp)
 for n,(cat,left,right,x,y) in enumerate(cases):
  for product,k in (("shares",1),("face currency",100)):
   path=root/f"{n}-{k}.db"
   role_values={r:"unique independent role "+r for r in roles}
   role_values.update({left:x,right:y})
   with sqlite3.connect(path) as db:
    db.execute("CREATE TABLE evidence(role TEXT PRIMARY KEY,source TEXT NOT NULL)")
    db.executemany("INSERT INTO evidence VALUES(?,?)",role_values.items())
    db.execute("CREATE TABLE transactions(sequence INTEGER PRIMARY KEY,kind TEXT,q INTEGER,f INTEGER,y INTEGER)")
    db.executemany("INSERT INTO transactions VALUES(?,?,?,?,?)",
                   [(1,"transfer",2*k,20,200),(2,"buy_specific",4*k,100,1200),
                    (3,"transfer",3*k,45,500),(4,"sell_general",2*k,36,432)])
   original=path.read_bytes()
   with sqlite3.connect("file:"+str(path)+"?mode=ro",uri=True) as db:
    observed=db.execute("SELECT role,source FROM evidence ORDER BY rowid").fetchall()
    assert dict(observed)==role_values
    old,new=prior_and_new(observed)
    assert axes(db,k)==[str(3*k),"39","420",str(9*k),"135","1500"]
   assert original==path.read_bytes()
   if cat in ("same","legacy exact"):
    assert not new
    outcome="old_false_to_hold" if old else "prior_hold"
   else:
    assert old and new
    outcome="normal_exact"
   counts[outcome]+=1;by_category[cat]+=1
   path.unlink()
print(json.dumps(dict(total=sum(counts.values()),counts=counts,case_categories=by_category,role_count=len(roles),
                      exact_axes="general 3*unit, USD39, JPY420; specific 9*unit, USD135, JPY1500"),ensure_ascii=False,indent=2))
