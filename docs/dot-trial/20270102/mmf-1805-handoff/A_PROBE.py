"""Physical synthetic SQLite locator and exact three-axis model.
Not execution of C#; no customer data or external access.
"""
from pathlib import Path
from tempfile import TemporaryDirectory
import sqlite3, unicodedata, itertools, re, json
from fractions import Fraction
from collections import Counter

ROOT=Path(__file__).parent

def ident(s): return " ".join(unicodedata.normalize("NFKC",s).strip().upper().split())
def folio(s):
    if s.startswith("P."): s=s[2:]
    elif s.startswith("P"): s=s[1:]
    s=s.lstrip(" ")
    if not re.fullmatch(r"[0-9]{1,32}",s):return None
    return s.lstrip("0") or None

def loc(s):
    parts=[x.strip() for x in ident(s).split("/")]
    if len(parts)!=2 or not parts[0]:return None
    p=folio(parts[1])
    return (parts[0],p) if p else None

def compare(left,right):
    prior=ident(left)!=ident(right)
    a,b=loc(left),loc(right)
    after=prior and not(a is not None and a==b)
    return prior,after

def three_axes(c, qtyunit):
    gen=(40*qtyunit,Fraction(400),Fraction(48000))
    spe=(60*qtyunit,Fraction(600),Fraction(72000))
    for row,kind,account,q,f,y,_ in c.execute("SELECT * FROM fills ORDER BY row"):
        prior=gen if account=="general" else spe
        if kind=="sale": nxt=tuple(Fraction(a)*(prior[0]-q)/prior[0] for a in prior)
        else:nxt=tuple(a+b for a,b in zip(prior,(q,f,y)))
        if account=="general":gen=nxt
        else:spe=nxt
    return tuple(str(x) for x in gen+spe)

doc="fiction receipt"
cases=[]
# Exact known duplicate folio with distinct source-form spelling.
for page in (1,9,12,99,2026):
    aliases=(str(page),f"p{page}",f"P.{page}",f"{page:05}",f"p. {page:05}",
             "Ｐ．"+"".join(chr(ord(x)+0xFEE0) for x in f"{page:05}"))
    for a,b in itertools.product(aliases,repeat=2):
        cases.append(("same physical",doc+" / "+a,doc.upper()+"／"+b))
    for a,b in itertools.product(aliases[:3],repeat=2):
        cases.append(("different page",doc+" / "+a,doc.upper()+"／"+b.replace(str(page),str(page+100))))
        cases.append(("different document",doc+" / "+a,doc+" another / "+b))
    cases += [("row-specific",f"{doc} / p.{page} / row 1",f"{doc} / p.{page} / row 2"),
              ("legacy exact",f"{doc} / p.{page} / row 1",f"{doc} / p.{page} / row 1"),
              ("free form",f"{doc} statement alpha {page}",f"{doc} statement beta {page}")]
counts=Counter();details=[]
# Physical SQLite files: independent two receipt citations per scenario and
# exact stored trade amounts. The checked output is the source-bound Python
# model, not product C# or proof of original document authenticity.
with TemporaryDirectory() as tmp:
 for ix, (category,a,b) in enumerate(cases):
  for product,k in (("shares",1),("face currency",100)):
   path=Path(tmp)/f"{ix}-{k}.sqlite"
   with sqlite3.connect(path) as db:
    db.execute("CREATE TABLE fills(row INTEGER PRIMARY KEY,kind TEXT,account TEXT,q INTEGER,f INTEGER,y INTEGER,receipt TEXT NOT NULL)")
    db.executemany("INSERT INTO fills VALUES(?,?,?,?,?,?,?)",
                   [(101,"buy","specific",10*k,200,30000,a),(102,"sale","general",10*k,130,16000,b)])
   original=path.read_bytes()
   with sqlite3.connect("file:"+str(path)+"?mode=ro",uri=True) as db:
    actual=tuple(x[0] for x in db.execute("SELECT receipt FROM fills ORDER BY row"))
    assert actual==(a,b)
    old,new=compare(*actual)
    axis=three_axes(db,k)
    assert axis==(str(30*k),"300","36000",str(70*k),"800","102000")
   assert path.read_bytes()==original
   if category=="same physical":
    assert not new
    tag="new_hold" if old else "prior_hold"
   elif category=="legacy exact":
    assert not old and not new;tag="prior_hold"
   else:
    assert old and new;tag="normal_unchanged"
   counts[tag]+=1
   details.append(dict(category=category,product=product,first=a,second=b,old=old,new=new,three_axes=axis))
   path.unlink()
print(json.dumps(dict(counts=dict(counts),total=len(details),details=details),ensure_ascii=False,indent=2))
