"""Physical synthetic SQLite exact-source model, not native CLR replay."""
from pathlib import Path
from tempfile import TemporaryDirectory
import sqlite3, unicodedata, itertools, re, json, hashlib
from fractions import Fraction
from collections import Counter
def ident(v):return " ".join(unicodedata.normalize("NFKC",v).strip().upper().split())
def folio(s):
 if s.startswith("P."):s=s[2:]
 elif s.startswith("P"):s=s[1:]
 s=s.lstrip(" ")
 if not re.fullmatch(r"[0-9]{1,32}",s):return None
 return s.lstrip("0") or None
def key(raw):
 parts=[x.strip() for x in ident(raw).split("/")]
 if len(parts)!=2 or not parts[0]:return None
 p=folio(parts[1]);return (parts[0],p) if p else None
def unique(values):return len(set(values))==len(values)
def verdict(rows):
 vals=[ident(raw) for role,raw in rows]
 receipts=[key(raw) for role,raw in rows if role.startswith("fill") and key(raw)]
 old=unique(vals) and unique(receipts)
 pages=[key(raw) for role,raw in rows if key(raw)]
 return old,old and unique(pages)
roles=("terms","transfer_header","ordinary_header","open_quantity","open_general","open_specific",
       "mid_quantity","mid_general","mid_specific","last_quantity","last_general","last_specific",
       "basis1","debit1","credit1","continuity1","basis2","debit2","credit2","continuity2","fill1","fill2")
pairs=list(itertools.combinations(("terms","ordinary_header","open_general","last_specific","basis1","fill1"),2))
pairs.extend((("debit1","credit2"),("fill1","fill2"),("transfer_header","mid_quantity"),("continuity2","fill2")))
cases=[];doc="fiction same reference"
for a,b in pairs:
 for page in (9,12):
  aliases=(str(page),f"p{page}",f"P.{page:04}",f"{page:05}","ｐ．"+''.join(chr(ord(c)+0xFEE0) for c in f'{page:04}'))
  for x,y in itertools.product(aliases,repeat=2):
   cases.append(("same",a,b,doc+" / "+x,doc.upper()+"／"+y))
  cases.extend((("different page",a,b,doc+f" / p.{page}",doc+f" / P.{page+1}"),
                ("different doc",a,b,doc+f" / p.{page}",doc+" other"+f" / P.0{page}"),
                ("different row",a,b,doc+f" / p.{page} / row 1",doc+f" / P.0{page} / row 2"),
                ("opaque",a,b,doc+" opaque first",doc+" opaque second"),
                ("exact",a,b,doc+f" / p.{page}",doc+f" / p.{page}")))
counts=Counter();by_role=Counter()
with TemporaryDirectory() as td:
 for i,(kind,a,b,x,y) in enumerate(cases):
  for k in (1,100):
   p=Path(td)/f"{i}-{k}.sqlite";data={r:"fiction source "+r for r in roles};data.update({a:x,b:y})
   with sqlite3.connect(p) as db:
    db.execute("CREATE TABLE evidence(role TEXT PRIMARY KEY,source TEXT NOT NULL)")
    db.executemany("INSERT INTO evidence VALUES(?,?)",data.items())
    db.execute("CREATE TABLE ordinary(seq INTEGER PRIMARY KEY,kind TEXT,q INTEGER,fc INTEGER,jpy INTEGER)")
    db.executemany("INSERT INTO ordinary VALUES(?,?,?,?,?)",[(1,"buy",2*k,20,2200),(2,"sell",k,0,0)])
   oldbytes=p.read_bytes()
   with sqlite3.connect("file:"+str(p)+"?mode=ro",uri=True) as db:
    rows=db.execute("SELECT * FROM evidence ORDER BY rowid").fetchall();assert dict(rows)==data
    old,new=verdict(rows)
    g=[Fraction(4*k),Fraction(40),Fraction(4000)]
    for _,kind2,q,f,y2 in db.execute("SELECT * FROM ordinary ORDER BY seq"):
     if kind2=="buy":g=[u+v for u,v in zip(g,(q,f,y2),strict=True)]
     else:g=[u*(g[0]-q)/g[0] for u in g]
    assert g==[Fraction(5*k),Fraction(50),Fraction(15500,3)]
   assert p.read_bytes()==oldbytes
   if kind in ("same","exact"):
    assert not new
    c="false_to_HOLD" if old else "prior_HOLD"
   else:
    assert old and new
    c="unchanged_normal"
   counts[c]+=1;by_role[(a,b,c)]+=1
   p.unlink()
print(json.dumps({"total":sum(counts.values()),"counts":counts,"selected_role_pairs":len(pairs),"role_count":len(roles),
 "quantity_foreign_yen_exact":"5*quantity unit, foreign50, yen15500/3; SQLite bytes unchanged",
 "pair_counts":[[a,b,c,x] for (a,b,c),x in sorted(by_role.items())]},ensure_ascii=False,indent=2))
