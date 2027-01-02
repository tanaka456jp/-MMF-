"""Actual synthetic SQLite read/correction/re-read, raw-pin source-contract model.
Not CLR, not a claim that all linked evidence shares a single DB snapshot.
"""
from pathlib import Path
from contextlib import closing
import tempfile,sqlite3,json,hashlib
ROOT=Path(__file__).parent
KINDS=("Ordinary","External","Internal")
CALLERS=("report","prepare","batch","options","expected-info","expected-compare","customer-units")
hash_bytes=lambda b:hashlib.sha256(b).hexdigest().upper()
def encode(d):return json.dumps(d,sort_keys=True,separators=(",",":")).encode()
def init(path,kind,depth):
    with closing(sqlite3.connect(path)) as db:
        for table in ("sources","annual"):
            db.execute(f"CREATE TABLE {table}(id TEXT PRIMARY KEY, owner TEXT NOT NULL, data BLOB NOT NULL,digest TEXT NOT NULL)")
        def row(table,id,d):
            b=encode(d)
            db.execute(f"INSERT INTO {table} VALUES(?,?,?,?)",(id,"SYN",b,hash_bytes(b)))
        for i in range(depth+1):
            d={"kind":kind,"key":"SYN-A","currency":"JPY","start":2025+i,"end":2026+i,"quantity":10+i,"basis":1000+100*i}
            if kind=="Ordinary":
                d["parent"]=f"ordinary-anchor-{i}"
                row("sources",d["parent"],{"kind":"Ordinary","synthetic_label":"ancestor","index":i})
            row("sources",f"source-{i}",d)
            if i:
                row("annual",f"annual-{i}",{"prior":f"annual-{i-1}" if i>1 else "source-0","next":f"source-{i}",
                                            "end":2026+i,"quantity":10+i,"basis":1000+100*i})
        db.commit()
def read(path,table,id):
    with closing(sqlite3.connect(path)) as db:
        row=db.execute(f"SELECT data,digest FROM {table} WHERE id=? AND owner='SYN'",(id,)).fetchone()
    if row is None or hash_bytes(row[0])!=row[1]:raise ValueError("missing/damaged")
    return json.loads(row[0]),(id,row[1])
def read_source(path,id):
    source,pin=read(path,"sources",id);pins=[pin];p=source;seen={id}
    while "parent" in p:
        ancestor=p["parent"]
        if ancestor in seen:raise ValueError("ordinary cycle")
        seen.add(ancestor)
        p,pin=read(path,"sources",ancestor)
        pins.append(pin)
    return source,tuple(pins)
def verify(path,leaf):
    chain=[];seen=set()
    while leaf.startswith("annual-"):
        if leaf in seen or len(seen)>=100:raise ValueError("annual cycle/limit")
        seen.add(leaf);link,_=read(path,"annual",leaf);chain.append(link);leaf=link["prior"]
    previous,pins=read_source(path,leaf)
    for link in reversed(chain):
        source,pins=read_source(path,link["next"])
        if (source["key"],source["currency"],source["start"],source["end"],source["quantity"],source["basis"]) != (
                previous["key"],previous["currency"],previous["end"],link["end"],link["quantity"],link["basis"]):
            raise ValueError("initial chain inconsistent")
        previous=source
    return chain[0],previous,pins
def change(path,depth,mode):
    if mode=="stable":return
    id=f"ordinary-anchor-{depth}" if mode=="ancestor-alias" else f"source-{depth}"
    with closing(sqlite3.connect(path)) as db:
        row=db.execute("SELECT data FROM sources WHERE id=?",(id,)).fetchone()
        if mode=="missing":
            db.execute("DELETE FROM sources WHERE id=?",(id,))
        else:
            d=json.loads(row[0])
            if mode=="corrected":d.update(key="SYN-B",quantity=77,basis=5000)
            elif mode=="period":d.update(start=d["start"]+1,end=d["end"]+1)
            elif mode=="damaged":d.update(quantity=999)
            elif mode not in ("alias","ancestor-alias"):raise AssertionError(mode)
            payload=(row[0]+b" ") if mode in ("alias","ancestor-alias") else encode(d)
            db.execute("UPDATE sources SET data=?,digest=? WHERE id=?",(payload,"invalid" if mode=="damaged" else hash_bytes(payload),id))
        db.commit()
def run(path,depth,mode,new,pre_change=False,public_load_only=False):
    if pre_change:change(path,depth,mode)
    try:
        link,captured,pins=verify(path,f"annual-{depth}")
        if not pre_change:change(path,depth,mode)
        if public_load_only:return link
        reread,reread_pins=read_source(path,link["next"])
        if new and pins!=reread_pins:raise ValueError("raw pin disagreement")
        displayed=captured if new else reread
        return (displayed["key"],displayed["currency"],displayed["start"],displayed["end"],
                displayed["quantity"],link["quantity"],link["basis"])
    except ValueError:return "HOLD"
counts={k:0 for k in ("stable","old_mixed","new_mixed","preserved_missing_damaged_hold","new_raw_alias_hold",
                      "new_ordinary_ancestor_alias_hold","preexisting_hold","public_load_unchanged")}
with tempfile.TemporaryDirectory(prefix="mmf-captured-pin-") as td:
    path=Path(td)/"synthetic.sqlite"
    for kind in KINDS:
        for depth in (1,2,3):
            for caller in CALLERS:
                for mode in ("stable","corrected","period","missing","damaged","alias",*(("ancestor-alias",) if kind=="Ordinary" else ())):
                    outcomes=[]
                    for new in (False,True):
                        if path.exists():path.unlink()
                        init(path,kind,depth)
                        outcomes.append(run(path,depth,mode,new))
                    old,new=outcomes
                    correct=("SYN-A","JPY",2025+depth,2026+depth,10+depth,10+depth,1000+100*depth)
                    if mode=="stable":
                        assert old==new==correct;counts["stable"]+=1
                    elif mode in ("corrected","period"):
                        assert old!="HOLD" and old!=correct and new=="HOLD";counts["old_mixed"]+=1
                    elif mode in ("missing","damaged"):
                        assert old==new=="HOLD";counts["preserved_missing_damaged_hold"]+=1
                    elif mode=="alias":
                        assert old==correct and new=="HOLD";counts["new_raw_alias_hold"]+=1
                    elif mode=="ancestor-alias":
                        assert old==correct and new=="HOLD";counts["new_ordinary_ancestor_alias_hold"]+=1
                    counts["new_mixed"]+=new not in (correct,"HOLD")
                # Mismatch observed during initial chain, not after capture.
                for new in (False,True):
                    path.unlink();init(path,kind,depth)
                    assert run(path,depth,"corrected",new,pre_change=True)=="HOLD";counts["preexisting_hold"]+=1
        for new in (False,True):
            path.unlink();init(path,kind,1)
            assert run(path,1,"missing",new,public_load_only=True)!="HOLD"
            counts["public_load_unchanged"]+=1
print("Actual Linux SQLite source-contract scenarios:",json.dumps(counts,sort_keys=True))

# Exact static wiring of the prototype, not C# or Windows runtime.
v2=ROOT/"v2/desktop/Mmf.Core"
a=(v2/"SpecialAnnualStore.cs").read_text()
assert "ReadVerifiedSpecialAnnual(id,customer,100,false).Link" in a
assert "ReadVerifiedSpecialAnnual(id,customer,maximum,true).Source" in a
assert "ReadVerifiedSpecialAnnual(id,customer,100,true);" in a
assert "RequireSameSourcePins(prior,ReadSpecialSource(chain[0].Next,customer));" in a
assert "!captured.Pins.SequenceEqual(reread.Pins)" in a
assert a.index("VerifySpecialAnnualPlan(link.Plan,rebuilt);")<a.index("RequireSameSourcePins(prior,")
assert a.index("RequireSameSourcePins(prior,")<a.index("return new(chain[0],prior with")
for name in ("WorkStore.cs","InternalStore.cs","ExternalStore.cs"):
    t=(v2/name).read_text()
    assert "digest=reader.GetString(5);" in t and "Convert.ToHexString(SHA256.HashData(bytes))!=digest" in t
w=(v2/"WorkStore.cs").read_text()
assert "var visited=new List<StoredPayloadPin>{new(id,digest)};" in w
assert "visited.Add(new(parent,digest));" in w
assert "pins=visited.ToArray();" in w
assert "LoadChain(reference.Id,customer,MaxAnnualChain,out var pins)" in a
print("Static source pin/wiring conditions PASS, CLR/Windows NOT_RUN, no product integration; no whole-chain snapshot/CAS/external authenticity claim.")
