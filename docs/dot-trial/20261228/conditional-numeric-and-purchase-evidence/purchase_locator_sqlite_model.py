"""MMF synthetic purchase receipt admission only. Python/SQLite, not the .NET product.
Run: python3 <this file>. No files, credentials, I/O, user records, runner or filing.
"""
import itertools, json, sqlite3, unicodedata
from collections import Counter
from hashlib import sha256

SOURCE="synthetic broker"
PAGE="P3"
ROW=11
INTEGRATED="取引一覧（統合）"
def key(value):
    return " ".join(unicodedata.normalize("NFKC",value).upper().split())
def aliases(s,p,r):
    page=f"{s} / p.{p}";full=f"{INTEGRATED} / {page}"
    return (s,p,page,full,f"{page} / row {r}",f"{full} / row {r}",f"{s} / {p} / {r}")
def wide(s):
    return "".join(chr(ord(c)+0xfee0) if 0x21<=ord(c)<=0x7e else "　" if c==" " else c for c in s)
def variants(s):
    return {s,s.upper(),wide(s),s.replace(" / ","   /   ")}
scope_rows=[("FX",SOURCE,PAGE,ROW),("FX","other sheet","P8",22),("OTHER","only-neighbor","P99",33)]
a0=aliases(SOURCE,PAGE,ROW)
def gate(receipt,new=True):
    # Four checked representations in old CheckForeign; new prospective guard compares
    # the same 7 representations as Replay, for all same-security rows and no others.
    found={key(a0[i]) for i in (0,1,3,6)}
    if new:found.update(key(t) for code,s,p,r in scope_rows if code=="FX" for t in aliases(s,p,r))
    return key(receipt) not in found
def write_db(db, op, parent, mode, receipt, *, new=True):
    body=json.dumps([op,parent,mode,receipt],ensure_ascii=False,separators=(",",":")).encode()
    dg=sha256(body).hexdigest();u,c="synthetic-owner","FX"
    with db:
        old=db.execute("SELECT revision,body FROM fx_review_log_v1 WHERE operation=?",(op,)).fetchone()
        if old:
            assert old[1]==body
            return "already",old[0]
        head=db.execute("SELECT revision FROM fx_review_head_v1 WHERE customer=? AND code=?",(u,c)).fetchone()
        assert (head[0] if head else 0)==parent
        assert mode in ("register","correct","cancel")
        if mode!="cancel" and not gate(receipt,new): raise ValueError("independent receipt")
        db.execute("INSERT INTO fx_review_log_v1 VALUES(?,?,?,?,?,?)",(u,c,parent+1,op,body,dg))
        db.execute("INSERT INTO fx_review_head_v1 VALUES(?,?,?,?,?) ON CONFLICT(customer,code) DO UPDATE SET revision=excluded.revision,digest=excluded.digest",(u,c,"synthetic-source",parent+1,dg))
        return "recorded",parent+1
def db_new():
    db=sqlite3.connect(":memory:")
    db.execute("CREATE TABLE fx_review_head_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, ledger TEXT NOT NULL, revision INTEGER NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code)) WITHOUT ROWID")
    db.execute("CREATE TABLE fx_review_log_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, revision INTEGER NOT NULL, operation TEXT NOT NULL UNIQUE, body BLOB NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code,revision)) WITHOUT ROWID")
    return db
def state(db):
    return (db.execute("SELECT * FROM fx_review_head_v1 ORDER BY customer,code").fetchall(),db.execute("SELECT * FROM fx_review_log_v1 ORDER BY customer,code,revision").fetchall())

counts=Counter()
cases={x for code,s,p,r in scope_rows if code=="FX" for l in aliases(s,p,r) for x in variants(l)}
clean={s for l in ("independent slip K7","synthetic broker / p.P3 / row 110 / broker receipt","only-neighbor / p.P99 / row 33","other sheet / p.P8 independent signed item") for s in variants(l)}
for mode, label, receipt in itertools.product(("register","correct"),("old","new"), sorted(cases|clean)):
    db=db_new()
    if mode=="correct":write_db(db,"op0",0,"register","ordinary independent slip")
    saved=state(db)
    try:
        result=write_db(db,"op1",int(mode=="correct"),mode,receipt,new=label=="new")
        assert result==("recorded",1+int(mode=="correct"))
        accepted=True
    except ValueError:
        assert state(db)==saved
        accepted=False
    if receipt in clean:
        assert accepted;counts[f"{label}_accepted_controls"]+=1
    elif label=="new":
        assert not accepted;counts["new_rejected_aliases_unchanged_head_log"]+=1
    else:counts["old_admitted_aliases" if accepted else "old_rejected_aliases"]+=1
    db.close()
for receipt in sorted({x for x in cases if gate(x,False)}):
    for mode in ("correct","cancel"):
        db=db_new();legacy_args=("legacy",0,"register",receipt)
        assert write_db(db,*legacy_args,new=False)==("recorded",1)
        before=state(db)
        assert write_db(db,*legacy_args)==("already",1) and state(db)==before
        assert not gate(receipt)
        assert write_db(db,"fix",1,mode,None if mode=="cancel" else "independent source item")==("recorded",2)
        after=state(db);assert before[1]==after[1][:1] and after[0][0][3]==2
        counts["historical_repair_cancel_with_idempotent_retry"]+=1;db.close()
print(json.dumps({"sqlite":sqlite3.sqlite_version,"unique_aliases_tested":len(cases),"unique_controls":len(clean),"counts":dict(sorted(counts.items()))},sort_keys=True))
