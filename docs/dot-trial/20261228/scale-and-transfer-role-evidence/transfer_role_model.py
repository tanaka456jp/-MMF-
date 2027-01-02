"""MMF independent transfer-document admission boundary.
Version 2: exact predicates of the 4 additional checked roles, plus retained purchase gate.
Standalone synthetic SQLite model, not CLR/provider/production evidence.
"""
import itertools, sqlite3, unicodedata, json
from hashlib import sha256
from collections import Counter
SOURCE,PAGE,ROW="sample broker","F3",17
INTEGRATED="取引一覧（統合）"
ROLES=("basis","debit","credit","continuity")
def key(s):
    return " ".join(unicodedata.normalize("NFKC",s).upper().split())
def labels(s,p,r):
    page=f"{s} / p.{p}"
    full=f"{INTEGRATED} / {page}"
    return s,p,page,full,f"{page} / row {r}",f"{full} / row {r}",f"{s} / {p} / {r}"
def wide(s):
    return "".join(chr(ord(c)+0xfee0) if 0x21<=ord(c)<=0x7e else "　" if c==" " else c for c in s)
def variants(s):
    return {s,s.upper(),wide(s),s.replace(" / ","   /   ")}
rows=(("FX",SOURCE,PAGE,ROW),("FX","second source","F9",83),("OTHER","other security","OTHERP",15))
aliases={s for c,src,page,row in rows if c=="FX" for label in labels(src,page,row) for s in variants(label)}
controls={s for label in ("independent broker receipt","sample broker / p.F3 / row 170 certified document","other security / p.OTHERP / row 15","second source / p.F9 recognized original") for s in variants(label)}
native_keys={key(x) for x in aliases}
def proof(role,source):
    p={r:f"valid source {r}" for r in ROLES};p["purchase"]="valid receipt";p[role]=source;return p
def admissible(p,version):
    # v1 gate checked only the purchase Source. v2 uses exact shared locator
    # identities also for all four transfer roles. Other roles deliberately untouched.
    checked=("purchase",) if version==1 else (*ROLES,"purchase")
    return all(key(p[r]) not in native_keys for r in checked)
DDL_HEAD="CREATE TABLE IF NOT EXISTS fx_review_head_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, ledger TEXT NOT NULL, revision INTEGER NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code)) WITHOUT ROWID"
DDL_LOG="CREATE TABLE IF NOT EXISTS fx_review_log_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, revision INTEGER NOT NULL, operation TEXT NOT NULL UNIQUE, body BLOB NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code,revision)) WITHOUT ROWID"
def state(db):
    schema=db.execute("SELECT name,sql FROM sqlite_schema WHERE type='table' ORDER BY name").fetchall()
    return schema,tuple((name,db.execute(f"SELECT * FROM {name} ORDER BY 1,2,3").fetchall()) for name,_ in schema)
def write(db,req,version=2):
    op,parent,action,entry=req; body=json.dumps(req,ensure_ascii=False,separators=(",",":")).encode()
    digest=sha256(body).hexdigest()
    db.execute("BEGIN IMMEDIATE")
    try:
        db.execute(DDL_HEAD);db.execute(DDL_LOG)
        old=db.execute("SELECT revision,body FROM fx_review_log_v1 WHERE operation=?",(op,)).fetchone()
        if old:
            assert old[1]==body
            db.commit();return "already",old[0]
        previous=db.execute("SELECT revision,digest FROM fx_review_head_v1 WHERE customer='U' AND code='FX'").fetchone()
        assert (previous[0] if previous else 0)==parent
        if action!="cancel" and not admissible(entry,version):raise ValueError("independent document")
        db.execute("INSERT INTO fx_review_log_v1 VALUES('U','FX',?,?,?,?)",(parent+1,op,body,digest))
        if previous:
            q=db.execute("UPDATE fx_review_head_v1 SET revision=?,digest=? WHERE customer='U' AND code='FX' AND revision=? AND digest=?",(parent+1,digest,*previous))
            assert q.rowcount==1
        else:
            db.execute("INSERT INTO fx_review_head_v1 VALUES('U','FX','bound-ledger',?,?)",(parent+1,digest))
        db.commit();return "recorded",parent+1
    except BaseException:db.rollback();raise
def new():
    return sqlite3.connect(":memory:")
# Measure each role, each action, and all recognized aliases and near-but-distinct controls.
stats=Counter()
for role, action, version, src in itertools.product((*ROLES,"purchase"),("register","correct"),(1,2),sorted(aliases|controls)):
    db=new()
    parent=int(action=="correct")
    if parent:assert write(db,("initial",0,"register",proof(role,"original signed receipt")))==("recorded",1)
    before=state(db)
    try:
        assert write(db,("candidate",parent,action,proof(role,src)),version)==("recorded",parent+1)
        accepted=True
    except ValueError:
        assert state(db)==before  # includes schema rollback on rejected first register
        accepted=False
    if src in controls:
        assert accepted;stats[f"v{version}_controls"]+=1
    elif role=="purchase":
        assert not accepted;stats[f"v{version}_preserved_purchase_rejection"]+=1
    else:
        assert accepted==(version==1)
        stats["v1_wrong_role_writes" if accepted else "v2_role_rejections_invariant"]+=1
    db.close()
# Model pre-v2 committed revisions, including their identical re-delivery,
# then each repair and cancellation; historical log body/digest must be preserved.
for role,src,action in itertools.product(ROLES,sorted(aliases),("correct","cancel")):
    db=new();req=("legacy",0,"register",proof(role,src))
    assert write(db,req,1)==("recorded",1)
    before=state(db)
    assert write(db,req,2)==("already",1) and state(db)==before
    assert not admissible(req[3],2)  # cannot promote existing evidence by mere redelivery
    replacement=proof(role,"independent signed original") if action=="correct" else None
    assert write(db,("repair",1,action,replacement))==("recorded",2)
    after=state(db)
    assert before[1][1][1]==after[1][1][1][:1]
    assert after[1][0][1][0][3]==2
    stats["legacy_retry_plus_repair_cancel"]+=1;db.close()
print(json.dumps({"sqlite":sqlite3.sqlite_version,"roles":ROLES,"alias_strings":len(aliases),"control_strings":len(controls),"counts":dict(sorted(stats.items()))},sort_keys=True))
