"""MMF independent transfer-document admission boundary.
Version 3: exact cutoff roles in addition to earlier 4 transfer roles and purchase.
Standalone synthetic SQLite model, not CLR/provider/production evidence.
"""
import itertools, sqlite3, unicodedata, json
from hashlib import sha256
from collections import Counter
SOURCE,PAGE,ROW="sample broker","F3",17
INTEGRATED="取引一覧（統合）"
OLD_ROLES=("basis","debit","credit","continuity")
CUT_ROLES=("begin","end")
ROLES=OLD_ROLES+CUT_ROLES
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
    # V2's guard checked only the four transfer roles and purchase Source.
    # V3 also checks both exact cut labels, not any other document fields.
    checked=(*OLD_ROLES,"purchase") if version==2 else (*ROLES,"purchase")
    return all(key(p[r]) not in native_keys for r in checked)
DDL_HEAD="CREATE TABLE IF NOT EXISTS fx_review_head_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, ledger TEXT NOT NULL, revision INTEGER NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code)) WITHOUT ROWID"
DDL_LOG="CREATE TABLE IF NOT EXISTS fx_review_log_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, revision INTEGER NOT NULL, operation TEXT NOT NULL UNIQUE, body BLOB NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code,revision)) WITHOUT ROWID"
def state(db):
    schema=db.execute("SELECT name,sql FROM sqlite_schema WHERE type='table' ORDER BY name").fetchall()
    return schema,tuple((name,db.execute(f"SELECT * FROM {name} ORDER BY 1,2,3").fetchall()) for name,_ in schema)
def shared_cut_ok(left,right):
    # Bounded adjacent synthetic fixture: both cut dates and two account
    # quantities are equal; exact normalized citation equality is required too.
    return key(left["end"])==key(right["begin"])
def write(db,req,version=3,peer=None,as_left=False):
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
        if action!="cancel":
            if not admissible(entry,version):raise ValueError("independent document")
            if peer is not None and not (shared_cut_ok(entry,peer) if as_left else shared_cut_ok(peer,entry)):
                raise ValueError("adjacent cutoff mismatch")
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
for role, action, version, src in itertools.product((*ROLES,"purchase"),("register","correct"),(2,3),sorted(aliases|controls)):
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
    elif role in (*OLD_ROLES,"purchase"):
        assert not accepted;stats[f"v{version}_preserved_earlier_role_rejections"]+=1
    else:
        assert accepted==(version==2)
        stats["v2_wrong_cut_writes" if accepted else "v3_cut_rejections_invariant"]+=1
    db.close()
# Model pre-v2 committed revisions, including their identical re-delivery,
# then each repair and cancellation; historical log body/digest must be preserved.
for role,src,action in itertools.product(CUT_ROLES,sorted(aliases),("correct","cancel")):
    db=new();req=("legacy",0,"register",proof(role,src))
    assert write(db,req,2)==("recorded",1)
    before=state(db)
    assert write(db,req,3)==("already",1) and state(db)==before
    assert not admissible(req[3],3)  # cannot promote existing evidence by mere redelivery
    replacement=proof(role,"independent signed original") if action=="correct" else None
    assert write(db,("repair",1,action,replacement))==("recorded",2)
    after=state(db)
    assert before[1][1][1]==after[1][1][1][:1]
    assert after[1][0][1][0][3]==2
    stats["legacy_retry_plus_repair_cancel"]+=1;db.close()
# Legitimate shared cut across adjacent transfers is not forbidden. Both
# records may use the exact same citation/date/two account quantities. Also
# preserve the prior admission-only normalization allowance (not exact replay).
for source,normalized_only,version in itertools.product(sorted(controls),(False,True),(2,3)):
    left,right=proof("end",source),proof("begin",wide(source.upper()) if normalized_only else source)
    assert shared_cut_ok(left,right)
    if not normalized_only:assert left["end"]==right["begin"]
    db=new()
    assert write(db,("L",0,"register",left),version)==("recorded",1)
    assert write(db,("R",1,"register",right),version,peer=left)==("recorded",2)
    stats[f"v{version}_normalized_admission_only_pairs" if normalized_only else f"v{version}_valid_exact_shared_cut_pairs"]+=1
    db.close()
# Existing malformed adjacent pair: V2 accepts both aliases. A single repair of
# only one cut is NOT enough under the preexisting shared-cut agreement rule.
# V3 refuses a new pair from the first operation; old pair is not repaired here.
for source in sorted(aliases):
    left,right=proof("end",source),proof("begin",wide(source.upper()))
    assert shared_cut_ok(left,right)
    db=new()
    assert write(db,("L",0,"register",left),2)==("recorded",1)
    assert write(db,("R",1,"register",right),2,peer=left)==("recorded",2)
    before=state(db)
    for version,as_left in itertools.product((2,3),(False,True)):
        candidate=proof("end" if as_left else "begin","new independent cutoff")
        try:
            write(db,("only-one",2,"correct",candidate),version,peer=right if as_left else left,as_left=as_left)
            raise AssertionError("single-side correction should HOLD")
        except ValueError:
            assert state(db)==before
            stats[f"v{version}_prior_shared_cut_single_repair_HOLD"]+=1
    db.close();db=new();before=state(db)
    try:
        write(db,("L",0,"register",left),3)
        raise AssertionError("new alias must not enter journal")
    except ValueError:
        assert state(db)==before;stats["v3_rejected_new_bad_shared_pair_first_write"]+=1
    db.close()
print(json.dumps({"sqlite":sqlite3.sqlite_version,"roles":ROLES,"alias_strings":len(aliases),"control_strings":len(controls),"counts":dict(sorted(stats.items()))},sort_keys=True))
