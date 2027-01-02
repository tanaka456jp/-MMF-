"""Offline byte-level independent replay of accepted C# source deltas; not a CLR test."""
from pathlib import Path
from difflib import SequenceMatcher
from hashlib import sha1,sha256
import json
P=Path(__file__).resolve().parent
def source(label,pin):
    s=(P/(label+'.cs')).read_bytes()
    blob=sha1(b'blob '+str(len(s)).encode()+b'\0'+s).hexdigest()
    assert blob==pin, (label,blob,pin)
    return s.splitlines(keepends=True)
p={'common':'9d5e274b232aa668cfb2d32fe9a48b6129970757','base':'23da3b8d00869ad302459d8ddb2c286ef63e7c5c','ours':'55a8305766d1cbd441a2775664244f753bea4600','latest':'25ab8618fb10bae3a52ba5482c827b60b34e7a75','ReferenceReports':'e7295b891e84ca8a603f6f609ca9a8c7d7929a14'}
c,b,o,l,m=[source(k,v) for k,v in p.items()]
def edits(a,z):
    match=SequenceMatcher(None,a,z,autojunk=False)
    return [(i,j,a[i:j],z[k:h])for tag,i,j,k,h in match.get_opcodes() if tag!='equal']
def content(x):return [(old,new) for i,j,old,new in x]
bo=edits(b,o); bl=edits(b,l)
assert content(bo)==content(edits(l,m))
assert content(bl)==content(edits(o,m))
# Replay both sets on the pin by coordinates, not text search, staging in either order.
for edits1,edits2 in [(bo,bl),(bl,bo)]:
    union=sorted(edits1+edits2,key=lambda x:(x[0],x[1]))
    end=0; out=[]
    for i,j,old,new in union:
        assert end<=i<=j
        assert old==b[i:j]
        out+=b[end:i]+new; end=j
    out+=b[end:]
    assert out==m
# Independent of diff hunk boundaries: full-body identity checks around the one conflict.
def span(src,a,z):
    txt=b''.join(src); return txt[txt.index(a): txt.index(z,txt.index(a)+len(a))]
def equal_scope(src,a,z):return span(src,a,z)==span(m,a,z)
assert equal_scope(l,b'    public static ReportBook BuildGeneralUnits',b'    public static ReportBook BuildSpecialGeneral')
assert equal_scope(o,b'    static bool ConsistentCustomerUnitRow',b'    public static ReportBook Build(')
assert equal_scope(o,b'        rule.Validate(account.Key.Account);',b'        const string heading=')
assert equal_scope(o,b'    public static void SaveExcel(',b'    static void PopulateExcel(')
xls_marker=b'    static void PopulateExcel('
assert b''.join(m).split(xls_marker,1)[1]==b''.join(l).split(xls_marker,1)[1]==b''.join(o).split(xls_marker,1)[1]
assert all(not line.startswith((b'<<<<<<<',b'=======',b'>>>>>>>')) for line in m)
print(json.dumps(dict(pins=p,disjoint_base_edits=len(union),prior_guards_equal=len(bo),donor_edits_equal=len(bl),
    replay_both_orders=True, external_internal_donor_byte_identical=True, precision_and_owned_stage_byte_identical=True,
    xlsx_render_body_identical=True, merged_sha256=sha256(b''.join(m)).hexdigest(), windows='NOT_RUN',csharp='NOT_RUN'),indent=2))
