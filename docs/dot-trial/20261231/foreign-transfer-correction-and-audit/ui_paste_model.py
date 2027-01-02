"""Synthetic UTF-16 edit/consent model, not WPF/CLR. No real files, records, or clipboard."""
import collections
import itertools
import json
import pathlib
import re
import subprocess

BASE = pathlib.Path(__file__).parent
def u16(s): return s.encode("utf-16-le", "surrogatepass")
def valid_units(b):
    try: return b.decode("utf-16-le")
    except UnicodeDecodeError: return None
def repo_hash(p):
    return subprocess.check_output(["git","hash-object",str(p)],text=True).strip()
def new_edit(old,start,selection,payload,fmt,failed=False):
    raw=u16(old); pos=start*2; stop=(selection+start)*2
    if failed or fmt!="UnicodeText" or not payload: return old,False
    data=u16(payload)
    if len(data)+len(raw)-2*selection>1000: return old,False
    if re.search(r"[\x00-\x1f\x7f-\x9f\u2028\u2029]",payload): return old,False
    final=valid_units(raw[:pos]+data+raw[stop:])
    return (old,False) if final is None else (final,True)

def contract(old,start,selection,payload,fmt,failed):
    raw=u16(old)
    combined=raw[:start*2]+u16(payload)+raw[2*(start+selection):]
    exact=valid_units(combined)
    allowed=(fmt=="UnicodeText" and not failed and bool(payload) and exact is not None
             and len(combined)<=1000 and all(not(ord(ch)<32 or 127<=ord(ch)<=159 or ord(ch) in (0x2028,0x2029)) for ch in payload))
    return (exact,True) if allowed else (old,False)

# Fixed old/product and prospective Windows fixture remain individually pinned.
assert repo_hash(BASE/"ManualForeignTransferDraftDialog.cs")=="5a2f461b4dd7319f175eb79df66ebee74a003c0b"
assert repo_hash(BASE/"ManualForeignTransferSmoke.cs")=="5d9ed9ac572fe53e76e0b08aceb3bf13b033c432"
product=(BASE/"ManualForeignTransferDraftDialog.cs").read_text()
for token in ("DataObject.AddPastingHandler(field", "e.CancelCommand();","e.DataObject.GetData(DataFormats.UnicodeText,false)",
              "field.SelectedText=piece", "string.Equals(field.Text,exact,StringComparison.Ordinal)",
              "return Number(Raw(field),label)", "return Day(Raw(field),label)","return RowNumber(Raw(field))","var raw=Raw(field);"):
    assert token in product
assert product.index("pasteHolds.Add(field);Invalidate();")<product.index("e.DataObject.GetDataPresent(")
counts=collections.Counter()
for n in (0,1,2,497,498,499,500,501):
    old="X"*n
    edits={(0,0),(0,n),(n,0),(max(0,n-2),min(n,2))}
    for (start,sel),(value,fmt,fail) in itertools.product(sorted(edits), itertools.product(
        ("A","Ａ","本","𠮷","e\u0301","", "0\t1","A\r\nB","A\u0085B","A\u2028B","A\u2029B",
         "X"*500,"X"*501,"\ud800","\udfff"),
         ("UnicodeText","TextOnly","Drop"),(False,True))):
        got=new_edit(old,start,sel,value,fmt,fail)
        assert got==contract(old,start,sel,value,fmt,fail)
        counts["accepted_exact" if got[1] else "held_unchanged"]+=1

# State dependencies: optional inputs never participate unless enabled. A failed paste
# in A must not be released by a re-attestation, a change to B or optional toggle.
def admit(hold,consent,optional): return consent and 'A' not in hold and 'B' not in hold and (not optional or 'O' not in hold)
state=collections.Counter()
for initially_rejected in ('A','B','O'):
    for corrections in ((),('A',),('B',),('O',),('A','B'),('A','O'),('B','O'),('A','B','O')):
        for consent,optional in itertools.product((False,True),repeat=2):
            holds={initially_rejected}-set(corrections)
            got=admit(holds,consent,optional)
            needed=initially_rejected!='O' or optional
            assert got==(consent and (not needed or initially_rejected in corrections))
            state["allowed" if got else "held"]+=1

# Compare pre/post-provider capture for all three bindings; late changes must not
# overwrite the user's intervening edit. The actual native Windows dispatcher is NOT_RUN.
body=product[product.index("DataObject.AddPastingHandler(field"):product.index("            return field;",product.index("DataObject.AddPastingHandler(field"))]
assert body.index("string old=field.Text;") < body.index("e.DataObject.GetDataPresent")
assert body.index("field.Text!=old||field.SelectionStart!=startAt||field.SelectionLength!=selected") < body.index("field.SelectedText=piece")
assert "if(readingPaste){interruptedPaste=true;Reject();return;}" in body
assert "if(readingPaste)throw new InvalidDataException" in product
late=collections.Counter()
for initial,other,interrupted in itertools.product(
    [(v,s,z) for v in ("orig p.12","orig p.13","orig p.123") for s in range(5) for z in range(3)],
    [(v,s,z) for v in ("orig p.12","orig p.13","orig p.123") for s in range(5) for z in range(3)],
    (False,True)):
    same=tuple(initial)==tuple(other)
    wrote=(not interrupted and initial[0]==other[0] and initial[1]==other[1] and initial[2]==other[2])
    assert wrote==(same and not interrupted)
    late["exact_target" if wrote else "held_without_overwriting_intervening_value"]+=1

print(json.dumps({"runtime":"Python UTF-16/reference and state model only","clipboard_cases":dict(counts),"field_state_cases":dict(state),"late_provider_cases":dict(late),"Windows_WPF":"NOT_RUN"}, ensure_ascii=False))
