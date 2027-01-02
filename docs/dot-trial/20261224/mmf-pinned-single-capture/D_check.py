"""Defensive acceptance oracle: two ordinary versions of synthetic read-only views.
Opaque revision receipts here are *not* C# JSON/digests and the SQLite schema is independent.
Product fixture owns native wire, sharing semantics, DB schema and command execution.
"""
import collections, hashlib, itertools, json, pathlib, sqlite3, subprocess
from itertools import product
src = pathlib.Path(__file__).resolve().parent.parent / 'mmf-pinned-capture-20261224'
pins = {'ManualFxReviewStore.cs':'d11f711701e1d7f859239f2210fc75b5d39d1120',
        'ManualFxProbeFixture.cs':'4a7c36a12bd81285967563a756ed99b14aa941fe',
        'old_ManualFxReviewStore.cs':'c0afdafd810d995d0654f547399615e0dfd0bbc4',
        'old_ManualFxProbeFixture.cs':'93f6342c04e4bd2af4350416ec527f93544f211d'}
for f,p in pins.items():
    assert subprocess.check_output(['git','hash-object',str(src / f)],text=True).strip()==p
source=(src/'ManualFxReviewStore.cs').read_text()
old=(src/'old_ManualFxReviewStore.cs').read_text()
def section(text,start,end):
    return text.split(start,1)[1].split(end,1)[0]
def inspect(text):
    app=section(text,'public FxReviewReceipt AppendFxReview','public FxReviewWriteResult AppendPinnedFxReview')
    pin=section(text,'public FxReviewWriteResult AppendPinnedFxReview','FxReviewReceipt AppendFxCore(')
    core=text.rsplit('FxReviewReceipt AppendFxCore(',1)[1]
    return app,pin,core
app,pin,core=inspect(source);oa,op,oc=inspect(old)
# Strip implementation comments so commentary isn't mistaken for an executed call.
clean=lambda s:'\n'.join(l.split('//',1)[0] for l in s.splitlines())
app,pin,core,oa,op,oc=map(clean,[app,pin,core,oa,op,oc])
assert [s.count('FxLedger(') for s in (oa,op,oc)]==[0,1,1]
assert [s.count('FxLedger(') for s in (app,pin,core)]==[1,1,0]
assert 'out var copy' in app and 'out var copy' in pin and 'original' not in core
assert 'AppendFxCore(owner,code,hash,copy,request,expectedOperation,ref commitEntered)' in app
assert 'AppendFxCore(owner,code,fingerprint,copy,request!,expectedOperation,ref entered)' in pin
assert 'lease.Source==fingerprint' in pin and 'catch(InvalidDataException) when(!entered)' in pin
# Every prior DB/receipt/replay line must be untouched, independent of collection capture.
first='FxNeed(request!=null&&request.Previous!=null'
assert core[core.index(first):]==oc[oc.index(first):]
assert 'copy=FxDecode<NativePreview>(bytes);return FxHash(bytes);' in source
fixture=(src/'ManualFxProbeFixture.cs').read_text()
for token in ('if(OperatingSystem.IsWindows())','RecaptureList<NativeSecurity>','changing.Enumerations==1',
              'D(capturePath)==unchanged','correct.Receipt?.Operation==expectedA','security.Sheet+"-synthetic-B"'):
    assert token in fixture
# Enumerate reachable lease states, empty or recorded for that same source (no invented distinct old head).
states=['A','B']; seen=collections.Counter(); contrasts=collections.Counter()
samples={}
for lease,first,second,existing,operation_pin,rev_delta,flags_ok,live_ok in product(states,states,states,(False,True),('A','B',None),(-1,0,1),(False,True),(False,True)):
    parent=1 if existing else 0
    expected=None if operation_pin is None else (operation_pin,parent+1+rev_delta)
    initial=(lease,parent) if existing else None
    allowed=(flags_ok and live_ok and first==lease and expected==(first,parent+1))
    for mode in ('old','v1'):
        db=sqlite3.connect(':memory:')
        db.execute('CREATE TABLE log (revision INTEGER PRIMARY KEY, ledger TEXT NOT NULL)')
        if initial: db.execute('INSERT INTO log VALUES(?,?)',(parent,lease))
        before=db.execute('SELECT * FROM log ORDER BY revision').fetchall()
        stored=second if mode=='old' else first
        ok=flags_ok and live_ok and lease==first and expected==(stored,parent+1) and (not existing or stored==lease)
        if ok: db.execute('INSERT INTO log VALUES(?,?)',(parent+1,stored))
        after=db.execute('SELECT * FROM log ORDER BY revision').fetchall();db.close()
        if not ok: assert before==after
        if mode=='v1':
            assert bool(ok)==bool(allowed)
            if ok: assert stored==lease and after[-1]==(parent+1,lease)
        else:
            if ok and stored!=lease:
                assert not existing and first==lease and second!=lease and expected==(second,parent+1)
                contrasts['old_other_source_on_empty_scope']+=1
                samples['old_alternate_source']=dict(lease=lease,first=first,second=second,expected=expected,actual=after[-1])
            if allowed and not ok and first!=second:contrasts['old_rejects_valid_captured_first_version']+=1
        seen[f'{mode}_accept' if ok else f'{mode}_reject']+=1
assert contrasts=={'old_other_source_on_empty_scope':2,'old_rejects_valid_captured_first_version':4}
print(json.dumps(dict(scope="independent finite source-binding oracle on synthetic SQLite, not .NET product run",
        fixed_product="39b91d98e9f1c7b2a67209a9def4dc933904fa8d",candidate_blobs=pins,
        reachable_case_count=sum(v for k,v in seen.items() if k.startswith('v1_')),by_mode=seen,
        contrasts=contrasts,example=samples,
        remaining="C#/System.Text.Json/SQLite provider, Windows leases, workflow, original provenance, product acceptance NOT_RUN"),
        indent=2,sort_keys=True))
