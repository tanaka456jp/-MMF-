"""Synthetic input/SQLite schema model, not the MMF C# runtime or real Windows locks."""
import itertools, ntpath, sqlite3
from pathlib import Path
from collections import Counter
from decimal import Decimal as D
root=Path(__file__).resolve().parent
core=(root/'candidate/desktop/Mmf.Core/FxMultipleTransferIntake.cs').read_text()
cs=(root/'candidate/desktop/Mmf.Tests/FxMultipleTransferIntakeTests.cs').read_text()
old=(root/'base/desktop/Mmf.Core/FxMultipleTransferIntake.cs').read_text()
assert 'memoryConnectionString==null&&selectedPaths.Add(path)' in core
assert 'new HashSet<string>(StringComparer.OrdinalIgnoreCase)' in core
assert 'Receipt(t,out var head,out var id)&&heads.Add(head!)&&moves.Remove(id' in core
assert 'ReserveIndependentFxJournalPath' not in old
assert core[core.index('    public static FxMixedPeriodPreview ReadVerified'):core.index('public sealed partial class WorkStore')]==old[old.index('    public static FxMixedPeriodPreview ReadVerified'):old.index('public sealed partial class WorkStore')]
assert core[core.index('    // Validate an explicitly selected file'):]==old[old.index('    // Validate an explicitly selected file'):]
assert all(k in cs for k in ['same normalized path','Windows case alias','same external journal head','different directories'])
def prepare(rows,inventory,new):
    # Fixtures use canonical receipts and valid cutoffs/dimensions except the chosen fault.
    ids=set(inventory); paths=set(); heads=set()
    for source,pin,id_,filebacked in rows:
        if new:
            path=ntpath.normpath(source).lower()
            if not filebacked or path in paths or pin in heads: return False
            paths.add(path); heads.add(pin)
        if id_ not in ids:return False
        ids.remove(id_)
    return not ids
cnt=Counter()
for n in [2,3,4,8,16,32,64]:
    ids=list(range(1,n+1));pins=[(1,str(i).zfill(64)) for i in ids]
    # Distinct directories sharing a basename, and same revision with distinct receipt content.
    clean=[(fr'C:\work\j{i}\book.db',p,i,True) for i,p in zip(ids,pins)]
    for pivot in range(n):
        rot=lambda l:l[pivot:]+l[:pivot]
        k=(pivot+1)%n
        base=rot(clean)
        assert prepare(base,ids,False) and prepare(base,ids,True)
        cnt['valid_reverse_or_rotated']+=1
        src,pin,i,fb=clean[pivot]
        for alt in [clean[k][0],clean[k][0].upper(),ntpath.join(ntpath.dirname(clean[k][0]),'.','book.db'),ntpath.join(ntpath.dirname(clean[k][0]),'q','..','book.db')]:
            changed=clean[:];changed[pivot]=(alt,pin,i,fb)
            assert prepare(rot(changed),ids,False) and not prepare(rot(changed),ids,True)
            cnt['duplicate_path_old_true_new_false']+=1
        for variant in [(src,pins[k],i,True),(src,pin,i,False)]:
            changed=clean[:];changed[pivot]=variant
            assert prepare(rot(changed),ids,False) and not prepare(rot(changed),ids,True)
            cnt['duplicate_head' if variant[3] else 'memory_store']+=1
        wrong=clean[:];wrong[pivot]=(src,pin,ids[k],True)
        assert not prepare(rot(wrong),ids,False) and not prepare(rot(wrong),ids,True)
        cnt['prior_bad_ids_still_false']+=1
# Independent schema exercise: one owner/code cannot accept unrelated transfer-original fingerprint.
# This models the v1 uniqueness/CAS clauses, not the provider, actual read lock or model execution.
db=sqlite3.connect(':memory:')
db.execute('CREATE TABLE head (customer TEXT, code TEXT, ledger TEXT, revision INTEGER, digest TEXT, PRIMARY KEY(customer,code)) WITHOUT ROWID')
db.execute('INSERT INTO head VALUES(?,?,?,?,?)',('Owner','BOND','original-A',1,'receipt-1'))
for rev in range(1,129):
    cur=db.execute('UPDATE head SET revision=?,digest=? WHERE customer=? AND code=? AND ledger=? AND revision=? AND digest=?',(rev+1,f'receipt-{rev+1}','Owner','BOND','original-B',rev,f'receipt-{rev}'))
    assert cur.rowcount==0;cnt['separate_raw_original_rejected_by_schema_cas']+=1
    if rev<128:
        cur=db.execute('UPDATE head SET revision=?,digest=? WHERE customer=? AND code=? AND ledger=? AND revision=? AND digest=?',(rev+1,f'receipt-{rev+1}','Owner','BOND','original-A',rev,f'receipt-{rev}'))
        assert cur.rowcount==1;cnt['same_original_revision_advanced']+=1
db.close()
print('PASS synthetic Python model, source checks and SQLite in-memory experiment:',dict(cnt))
