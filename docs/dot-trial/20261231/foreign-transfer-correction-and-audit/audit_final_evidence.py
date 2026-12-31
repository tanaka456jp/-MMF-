from verify import *
from verify_routes import checkshape,run2
import verify
base=verify.case
M={}
def finalbase(group,opening,refs,outs,tot,expected):
    base(group,opening,refs,outs,tot,expected)
    val=auditor(2,opening,refs,outs,tot) and all(checkshape(o) for o in outs)
    # Stage 1 used 457 as forged rate while amount was held fixed; final V2 binds them.
    wanted=(False if group.startswith('jointly forged positive rate') else expected[2])
    assert val==wanted
    c=M.setdefault(group,[0,0]);c[0]+=1;c[1]+=int(val)
verify.case=finalbase
model_1=verify.run()
model_2=run2()
p=Path('mmf-31-1305-root')
def blob(data):
    return hashlib.sha1(f'blob {len(data)}\0'.encode()+data).hexdigest()
# Check fixed sources reproduced as reviewed, including upstream actual calculation exactly.
expected={
p/'IndependentAverageAudit.cs':'8487263aeebd1e5f5bdec525846e70656aa8765f',
p/'IndependentAverageAuditBindingFixture.cs':'e3c0343fbbea54519a3d4eaf29be03a47bc927e2',
p/'Program.cs':'20bff3f4b11b8793d89df721de60fba676b2e19e',
p/'base-audit.cs':'f4de4c28f5dc473e8cfaa85d8baf78f7ebff4d81',
Path('mmf-31-1105-page-a/ReferenceCalculation.cs'):'56a0d99dffe106a9843019f835d5b70809bcb21d',
Path('mmf-31-1105-page-a/Fx.cs'):'e660811c96729ea2736bb022e67c8a7147b75332',
Path('mmf-30-1405-readiness-root/combined/desktop/Mmf.Core/Ledger.cs'):'aee79d7da3df5a79199694c7d251d0b68e4b4f65'}
for x,h in expected.items():assert blob(x.read_bytes())==h,x
orig=(p/'base-audit.cs').read_text();new=(p/'IndependentAverageAudit.cs').read_text()
# Original arithmetic replay and tolerance remain byte-for-byte identical.
assert orig[orig.index('                decimal? sold='):] == new[new.index('                decimal? sold='):]
assert orig[orig.index('    const decimal Tolerance'):orig.index('    public static bool Matches')] == new[new.index('    const decimal Tolerance'):new.index('    // Original yen and rate-derived')]
print(json.dumps({'review':'LIMITED_REVIEWED','nonoverlapping_input_generators':False,
'asserted_scenarios':model_1['total']+model_2['total'],'initial_challenger_plus_final':M,'resolver_challenger':model_2,'verified_git_blobs':{k.name:v for k,v in expected.items()},'scope':'Static C# review and Python exact-rational structural challenger on synthetic data. Input sets can overlap; this is not CLR/Windows/Excel/external FX data authentication.'},indent=2))
