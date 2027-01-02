"""Source-bound finite model, NOT a compiled C# or Windows execution."""
import pathlib,re,itertools,json,hashlib
root=pathlib.Path(__file__).resolve().parent
old=(root/'old_ManualFxReviewStore.cs').read_text()
new=(root/'ManualFxReviewStore.cs').read_text()
def body(s,name,nextname):
    return s[s.index(name):s.index(nextname,s.index(name))]
prefix='public FxReviewWriteResult AppendPinnedFxReview('
assert 'out _);' in body(old,prefix,'FxReviewReceipt AppendFxCore(')
assert 'AppendFxCore(owner,code,original,' in body(old,prefix,'FxReviewReceipt AppendFxCore(')
assert 'FxLedger(owner,code,original' in old[old.index('FxReviewReceipt AppendFxCore('):]
assert 'out var copy);' in body(new,prefix,'FxReviewReceipt AppendFxCore(')
assert 'AppendFxCore(owner,code,fingerprint,copy,' in body(new,prefix,'FxReviewReceipt AppendFxCore(')
assert 'FxLedger(' not in new[new.index('FxReviewReceipt AppendFxCore('):]
# A,B,C stand for different exact source hash/capture pairs. Only matching
# lease, expected operation hash and stored head are modeled. No actual DB.
def gate(lease,first,second,expected,head,old):
    if first!=lease:return 'HOLD'
    final=second if old else first
    if final!=expected:return 'HOLD'
    if head is not None and head!=final:return 'HOLD'
    return final
checks=0;old_wrong=new_wrong=0;stable_controls=0
for lease,first,second,expected,head in itertools.product('ABC','ABC','ABC','ABC',(None,'A','B','C')):
    a=gate(lease,first,second,expected,head,True)
    b=gate(lease,first,second,expected,head,False)
    old_wrong+=a!='HOLD' and a!=lease
    new_wrong+=b!='HOLD' and b!=lease
    if first==second:
        assert a==b
        stable_controls+=1
    checks+=1
assert old_wrong>0 and new_wrong==0
assert gate('A','A','B','B',None,True)=='B'
assert gate('A','A','B','B',None,False)=='HOLD'
assert gate('A','A','B','A',None,False)=='A'
print(json.dumps(dict(model_cases=checks,stable_controls=stable_controls,old_wrong_source=old_wrong,new_wrong_source=new_wrong,source_bound=True,native_Csharp_Windows='NOT_RUN')))
