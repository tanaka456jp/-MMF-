from pathlib import Path
from itertools import combinations_with_replacement,product
import hashlib,subprocess,tempfile,shutil,json
root=Path(__file__).resolve().parent
old=(root/'base/desktop/Mmf.Core/StoredBasis.cs').read_text()
new=(root/'candidate/desktop/Mmf.Core/StoredBasis.cs').read_text()
fixture=(root/'candidate/desktop/Mmf.Tests/GeneralUnitDateFixture.cs').read_text()
vba=(root/'fixed/VbaBasis.cs').read_text()
work=(root/'fixed/WorkStore.cs').read_text()
calc=(root/'fixed/ReferenceCalculation.cs').read_text()
report=(root/'fixed/ReferenceReports.cs').read_text()
assert old[:old.index('public static class GeneralUnitList')]==new[:new.index('public static class GeneralUnitList')]
assert 'var receipt=b.Rows.All(x=>x.Receipt.HasValue);' in old
assert 'b.Rows.Max(x=>x.Receipt!.Value)' in old
for fragment in ['if(rows.Length==0)return (noTradeEnd,"無取引・対象終了日");','if(row.Receipt is not DateOnly day){missing=true;continue;}',
 'if(day<row.Date||(priorReceipt.HasValue&&day<priorReceipt.Value))inconsistent=true;',
 'priorReceipt=day;', 'if(!missing&&!inconsistent&&priorReceipt.HasValue)return (priorReceipt.Value,"最終受渡日");',
 'missing&&inconsistent?"受渡未確認・受渡日不整合":missing?"受渡未確認":"受渡日不整合"',
 'return (rows.Max(row=>row.Date),"最終約定日（参考・"+reason+"）");','DisplayDate(b.Rows,snapshot.End)','var result=snapshot.Replay();',
 'VbaBasis.ClosingUnit(b.Quantity,b.YenCost,b.Rule)','if(b==null)return new GeneralUnitEntry']:
 assert fragment in new,fragment
assert 'public bool NeedsReceipt=>Profile is BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf or BasisProfile.NomuraSpecificShares;' in vba
assert 'if(rule.NeedsReceipt)' in vba and 't.Receipt>=t.Date' in vba
assert '.OrderBy(t=>t.Date).ThenBy(t=>t.Row).ToArray();' in calc
assert 'basis.Verify(computed,carry?.YenCost);' in work
assert 'GeneralUnitList.Build(snapshot).Chunk(5)' in report
assert all(t in fixture for t in ['saved.Replay()','GeneralUnitList.Build(saved)','ReferenceReports.BuildGeneralUnits(saved)','BasisYears.Summarize','same trade day reversed','missing with intervening reversed','empty general rows unchanged','BasisProfile.GeneralFund10000','reverseInput'])
# Separately derived all-pairs oracle vs sequential source-bound classifier.
stats={'empty':0,'receipt':0,'missing':0,'inconsistent':0,'both':0}
false_old=0;total=0;unchanged_valid=0;gap_conflicts=0
for n in range(5):
 for trade in combinations_with_replacement(range(4),n):
  for receipts in product([None,-1,0,1,2,3,4,5],repeat=n):
   prior=None;missing=False;bad=False
   for td,r in zip(trade,receipts):
    if r is None:missing=True;continue
    if r<td or prior is not None and r<prior:bad=True
    prior=r
   if not n:actual=(99,'empty')
   elif not missing and not bad:actual=(prior,'receipt')
   else:actual=(max(trade),'both' if missing and bad else 'missing' if missing else 'inconsistent')
   m=any(r is None for r in receipts)
   b=any(r is not None and r<td for td,r in zip(trade,receipts)) or any(receipts[i] is not None and receipts[j] is not None and receipts[j]<receipts[i] for i in range(n) for j in range(i+1,n))
   oracle=(99,'empty') if not n else (max(receipts),'receipt') if not m and not b else (trade[-1],'both' if m and b else 'missing' if m else 'inconsistent')
   assert actual==oracle,(trade,receipts,actual,oracle)
   if n and not m and b:false_old+=1
   if n and not m and not b:
    assert actual==(max(receipts),'receipt');unchanged_valid+=1
   if m and any(receipts[i] is not None and receipts[j] is not None and receipts[j]<receipts[i] and None in receipts[i+1:j] for i in range(n) for j in range(i+1,n)):
    assert actual[1]=='both';gap_conflicts+=1
   stats[actual[1]]+=1;total+=1
# Actual source only display scope changed: reproduce diff and verify cold apply.
raw=subprocess.run(['git','diff','--no-index','--','base/desktop','candidate/desktop'],cwd=root,capture_output=True)
assert raw.returncode==1
patch=raw.stdout.replace(b'a/base/desktop/',b'a/desktop/').replace(b'a/candidate/desktop/',b'a/desktop/').replace(b'b/candidate/desktop/',b'b/desktop/')
(root/'GENERAL_UNIT_DATE.patch').write_bytes(patch)
with tempfile.TemporaryDirectory(dir=root) as p:
 target=Path(p)/'tree';shutil.copytree(root/'base',target)
 subprocess.run(['git','apply','--check',str(root/'GENERAL_UNIT_DATE.patch')],cwd=target,check=True)
 subprocess.run(['git','apply',str(root/'GENERAL_UNIT_DATE.patch')],cwd=target,check=True)
 for f in (root/'candidate').rglob('*.cs'):assert f.read_bytes()==(target/f.relative_to(root/'candidate')).read_bytes()
def blob(b):return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
data={'fixed_parent':'56d757a24990432c2ba70f1e7c65dcdca28d859c','model_total':total,'labels':stats,'old_false_settlement_labels':false_old,'valid_unchanged':unchanged_valid,'known_reversal_across_missing_receipt':gap_conflicts,'new_false_settlement_labels':0,'patch_sha256':hashlib.sha256(patch).hexdigest(),'base_blobs':{str(f.relative_to(root/'base')):blob(f.read_bytes()) for f in (root/'base').rglob('*.cs')},'candidate_blobs':{str(f.relative_to(root/'candidate')):blob(f.read_bytes()) for f in (root/'candidate').rglob('*.cs')},'fixed_dependency_blobs':{f.name:blob(f.read_bytes()) for f in (root/'fixed').glob('*')},'csharp_fixture_cases_each_profile':14,'csharp':'NOT_RUN','windows':'NOT_RUN','independent':'NOT_RUN_BY_AUTHOR'}
(root/'AUTHOR.json').write_text(json.dumps(data,indent=2)+'\n')
print(json.dumps(data,indent=2))
