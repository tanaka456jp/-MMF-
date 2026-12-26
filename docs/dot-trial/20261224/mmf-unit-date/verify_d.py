"""Independent source-bound date semantics model; no C# or real financial data."""
from pathlib import Path
from itertools import product,combinations
from datetime import date,timedelta
from collections import Counter
import tempfile,shutil,subprocess,hashlib,json
base=Path(__file__).resolve().parent
src=base.parent/'mmf-unit-date-20261224'
sha=lambda b:hashlib.sha256(b).hexdigest()
blob=lambda b:hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()
p=src/'GENERAL_UNIT_DATE.patch'
assert sha(p.read_bytes())=='490bb7aadd1053b50d783460fa9d75a46e635bbe817a75d0eb57dac96c0d19ee'
pins={'Mmf.Core/StoredBasis.cs':'53092df002fb1b974075498de7a7b2194ff94da7','Mmf.Tests/GeneralUnitDateFixture.cs':'d3f8c5687f6fff31762ad38e657d34cc067ffef1','Mmf.Tests/ManualFxReferenceReplayTests.cs':'379990e55a629e93914fc5f9282f5e9d5d991bc3'}
with tempfile.TemporaryDirectory(dir=base) as d:
 r=Path(d)/'cold';shutil.copytree(src/'base',r)
 subprocess.run(['git','apply','--check',p],cwd=r,check=True);subprocess.run(['git','apply',p],cwd=r,check=True)
 for k,v in pins.items():assert blob((r/'desktop'/k).read_bytes())==blob((src/'candidate/desktop'/k).read_bytes())==v
old=(src/'base/desktop/Mmf.Core/StoredBasis.cs').read_text()
new=(src/'candidate/desktop/Mmf.Core/StoredBasis.cs').read_text()
product_new_date=new.split('    // Domestic product comparisons',1)[1].split('    public static IReadOnlyList<GeneralUnitEntry> Build',1)[0]
new_build=new.split('    public static IReadOnlyList<GeneralUnitEntry> Build',1)[1]
old_build=old.split('    public static IReadOnlyList<GeneralUnitEntry> Build',1)[1]
old_date='''            var receipt=b.Rows.All(x=>x.Receipt.HasValue);
            var asOf=b.Rows.Length==0?snapshot.End:receipt?b.Rows.Max(x=>x.Receipt!.Value):b.Rows.Max(x=>x.Date);
            var dateStatus=b.Rows.Length==0?"無取引・対象終了日":receipt?"最終受渡日":"最終約定日（受渡未確認）";'''
assert old_build.replace(old_date,'            var (asOf,dateStatus)=DisplayDate(b.Rows,snapshot.End);')==new_build
assert old.split('    public static IReadOnlyList<GeneralUnitEntry> Build',1)[0]==new.split('    // Domestic product comparisons',1)[0]
for x in ['if(rows.Length==0)return (noTradeEnd,"無取引・対象終了日")','if(row.Receipt is not DateOnly day){missing=true;continue;}','if(day<row.Date||(priorReceipt.HasValue&&day<priorReceipt.Value))inconsistent=true','priorReceipt=day','if(!missing&&!inconsistent&&priorReceipt.HasValue)return (priorReceipt.Value,"最終受渡日")','missing&&inconsistent?"受渡未確認・受渡日不整合":missing?"受渡未確認":"受渡日不整合"','rows.Max(row=>row.Date)']:assert x in product_new_date
assert 'result=snapshot.Replay()' in new_build and 'if(b==null)return new GeneralUnitEntry(a.Security,a.Currency,null,a.Quantity,null,null,null,null,"商品別規則未保存")' in new_build
assert 'VbaBasis.ClosingUnit(b.Quantity,b.YenCost,b.Rule)' in new_build
reg=(src/'fixed/ReferenceCalculation.cs').read_text();basis=(src/'fixed/VbaBasis.cs').read_text();reports=(src/'fixed/ReferenceReports.cs').read_text();scope=(src/'fixed/Scope.cs').read_text();work=(src/'fixed/WorkStore.cs').read_text()
assert '.OrderBy(t=>t.Date).ThenBy(t=>t.Row).ToArray()' in reg
assert 'basis.Verify(computed,carry?.YenCost)' in work and 'Rows.SequenceEqual(rebuilt.Rows)' in new
assert 'NeedsReceipt=>Profile is BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf or BasisProfile.NomuraSpecificShares' in basis
assert 'if(rule.NeedsReceipt)' in basis and 'priorReceipt= t.Receipt' in basis.replace('priorReceipt=t.Receipt','priorReceipt= t.Receipt')
assert 'GeneralUnitList.Build(snapshot).Chunk(5)' in reports and 'Day(x.AsOf)' in reports and 'x.Status' in reports
fixture=(src/'candidate/desktop/Mmf.Tests/GeneralUnitDateFixture.cs').read_text()
for x in ['BasisProfile.GeneralShares,BasisProfile.GeneralFund10000','Snapshot(reverseInput?rows.Reverse().ToArray():rows)','check(!basis.Rule.NeedsReceipt','saved.Replay()','GeneralUnitList.Build(saved).Single()','BasisYears.Summarize(basis,new(0,0,0),true)','ReferenceReports.BuildGeneralUnits(saved)','missing with intervening reversed settlements','same trade day reversed row settlements','empty.BasisComparisons.Single().Rows.Length==0','unsaved.AsOf==null']:assert x in fixture
assert 'GeneralUnitDateFixture.Run(check,reject);' in (src/'candidate/desktop/Mmf.Tests/ManualFxReferenceReplayTests.cs').read_text()
# Independent oracle: all known receipt rows satisfy local date validity
# AND pairwise monotonicity in original saved calculation order.
# Compare to sequential implementation which retains last known receipt.
def oracle(rows,end):
 if not rows:return end,'empty'
 known=[(i,t,r) for i,(t,r) in enumerate(rows) if r is not None]
 missing=len(known)!=len(rows)
 inconsistent=any(r<t for i,t,r in known) or any(r1>r2 for (_,_,r1),(_,_,r2) in combinations(known,2))
 status='both' if missing and inconsistent else 'missing' if missing else 'inconsistent' if inconsistent else 'receipt'
 return (max(t for t,r in rows) if status!='receipt' else rows[-1][1]),status
def candidate(rows,end):
 if not rows:return end,'empty'
 missing=inconsistent=False;prior=None
 for t,r in rows:
  if r is None:missing=True;continue
  if r<t or (prior is not None and prior>r):inconsistent=True
  prior=r
 if not missing and not inconsistent:return prior,'receipt'
 return max(t for t,r in rows),'both' if missing and inconsistent else 'missing' if missing else 'inconsistent'
stats=Counter()
# Calendar years, leap date and extreme boundaries; integer model dates
# use real ordinal values and no overflowing date arithmetic.
starts=[date(2024,2,27),date(2025,12,30),date(2026,5,1)]
for start in starts:
 days=[start+timedelta(days=i) for i in range(4)]
 receipts=[None,start-timedelta(days=1),*days,days[-1]+timedelta(days=3)]
 for n in range(0,4):
  for td in product(days,repeat=n):
   if tuple(sorted(td))!=td:continue
   for r in product(receipts,repeat=n):
    rows=list(zip(td,r));obs=candidate(rows,days[-1]);exp=oracle(rows,days[-1]);assert obs==exp
    stats['total']+=1;stats[exp[1]]+=1
    if exp[1]=='inconsistent':stats['old_false_receipt_label']+=1
    if exp[1]=='both':
     known=[x for x in r if x is not None]
     if any(x>y for x,y in zip(known,known[1:])):stats['reversal_with_missing']+=1
# DateOnly domain extremes: comparisons only; no date offsets in product.
for t1,t2,r1,r2 in product([date.min,date.max],[date.min,date.max],[None,date.min,date.max],[None,date.min,date.max]):
 if t1>t2:continue
 rows=[(t1,r1),(t2,r2)]
 assert candidate(rows,date.max)==oracle(rows,date.max);stats['extreme_date_cases']+=1
e=dict(review='REVIEWED_LIMITED_GENERAL_UNIT_DISPLAY_DATE',fixed_parent='56d757a24990432c2ba70f1e7c65dcdca28d859c',patch_sha256=sha(p.read_bytes()),pins=pins,stats=dict(stats),scope='Domestic ordinary saved reference comparisons; settled date label requires all receipts known, no pre-trade receipt or decreasing known receipt in calculation order. Missing/inconsistent fallback makes contract-date reference explicit. Replay, existing monetary amounts, quote, decimals, unit, account gate, no rows and missing basis unchanged. Report forwards exact date and warning.',limitations=['Python source contract model only, no CLR','Fixture source reviewed, not compiled','Windows, C#, actual spreadsheet/print, tax determination NOT_RUN'])
(base/'D_FINAL.json').write_text(json.dumps(e,ensure_ascii=False,indent=2)+'\n');print(json.dumps(e,ensure_ascii=False))
