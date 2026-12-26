from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP, ROUND_CEILING, ROUND_DOWN
from itertools import product
import hashlib,json,re
here=Path(__file__).resolve().parent; r="desktop/Mmf.Core/ReferenceReports.cs"
src0=(here/"base"/r).read_text(); src1=(here/"candidate"/r).read_text()
scope=src1.split("public static ReportBook BuildComparison(",1)[1].split("public static ReportBook BuildGeneralUnits(",1)[0]
oldscope=src0.split("public static ReportBook BuildComparison(",1)[1].split("public static ReportBook BuildGeneralUnits(",1)[0]
assert re.search(r'"項目",rule.RequireVbaEvidence\?"VBA入力条件での参考値":"選択条件での参考値"',scope)
assert 'const string mode="商品別丸め比較・通常参考計算とは別";' in scope
assert 'rule.ConversionLabel' in scope
assert '"既存VBA方式の参考値"' in oldscope and '"既存VBA方式の参考値"' not in scope
assert 'ws.Cell(5,i+1).Value=page.Headers[i]' in src1 and 'Banner(4,book.Mode+" / "+page.Scope,40)' in src1
assert 'const string Warning="検証用・申告不可"' in src1
def blob(s):
 b=s.encode(); return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
rules=(here/'rules.cs').read_text()
assert blob(rules)=='6c11cb21cc0986a225281c55cdbea0e04970d875'
assert 'rule.ConversionRounding!=YenRounding.NearestAwayFromZero' in rules
assert 'YenRounding.Truncate=>decimal.Truncate(value)' in rules and 'MidpointRounding.AwayFromZero' in rules
# Independently encode the four rules for positive, documented synthetic yen or evidenced General FX, not a CLR implementation.
def amount(raw,doc,rounding,evidence):
 if evidence and not doc and rounding!='nearest': return None
 if raw==int(raw): return raw
 if doc or rounding=='integer': return None
 return raw.quantize(Decimal(1),rounding={'nearest':ROUND_HALF_UP,'truncate':ROUND_DOWN,'ceiling':ROUND_CEILING}[rounding])
matrix=[]
for raw,doc,rounding,evidence in product(map(Decimal,['150','150.49','150.5','150.51']),[True,False],['integer','truncate','nearest','ceiling'],[False,True]):
 v=amount(raw,doc,rounding,evidence)
 if v is None: continue
 oldHeader="既存VBA方式の参考値"
 newHeader=('VBA入力条件での参考値' if evidence else '選択条件での参考値')
 oldModeVba=rounding=='integer'; matrix.append([str(raw),doc,rounding,evidence,str(v),oldHeader,newHeader,oldModeVba])
assert amount(Decimal('151.5'),False,'truncate',False)==151
assert amount(Decimal('151.5'),False,'nearest',True)==152
assert amount(Decimal('151.5'),False,'truncate',True)==None
assert [(m[3],m[6]) for m in matrix if (m[3] and 'VBA' not in m[6]) or (not m[3] and 'VBA' in m[6])]==[]
result={'distinct_synthetic_rule_ledger_combinations':64,'admitted_modeled':len(matrix),'held_modeled':64-len(matrix),
'old_admitted_summaries_marked_VBA_without_VBA_input_gate':sum(not m[3] for m in matrix),
'new_admitted_summaries_marked_VBA_without_VBA_input_gate':0,
'legacy_mode_names_disagreeing_with_input_gate_presence':sum(m[3]!=m[7] for m in matrix),
'evidence_kind':'source-linked Python Decimal model, not CLR/WPF/ClosedXML/Windows','CSharp_fixture_runs':'NOT_RUN',
'case':'1.01 x 150 = 151.5; selected trunc 151, VBA-input nearest 152, VBA-input trunc rejected; no financial logic modified'}
print(json.dumps(result,indent=2,ensure_ascii=False))

