import itertools,json,collections
from fractions import Fraction as F
from pathlib import Path
r=Path(__file__).resolve().parent;p=r.parent/'mmf-jan2-2005-c'
for lane in ('dedicated','formal'):
 source=(p/lane/'desktop/Mmf.Core/ReferenceReports.cs').read_text()
 assert 'if(t.ForeignAmount<=0||t.Rate is <=0||' in source and '(t.Currency=="JPY"&&t.Yen==null&&t.Rate!=null)' in source
def old_gate(cur,foreign,rate,explicit,yen):
 prior_explicit=explicit if explicit is not None else foreign if cur=='JPY' else None
 return yen>0 and (prior_explicit is None or prior_explicit==yen)
def gate(cur,foreign,rate,explicit,yen):
 return old_gate(cur,foreign,rate,explicit,yen) and foreign>0 and (rate is None or rate>0) and not(cur=='JPY' and explicit is None and rate is not None)
def producer_possible(cur,foreign,rate,explicit,yen):
 # Given already independently known matched resolution and explicit or actual positive rate.
 if yen<=0 or foreign<=0 or (rate is not None and rate<=0):return False
 if explicit is not None:return explicit==yen
 if cur=='JPY':return rate is None and foreign==yen
 # A valid positive specified rate may override the stored rate; no reconstruction.
 return True
rows=[]
for cur,foreign,rate,explicit,yen in itertools.product(('JPY','USD','CAD','AUD','GBP','NZD'),map(F,('-23','0','0.1','25','1000')),(None,F(0),F(-1),F('0.01'),F('150')),(None,F(-5),F(0),F(25),F(1000)),map(F,('25','1000','0'))):
 old=old_gate(cur,foreign,rate,explicit,yen);new=gate(cur,foreign,rate,explicit,yen)
 assert new==producer_possible(cur,foreign,rate,explicit,yen)
 rows.append(dict(currency=cur,foreign=str(foreign),rate=str(rate),explicit=str(explicit),yen=str(yen),old=old,new=new))
(r/'c_comparison_inputs_independent.json').write_text(json.dumps(rows));print(len(rows),collections.Counter((x['old'],x['new'])for x in rows))
