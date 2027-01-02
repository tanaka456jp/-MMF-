"""Exact bounded rounded-report input predicate model, not CLR or native report."""
from decimal import Decimal as D, ROUND_HALF_UP
from itertools import product
from collections import Counter
from pathlib import Path
import json,openpyxl
root=Path(__file__).resolve().parent
for lane in ('dedicated','formal'):
 s=(root/lane/'desktop/Mmf.Core/ReferenceReports.cs').read_text()
 o=(root/'old'/lane/'ReferenceReports.cs').read_text()
 fx=(root/lane/'desktop/Mmf.Core/Fx.cs').read_text()
 assert 'trade.ForeignAmount<=0' in fx and 'trade.Rate is <=0' in fx and 'trade.Currency=="JPY"' in fx
 assert 't.ForeignAmount<=0||t.Rate is <=0' in s and 't.ForeignAmount<=0||t.Rate is <=0' not in o
counts=Counter();rows=[]
for currency,amount,rate,yen,before,explicit,require in product(
 ('USD','AUD','JPY'),map(D,['-1','0','1','1.01','152']),
 (None,D(-1),D(0),D(1),D(149),D(150)),
 (None,D(-1),D(0),D(152)),(None,D('151.5'),D(152),D('99.5')),
 (False,True),(False,True)):
 if explicit != (yen is not None):continue
 final=D(152)
 # Fixed internally coherent buy quantity100, result balance/yen/final unit
 # valid. Only prior observable yen/rounding and known VBA inputs modeled.
 orig=yen if yen is not None else amount if currency=='JPY' else None
 old=(orig is None or orig==final)
 if before is not None:
  old=old and orig is None and before>0 and before!=before.to_integral_value() and before.quantize(D('1'),rounding=ROUND_HALF_UP)==final
 # General foreign RequireVbaEvidence known rounding is nearest (always here).
 source_ok=amount>0 and (rate is None or rate>0) and not(currency=='JPY' and yen is None and rate is not None)
 new=old and source_ok
 classification='false_admit_rejected' if old and not new else ('valid_preserved' if new else 'prior_hold_preserved')
 counts[classification]+=1
 rows.append({'currency':currency,'source_amount':str(amount),'stored_rate':str(rate),'original_yen':str(yen),'raw':str(before),
              'require_vba':require,'old':old,'new':new,'source_input_preconditions':source_ok,'classification':classification})
# Distinct real synthetic physical workbook illustration (not product rendering).
wb=openpyxl.Workbook();ws=wb.active;ws.append(['Currency','Original amount','Recorded rate','Recorded yen','Before round','Old model','New model'])
for r in [x for x in rows if x['old'] and not x['new']][:24]+[x for x in rows if x['new']][:12]:
 ws.append([r['currency'],r['source_amount'],r['stored_rate'],r['original_yen'],r['raw'],r['old'],r['new']])
out=root/'synthetic-fx-source-model.xlsx';wb.save(out);wb.close()
read=openpyxl.load_workbook(out,read_only=True);assert read.active.max_row==37;read.close()
import hashlib
print(json.dumps({'scope':'Exact source predicate model on coherent buy-chain metadata and synthetic openpyxl illustration; native C#/Windows/real report NOT_RUN','cases':len(rows),'counts':counts,'workbook_sha256':hashlib.sha256(out.read_bytes()).hexdigest(),'rows':rows},ensure_ascii=False,indent=2))
