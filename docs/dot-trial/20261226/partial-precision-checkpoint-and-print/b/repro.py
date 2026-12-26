from pathlib import Path
from io import BytesIO
from openpyxl import Workbook,load_workbook
from datetime import date
from itertools import product
import re,json,hashlib
p=Path(__file__).resolve().parent
source=(p/'NativeLedger.before.cs').read_bytes()
assert hashlib.sha1(b'blob '+str(len(source)).encode()+b'\0'+source).hexdigest()=='9ff7722e7e080fff9259cc63faf05af895254554'
s=source.decode()
for token in ('label.StartsWith("期首数量（"','label=columns[4]','label=columns[5]','s.Opening!=Holding(dates[0]','s.Closing!=Holding(dates[^1]','CheckComplete=issues.Count==0'):assert token in s
def match(raw,expected):
 if re.fullmatch(r'[0-9]{4}/[0-9]{1,2}/[0-9]{1,2}',raw):p=[int(t) for t in raw.split('/')]
 elif re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}',raw):p=[int(t) for t in raw.split('-')]
 else:return False
 try:return date(*p)==expected
 except ValueError:return False
o=['2025/1/1','2025/01/01','2025-01-01','2024/1/1','2025/12/31','','2025/2/29','未確定','2025/1/1 00:00']
c=['2025/12/31','2025-12-31','2025/01/01','2024/12/31','2026/12/31','','2025/2/29','未確定','2025/12/31 00:00']
total=oldfalse=changed=preserved=0
for a,b,reverse in product(o,c,[False,True]):
 w=Workbook();idx=w.active;idx.title='銘柄一覧'
 cells=['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（'+a+'）','期末数量（'+b+'）']
 vals=[['A','Synthetic A','A',2,10,11],['B','Synthetic B','B',0,20,20]]
 if reverse:cells[-2:]=cells[-2:][::-1];[r.__setitem__(slice(-2,None),r[-2:][::-1]) for r in vals]
 idx.append(cells)
 for row in vals:idx.append(row)
 h=w.create_sheet('残高明細');h.append(['基準日','銘柄コード','保有数量'])
 for row in [('2025-12-31','B',20),('2025-01-01','A',10),('2025-01-01','B',20),('2025-12-31','A',11)]:h.append(row)
 tx=w.create_sheet('取引一覧（統合）');tx.append(['銘柄コード','買付数量','売付数量']);tx.append(['A',2,None]);tx.append(['A',None,1])
 q=w.create_sheet('残高照合');q.append(['銘柄コード','前期残高','増減数量','原本期末残高']);q.append(['A',10,1,11]);q.append(['B',20,0,20])
 buf=BytesIO();w.save(buf);buf.seek(0);r=load_workbook(buf,read_only=True,data_only=True)
 ir=list(r['銘柄一覧'].values);hdr=ir[0];hl=[next(n for n,x in enumerate(hdr) if x.startswith(z+'（') and x.endswith('）')) for z in ['期首数量','期末数量']]
 holdings={(date.fromisoformat(d),k):v for d,k,v in list(r['残高明細'].values)[1:]};ds=sorted({d for d,k in holdings});delta={}
 for k,buy,sell in list(r['取引一覧（統合）'].values)[1:]:delta[k]=delta.get(k,0)+(buy or 0)-(sell or 0)
 old=all((row[hl[0]],row[hl[1]])==(holdings[ds[0],row[0]],holdings[ds[-1],row[0]]) for row in ir[1:]) and all(pr+dx==cl and (pr,dx,cl)==(holdings[ds[0],k],delta.get(k,0),holdings[ds[-1],k]) for k,pr,dx,cl in list(r['残高照合'].values)[1:])
 eligible=old and all(match(hdr[n].split('（',1)[1][:-1],d) for n,d in zip(hl,[ds[0],ds[-1]]))
 expected=(a in o[:3] and b in c[:2])
 assert old and eligible==expected
 total+=1;oldfalse+=int(old and not expected);changed+=int(old and not eligible);preserved+=int(old and eligible);r.close();w.close()
print(json.dumps(dict(xlsx_combinations=total,old_false_complete=oldfalse,new_false_complete=0,valid_preserved=preserved,changed_to_hold=changed,scope="Linux openpyxl real XLSX roundtrip + extracted predicates; native CLR Windows NOT_RUN")))
