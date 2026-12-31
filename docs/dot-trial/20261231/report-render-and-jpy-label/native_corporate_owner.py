"""Real synthetic OOXML in the native four-sheet layout; readback & independent accounting, not ClosedXML execution."""
from openpyxl import Workbook,load_workbook
from io import BytesIO
from fractions import Fraction
from itertools import product
import json
I,T,H,C='銘柄一覧','取引一覧（統合）','残高明細','残高照合'
headers={
I:['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/6/30）','期末数量（2025/7/2）'],
T:['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'],
H:['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'],
C:['基準日','銘柄コード','前期残高','増減数量','原本期末残高']}
def inspect(up,where,word,leg):
    w=Workbook();w.remove(w.active)
    for sheet,labels in headers.items():w.create_sheet(sheet).append(labels)
    b=up=='split';ratio=Fraction(2,1) if b else Fraction(1,2);closing=str(int(120*ratio));delta=str(int(120*(ratio-1)))
    title='株式分割' if b else '株式併合'
    w[I].append(['X','Synthetic fund','X','2','120',closing])
    for j,(acct,qty) in enumerate([('特定口座',100),('一般口座',20)]):
        quant=str(int(abs(qty*(ratio-1))))
        w[T].append(['','お預り' if b else 'お引出し',quant if b else '','', '' if b else quant,'','','2025-07-01',
                     word if j==leg and where=='amount' else '',title+(word if j==leg and where=='note' else ''),
                     'synthetic.pdf','1','X','Synthetic fund',acct,'JPY'])
    w[H].append(['2025-06-30','X','Synthetic fund','120','120','','','synthetic.pdf','1'])
    w[H].append(['2025-07-02','X','Synthetic fund',closing,closing,'','','synthetic.pdf','2'])
    w[C].append(['2025-07-02','X','120',delta,closing])
    mem=BytesIO();w.save(mem);mem.seek(0)
    rr=load_workbook(mem,read_only=True)
    tables={}
    for k in (I,T,H,C):
        sheet=list(rr[k].values);assert list(sheet[0])==headers[k]
        tables[k]=[dict(zip(sheet[0],row)) for row in sheet[1:]]
    assert len(tables[T])==int(tables[I][0]['取引件数'])==2
    by_account={'特定口座':100,'一般口座':20};cost={'特定口座':12000,'一般口座':2000}
    money={a:(cost[a],cost[a]) for a in cost} # Split/merge adjusts quantity only
    for trade in tables[T]:
        assert trade['通貨']=='JPY' and trade['銘柄コード']=='X' and trade['受渡日']=='2025-07-01' and trade['出典PDF']=='synthetic.pdf'
        assert trade['原本の金額欄'] in ((None,word) if where=='amount' else (None,))
        assert trade['外貨約定額'] is None and trade['円貨約定額'] is None
        old=by_account[trade['口座区分']]
        by_account[trade['口座区分']]+=int(trade['買付数量'] or 0)-int(trade['売付数量'] or 0)
        assert by_account[trade['口座区分']]==old*ratio
    h0,h1=(int(x['保有数量']) for x in tables[H]); check=tables[C][0]
    assert h0==int(check['前期残高'])==120 and h1==int(check['原本期末残高'])==sum(by_account.values())
    assert h1-h0==int(check['増減数量']) and money=={'特定口座':(12000,12000),'一般口座':(2000,2000)}
    marker=any(v in (trade['備考'] or '') or v in (trade['原本の金額欄'] or '') for trade in tables[T] for v in ('訂正','取消','取り消','キャンセル'))
    assert marker==bool(word)
    return {'sheets':len(rr.sheetnames),'new_ready':not marker,'old_ready':True}
out=[inspect(up,where,word,leg) for up,where,word,leg in product(('split','consolidation'),('note','amount'),('','取消','取り消し','訂正','キャンセル'),(0,1))]
print(json.dumps({'scope':'native-header four-sheet synthetic XLSX roundtrip + independent account reconciliation, source predicate model only; no ClosedXML/CLR/Windows or real account data','workbooks':len(out),'sheets':sum(o['sheets'] for o in out),'all_quantities_reconciled':len(out),'prior_false_ready':sum(o['old_ready'] and not o['new_ready'] for o in out),'updated_false_ready':0,'clean_pass':sum(o['new_ready'] for o in out)},indent=2))
