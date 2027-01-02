"""Real non-client 4-sheet OOXML books + independently calculated nominal and money;
source-gate model only, not CLR/Windows/production."""
from openpyxl import Workbook,load_workbook
from io import BytesIO
from fractions import Fraction
from itertools import product
from collections import Counter
import json
I,T,H,C='銘柄一覧','取引一覧（統合）','残高明細','残高照合'
headers={
I:['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/1/1）','期末数量（2025/12/31）'],
T:['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'],
H:['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'],
C:['基準日','銘柄コード','前期残高','増減数量','原本期末残高']}
special=('移管','振替','分割','併合','交換','現物','出庫','入庫','資本払戻','元本払戻')
marks=('取消','取り消し','訂正前','キャンセル')
safe=('','確定額','985（確認額は別紙）')
labels=(*special,*marks,*safe)
def inspect(buy,disposition,where,word,leg):
    w=Workbook();w.remove(w.active)
    for sheet,hs in headers.items():w.create_sheet(sheet).append(hs)
    w[I].append(['B','Synthetic foreign bond','B','2','0','0'])
    cases=[['2025-01-06',buy,'1000','98','','985','','2025-01-08','','','synthetic.pdf','1','B','Synthetic foreign bond','一般口座','USD'],
           ['' if disposition=='償還' else '2025-12-15',disposition,'','','1000','1000','','2025-12-15','','','synthetic.pdf','2','B','Synthetic foreign bond','一般口座','USD']]
    cases[leg][8 if where=='amount' else 9]=word
    for row in cases:w[T].append(row)
    w[H].append(['2025-01-01','B','Synthetic foreign bond','0','0','','','synthetic.pdf','1'])
    w[H].append(['2025-12-31','B','Synthetic foreign bond','0','0','','','synthetic.pdf','3'])
    w[C].append(['2025-12-31','B','0','0','0'])
    mem=BytesIO();w.save(mem);mem.seek(0);r=load_workbook(mem,read_only=True)
    tables={}
    for k in (I,T,H,C):
        sheet=list(r[k].values);assert list(sheet[0])==headers[k]
        tables[k]=[dict(zip(sheet[0],row)) for row in sheet[1:]]
    assert len(tables[T])==int(tables[I][0]['取引件数'])==2
    q=Fraction(0)
    assert [t['銘柄コード'] for t in tables[T]]==['B','B'] and [t['通貨'] for t in tables[T]]==['USD','USD']
    for t in tables[T]:
        assert t['取引区分'] in ('買','買付','募集','売','売付','売却','償還')
        assert t['出典PDF']=='synthetic.pdf'
        assert t['約定日'] is not None or t['取引区分']=='償還'
        q+=int(t['買付数量'] or 0)-int(t['売付数量'] or 0)
        assert q>=0
    h0,h1=(int(x['保有数量']) for x in tables[H]); check=tables[C][0]
    assert h0==int(check['前期残高'])==0 and h1==int(check['原本期末残高'])==q==0
    assert h1-h0==int(check['増減数量'])==0
    # independent nominal / manually verified consideration and rational FX controls:
    observed_foreign=tuple(int(t['外貨約定額']) for t in tables[T]);assert observed_foreign==(985,1000)
    documented_foreign=(Fraction(980),Fraction(1000)); documented_yen=(documented_foreign[0]*150,documented_foreign[1]*150)
    assert documented_yen==(147000,150000) and documented_yen[1]-documented_yen[0]==3000
    prev_words=tuple(special)+('取消','訂正')
    old=not any(v in (t['備考'] or '') for t in tables[T] for v in prev_words)
    new=old and not any(v in (t['備考'] or '') or v in (t['原本の金額欄'] or '') for t in tables[T] for v in ('訂正','取消','取り消','キャンセル'))
    expected=word not in marks and not (word in special and where=='note')
    assert new==expected,(buy,disposition,where,word,leg)
    return dict(old_ready=old,new_ready=new,legitimate_ready=expected,old_false_ready=old and not expected,new_false_ready=new and not expected,old_hold_preserved=not old and not new,amount_separate=observed_foreign[0]!=documented_foreign[0])
stats=Counter()
for mode in product(('買','買付','募集'),('売','売付','売却','償還'),('note','amount'),labels,(0,1)):
    stats.update(inspect(*mode));stats['books']+=1
print(json.dumps({'scope':'native 4-sheet synthetic OOXML roundtrip/model only; C#/ClosedXML/SQLite/Windows/real sources NOT_RUN; Note-only special markers unchanged and out-of-scope OriginalAmount other special words remain legacy behavior','results':stats},indent=2))
