"""Synthetic actual XLSX roundtrip; source-projection oracle, NOT C#/Windows execution."""
import hashlib
import json
from pathlib import Path
from fractions import Fraction
from datetime import date, timedelta
from itertools import product
from tempfile import TemporaryDirectory
from openpyxl import Workbook, load_workbook

here = Path(__file__).parent
def blob(path):
    data = path.read_bytes()
    return hashlib.sha1(b"blob " + str(len(data)).encode() + b"\0" + data).hexdigest()

assert blob(here/'baseline'/'BondPreparation.cs')=='e6537c35af1b54ea363c0b5e76cfe12ade3b7676'
assert blob(here/'baseline'/'LocalAcceptance.cs')=='178cba621d7ced6c5f50e3b1795121a995090180'
assert blob(here/'candidate'/'BondPreparation.cs')=='36c461eacb311ccf1b1b1d814ed8af022bdf07e9'
assert blob(here/'candidate'/'LocalAcceptance.cs')=='f9483b05193c5df1c1c22057368cde2fb123da74'
old=(here/'baseline'/'BondPreparation.cs').read_text()
new=(here/'candidate'/'BondPreparation.cs').read_text()
assert 'Receipt=' not in old and 'Receipt=receiptBound?settlement:null' in new
assert '=>PrepareCore(p,code,amounts,confirmed,true)' in new
assert '=>PrepareCore(p,basis.Code,basis.Amounts,true,basis.ReceiptBound)' in new
assert 'var rebuilt=Rebuild(basis.Source,basis)' in new
assert 'if(facts)rebuilt=BondPreparation.Rebuild(actual.Native!,bond);' in (here/'candidate'/'LocalAcceptance.cs').read_text()
assert 'settlement<=dates[0] || settlement>dates[^1]' in old and 'settlement<=dates[0] || settlement>dates[^1]' in new

H=['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨']
from_day=date(2025,1,1)
thru=date(2025,12,31)
buy=date(2025,1,6)
sale=date(2025,9,1)
redemption_day=date(2025,12,17)
currencies=['USD','CAD','AUD','GBP','NZD']
modes=['normal','same_day','later_receipt','missing','before_trade','after_period','wrong_confirmed_date']
def asdate(s): return None if not s else date.fromisoformat(s)

def make(dest,currency,is_redemption,mode,swap):
    wb=Workbook(); wb.remove(wb.active)
    w=wb.create_sheet('銘柄一覧')
    w.append(['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/1/1）','期末数量（2025/12/31）'])
    w.append(['SYN-B','Synthetic bond','B','4','0','1500'])
    w=wb.create_sheet('取引一覧（統合）');w.append(H)
    receipt={'normal':'2025-01-08','same_day':'2025-01-06','later_receipt':'2025-01-09','missing':None,
             'before_trade':'2025-01-05','after_period':'2026-01-01','wrong_confirmed_date':'2025-01-08'}[mode]
    accounts=['一般口座','特定口座'] if not swap else ['特定口座','一般口座']
    for r in [
        ['2025-01-06','募集','1000','98',None,'985','149001',receipt,None,None,'synthetic.pdf','1','SYN-B','Synthetic bond',accounts[0],currency],
        ['2025-02-03','買付','2000','99',None,'1985','301001','2025-02-05',None,None,'synthetic.pdf','2','SYN-B','Synthetic bond',accounts[1],currency],
        ['2025-09-01','売',None,None,'500','510','77501','2025-09-03',None,None,'synthetic.pdf','3','SYN-B','Synthetic bond',accounts[0],currency],
        [None if is_redemption else '2025-12-15','償還' if is_redemption else '売却',None,None,'1000','1000','152000','2025-12-17',None,None,'synthetic.pdf','4','SYN-B','Synthetic bond',accounts[1],currency]
    ]:w.append(r)
    w=wb.create_sheet('残高明細')
    w.append(['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'])
    w.append(['2025-01-01','SYN-B','Synthetic bond','0','0',None,None,'synthetic.pdf','10'])
    w.append(['2025-12-31','SYN-B','Synthetic bond','1500','1500',None,None,'synthetic.pdf','11'])
    w=wb.create_sheet('残高照合')
    w.append(['基準日','銘柄コード','前期残高','増減数量','原本期末残高'])
    w.append(['2025-12-31','SYN-B','0','1500','1500'])
    wb.save(dest);wb.close()

def read(dest):
    with dest.open('rb') as source:
        wb=load_workbook(source,read_only=True)
        rows=list(wb['取引一覧（統合）'].values)
        holdings=list(wb['残高明細'].values)
        check=list(wb['残高照合'].values)[1]
        wb.close()
    assert list(rows[0][:16])==H
    assert int(holdings[1][3])==int(check[2])==0
    assert int(holdings[2][3])==int(check[4])==1500
    facts=[]
    for i,r in enumerate(rows[1:],2):
        facts.append(dict(row=i,account=r[14],currency=r[15],trade=asdate(r[0]),receipt=asdate(r[7]),kind=r[1],
                          qty=Fraction(r[2] or r[4]),raw_foreign=Fraction(r[5]),raw_yen=Fraction(r[6])))
    assert sum((-row['qty'] if row['kind'] in ('売','売却','償還') else row['qty']) for row in facts)==int(check[3])
    return facts

def project(facts,confirm,receipt_bound):
    result=[]
    for f,(day,foreign,yen) in zip(facts,confirm):
        if (f['receipt'] is None or not from_day < f['receipt'] <= thru or day <= from_day or day>f['receipt'] or
            (f['trade'] is not None and f['trade']!=day) or (f['trade'] is None and (f['kind']!='償還' or day!=f['receipt']))):
            return None
        result.append((f['row'],f['account'],f['currency'],day,f['receipt'] if receipt_bound else None,
                       f['kind'],f['qty'],Fraction(foreign),Fraction(yen)))
    return tuple(result)

def independent_account_oracle(events):
    out={}
    for _,account,_,_,_,kind,qty,f,y in events:
        q,fc,yc,sc,g=out.get(account,(Fraction(0),)*5)
        if kind in ('売','売却','償還'):
            assert q>=qty
            sold=yc*qty/q
            remaining=(q-qty,fc*(q-qty)/q,yc-sold,sc+sold,g+y-sold)
        else:remaining=(q+qty,fc+f,yc+y,sc,g)
        out[account]=remaining
    return out

def report(events):
    return [(row, str(day), str(receipt) if receipt is not None else '—')
            for row,account,currency,day,receipt,kind,qty,f,y in events]

stats={'workbooks':0,'valid_workbooks':0,'rejected_both':0,'original_receipts_restored':0,
       'legacy_receipts_unchanged':0,'per_account_basis_exactly_unchanged':0,'ordinary_date_controls_unchanged':0,
       'new_receipt_tamper_rejected':0,'legacy_fabricated_receipt_rejected':0,
       'new_marker_mismatch_rejected':0,'changed_source_old_and_new':0}
with TemporaryDirectory() as tmp:
    for currency,redemption,mode,swap in product(currencies,[False,True],modes,[False,True]):
        dest=Path(tmp)/'witness.xlsx';make(dest,currency,redemption,mode,swap);facts=read(dest)
        stats['workbooks']+=1
        confirmation=[(buy if mode!='wrong_confirmed_date' else buy+timedelta(days=1),980,147000),
                      (date(2025,2,3),1980,297000),(sale,510,76500),
                      (redemption_day if redemption else date(2025,12,15),1000,150000)]
        old_events=project(facts,confirmation,False);new_events=project(facts,confirmation,True)
        if mode in ('missing','before_trade','after_period','wrong_confirmed_date'):
            assert old_events is None and new_events is None
            stats['rejected_both']+=1;continue
        stats['valid_workbooks']+=1
        assert old_events and new_events
        expected=[f['receipt'].isoformat() for f in facts]
        assert [a[2] for a in report(new_events)]==expected
        assert [a[2] for a in report(old_events)]==['—']*4
        stats['original_receipts_restored']+=4
        restored_legacy=project(facts,confirmation,False)
        assert restored_legacy==old_events
        stats['legacy_receipts_unchanged']+=4
        # Strip only receipt to compare entire original projection, independent of the
        # two account basis oracle. The original booked trade/FX input dates remain.
        assert [e[:4]+e[5:] for e in old_events]==[e[:4]+e[5:] for e in new_events]
        stats['ordinary_date_controls_unchanged']+=4
        old_basis=independent_account_oracle(old_events)
        new_basis=independent_account_oracle(new_events)
        assert old_basis==new_basis
        expected_first=(500,490,73500,73500,3000);expected_second=(1000,990,148500,148500,1500)
        assert old_basis[old_events[0][1]]==expected_first and old_basis[old_events[1][1]]==expected_second
        stats['per_account_basis_exactly_unchanged']+=2
        for i,event in enumerate(new_events):
            for replacement in (None,event[4]+timedelta(days=1),event[4]-timedelta(days=1)):
                altered=list(new_events);altered[i]=event[:4]+(replacement,)+event[5:]
                assert tuple(altered)!=project(facts,confirmation,True)
                stats['new_receipt_tamper_rejected']+=1
            fabricated=list(old_events);fabricated[i]=event
            assert tuple(fabricated)!=restored_legacy
            stats['legacy_fabricated_receipt_rejected']+=1
        assert old_events!=project(facts,confirmation,True) and new_events!=project(facts,confirmation,False)
        stats['new_marker_mismatch_rejected']+=2
        # Original verification compares full source facts before replay, not
        # merely the projected legacy row. A changed but still valid original
        # settlement is a mismatch for either history mode.
        changed=[dict(f) for f in facts];changed[0]['receipt']+=timedelta(days=1)
        assert facts!=changed
        stats['changed_source_old_and_new']+=2
print(json.dumps(stats,indent=2))
