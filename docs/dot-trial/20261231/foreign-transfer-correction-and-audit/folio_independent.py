"""Fictional cutoff locator review: native-format OOXML round-trip plus SQLite page-identity oracle. No customer data."""
from datetime import date,timedelta
from decimal import Decimal
from io import BytesIO
from itertools import product
from pathlib import Path
import json, re, sqlite3, unicodedata
from openpyxl import Workbook,load_workbook

def key(s):
    return ' '.join(unicodedata.normalize('NFKC',str(s)).strip().upper().split())
def doc(s): return '/'.join(v.strip() for v in key(s).split('/'))
def folio(s):
    s=str(s)
    # Width-equivalent digits, P/dot and ordinary/full-width space only.
    if any(c not in '0123456789０１２３４５６７８９PpＰｐ.． 　' for c in s): return None
    m=re.fullmatch(r'(?:P\.? *)?([0-9]{1,32})',key(s))
    if not m or int(m[1])==0: return None
    return m[1].lstrip('0')
def rawcheck(obs):
    keys=[(key(d),key(p)) for d,p in obs]
    return len(set(keys))==len(keys)
def gate(obs):
    keys=[(doc(d),folio(p)) for d,p in obs]
    return all(k[1] is not None for k in keys) and len(set(keys))==len(keys)
db=sqlite3.connect(':memory:')
db.execute('CREATE TABLE actual_page (source_id INTEGER, folio INTEGER, PRIMARY KEY(source_id,folio))')
def specimen_expect(*identities):
    db.execute('DELETE FROM actual_page')
    try: db.executemany('INSERT INTO actual_page VALUES (?,?)',identities)
    except sqlite3.IntegrityError: return False
    return True
def save_read(facts, is_prior, is_bond):
    # Construct a native-format ledger, including original amounts and period-index captions.
    wb=Workbook(); idx=wb.active;idx.title='銘柄一覧'
    target='SYN-Q'; name='架空社債' if is_bond else '架空株式'; k=100 if is_bond else 1
    first,last=facts[0][0],facts[-1][0]
    def caption(day):return day.isoformat()
    idx.append(['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（'+caption(first)+'）','期末数量（'+caption(last)+'）'])
    idx.append([target,name,'SYN',0 if is_prior else 1,facts[0][1]*k,facts[-1][1]*k])
    tr=wb.create_sheet('取引一覧（統合）')
    tr.append('約定日 取引区分 買付数量 買付単価 売付数量 外貨約定額 円貨約定額 受渡日 原本の金額欄 備考 出典PDF PDF頁 銘柄コード 銘柄名 口座区分 通貨'.split())
    if not is_prior: tr.append([(first+timedelta(1)).isoformat(),'買付',2*k,10,None,20,2000,(last-timedelta(1)).isoformat(),None,None,'取引PDF','33',target,name,'一般口座','USD'])
    h=wb.create_sheet('残高明細'); h.append('基準日 銘柄コード 銘柄名 保有数量 原本数量 原本銘柄名 原本記載（参考） 出典PDF PDF頁'.split())
    c=wb.create_sheet('残高照合');c.append('基準日 銘柄コード 前期残高 増減数量 原本期末残高'.split())
    for i,(day,qty,d,p) in enumerate(facts):
        orig=('額面 USD '+str(qty*k)) if is_bond else str(qty)+' 株'
        h.append([day.isoformat(),target,name,qty*k,orig,name,'',d,p])
        if i:c.append([day.isoformat(),target,facts[i-1][1]*k,(qty-facts[i-1][1])*k,qty*k])
    bio=BytesIO();wb.save(bio);bio.seek(0)
    wb2=load_workbook(bio,read_only=True,data_only=False)
    out=list(wb2['残高明細'].values)[1:]; cr=list(wb2['残高照合'].values)[1:]
    assert all(a[1]==target and a[8] is not None for a in out)
    assert all(a[2]+a[3]==a[4] for a in cr)
    assert len(list(wb2['取引一覧（統合）'].values))-1==(0 if is_prior else 1)
    assert len(out)==len(facts) and all(out[i][3]==n[1]*k for i,n in enumerate(facts))
    wb2.close()
    return out
D=date(2026,2,1)
counts={'workbooks':0,'ooxml_cases':0,'old_false_ready':0,'new_false_ready':0,'true_ready':0,'literal_duplicates':0}
for bond,slot,ctor,actual_doc,physical in product([False,True],[0,1,2],['{}','p{}','P.00{}','p. 00{}','Ｐ．０{}'],[1,2],[7,10,11,19]):
    b=[(D,12,'Synthetic/Statement',7),(D+timedelta(6),12,'Synthetic/Statement',10),(D+timedelta(9),12,'Synthetic/Statement',11)]
    idlist=[(1,7),(1,10),(1,11)]
    # slot chooses one of three prior labels whose (case, zeroes, width) may be reused at closing.
    # distinct cases preserve unrelated prior entries; also exercise endpoint equality and period exclusion.
    pfolio=physical
    source='Synthetic/Statement' if actual_doc==1 else 'Different PDF'
    if slot==1 and actual_doc==1:source='synthetic/statement'
    if slot==2 and actual_doc==1:source='Ｓｙｎｔｈｅｔｉｃ／Ｓｔａｔｅｍｅｎｔ'
    ordinary=[b[-1],(D+timedelta(17),14,source,ctor.format(pfolio))]
    before,after=save_read(b,True,bond),save_read(ordinary,False,bond)
    assert before[-1]==after[0]
    pages=[(h[7],h[8]) for h in before+after[1:]]
    expect=specimen_expect(*(idlist+[(actual_doc,pfolio)]));old=rawcheck(pages);new=gate(pages)
    counts['workbooks']+=2;counts['ooxml_cases']+=1
    counts['old_false_ready']+=old and not expect;counts['new_false_ready']+=new and not expect
    counts['true_ready']+=expect;counts['literal_duplicates']+=not old and not expect
    assert new==expect and (not expect or old)
print('native_four_sheet_workbook_model',json.dumps(counts,sort_keys=True))
# Independent combinatorics; assign physical identities first, only then generate display labels.
m={'cases':0,'old_false_ready':0,'correct_ready':0,'correct_hold':0}
for n,mn,d1,d2,tagA,tagB in product([1,2,11,101],[1,2,11,101],[1,2],[1,2],range(8),range(8)):
    def represent(n,tag):
        return [str(n),'P'+str(n),'p.'+str(n),'00'+str(n),'P. 000'+str(n),'Ｐ．'+str(n),str(n).translate(str.maketrans('0123456789','０１２３４５６７８９')),'P '+str(n)][tag]
    obs=[('PDF '+str(d1),represent(n,tagA)),('PDF '+str(d2),represent(mn,tagB))]
    truth=specimen_expect((d1,n),(d2,mn))
    assert gate(obs)==truth
    m['cases']+=1;m['old_false_ready']+=rawcheck(obs) and not truth;m['correct_ready']+=truth;m['correct_hold']+=not truth
print('identified_originals_model',json.dumps(m,sort_keys=True))
opaque=['0','000','P.00','i','P.I','10/20','p1[1]','封面','１０ の１','1,001','+1','3'*33,'p.\u200b7','七']
assert all(folio(p) is None for p in opaque)
print('opaque_or_zero_fail_closed',len(opaque))

wide='０１２３４５６７８９'
symbols=['①','⑫','²','₇','𝟟','⑦','７\uFE0F','１\u2060','ℙ.10','㈠','P․7','P．\u00a07']
for text in symbols: assert folio(text) is None
for num in [1,10,99,1357924,10**31+1]:
    for mark in ['','p','P.','ｐ．　']:
        assert folio(mark+str(num))==str(num)
    assert folio(str(num).translate(str.maketrans('0123456789',wide)))==str(num)
for s in ['P.'+'0'*32+'1','P.'+'1'*33]:assert folio(s) is None
assert gate([('root / x','1'),('root/x','2')]) and not gate([('root / x','p.01'),('root/x','1')])
assert gate([('root/x2','1'),('root/x','1')])
print('V2 raw symbol block',len(symbols),'numeric/width controls',25,'precision bounds',2,'separator docs',3)

