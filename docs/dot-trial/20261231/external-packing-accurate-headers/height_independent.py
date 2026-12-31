"""Independent row height model including C# UTF-16 width, with fictional data."""
import json
import itertools

def units(s):
    return sum(1 if u<128 else 2 for u in (int.from_bytes(s.encode('utf-16-le')[i:i+2],'little') for i in range(0,len(s.encode('utf-16-le')),2)))
def lines(s,w,font=11):
    chars=max(4,int(w*.72*10/font))
    return sum(max(1,(units(line)+chars-1)//chars) for line in s.replace('\r\n','\n').replace('\r','\n').split('\n'))
def height(s,w,font=11,minimum=76):
    return max(minimum,lines(s,w,font)*(font+5)+10)
def row_height(r):
    return max(height(s,w) for s,w in zip(r,(22,23,27,24)))
def fixtures(amt='12',cost='1,800',foreign='12',unit='150',sequence=77,ev='確認A',cc='相手側A',external=True):
    if external:
        first=f'2026-01-13\n外部入庫 / 一般口座\n数量 {amt}\n行 {sequence}'
        evidence='引継簿価・為替再換算なし\n原本 A / row '+str(sequence)+'\n取得費：'+ev+'\n相手側：'+cc
    else:
        first=f'2026-01-13\n買付 / 一般口座\n数量 {amt}\n行 {sequence}'
        evidence=f'合成原本A / page 1 / row {sequence}\nTTM 150\n{ev}'
    balance='\n'.join([f'一般 {amt} / {cost}',f'外貨簿価 {foreign}',f'一般円単価 {unit}','特定 0 / 0','外貨簿価 0','特定円単価 —','売却取得費 —','損益 —'])
    return (first,f'({foreign})\n{cost}',balance,evidence)
controls={
 'short_external':fixtures(),
 'short_ordinary':fixtures(external=False),
 'very_long_ascii_basis': fixtures(ev='a'*500),
 'medium_jp_basis':fixtures(ev='根'*75),
 'medium_jp_counterparty':fixtures(cc='根'*75),
 'many_deliberate_lines':fixtures(ev='根\n'*10),
 'surrogate_aware':fixtures(ev='😀'*22),
 'large_numeric_width':fixtures(amt='999,999,999,999,999',cost='99,999,999,999,999',foreign='9,999,999,999,999.99999999',unit='0.6666666666666666666666666667'),
}
result={k:{'max':row_height(v),'col':[height(s,w) for s,w in zip(v,(22,23,27,24))]} for k,v in controls.items()}
summary='検証用・申告不可 | 外部入出庫・取引明細'
customer='顧客：SYN-EXT-31 / 2026-01-01 ～ 2026-12-31'
name='架空試験通貨 / USD'
mode='外部入出庫を含む丸め前参考計算 / 円単価は表示精度内の近似を含む / 取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）'
title=['取引日・口座','取引数量・金額','残高・参考損益','原本・確認根拠']
chrome=height(summary,96,font=15,minimum=30)+height(customer,96,minimum=34)+height(name,96,minimum=40)+height(mode,96,minimum=40)+max(height(v,w,minimum=25) for v,w in zip(title,(22,23,27,24)))+28
assert result['short_external']['max']<=170
assert result['short_ordinary']['max']<=170
assert result['very_long_ascii_basis']['max']>380
assert result['medium_jp_basis']['max']>170
assert result['medium_jp_counterparty']['max']>170
assert result['many_deliberate_lines']['max']>170
assert result['large_numeric_width']['max']>170
assert chrome+2*170<=700
print(json.dumps({'fictional_controls':result,'chrome_estimated':chrome,'budget':700-chrome,'short_pair_max_estimated':chrome+340},ensure_ascii=False))
