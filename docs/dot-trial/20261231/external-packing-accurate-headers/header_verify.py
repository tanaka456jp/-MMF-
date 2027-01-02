"""Read-only source & layout-equivalence check; never starts CLR/ClosedXML/Windows."""
from pathlib import Path
from hashlib import sha1
from itertools import product
from collections import Counter
from functools import lru_cache
import difflib,json,re
P=Path(__file__).resolve().parent
def read(n):return (P/n).read_text()
def blob(n):
    d=(P/n).read_bytes()
    return sha1(b'blob '+str(len(d)).encode()+b'\0'+d).hexdigest()
b=read('base.cs');m=read('ReferenceReports.cs')
assert blob('base.cs')=='e7295b891e84ca8a603f6f609ca9a8c7d7929a14'
assert blob('ReferenceReports.cs')=='96b097479c11c0aa8e35cca1f63126b673cdf1b3'
assert blob('Program.base.cs')=='4e798f4d77dfd01b2dc532c4909297c972373d6b'
assert blob('Program.cs')=='7369008fb047bf6057748a361434524691ad216a'
changes=[x for x in difflib.SequenceMatcher(None,b.splitlines(),m.splitlines(),autojunk=False).get_opcodes() if x[0]!='equal']
assert len(changes)==2 and all(x[0]=='replace' and x[2]-x[1]==x[4]-x[3]==1 for x in changes)
assert all('headers=' in b.splitlines()[x[1]] and 'headers=' in m.splitlines()[x[3]] for x in changes)
assert re.findall(r'\b\w+\.Run\s*\(',read('Program.cs'))==re.findall(r'\b\w+\.Run\s*\(',read('Program.base.cs'))
assert len(re.findall(r'\bCheck\s*\(',read('Program.cs')))-len(re.findall(r'\bCheck\s*\(',read('Program.base.cs')))==5
assert all(tag!='delete' and tag!='replace' for tag,*_ in difflib.SequenceMatcher(None,read('Program.base.cs').splitlines(),read('Program.cs').splitlines(),autojunk=False).get_opcodes())

widths=(22,23,27,24)
assert '4=>[22,23,27,24]' in b
assert 'width*0.72*10/fontSize' in b and 'fontSize+5)+10' in b and 'if(height>380)' in b
cap=lambda width,font:max(4,int(width*.72*10/font))
def glyph(s):
    bs=s.encode('utf-16-le')
    return sum(1 if int.from_bytes(bs[i:i+2],'little')<=127 else 2 for i in range(0,len(bs),2))
@lru_cache(None)
def h(s,width,font=11,minimum=76):
    c=cap(width,font)
    lines=s.replace('\r\n','\n').replace('\r','\n').split('\n')
    n=sum(max(1,(glyph(line)+c-1)//c) for line in lines)
    height=max(minimum,n*(font+5)+10)
    if height>380: raise ValueError('oversize')
    return height
old_headers={
    'ext':('取引日・口座','取引数量・金額','残高・参考損益','原本・確認根拠'),
    'int':('取引日・円単価','取引・為替','残高・参考損益','原本・確認根拠'),
}
new_headers={
    'ext':('日付/口座/数量','金額(円・外貨)','残高・参考損益','為替・確認根拠'),
    'int':('取引/数量/単価','金額(円・外貨)','残高・参考損益','根拠・為替出典'),
    'corp':('取引/数量/単価','金額・数量比率','残高・参考損益','根拠・為替出典'),
}
old_headers['corp']=old_headers['int'];old_headers['mix']=old_headers['int'];new_headers['mix']=new_headers['int']
measure={}
for lane in old_headers:
    oh=tuple(h(x,w,11,25) for x,w in zip(old_headers[lane],widths))
    nh=tuple(h(x,w,11,25) for x,w in zip(new_headers[lane],widths))
    assert oh==nh==(26,26,26,26)
    measure[lane]={'old_width_units':[glyph(x) for x in old_headers[lane]],'new_width_units':[glyph(x) for x in new_headers[lane]],'each_height':nh}
def chrome(lane,headers,customer,security,currency):
    heading={'ext':'外部入出庫・取引明細','int':'内部移管・取引明細','mix':'内部・外部移管・取引明細','corp':'特殊取引・取引明細'}[lane]
    mode={'ext':'外部入出庫','int':'内部移管','mix':'内部・外部移管','corp':'分割・併合'}[lane]+'を含む丸め前参考計算 / 円単価は表示精度内の近似を含む'
    scope='取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）' if lane=='ext' else '一般・特定口座の同時残高・円単価は1数量単位'
    n=sum(widths)
    return (h('検証用・申告不可 | '+heading,n,15,30)
        +h('顧客：'+customer+' / 2025-01-01 ～ 2025-12-31',n,11,34)
        +h(security+' / '+currency,n,11,40)+h(mode+' / '+scope,n,11,40)
        +max(h(x,w,11,25) for x,w in zip(headers,widths))+28)
def synthetic_row(lane,currency,kind,source,seq):
    foreign=currency!='JPY';q=40+seq;bq=100+seq
    n=lambda a:f'{a:,}'
    date='2025-07-01';amount=(f'({n(q)})\n' if foreign else '')+n(q*100)
    event='外部入庫' if kind=='transfer' and lane=='ext' else '特定口座 → 一般口座 / 内部移管' if kind=='transfer' else '買付 / 一般口座'
    label=event+'\n数量 '+n(q)
    evidence='引継簿価・為替再換算なし\n'+source+'\n取得費：B\n相手側：C' if kind=='transfer' and lane=='ext' else '出庫：'+source+'\n入庫：B\n取得費：C' if kind=='transfer' else source+'\nTTB 149\nMURC年次公表値'
    if lane=='ext':
        rows=[date+'\n'+label+'\n行 '+n(seq),amount,
              '一般 '+n(bq)+' / '+n(bq*100)+ ('\n外貨簿価 '+n(bq) if foreign else '')+
              '\n一般円単価 100\n特定 0 / 0'+ ('\n外貨簿価 0' if foreign else '')+
              '\n特定円単価 —\n売却取得費 —\n損益 —',evidence]
    else:
        if kind=='split':
            label='株式分割';amount='比率 2 : 1\n取得費総額維持・譲渡損益なし';evidence=source
        else:
            label+='\n'+('為替再換算なし' if kind=='transfer' else 'TTB 149')
        rows=[date+'\n'+label+'\n行 '+n(seq)+'\n一般円単価 100\n特定円単価 —',amount,
              '一般数量 '+n(bq)+'\n外貨簿価 '+n(bq)+'\n円簿価 '+n(bq*100)+
              '\n特定数量 0\n外貨簿価 0\n円簿価 0\n売却取得費 —\n損益 —',evidence]
    return max(h(x,w) for x,w in zip(rows,widths))
def pack(heights,budget,lane,currency,rescue):
    if any(h1==10000 for h1 in heights):return ('HOLD_TEXT_HEIGHT',())
    if any(h1>budget for h1 in heights):return ('HOLD_OVERSIZE',())
    pages=[];start=0;used=0
    for i,h1 in enumerate(heights):
        maxrows=(4 if currency=='JPY' else 2 if rescue and 500<=len(heights)<=998 and h1<=170 and used<=170 else 1) if lane=='ext' else 3
        if i-start>=maxrows or used+h1>budget:
            pages.append((start,i));start=i;used=0
        used+=h1
    if start<len(heights):pages.append((start,len(heights)))
    return ('HOLD_PAGE_LIMIT' if len(pages)+1>500 else 'ADMISSIBLE_MODEL',tuple(pages))
outcomes=Counter();cases=0;row_height_cases=0;chrome_cases=0
for lane,currency,customer,security in product(('ext','int','mix','corp'),('JPY','USD','AUD'),
          ('SYN','合成'*15,'SYN'+ '証'*32),('Synthetic','架空'*18,'X'*80)):
    old=chrome(lane,old_headers[lane],customer,security,currency)
    new=chrome(lane,new_headers[lane],customer,security,currency)
    assert old==new
    budget=700-old;chrome_cases+=1
    hs=[]
    for source,seq,kind in product(('原本行 1','E'*15,'根拠'*12,'証'*94,'証'*150,'根'*220), (1,999,9999),
                        (('transfer','ordinary','split') if lane=='corp' else ('transfer','ordinary'))):
        try:hs.append(synthetic_row(lane,currency,kind,source,seq));row_height_cases+=1
        except ValueError:hs.append(10000);row_height_cases+=1
    patterns=[tuple(hs),tuple(reversed(hs)),(min(hs),), (max(hs),), (min(hs),min(hs),186), (138,154,170,186,298,380)]
    for n,pat,rescue in product((0,1,2,3,4,5,499,500,501,998,999),patterns,(False,True) if lane=='ext' else (False,)):
        heights=tuple(pat[i%len(pat)] for i in range(n))
        a=pack(heights,700-old,lane,currency,rescue)
        c=pack(heights,700-new,lane,currency,rescue)
        assert a==c
        outcomes[a[0]]+=1;cases+=1
print(json.dumps({'base':blob('base.cs'),'product':blob('ReferenceReports.cs'),'program':blob('Program.cs'),
    'product_changed_lines':2,'program_only_added_assertions':5,'header_width_capacities':[cap(w,11) for w in widths],
    'header_measurements':measure,'chrome_combinations':chrome_cases,'synthetic_row_height_cases':row_height_cases,
    'identical_ordered_partitions':cases,'partition_results':outcomes,
    'including_external_rescue_500_to_998_short_pairs':True,'CSharp_ClosedXML_Windows_PDF':'NOT_RUN'},ensure_ascii=False,indent=2))
