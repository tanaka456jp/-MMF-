from fractions import Fraction as F
from itertools import product
from collections import Counter
from pathlib import Path
import json,io,zipfile,xml.etree.ElementTree as ET
import openpyxl
M=2**96-1;S=10**28;T=F(1,S);Z=F(0)
def rnd(x):
    for s in range(28,-1,-1):
        n=round(x*10**s)
        if abs(n)<=M:return F(n,10**s)
    raise OverflowError
def u(x):q=x*S;assert q.denominator==1;return q.numerator
def accepts_ir(rows,before,after):
    # Independent mathematical conservation, and exact full reissue requirement.
    incoming=[q for direction,q in rows if direction=='B']
    outgoing=[q for direction,q in rows if direction=='S']
    if sum(incoming)-sum(outgoing)!=after-before:return False
    if incoming and outgoing:
        return sum(incoming)==after and sum(outgoing)==before
    return True
def accepts_candidate(rows,before,after):
    b=sum(u(q) for t,q in rows if t=='B');s=sum(u(q) for t,q in rows if t=='S')
    a=u(after);p=u(before)
    return p+b-s==a and (not(b>0 and s>0) or s==p and b==a)
def accepts_old(rows,before,after):
    try:
        b=s=Z
        for t,q in rows:
            if t=='B':b=rnd(b+q)
            else:s=rnd(s+q)
        return rnd(rnd(before+b)-s)==after and (not(b>0 and s>0) or s==before and b==after)
    except OverflowError:return False
def txt(q):
    n=abs(u(q));sign='-' if q<0 else ''
    return sign+(str(n//S)+'.'+str(n%S).zfill(28)).rstrip('0').rstrip('.')
rows=[]
for (num,den),mult,sgn in product([(2,1),(1,2),(3,2),(2,3),(5,2),(2,5)],[F(1),F(10),F(100),F(10**8),F(1,2)],[-1,1]):
    # Same quantities for both accounts, one may have no movement only if both
    # actual opening/closing zero (below).
    before=mult*den*F(4)
    after=mult*num*F(4)
    q=abs(after-before);d='B' if after>before else 'S'
    clean=[(d,q)]
    split=[(d,q-T),(d,T)] if q<7 else [(d,q-1),(d,1)]
    # Split sources must themselves be decimal-representable: use q-1 and
    # 1-T (not direct q-T at high magnitude).
    plus=[(d,q),(d,T)];minus=[(d,q-1),(d,1-T)]
    full=[('S',before),('B',after)]
    fake=full+[('S',T),('B',T)]
    partial=[('S',F(1)),('B',1+q)] if d=='B' else [('S',1+q),('B',F(1))]
    variants=[('single',clean,clean,True),('segmented',split,clean,True),
        ('offset',plus if sgn==1 else minus,minus if sgn==1 else plus,False),
        ('full',full,full,True),('same-tiny-reissue',fake,full,False),('partial-mix',partial,clean,False)]
    for name,g,s,expected in variants:
      for order in (False,True):
        if order:g=list(reversed(g));s=list(reversed(s))
        rows.append((num,den,before,after,g,s,expected,name))
# Genuine zero general account; other stock account remains consistent.
rows.append((2,1,F(100),F(200),[],[('B',F(100))],True,'zero-general'))
# Real synthetic XLSX accounts / quantity text, separate self-contained files.
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def actual_rows(g,s,bg,bs,ag,ass):
    wb=openpyxl.Workbook()
    i=wb.active;i.title="銘柄一覧"
    i.append(['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/6/30）','期末数量（2025/7/2）'])
    i.append(['X','SYN','X',str(len(g+s)),txt(bg+bs),txt(ag+ass)])
    tr=wb.create_sheet('取引一覧（統合）')
    tr.append(['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'])
    for account,rr in [('一般口座',g),('特定口座',s)]:
        for d,q in rr:
            tr.append([None,'お預り' if d=='B' else 'お引出し',txt(q) if d=='B' else None,None,txt(q) if d=='S' else None,None,None,'2025-07-01',None,'分割' if ag+ass>bg+bs else '併合','synthetic.pdf','1','X','SYN',account,'JPY'])
    holds=wb.create_sheet('残高明細')
    holds.append(['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'])
    for day,q in [('2025-06-30',bg+bs),('2025-07-02',ag+ass)]:
        holds.append([day,'X','SYN',txt(q),txt(q),'SYN',None,'synthetic.pdf','1'])
    ck=wb.create_sheet('残高照合');ck.append(['基準日','銘柄コード','前期残高','増減数量','原本期末残高']);ck.append(['2025-07-02','X',txt(bg+bs),txt(ag+ass-bg-bs),txt(ag+ass)])
    stream=io.BytesIO();wb.save(stream)
    out={'一般口座':[],'特定口座':[]}
    with zipfile.ZipFile(stream) as archive:
        xml=ET.fromstring(archive.read('xl/worksheets/sheet2.xml'))
        for row in xml.findall('.//m:row',ns)[1:]:
            cells={''.join(ch for ch in c.attrib['r'] if ch.isalpha()):''.join(t.text or '' for t in c.findall('.//m:t',ns)) for c in row.findall('m:c',ns)}
            assert cells['H']=='2025-07-01' and cells['M']=='X' and cells['P']=='JPY'
            d='B' if cells.get('C') else 'S'
            q=F(cells['C' if d=='B' else 'E'])
            out[cells['O']].append((d,q))
    assert out['一般口座']==g and out['特定口座']==s
    return out['一般口座'],out['特定口座']
counts=Counter();books=0; examples={}
for j,(num,den,before,after,g,s,expected,name) in enumerate(rows):
    bg,ag=(Z,Z) if name=='zero-general' else (before,after);bs,ass=before,after
    assert bg*num==ag*den and bs*num==ass*den
    assert all(any((q*10**i).denominator==1 and (q*10**i).numerator<=M for i in range(29)) for _,q in g+s)
    assert sum((q if d=='B' else -q for d,q in g+s),Z)==ag+ass-bg-bs
    expected2=accepts_ir(g,bg,ag) and accepts_ir(s,bs,ass)
    new=accepts_candidate(g,bg,ag) and accepts_candidate(s,bs,ass)
    old=accepts_old(g,bg,ag) and accepts_old(s,bs,ass)
    assert expected==expected2==new,(name,before,after,g,s)
    key=('old_PASS' if old else 'old_HOLD')+'__'+('new_PASS' if new else 'new_HOLD')
    counts[key]+=1;examples.setdefault(key,name)
    if j%11==0 or name=='zero-general':
        a,b=actual_rows(g,s,bg,bs,ag,ass)
        assert (accepts_candidate(a,bg,ag) and accepts_candidate(b,bs,ass))==expected
        books+=1
result={'cases':len(rows),'counts':counts,'serialized_two_account_books':books,'examples':examples}
Path('corporate.json').write_text(json.dumps(result,indent=2))
print(result)
