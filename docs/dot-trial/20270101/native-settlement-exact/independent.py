from fractions import Fraction as F
from itertools import product, permutations
from collections import Counter,defaultdict
import json, random, hashlib, zipfile, xml.etree.ElementTree as ET, io
import openpyxl
from pathlib import Path
M=2**96-1
S=10**28
T=F(1,S)
Z=F(0)
def f(x): return F(x) if x is not None else Z
def exact_oracle(x):
    # rational denominator enumeration, not coefficient trimming
    return any((x*10**scale).denominator==1 and abs((x*10**scale).numerator)<=M for scale in range(29))
def units(x):
    u=x*S
    assert u.denominator==1
    return u.numerator
def candidate_decode(u):
    q=abs(u); scale=28
    while scale>0 and q%10==0:q//=10;scale-=1
    if q>M:return None
    lo=q&0xffffffff; mid=(q>>32)&0xffffffff; hi=(q>>64)&0xffffffff
    return F((lo+(mid<<32)+(hi<<64))*(-1 if u<0 else 1),10**scale)
def round_dotnet(x):
    # Model old System.Decimal exact result, or nearest coefficient at highest usable scale.
    for scale in range(28,-1,-1):
        coeff=round(x*10**scale)
        if abs(coeff)<=M:return F(coeff,10**scale)
    raise OverflowError
def old_delta(rows):
    result=Z
    for buy,sell in rows:
        result=round_dotnet(round_dotnet(result+f(buy))-f(sell))
    return result
def old_match(opening, rows, closing, reported):
    try:
        d=old_delta(rows)
        return round_dotnet(round_dotnet(opening+d)-closing)==0 and (opening,d,closing)==reported
    except OverflowError:return False
def new_match(opening,rows,closing,reported):
    u=sum(units(f(buy))-units(f(sell)) for buy,sell in rows)
    d=candidate_decode(u)
    if d is None:return False
    diff=candidate_decode(units(opening)+units(d)-units(closing))
    return diff is not None and units(opening)+units(d)==units(closing) and (opening,d,closing)==reported
def oracle_match(opening,rows,closing,reported):
    d=sum((f(b)-f(s) for b,s in rows),Z)
    diff=opening+d-closing
    return exact_oracle(d) and exact_oracle(diff) and diff==0 and (opening,d,closing)==reported
def decimal_text(x):
    # Exact decimal source cells (no binary floats).
    n=units(x); sign='-' if n<0 else ''; n=abs(n)
    s=str(n//S)+'.'+str(n%S).zfill(28)
    return sign+s.rstrip('0').rstrip('.')
# Signed limbs and scale: deterministic plus random representable and unrepresentable sums.
rng=random.Random(20270101)
values=[Z,T,-T,F(1),F(-1),F(M),F(-M),F(M,10),F(-M,10),F(M,10**28),F(1,10**12),F(1000)]
for n,s,sgn in product([1,2**32-1,2**32,2**64-1,2**64,M-1,M],[0,1,6,12,27,28],[-1,1]):
    values.append(F(n*sgn,10**s))
for _ in range(400):values.append(F(rng.randrange(-M,M+1),10**rng.randrange(29)))
values=sorted(set(values))
checks=0
for x in values:
    assert exact_oracle(x) and candidate_decode(units(x))==x;checks+=1
for _ in range(14000):
    a,b,c=rng.choices(values,k=3)
    x=a+b-c
    q=candidate_decode(units(a)+units(b)-units(c))
    assert (q is not None)==exact_oracle(x) and (q is None or q==x)
    checks+=1
# Source window matrix; independent Fraction expected vs candidate fixed-lattice.
cases={}
def add(label,op,tx,end,report=None):
    op,end=F(op),F(end)
    rows=[(None if b is None else F(b),None if s is None else F(s)) for b,s in tx]
    report=(op,round_dotnet(sum((f(b)-f(s) for b,s in rows),Z)),end) if report is None else tuple(map(F,report))
    assert all(exact_oracle(v) for v in (op,end,*report,*[f(i) for r in rows for i in r]))
    cases[label]=(op,rows,end,report)
for qty in [10,100,10000,10**12,10**27,M-1]:
    q=F(qty)
    for sign in [-1,1]:
      for eps in [T,10*T,100*T]:
        # Valid source numeric strings expose discrepancy at old boundary when
        # original holdings and declared check row are consistent only after rounding.
        add(f'prior-{qty}-{sign}-{eps}',q,[(eps,None) if sign>0 else (None,eps)],q,(q,eps*sign,q))
        rows=[(q,None),(eps,None)] if sign>0 else [(q,None),(None,eps)]
        add(f'aggregate-{qty}-{sign}-{eps}',Z,rows,q,(Z,q,q))
        for rm,order in enumerate(permutations(rows+[(None,q)])):
            # Same final signed net quantity exists despite intermediate mixed scale.
            if sign>0:
                add(f'valid-cancel-{qty}-{sign}-{eps}-{rm}',Z,order,eps,(Z,eps,eps))
            else:
                add(f'valid-cancel-{qty}-{sign}-{eps}-{rm}',eps,order,Z,(eps,-eps,Z))
# Explicit order and net equivalence, report mismatch, full range cancellation.
for i,order in enumerate(permutations([(F(M),None),(F(1),None),(None,F(1))])):
    add(f'max-overflow-valid-{i}',0,order,F(M),(0,F(M),F(M)))
add('unrepr-net-but-holding-exact',T,[(F(100),None),(None,T)],100,(T,100,100))
add('unrepr-difference',F(M),[(F(M),None)],0,(F(M),F(M),0))
add('difference-exact-overflow-intermediate',F(M),[(F(1),None)],F(M),(F(M),1,F(M)))
for i in range(12):
    op=F(i); tx=[(F(i+10),None),(None,F(3))]; end=op+i+7
    add('normal-'+str(i),op,tx,end,(op,i+7,end))
    for j in range(3):
        reporting=[op,F(i+7),end]; reporting[j]+=1
        add(f'report-mismatch-{i}-{j}',op,tx,end,reporting)
# Actual synthetic OOXML generator. Mixed exact text and empty optional quantity.
# No source from users, not a CLR or ClosedXML run.
head={
'銘柄一覧':['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/1/1）','期末数量（2025/12/31）'],
'取引一覧（統合）':['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'],
'残高明細':['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'],
'残高照合':['基準日','銘柄コード','前期残高','増減数量','原本期末残高']}
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def xmlrows(z,idx):
    tree=ET.fromstring(z.read(f'xl/worksheets/sheet{idx}.xml'))
    for row in tree.findall('.//m:row',ns):
      d={}
      for c in row.findall('m:c',ns):
        assert c.attrib.get('t') in ('inlineStr','n')
        val=''.join(t.text or '' for t in c.findall('.//m:t',ns)) if c.attrib.get('t')=='inlineStr' else c.findtext('m:v','',ns)
        d[''.join(ch for ch in c.attrib['r'] if ch.isalpha())]=val
      yield d
def actual_book(case):
    op,rows,end,report=case
    wb=openpyxl.Workbook(); wb.remove(wb.active)
    for k,v in head.items():wb.create_sheet(k).append(v)
    wb.worksheets[0].append(['A','SYN-A','A',str(len(rows)),decimal_text(op),decimal_text(end)])
    # Other security unaffected, no-trade explicit.
    wb.worksheets[0].append(['B','SYN-B','B','0','1000','1000'])
    for n,(b,s) in enumerate(rows):
        wb.worksheets[1].append(['2025-01-06','お預り' if b is not None else 'お引出し',None if b is None else decimal_text(b),None,None if s is None else decimal_text(s),None,None,'2025-01-08',None,None,'synthetic.pdf',str(n+1),'A','SYN-A','一般口座','JPY'])
    for code,begin,final in [('A',op,end),('B',F(1000),F(1000))]:
        for day,q in [('2025-01-01',begin),('2025-12-31',final)]:
            wb.worksheets[2].append([day,code,'SYN-'+code,decimal_text(q),decimal_text(q),'SYN-'+code,None,'synthetic.pdf','1'])
    wb.worksheets[3].append(['2025-12-31','A',*map(decimal_text,report)])
    wb.worksheets[3].append(['2025-12-31','B','1000','0','1000'])
    stream=io.BytesIO();wb.save(stream)
    with zipfile.ZipFile(stream) as z:
      idx,tr,holds,check=[list(xmlrows(z,i))[1:] for i in [1,2,3,4]]
      assert len(idx)==2 and int(idx[0]['D'])==len(tr)
      read_rows=[(F(r['C']) if r.get('C') else None,F(r['E']) if r.get('E') else None) for r in tr if r['M']=='A']
      bs={(r['A'],r['B']):F(r['D']) for r in holds}
      read=(bs['2025-01-01','A'],read_rows,bs['2025-12-31','A'],tuple(F(check[0][col]) for col in 'CDE'))
      assert read==case
      assert oracle_match(bs['2025-01-01','B'],[],bs['2025-12-31','B'],tuple(F(check[1][c]) for c in 'CDE'))
    return read,hashlib.sha256(stream.getvalue()).hexdigest()
result={'independent_integer_rational':checks,'source_window_cases':len(cases),'counts':Counter(),'serialized_cases':0,'book_hashes':{},'examples':{}}
for i,(label,case) in enumerate(cases.items()):
    old,new,oracle=old_match(*case),new_match(*case),oracle_match(*case)
    assert new==oracle,(label,case)
    outcome=('old_PASS' if old else 'old_HOLD')+'__'+('new_PASS' if new else 'new_HOLD')
    result['counts'][outcome]+=1
    if outcome not in result['examples']:result['examples'][outcome]=label
    if i%3==0 or label.startswith(('max-overflow','unrepr','difference')):
        actual,digest=actual_book(case)
        assert new_match(*actual)==oracle and old_match(*actual)==old
        result['serialized_cases']+=1;result['book_hashes'][label]=digest
# Direct NativeCheck.Difference path independent of aggregate. At high balances
# old intermediate rounds; candidate returns exact representable +/-tiny.
a=F(100); b=T; c=F(100)
assert round_dotnet(round_dotnet(a+b)-c)==0
assert candidate_decode(units(a)+units(b)-units(c))==T
# Account split residual (unchanged downstream algorithm): exact aggregate valid,
# but account source evidence disagrees on both sides at one unit 1e-28.
g=[(F(100),None),(T,None)]
s=[(F(99),None),(F(1)-T,None)]
assert new_match(F(200),g+s,F(400),(F(200),F(200),F(400)))
assert round_dotnet(F(100)+old_delta(g))==200 and round_dotnet(F(100)+old_delta(s))==200
assert F(100)+sum(f(b)-f(a) for b,a in g)==F(200)+T
assert F(100)+sum(f(b)-f(a) for b,a in s)==F(200)-T
result['downstream_corporate_offset']=True
Path('result.json').write_text(json.dumps(result,indent=2,ensure_ascii=False))
print({k:v for k,v in result.items() if k!='book_hashes'})
