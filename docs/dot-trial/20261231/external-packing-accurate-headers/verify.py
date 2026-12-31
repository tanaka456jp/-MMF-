"""Offline row geometry & optimal ordered adjacent-pair partition model.
Models literal accepted C# guards; does not run CLR, ClosedXML, WPF or Windows."""
from pathlib import Path
from hashlib import sha1,sha256
from itertools import product
from functools import lru_cache
from collections import Counter
import json, random, difflib

P=Path(__file__).resolve().parent
def blob(name):
    d=(P/name).read_bytes(); return sha1(b'blob '+str(len(d)).encode()+b'\x00'+d).hexdigest()
assert blob('base.cs')=='96b097479c11c0aa8e35cca1f63126b673cdf1b3'
assert blob('ReferenceReports.cs')=='43b6e54d822bed3691c7183625a548938983313c'
assert blob('ExternalUnitReportChecks.cs')=='d5a6e582228271b7acf896113248081744ed915c'
assert blob('Program.cs')=='7369008fb047bf6057748a361434524691ad216a'
assert (P/'ReferenceReports.cs').read_bytes()==(P/'reverse.cs').read_bytes()
assert blob('ExternalReportPackingChecks.cs')=='2d1058f10795a90aa3d79492d3080e1473acfaa4'
b=(P/'base.cs').read_text();m=(P/'ReferenceReports.cs').read_text()
edits=[op for op in difflib.SequenceMatcher(None,b.splitlines(),m.splitlines(),autojunk=False).get_opcodes() if op[0]!='equal']
assert len(edits)==2
assert 'if(height>budget)' in m and 'if(pending.Count>=cap||used+height>budget)Flush();' in m
for marker in ('var shortFxRescue','var cap='):
    assert m.count(marker)==1
assert b.split('    public static ReportBook BuildExternal(',1)[0]==m.split('    public static ReportBook BuildExternal(',1)[0]
assert b.split('    public static ReportBook BuildInternal(',1)[1]==m.split('    public static ReportBook BuildInternal(',1)[1]

# Exact .NET TextHeight arithmetic for BMP source and fixture strings.
def height(value,width,font=11,minimum=76):
    cap=max(4,int(width*.72*10/font))
    def glyphs(line):
        u=line.encode('utf-16-le')
        return sum(1 if int.from_bytes(u[i:i+2],'little')<=127 else 2 for i in range(0,len(u),2))
    total=sum(max(1,(glyphs(line)+cap-1)//cap) for line in value.replace('\r\n','\n').replace('\r','\n').split('\n'))
    result=max(minimum,total*(font+5)+10)
    if result>380: raise ValueError('oversized text')
    return result
head='外部入出庫・取引明細';mode='外部入出庫を含む丸め前参考計算 / 円単価は表示精度内の近似を含む'
scope='取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）'
headers=['日付/口座/数量','金額(円・外貨)','残高・参考損益','為替・確認根拠'];widths=(22,23,27,24)
chrome=height('検証用・申告不可 | '+head,96,15,30)+height('顧客：SYN-EXT-PAGES / 2025-01-01 ～ 2025-12-31',96,11,34)+height('Synthetic fund [X] / USD',96,11,40)+height(mode+' / '+scope,96,11,40)+max(height(x,w,11,25) for x,w in zip(headers,widths))+28
budget=700-chrome
assert chrome==216 and budget==484  # same as standalone page candidate
# Production-equivalent flush and metadata model (inputs are indexed tuples).
def pack(hs,budget,currency='USD',new=True):
    if any(h>budget for h in hs):return None
    eligible=new and currency!='JPY' and 500<=len(hs)<=998
    groups=[]; pending=[]; used=0
    for i,h in enumerate(hs):
        cap=4 if currency=='JPY' else 2 if eligible and h<=170 and used<=170 else 1
        if len(pending)>=cap or used+h>budget:
            groups.append(tuple(pending));pending=[];used=0
        pending.append(i);used+=h
    if pending: groups.append(tuple(pending))
    return tuple(groups)
# Independent optimal ordered partition: ending a page at i can follow
# any valid immediately preceding page of length 1 or 2. No greedy assumptions.
def optimal(hs,bd):
    n=len(hs)
    if any(x>bd for x in hs):return None
    best=[0]*(n+1)
    for i in range(1,n+1):
        best[i]=best[i-1]+1
        if i>=2 and 500<=n<=998 and max(hs[i-2:i])<=170 and sum(hs[i-2:i])<=bd:
            best[i]=min(best[i],best[i-2]+1)
    return best[n]
def invariant(result,hs,bd,currency='USD'):
    if result is None:return
    flat=[x for p in result for x in p]
    assert flat==list(range(len(hs)))
    for page in result:
        assert 1<=len(page)<=(4 if currency=='JPY' else 2)
        assert sum(hs[x] for x in page)<=bd
        if currency!='JPY' and len(page)==2:
            assert all(hs[x]<=170 for x in page)
    if currency!='JPY' and not 500<=len(hs)<=998:assert all(len(p)==1 for p in result)

# Synthetic accepted source uses non-customer constants and original yen.
def rows(n,src):
    out=[];balance=20
    for i in range(n):
        q=40 if i==0 else 1+i%3;balance+=q
        f=lambda v:f'{v:,}'
        line=f'取引一覧（統合） / {"S" if i==0 else src(i)} / p.1 / row {101+i}'
        provenance='引継簿価・為替再換算なし\n'+line+'\n取得費：B\n相手側：C' if i==0 else line+'\nTTS —\n原本円貨額'
        label=('2025-07-01\n外部入庫' if i==0 else '2025-07-02\n買付')+f' / 一般口座\n数量 {f(q)}\n行 {101+i}'
        amount=f'({f(q)})\n{f(q*100)}'
        remaining=f'一般 {f(balance)} / {f(balance*100)}\n外貨簿価 {f(balance)}\n一般円単価 100\n特定 0 / 0\n外貨簿価 0\n特定円単価 —\n売却取得費 —\n損益 —'
        out.append((label,amount,remaining,provenance))
    return out
cases=[];checks=0
long=lambda i:'根'*96
mixed=lambda i:long(i) if i==1 else 'S'
for n,source,expected in [(499,lambda i:'S',500),(500,lambda i:'S',251),(501,lambda i:'S',252),(998,lambda i:'S',500),(500,mixed,252),(999,lambda i:'S',1000),(500,long,501),(998,mixed,501)]:
    rs=rows(n,source)
    hs=[max(height(x,w) for x,w in zip(r,widths)) for r in rs]
    p=pack(hs,budget);invariant(p,hs,budget)
    assert 1+len(p)==expected
    assert len(p)==optimal(hs,budget)
    # Metadata at page-local row and column must correspond to that exact
    # transaction and complete four-cell row. No same-value assumption.
    rendered=[]
    for items in p:
        meta={(i,1):(rs[x][1],x) for i,x in enumerate(items)}
        for i,x in enumerate(items):
            assert meta[i,1]==(rs[x][1],x)
            rendered.append(rs[x])
    assert rendered==rs
    cases.append({'details':n,'source_long_rows':sum(1 for i in range(1,n) if len(source(i))>30),'old_pages':1+len(pack(hs,budget,new=False)),'new_pages':expected,'result':'PASS' if expected<=500 else 'HOLD','min_row_height':min(hs),'max_row_height':max(hs)})
    checks+=n
rng=random.Random(311105)
cases_count=0
lengths=(1,2,3,10,498,499,500,501,997,998,999,1000)
heights=(76,122,138,154,169,170,171,186,380)
for n,bd in product(lengths,(76,170,250,299,300,339,340,380,484)):
    seqs=[[x]*n for x in heights]+[[rng.choice(heights) for _ in range(n)] for _ in range(30)]
    for hs in seqs:
        p=pack(hs,bd); invariant(p,hs,bd)
        expected=optimal(hs,bd)
        assert (len(p) if p is not None else None)==expected
        if n<500 or n>998:assert p==pack(hs,bd,new=False)
        pj=pack(hs,bd,'JPY');invariant(pj,hs,bd,'JPY')
        assert pj==pack(hs,bd,'JPY',False)
        cases_count+=1
for n,bd,longheight in product((499,500,501,998,999),(299,340,484),(171,186,380)):
    for pos in range(n):
        hs=[138]*n;hs[pos]=longheight
        p=pack(hs,bd);invariant(p,hs,bd)
        assert (len(p) if p is not None else None)==optimal(hs,bd)
        if p is not None:assert any(tuple([pos])==pg for pg in p)
        cases_count+=1

print(json.dumps({'base_blob':blob('base.cs'),'product_blob':blob('ReferenceReports.cs'),'fixture_blob':blob('ExternalReportPackingChecks.cs'),'caller_blob':blob('ExternalUnitReportChecks.cs'),'strict_changes':len(edits),'chrome_estimate':chrome,'unchanged_detail_budget':budget,'exact_fixture_rows':checks,'fixture_cases':cases,'abstract_boundary_partition_cases':cases_count,'CLR':'NOT_RUN','ClosedXML':'NOT_RUN','WPF':'NOT_RUN','Windows':'NOT_RUN','PDF_physical_A4':'NOT_RUN'},ensure_ascii=False,indent=2))
