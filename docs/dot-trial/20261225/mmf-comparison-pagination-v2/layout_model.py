"""Source-bound comparison detail pagination only: no C#, Excel or WPF executed."""
import argparse,hashlib,json,itertools,math,random
from pathlib import Path
P=Path(__file__).resolve().parent
def blob(data):return hashlib.sha1(b'blob '+str(len(data)).encode()+b'\0'+data).hexdigest()
def source(root):return (root/'desktop/Mmf.Core/ReferenceReports.cs').read_bytes()
cli=argparse.ArgumentParser()
cli.add_argument('--baseline',type=Path,default=P.parent/'final')
cli.add_argument('--candidate',type=Path,default=P)
args=cli.parse_args()
old,new=source(args.baseline),source(args.candidate)
assert blob(old)=='ff60e20336ca5cf8391ff695ecc6d5e3ad0810a2'
assert blob(new)=='192d601e07eeac7343339c75eff2e3d9210ce57c'
ot,nt=(z.decode() for z in (old,new))
pre='public static ReportBook BuildComparison(';post='public static ReportBook BuildGeneralUnits('
def parts(t):a,b=t.split(pre);c,d=b.split(post);return a,c,d
a,o,d=parts(ot);aa,n,dd=parts(nt);assert a==aa and d==dd
assert 'result.Rows.Chunk(5)' in o and 'foreach(var x in result.Rows)' in n
for t in (ot,nt):
    assert '4=>[22,23,27,24]' in t and 'Math.Max(4,(int)(width*0.72*10/fontSize))' in t and 'if(height>380)' in t and 'Height)>850' in t
assert 'var budget=850-TextHeight' in n and 'pending.Count>=5||used+height>budget' in n
assert 'customer=WorkSnapshot.Customer(customer)' in n and '500 / 500",width,11,28' in n
def height(s,w,font,minimum):
    capacity=max(4,int(w*.72*10/font))
    def chwidth(c):return 1 if ord(c)<=127 else 2 if ord(c)<=0xffff else 4
    lines=sum(max(1, math.ceil(sum(chwidth(c) for c in line)/capacity)) for line in s.replace('\r\n','\n').replace('\r','\n').split('\n'))
    h=max(minimum,lines*(font+5)+10)
    if h>380:raise ValueError('cell-overflow')
    return h
widths=[22,23,27,24];width=sum(widths)
headers=['約定・受渡日','取引・円貨額','参考取得費・損益','原本出典']
heading='商品別取得費・比較明細';scope='一般口座 / 外貨MMF・一般 / 基準数量 100 / 小数 2 桁 / 整数円のみ / 比較条件';mode='既存VBA商品別丸め比較・通常参考計算とは別'
def footer(n,count):return height(f'検証用・申告不可 / 数値は精度保持の文字列 / {n} / {count}',width,11,28)
assert all(footer(n,count)==footer(500,500) for n in [1,9,10,99,100,499,500] for count in [1,9,10,99,100,499,500])
def chrome(customer='synthetic-layout',security='synthetic MMF parity'):
    return sum([height('検証用・申告不可 | '+heading,width,15,30),height('顧客：'+customer.strip()+' / 2025-01-06 ～ 2025-01-06',width,11,34),height(security+' / USD',width,11,40),height(mode+' / '+scope,width,11,40),max(height(s,w,11,25) for s,w in zip(headers,widths)),footer(500,500)])
def row(i,source):
    return ['2025-01-06\n受渡 2025-01-06','買付\n数量 1\n円貨 150',f'単価 —\n売却取得費 —\n損益 —\n残高 {i:,}\n円簿価 {150*i:,}',source+f'\n原本行 {i}']
def rowheight(r):return max(height(s,w,11,76) for s,w in zip(r,widths))
def pages(rows,chrome,limit=None):
    if limit is None:groups=[rows[j:j+5] for j in range(0,len(rows),5)]
    else:
        groups=[];acc=[];used=0
        for r in rows:
            h=rowheight(r)
            if h>limit-chrome:raise ValueError('row+chrome-overflow')
            if acc and (len(acc)==5 or used+h>limit-chrome):groups.append(acc);acc=[];used=0
            used+=h;acc.append(r)
        if acc:groups.append(acc)
    heights=[chrome+sum(map(rowheight,g)) for g in groups]
    return groups,heights
def optimal(rows,c):
    ns=len(rows);d=[ns+1]*(ns+1);d[0]=0
    for i in range(1,ns+1):
        for j in range(max(0,i-5),i):
            if c+sum(map(rowheight,rows[j:i]))<=850:d[i]=min(d[i],d[j]+1)
    return d[-1]
def old_admitted(groups,heights):return len(groups)+1<=500 and max(heights,default=0)<=850
tally={'old_fits':0,'old_overflow_new_fits':0,'individual_oversize_or_chrome_rejected':0,'still_page_count_hold':0}
cases=0
for l,count,unit,key in itertools.product([1,16,40,75,100,132,150,155,165,250,1000],[0,1,2,3,4,5,6,7,10,13],['e','根','𠮷'],['synthetic MMF parity','銘'*300,'銘'*500]):
    rows=[row(i,unit*l) for i in range(1,count+1)];cases+=1
    c=chrome(' '+('客'*80)+' ',key)
    try:oldpages,h=pages(rows,c)
    except ValueError:
        try:pages(rows,c,850)
        except ValueError:tally['individual_oversize_or_chrome_rejected']+=1;continue
        raise AssertionError('oversize released')
    try:newpages,nh=pages(rows,c,850)
    except ValueError:
        assert not old_admitted(oldpages,h);tally['individual_oversize_or_chrome_rejected']+=1;continue
    admissible=old_admitted(oldpages,h)
    assert [r for g in newpages for r in g]==rows and all(v<=850 for v in nh)
    if admissible:
        assert oldpages==newpages
        tally['old_fits']+=1
    elif len(newpages)+1<=500:tally['old_overflow_new_fits']+=1
    else:tally['still_page_count_hold']+=1
rng=random.Random(20261225);mixed=0
for _ in range(320):
    rows=[row(i,'根'*rng.choice([1,10,30,80,100,150])) for i in range(1,rng.randint(1,40))]
    c=chrome()
    a,ah=pages(rows,c)
    b,bh=pages(rows,c,850)
    assert len(b)==optimal(rows,c) and sum(map(len,b))==len(rows) and all(v<=850 for v in bh)
    if old_admitted(a,ah):assert a==b
    mixed+=1
rc=[row(i,'根'*100) for i in range(1,6)];c=chrome()
g,h=pages(rc,c,850);_,oh=pages(rc,c);assert len(g)>1 and oh[0]>850
single=[row(1,'根'*150)];sc=chrome('  '+'客'*80+'  ','銘'*300)
s,sh=pages(single,sc,850);assert len(s)==1 and 700<sh[0]<=850
assert height("𠮷"*75,24,11,76)==height("根"*150,24,11,76)==330
assert rowheight(row(1,"𠮷"*75))==rowheight(row(1,"根"*150))==346
try:pages(single,sc,700)
except ValueError:pass
else:raise AssertionError('V1 witness did not reject')
cliff={}
for cnt in [0,1996,1997,2000,2495,2496]:
    rs=[row(i,'e'*70) for i in range(1,cnt+1)]
    a,ah=pages(rs,c);b,bh=pages(rs,c,850);v1,vh=pages(rs,c,700)
    assert a==b and old_admitted(a,ah)==old_admitted(b,bh)
    cliff[cnt]={'old_total_pages':len(a)+1,'candidate_total_pages':len(b)+1,'v1_total_pages':len(v1)+1,'old_admitted':old_admitted(a,ah)}
assert cliff[2000]['v1_total_pages']>500 and cliff[2000]['candidate_total_pages']<=500
assert cliff[2495]['candidate_total_pages']==500 and not cliff[2496]['old_admitted']
print(json.dumps(dict(model='source-bound comparison detail pagination, not actual rendering',source_commit='e7ed37a7ef12ee033c66efdd7b8029cb077ff755',baseline_blob=blob(old),candidate_blob=blob(new),uniform_cases=cases,counts=tally,mixed_minimum_partition_cases=mixed,page_count_cliff=cliff,example=dict(old_heights_points=oh,new_heights_points=h,rows_per_new_page=list(map(len,g))),previously_fitting_long_chrome_singleton=sh,footer_height_points=footer(500,500),supplementary_75_vs_bmp_150_row_height=346,native_csharp='NOT_RUN',windows_pdf_excel='NOT_RUN'),indent=2))
