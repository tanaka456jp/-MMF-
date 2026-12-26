"""D review, source fingerprints + independent bounded arithmetic/page oracle; no CLR or renderer."""
from pathlib import Path
import subprocess,hashlib,json,re,math,sys,tempfile
from fractions import Fraction as F
from itertools import product
from collections import Counter
HERE=Path(__file__).resolve().parent
P=HERE.parent/'mmf-reports-20261224-1105'; WORK=P/'work'
body=(P/'EXTERNAL_UNIT_DETAILS.patch').read_bytes()
paths=['desktop/Mmf.Core/ReferenceReports.cs','desktop/Mmf.Tests/ExternalUnitReportChecks.cs','desktop/Mmf.Tests/Program.cs']
def blob(data):return hashlib.sha1(b'blob '+str(len(data)).encode()+b'\0'+data).hexdigest()
def sh(*xs):return subprocess.check_output(xs,cwd=WORK)
src,test,program=[(WORK/i).read_text() for i in paths]
before=sh('git','show','HEAD:'+paths[0]).decode(); progbase=sh('git','show','HEAD:'+paths[2]).decode()
pins={p:blob((WORK/p).read_bytes()) for p in paths};assert pins==json.loads((HERE/'v3_pins.json').read_text())['blobs']
assert pins[paths[2]]=='e2ad9e5d5b0dc3f00e569bb72cdc4859651e15f7' and blob(before.encode())=='fe86a26b58b1a2e71e4987d9a345b8505caff445'
def spl(x):
 a,b=x.split('public static ReportBook BuildExternal(ExternalSnapshot snapshot)');c,d=b.split('public static ReportBook BuildInternal(InternalSnapshot snapshot)');return a,c,d
pre,s,post=spl(src); a,b,c=spl(before);assert pre==a and post==c
assert program.count('ExternalUnitReportChecks.Run(fxExternalSnapshot,Check);')==1 and program.replace('ExternalUnitReportChecks.Run(fxExternalSnapshot,Check);\n','')==progbase
hunks=re.findall(rb'^diff --git a/([^ ]+) b/([^\n]+)$',body,re.M);assert [p.decode() for p,q in hunks if p==q]==paths and len(hunks)==3
manifest=json.loads((HERE/'v3_pins.json').read_text());assert hashlib.sha256(body).hexdigest()==manifest['patch']
with tempfile.TemporaryDirectory(prefix='replay-',dir=HERE) as name:
 replay=Path(name)
 for k in (0,2):
  dest=replay/paths[k];dest.parent.mkdir(exist_ok=True,parents=True);dest.write_bytes(sh('git','show','HEAD:'+paths[k]))
 subprocess.run(['git','apply','--check','--whitespace=error',str(P/'EXTERNAL_UNIT_DETAILS.patch')],check=True,cwd=replay)
 subprocess.run(['git','apply','--whitespace=error',str(P/'EXTERNAL_UNIT_DETAILS.patch')],check=True,cwd=replay)
 assert {f:blob((replay/f).read_bytes()) for f in paths}==pins
assert 'foreach(var generalEdge in new[]{false,true})' in test
assert 'Assert' not in s or 'Assert' in before
sources=['if(balance.Quantity==0)return N(null)','balance.YenCost/balance.Quantity','value==0&&balance.YenCost>0?"表示精度未満":N(value)','catch(OverflowException){return "表示範囲超過";}','一般円単価 "+Unit(x.General)','特定円単価 "+Unit(x.Specific)','["1数量単位あたり参考単価（円）",Unit(g),Unit(s)]','商品別丸め前・申告不可','foreach(var x in result.Result.Details)','result=snapshot.Replay()', 'pending.ToArray()', 'if(height>budget)throw','used+height>budget)Flush()', 'result.Key.Currency=="JPY"?4:1','evidence=t.LegEvidence+"\\n取得費："+t.Evidence+"\\n相手側："+t.CounterpartyEvidence']
assert all(t in s for t in sources)
# Check WPF/Excel applicability is bounded to strings and shared Excel exporter; no engine/authority changes.
assert 'CultureInfo.InvariantCulture' in pre and '#,##0.'+'#'*28 in pre and 'cell.Value=page.Rows[row][c]' in post
assert b.split('var pages=',1)[0].split('string[] Line',1)[1]==s.split('var pages=',1)[0].split('string[] Line',1)[1]
# Independent exact rational oracle: quantize rational result to nearest 96-bit coefficient with scale 0..28. Distinct states below/above range vs empty.
M=2**96-1; U=F(1,10**28)
def classify(q,y):
 if not q:assert not y;return ('empty',None)
 r=F(y,q)
 for k in range(28,-1,-1):
  coeff=round(r*10**k)
  if coeff<=M:
   return ('below',None) if coeff==0 and y else ('value',F(coeff,10**k))
 return ('above',None)
def ftext(r): # exact terminating decimal for model output
 i,rem=divmod(r.numerator,r.denominator);out=f'{i:,}'
 if rem:
  out+='.'
  while rem: rem*=10;j,rem=divmod(rem,r.denominator);out+=str(j)
 return out
def show(q,y):
 state,val=classify(q,y)
 return ftext(val) if state=='value' else {'empty':'—','above':'表示範囲超過','below':'表示精度未満'}[state]
assert show(0,0)=='—' and show(2,U)=='表示精度未満' and show(3,U)=='表示精度未満' and show(F(1,10),M)=='表示範囲超過'
assert show(1,M)=='79,228,162,514,264,337,593,543,950,335' and show(3,1)=='0.'+'3'*28 and show(2,3*U)=='0.'+'0'*27+'2'
nums=[0,U,2*U,3*U,F(1,10**18),F(1,100),F(1,3)*3,F(2),3,7,1000,F(123456789,100),10**22,M-1,M]
counts=Counter();seen=set()
for q,y in product(nums,repeat=2):
 if not q and y or q and not y:continue
 state,val=classify(q,y);counts[state]+=1;ss=show(q,y);seen.add(ss)
 if state=='value': assert F(ss.replace(',',''))==val and 'e' not in ss.lower() and val>0
 else:assert not any(c.isdigit() for c in ss)
# Simulate both directions and events touching either account; no deliberate copying across account or earlier rows.
event_count=0; histories=0; distinguish=0; balanced=0
for g0,s0,gp,sp,target in product([0,2,7],[0,3,11],[17,1250],[3,39],[0,1]):
 q=[F(g0),F(s0)];y=[q[0]*gp,q[1]*sp];histories+=1
 seq=[(target,2,125),(1-target,1,75),(target,4,55),(1-target,3,9)]
 last=list(map(show,q,y)); rows=[]
 for ix,d,money in seq:
  q[ix]+=d;y[ix]+=money;now=list(map(show,q,y));assert now[1-ix]==last[1-ix]
  if now[0]!=now[1]:distinguish+=1
  rows.append(now);last=now;event_count+=1
 for ix in (0,1): q[ix]=y[ix]=0;now=list(map(show,q,y));assert now[ix]=='—' and now[1-ix]==last[1-ix];last=now;balanced+=1;event_count+=1
# Independent calculations of weighted-character wraps. A page failure is explicit; no silently lost input.
def height(t,w,size=11,minh=76):
 cap=max(4,int(w*.72*10/size));lines=sum(max(1,math.ceil(sum(1 if ord(x)<=127 else 2 for x in l)/cap)) for l in t.replace('\r\n','\n').replace('\r','\n').split('\n'))
 h=max(minh,lines*(size+5)+10)
 if h>380:raise ValueError
 return h
def paginate(rows,fx,ch):
 pages=[];heights=[];pending=[];used=0
 for i,row in enumerate(rows):
  h=max(height(t,w) for t,w in zip(row,[22,23,27,24])); assert h<=700-ch
  if pending and (len(pending)==(1 if fx else 4) or used+h>700-ch):
   pages.append(pending);heights.append(used+ch);pending=[];used=0
  pending.append(i);used+=h
 if pending:pages.append(pending);heights.append(used+ch)
 assert [i for k in pages for i in k]==list(range(len(rows))) and max(heights)<=700
 return pages,heights
scope='取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）'
mode=re.search(r'mode="([^"]+)"',s)[1]
assert '近似' in mode and 'return Book(snapshot.CustomerCode,period,mode,pages);' in s and 'TextHeight(mode+" / "+scope,widths.Sum(),11,40)' in s
headers=['取引日・口座','取引数量・金額','残高・参考損益','原本・確認根拠']
nbooks=nrows=npages=failed=0;maxh=0
for fx,ls,rs,ln in product([False,True],['一般'],['特定'],[1,7,15,26,55,130,205]):
 for n in [1,4,10,21]:
  rows=[]
  for i in range(n):
   u=['1,234.567','—','表示精度未満','表示範囲超過','0.'+'3'*28][i%5]
   rows.append(['2026-12-19\n外部入庫 / 一般口座\n行 '+str(i+1),'数量 12,345.678\n引継円貨 7,654,321',f'{ls} 12,345.678 / 7,654,321'+('\n外貨簿価 5,432.1' if fx else '')+f'\n一般円単価 {u}\n特定 0 / 0'+('\n外貨簿価 0' if fx else '')+'\n特定円単価 —\n売却取得費 —\n損益 —','模'*ln+'\n取得費：A\n相手側：B'])
  try:
   chrome=height('検証用・申告不可 | 外部入出庫・取引明細',96,15,30)+height('顧客：SYN / 2026-01-01 ～ 2026-12-31',96,11,34)+height('架空銘柄 / USD',96,11,40)+height(mode+' / '+scope,96,11,40)+max(height(t,w,11,25) for t,w in zip(headers,[22,23,27,24]))+28
   pages,hs=paginate(rows,fx,chrome);npages+=len(pages);nrows+=n;maxh=max(maxh,max(hs));nbooks+=1
  except ValueError:failed+=1
assert failed and nbooks and maxh<=700
mutations=[
 ('Unit(x.General)','Unit(x.Specific)'),('Unit(x.Specific)','Unit(x.General)'),('Unit(x.General)','Unit(g)'),('Unit(x.Specific)','Unit(s)'),
 ('balance.YenCost/balance.Quantity','balance.ForeignCost/balance.Quantity'),('if(balance.Quantity==0)return N(null);','if(balance.Quantity==0)return N(0);'),('?"表示精度未満":N(value)','?N(0):N(value)'),('return "表示範囲超過";','return N(null);'),
 ('取引後の口座別参考単価','取引前の口座別申告単価'),('商品別丸め前・申告不可','申告用・確定'),('Unit(g),Unit(s)','Unit(s),Unit(g)'),('used+height>budget)Flush()','used+height>budget)pending.Clear()')]
guard = lambda x: (all(t in x for t in sources) and '取引後の口座別参考単価' in x)
assert guard(s)
for old,new in mutations:
 assert old in s and not guard(s.replace(old,new))
print(json.dumps({'cold_reapply':True,'source_mutants_rejected':len(mutations),'scope':'independent Python rational/height model and pinned C# source, no CLR, actual Excel/PDF NOT_RUN','patch_sha256':hashlib.sha256(body).hexdigest(),'blobs':pins,'registration':'single call, original remainder exact','unmodified':'everything outside BuildExternal including standard/summary renderer & formatting','ratio_cells':dict(counts),'display_strings':len(seen),'histories':histories,'event_rows':event_count,'distinct_account_rows':distinguish,'zero_transitions':balanced,'layout_candidate_books':nbooks+failed,'accepted_books':nbooks,'explicit_oversize_books':failed,'accepted_rows':nrows,'pages':npages,'max_modeled_page_pt':maxh},ensure_ascii=False,indent=2))
