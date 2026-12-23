"""Independent, local models and byte-bound source audit; not a C# or UI execution."""
from fractions import Fraction as F
from pathlib import Path
import hashlib,random,re
from collections import Counter
here=Path(__file__).parent
root=here/'checkout/desktop'
core=root/'Mmf.Core'
source=(core/'FxMixedPeriodPreview.cs').read_text()
replay=(core/'FxMixedProductPeriod.cs').read_text()
outer=(core/'FxProductPeriodReplay.cs').read_text()
tests=(root/'Mmf.Tests/FxMixedProductPeriodTests.cs').read_text()
def blob(p):
 b=p.read_bytes();return hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()
assert blob(core/'FxMixedPeriodPreview.cs')=='405218670d59827c2104d3528ca511853a9bd361'
assert blob(root/'Mmf.Tests/FxMixedProductPeriodTests.cs')=='440fd51b2353e075dbfa2d88b63c087a24949b84'
stats=Counter()
def require(text,*clauses):
 for c in clauses: assert c in text,c;stats['source_clauses']+=1
require(source,'product.Scope!=selection','opening.Scope!=selection','closing.Scope!=selection','selectedName!=product.SecurityName','selectedFrom!=opening.Cut.Date','selectedThrough!=closing.Cut.Date','!completeSeparateOriginalsChecked',
'FxProductPeriodReplay.CrossCheckRegisteredSlices(mixed,product,selection,opening,closing,','confirmations,registrations,inventory,completeSeparateOriginalsChecked);','return new(observed,selection,selectedFrom);',
'QuantityPerQuote==1m','QuantityPerQuote==100m','General=new("一般口座",r.General','Specific=new("特定口座",r.Specific','ReferenceReports.N(balance.Quantity)','ReferenceReports.N(balance.ForeignCost)','ReferenceReports.N(balance.YenCost)','UnitPrice(balance.YenCost,balance.Quantity,perUnit,quantityUnit)',
'if(quantity==0m)','(BigInteger)(uint)b[2]<<64','(BigInteger)(uint)b[1]<<32','(uint)b[0]','(b[3]>>16)&255','a.value*BigInteger.Pow(10,b.scale)','b.value*BigInteger.Pow(10,a.scale)','for(int i=0;i<8&&rem!=0;i++)','BigInteger.DivRem(rem*10,den,out rem)','CultureInfo.InvariantCulture','if(rem==0)','ReferenceReports.N(yen)','ReferenceReports.N(quantity)','integer==0&&frac.All')
require(outer,'p.Scope==scope','p.ProductAndUnitsChecked','b.SourceScope==scope','f.ConfirmationScope==scope','f.ConfirmationSecurityName==product.SecurityName','r.Source==f.LedgerSource','r.Page==f.Page','r.Account==f.AccountName','f.PrincipalOnlyAndZeroFeesTaxesInterest','f.IsActualSecurityPurchaseOrSale','f.Quantity*f.Price==f.ForeignTotal*product.QuantityPerQuote','Amount(o.Quantity)&&Amount(o.ForeignCost)&&Amount(o.YenCost)')
require(replay,'p.CheckComplete&&p.CheckIssues.Count==0','SetEquals(moves.Select(x=>x.ActiveId))','CheckHeader(p,scope','z.PinnedHead','RestoreFxReview(','o.ForeignCarry==e.Basis.ForeignProof!.Carried&&o.YenCarry==e.Basis.Yen','!ids.Any(HoldingCollision)','rows.Length==sec[0].TradeCount&&fills.Length==rows.Length','SetEquals(fills.Select(x=>x.Row))','general==z.Before.General&&specific==z.Before.Specific','general==z.After.General&&specific==z.After.Specific','general==closing.General&&specific==closing.Specific')
require((core/'ReferenceReports.cs').read_text(),'#,##0.############################','CultureInfo.InvariantCulture')
assert 'public FxMixedPeriodPreview(' not in source and 'public AccountLine(' not in source
for api in ('SaveExcel','WorkSnapshot','AppendFxReview','TransferEvent(','ReferenceCalculation.Run','File.','Process.',' set;',' init;'):assert api not in source
ops=set(re.findall(r'public static FxMixedPeriodPreview (\w+)\(',source));assert ops=={'FromOriginals'}
assert not any('FxMixedPeriodPreview.FromOriginals' in p.read_text() for p in (root/'Mmf.App').glob('*.cs'))
stats['public_factory_and_no_app_authority']=1
def scalar(n,s):
 if not s:return f'{n:,}'
 i,z=divmod(n,10**s);dec=str(z).zfill(s).rstrip('0');return f'{i:,}'+('.'+dec if dec else '')
def source_format(a,sa,b,sb):
 """Independent transcription of exact coefficient division from candidate."""
 if not b:return 'zero','',None
 den=b*10**sa;whole,r=divmod(a*10**sb,den);frac=''
 for i in range(8):
  if not r:break
  k,r=divmod(r*10,den);frac+=str(k)
 display=f'{whole:,}'+('.'+frac if frac else '')
 if not r:return 'exact',display,None
 pair=(scalar(a,sa),scalar(b,sb))
 return ('ratio_only','',pair) if not whole and set(frac)=={'0'} else ('truncated',display,pair)
def oracle(a,sa,b,sb):
 if b==0:return 'zero','',None
 x=F(a,10**sa)/F(b,10**sb)
 k,rest=divmod(x.numerator*100000000,x.denominator)
 if not rest:return 'exact',scalar(k,8),None
 pair=(scalar(a,sa),scalar(b,sb))
 if k==0:return 'ratio_only','',pair
 whole,digits=divmod(k,10**8);return 'truncated',f'{whole:,}.{digits:08d}',pair
def check(t):
 ans=oracle(*t);got=source_format(*t);assert got==ans,(t,ans,got);stats['fraction_'+ans[0]]+=1
xs=[(0,0),(1,0),(1,12),(2,0),(3,0),(7,0),(1,8),(1,9),(100000001,0),(100000000,0),(125000000,0),(1_000_000_000_000,0),(999999999999999999999999,12),(2**32+1,6),(2**64+1,9),(10101010,4)]
for a,sa in xs:
 for b,sb in xs:
  check((a,sa,b,sb))
rng=random.Random(201223)
for _ in range(12000):
 s=rng.randrange(13);t=rng.randrange(13)
 a=rng.randrange(1,10**(s+12));b=rng.randrange(1,10**(t+12));check((a,s,b,t))
# Deterministic fixture independent of C# computation. Split transfers, post-transfer purchase then partial sales,
# separate accounts, quote amount per share vs foreign bond denomination 100, purchase financial flows DON'T replace carried basis.
for k in [1,100]:
 for original in [10,24,36]:
  for shift1 in [1,2]:
   for shift2 in [1,3]:
    for buy in [4,8,12]:
     G=[F(0)]*3;S=[F(original*k),F(original*10),F(original*100)]
     def move(q,c,y):
      for j,v in enumerate([q,c,y]):G[j]+=v;S[j]-=v
     move(shift1*k,shift1*10,shift1*100)
     for j,v in enumerate([buy*k,buy*25,buy*300]):S[j]+=v
     frac=shift2*k/S[0];move(shift2*k,S[1]*frac,S[2]*frac)
     assert G[0]+S[0]==(original+buy)*k and G[1]+S[1]==original*10+buy*25 and G[2]+S[2]==original*100+buy*300
     before=S.copy();oldprice=G[2]/G[0]
     G=[v*(1-F(1,shift1+shift2)) for v in G]
     assert S==before and G[2]/G[0]==oldprice
     if (original,shift1,shift2,buy)==(10,2,3,4):
      G=[v*F(3,4) for v in G];assert (G,S)==([3*k,39,420],[9*k,135,1500]);assert G[2]/G[0]==F(140,k)
     stats['multi_axis_control']+=1
print(dict(stats))
