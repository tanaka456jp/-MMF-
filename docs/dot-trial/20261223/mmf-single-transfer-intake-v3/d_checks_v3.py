"""Original numeric fixtures and synthetic gates. Does not invoke C#/WPF/Windows."""
from fractions import Fraction as F
from itertools import product
from collections import Counter
from uuid import UUID
from re import fullmatch
from pathlib import Path
import sys,itertools
D=Path(__file__).resolve().parent
ctx=D/'checkout-v3/desktop';s=(ctx/'Mmf.Core/FxSingleTransferIntake.cs').read_text()
stats=Counter()
def req(*a):
 for v in a: assert v in s,v;stats['source_binding']+=1
req('!int.TryParse(a[0],NumberStyles.None,CultureInfo.InvariantCulture','rev is <1 or >128','a[0]!=rev.ToString(CultureInfo.InvariantCulture)','a[1].Length!=64','!Guid.TryParseExact(transfer.ExternalTransferId,"D",out id)','id==Guid.Empty','!string.Equals(id.ToString("D"),transfer.ExternalTransferId,StringComparison.OrdinalIgnoreCase)','!x.BothOriginalOwnersAndCustodiansChecked','names.Length!=1','names[0].Name!=x.SelectedName','x.Product.Scope!=s','x.Opening.Scope!=s||x.Closing.Scope!=s','x.SelectedFrom!=x.Opening.Cut.Date','x.SelectedThrough!=x.Closing.Cut.Date','ReferenceEquals(t.Original,x.Mixed)','t.Header.SourceScope!=s','t.Header!=x.Product.TransferHeader','t.Original.Rows.Any(z=>z.Code==s.Code)','!x.CompleteIndependentMoveInventoryChecked','inv.Count!=1','inv[0].ActiveId!=id','inv[0].Scope!=s','inv[0].SecurityName!=x.SelectedName','!x.AllIndependentSettlementsChecked','f.ConfirmationScope!=s','f.ConfirmationSecurityName!=x.SelectedName','expected.IsSubsetOf(provided)','provided.IsSubsetOf(expected)',
'InspectFxReviewForEdit(x.Selection.OwnerKey,x.Selection.Code,t.Original,true,head','using(lease)','probe.Status!=FxReviewProbeStatus.ValidActive||probe.Head!=head||probe.ActiveCount!=1||lease==null','state?.Head!=head','state!.Active.Count!=1||!state.Active.ContainsKey(id)','return FxMixedPeriodPreview.FromOriginals(','[new(explicitlySelectedExistingStore,t.Original,t.Header,t.Before,t.After,head!,id)]')
assert not any(k in s for k in ('AppendFxReview(', 'AppendPinnedFxReview(', 'new WorkStore(', 'GetFxReview','PreviewFxReviewCursor(','new FxMixedReference(', 'TransferEvent(', 'SaveExcel(', 'ReferenceReports.', '.List()', 'JsonSerializer.', 'File.Write'))
assert s.count('InspectFxReviewForEdit(')==1
# exact external receipt grammar and selected transfer identity, independent regex versus procedural validation.
valid='a55063c5-42b3-43aa-baa3-cbe5110f1e10'
def expected(pin,k):
 if not isinstance(pin,str) or not isinstance(k,str):return False
 m=fullmatch(r'([1-9][0-9]{0,2}):([0-9A-F]{64})',pin)
 return bool(m and int(m[1])<=128 and fullmatch(r'[a-fA-F0-9]{8}-(?:[a-fA-F0-9]{4}-){3}[a-fA-F0-9]{12}',k) and int(k.replace('-',''),16))
def modeled(pin,k):
 if not isinstance(pin,str) or not isinstance(k,str):return False
 a=pin.split(':')
 if len(a)!=2:return False
 try:rev=int(a[0]);gid=UUID(k)
 except (TypeError,ValueError):return False
 return 1<=rev<=128 and a[0]==str(rev) and len(a[1])==64 and all(c in '0123456789ABCDEF' for c in a[1]) and bool(gid.int) and str(gid)==k.lower()
for rev,dig,k in product(['0','1','2','127','128','129','0001','１',' 1','+1','-1','1.0','1:1'],['A'*64,'0'*64,'a'*64,'1'*63,'1'*65,' '*64,'F'*63+'Ｇ'],[valid,valid.upper(),'{'+valid+'}',valid.replace('-',''),' '+valid,str(UUID(int=0)),None]):
 assert bool(modeled(rev+':'+dig,k))==bool(expected(rev+':'+dig,k))
 stats['receipt_shape']+=1
# State machine: sole externally known active ID + pin + present active state + original owner and scope and independently attested inventory.
def gate(pinned_journal,external,active,lease,actual,observed):
 return lease and actual=='valid_active' and external==pinned_journal and len(active)==1 and active[0]==observed
for state,lease,pin,active,inv in product(('invalid','missing','uninitialized','valid_empty','valid_active'),(False,True),('H','J'),((),('A',),('B',),('A','B')),'AB'):
 a=gate('H',pin,active,lease,state,inv)
 assert a==(state=='valid_active' and lease and pin=='H' and active==(inv,))
 stats['journal_gate']+=1
for ty,k,opening,t1,pre,buy,sale in product(('share','face'),(1,100),(7,20),(1,2),(0,3),(1,5),(0,1)):
 if k!=(1 if ty=='share' else 100):continue
 # Independent three-axis, same-custody, exact-cost original. No revaluation and no formal posting.
 G=[F(pre*k),F(pre*13),F(pre*145)];S=[F(opening*k),F(opening*14),F(opening*160)]
 before=[G[i]+S[i] for i in range(3)]
 for i,v in enumerate((t1*k,t1*14,t1*160)):G[i]+=v;S[i]-=v
 assert [G[i]+S[i] for i in range(3)]==before
 before=tuple(G)
 for i,v in enumerate((buy*k,buy*18,buy*173)):S[i]+=v
 assert G==list(before)
 if sale:
  f=F(sale*k)/G[0];G=[v*(1-f) for v in G]
 assert G[0]==(pre+t1-sale)*k and S[0]==(opening-t1+buy)*k
 if G[0]:assert G[2]/G[0]==F(pre*145+t1*160,(pre+t1)*k)
 stats['one_transfer_axes']+=1
print(dict(stats))
req('Balance(c.General)&&Balance(c.Specific)&&c.General.Quantity==c.Cut.General&&c.Specific.Quantity==c.Cut.Specific','!HasCut(x.Opening)||!HasCut(x.Closing)','!HasCut(t.Before)||!HasCut(t.After)','!FxProductPeriodReplay.SingleEntryFillMatches(r,f,s,x.Product,x.SelectedFrom,x.SelectedThrough)','_=ReadFill(row,fill,scope,product,','from,through,single);')
outer=(D.parents[0]/'mmf-ui-next-20261223-1157/base/desktop/Mmf.Core/FxProductPeriodReplay.cs').read_text()
for z in ('static bool Amount(decimal x)=>x>=0&&x<=1000000000000m&&decimal.Round(x,12)==x','(o.Quantity==0?o.ForeignCost==0&&o.YenCost==0:o.ForeignCost>0&&o.YenCost>0)','var qty=kind==Kind.Sell?r.Sell:r.Buy;var other=kind==Kind.Sell?r.Buy:r.Sell;','qty==f.Quantity&&(other??0m)==0m','f.Quantity*f.Price==f.ForeignTotal*product.QuantityPerQuote'):assert z in outer
from fractions import Fraction as Q
m=2**96-1;vv=[-1,0,Q(1,10**13),Q(1,10**12),1,10**12,10**12+1,m]
def amt(v):return 0<=v<=10**12 and (v*10**12).denominator==1
def balance(q,f,y):return all(amt(i) for i in (q,f,y)) and ((f==0==y) if q==0 else f>0 and y>0)
accepted=total=overflowheld=0
for q,f,y,g,snap in product(vv,vv,vv,vv,(0,1)):
 ok=balance(q,f,y) and balance(g,0 if not g else 1,0 if not g else 1) and snap
 if ok: assert 0<=q+g<=2*10**12
 if q+g>m: assert not ok;overflowheld+=1
 total+=1;accepted+=int(bool(ok))
print('bounded cutoff cases',total,'accepted',accepted,'malformed overflows rejected',overflowheld,'total intake source guards',stats['source_binding'])
