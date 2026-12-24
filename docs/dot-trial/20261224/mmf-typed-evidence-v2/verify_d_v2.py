"""Independent structural policy model on synthetic records and byte strings.
Not .NET canonical JSON; never actual documents. Explicitly models blind spots."""
from pathlib import Path
from itertools import product
from dataclasses import dataclass,replace
import hashlib,json,tempfile,shutil,subprocess
from collections import Counter
root=Path(__file__).resolve().parent;src=root.parent/'mmf-typed-evidence-contract-20261224-v2'
patch=src/'TYPED_MANIFEST.patch'
sha=lambda b:hashlib.sha256(b).hexdigest()
blob=lambda p:hashlib.sha1(f'blob {len(p.read_bytes())}\0'.encode()+p.read_bytes()).hexdigest()
assert sha(patch.read_bytes())=='772db471e1faf5cf5667fa6c9e0035a2d49247800c2cd2c8425a1d847f8f8fef'
pins={'Mmf.Core/CustomerGeneralUnits.cs':'31f6955ea19abf6eb04149a0f462cb8c3635eaa7','Mmf.Core/FxTypedEvidenceManifest.cs':'e664b110d58d70e20a4dba687015cb9d08b34407','Mmf.Tests/FxTypedEvidenceManifestFixture.cs':'5dd7e3267dab251072e06e4b5438674b804bcda9','Mmf.Tests/FxMixedProductPeriodTests.cs':'63d0b40a17aa0775f7cc576a5a6337035a82c537'}
with tempfile.TemporaryDirectory(dir=root) as d:
 r=Path(d)/'cold';shutil.copytree(src/'base',r);subprocess.run(['git','apply','--check',patch],cwd=r,check=True);subprocess.run(['git','apply',patch],cwd=r,check=True)
 for f,pin in pins.items():assert blob(r/'desktop'/f)==blob(src/'candidate/desktop'/f)==pin
c=(src/'candidate/desktop/Mmf.Core/FxTypedEvidenceManifest.cs').read_text()
t=(src/'candidate/desktop/Mmf.Tests/FxTypedEvidenceManifestFixture.cs').read_text()
assert all(s in c for s in ['docs.TryAdd(d.OriginalId,d)&&rawDigests.Add(observed)','bytes!.ToArray()','d.ExpectedBytes.Length==bytes.Length','Receipt(d.CustodyReceiptId)','Projection(p)==parse.ExpectedProjection.Sha256','JsonSerializer.SerializeToUtf8Bytes(p','MaxRows=4096','raw==declaredLabel','rawPage==l.PhysicalPage.ToString(CultureInfo.InvariantCulture)','!labels.TryGetValue(raw,out var existing)||existing==l.OriginalId','pdfRows.Add((l.OriginalId,l.PhysicalPage,l.Row))','completePages.Add(page)','workbookRows.Add((l.OriginalId,l.SheetOrdinal,l.Row))','l.OriginalId!=parse.WorkbookOriginalId','required.Remove(proof.Key)','active.Select(r=>r.OperationId).Distinct().Count()==active.Length','r.Operation.Revision==h.Revision?r.Operation==h:r.Operation.Digest!=h.Digest','proof.DeclaredOperationId==receipt.OperationId&&proof.DeclaredPin==receipt.Operation','Disposition=>"HOLD_EXTERNAL_AUTHENTICITY"','ExecutionAuthority=>"NONE"'])
assert 'result.CheckComplete&&result.CheckIssues.Count==0&&result.Checks.Count>0&&result.Checks.All(c=>c.Matches)' in c
assert 'FxTypedEvidenceManifestFixture.Run(check,reject)' in (src/'candidate/desktop/Mmf.Tests/FxMixedProductPeriodTests.cs').read_text()
assert 'non-document synthetic bytes' in t
@dataclass(frozen=True)
class Doc:
 id:int;receipt:int;raw:bytes;digest:str;length:int;whole:bool;independent:bool;kind:str;limit:int
def document(id,receipt,raw,kind='pdf',limit=100):return Doc(id,receipt,raw,sha(raw),len(raw),True,True,kind,limit)
d0=document(1,1,b'A');d1=document(2,2,b'B')
def docs_ok(ds):
 ids=set();hashes=set();receipts=set()
 for d in ds:
  if not(d.id and d.receipt and d.id not in ids and d.receipt not in receipts and d.digest not in hashes and d.whole and d.independent and d.raw and d.digest==sha(d.raw) and d.length==len(d.raw) and (1<=d.limit<=(10000 if d.kind=='pdf' else 256)) and d.kind in ('pdf','xlsx')):return False
  ids.add(d.id);receipts.add(d.receipt);hashes.add(d.digest)
 return True
counts=Counter()
for id,receipt,data,declared,lenok,whole,indep,kind,limit in product([0,1,2],[0,1,2],[b'',b'A',b'B'],[0,1],[0,1],[0,1],[0,1],['pdf','xlsx','unknown'],[0,1,256,257,10001]):
 a=replace(d1,id=id,receipt=receipt,raw=data,digest=sha(data) if declared else 'bad',length=len(data) if lenok else len(data)+1,whole=bool(whole),independent=bool(indep),kind=kind,limit=limit)
 expected=id==2 and receipt==2 and data==b'B' and declared and lenok and whole and indep and 1<=limit<=(10000 if kind=='pdf' else 256) and kind in ['pdf','xlsx']
 assert docs_ok([d0,a])==bool(expected)
 counts['raw_docs_cases']+=1;counts['raw_docs_pass' if expected else 'raw_docs_hold']+=1
# PDF physical identity does not depend on independent receipt labels.
def coords_ok(entries):
 complete=set();trades=set();rows=set();labels={}
 for role,label,id,page,row,rawpage,declared in entries:
  if not 1<=id<=2 or not 1<=page<=5 or rawpage!=str(page) or label!=declared or (label in labels and labels[label]!=id):return False
  labels[label]=id;key=(id,page)
  if role=='trade':
   if row<1 or key in complete or (id,page,row) in rows:return False
   trades.add(key);rows.add((id,page,row))
  else:
   if row or key in trades or key in complete:return False
   complete.add(key)
 return True
for r1,r2,doc2,p2,row1,row2,label2 in product(['holding','trade','proof'],['holding','trade','proof'],[1,2],[-1,0,1,2,5,6],[0,1,2],[0,1,2],['a','b']):
 one=(r1,'a',1,1,row1,'1','a');two=(r2,label2,doc2,p2,row2,str(p2),label2)
 base=(1<=p2<=5 and ((row1>0)==(r1=='trade')) and ((row2>0)==(r2=='trade')) and not(label2=='a' and doc2!=1))
 overlap=(doc2==1 and p2==1)
 expected=base and (not overlap or r1==r2=='trade' and row1!=row2)
 assert coords_ok([one,two])==expected
 counts['coord_cases']+=1;counts['coord_pass' if expected else 'coord_hold']+=1
for token in ['1','01','1 ',' 1','P.1','１','1\n','+1','1.0','0','-1']:
 assert coords_ok([('holding','a',1,1,0,token,'a')])==(token=='1')
 counts['literal_page_cases']+=1
# Receipt slot and active operation identity.
def active_ok(active,head):
 ids,ops,revs,digests=[set() for _ in range(4)]
 for i,op,rev,digest,kind in active:
  if not all([i,op,digest]) or kind not in ('reg','correct') or not(1<=rev<=head[0]):return False
  if rev==head[0] and digest!=head[1] or rev!=head[0] and digest==head[1]:return False
  for x,s in zip((i,op,rev,digest),(ids,ops,revs,digests)):
   if x in s:return False
   s.add(x)
 return len(active)>=2
for tid,op,rev,digest,kind in product([0,1,2],[0,1,2],[0,1,2,3,4],['A','B','C'],['reg','correct','cancel']):
 v=active_ok([(1,1,1,'A','reg'),(tid,op,rev,digest,kind)],(3,'C'))
 e=tid==op==2 and ((rev==2 and digest=='B') or (rev==3 and digest=='C')) and kind in ('reg','correct')
 assert v==e;counts['active_cases']+=1;counts['active_pass' if v else 'active_hold']+=1

# Re-review actual changed quantity helper and mapping serialization domain.
helper=(src/'candidate/desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
before=(src/'base/desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
assert helper==before.replace('    static bool InventoryChain(', '    internal static bool InventoryChain(')
assert blob(src/'base/desktop/Mmf.Core/CustomerGeneralUnits.cs')=='00ed230d004deb03af31962412c5e793252c56f1'
assert all(a in c for a in ['p.Checks.All(c=>sec.Any(s=>s.Code==c.Code))','foreach(var v in sec)','WorkStore.InventoryChain([v],p.Rows.Where(r=>r.Code==v.Code).ToArray()','p.Holdings.Where(r=>r.Code==v.Code).ToArray(),p.Checks.Where(r=>r.Code==v.Code).ToArray(),dates)','Receipt(x.Mapping.ReceiptId)','input.Mapping.IndependentlyRetainedDeclared','Sha(input.Mapping.ExpectedMapping.Sha256)','Originals=artifacts.Select(a=>a.Declaration).ToArray()','Parse=parse,HoldingBindings=hb,TradeBindings=tb,DeclaredGlobalHead=h,DeclaredActiveReceipts=active','Proofs=proofs,x.IndependentCompleteDeclarations,MappingReceiptId=x.Mapping.ReceiptId','Version+" / TypedMapping\\0"','==x.Mapping.ExpectedMapping.Sha256'])
assert all(a in t for a in ['repinned projection with selected check missing','matching reported but wrong independent quantity chain','unknown code check is not part of full ledger','legitimate zero sparse unrelated code preserved','unchanged separately retained typed mapping pin detects document substitution','self-generated replacement mapping receipt can never prove external authenticity'])
# Exact same native chain body reviewed independently in another task, plus
# cross-code mandatory check / sparse behavior independently exhaustively checked.
from bisect import bisect_left
def chain(opening,closing,holdings,rows,checks,count,dates=(0,4,9)):
 if len(dates)<2 or len(dates)>400 or count!=len(rows) or len(dict(holdings))!=len(holdings) or len({k[0] for k in checks})!=len(checks):return False
 if any(q<0 for d,q in holdings):return False
 if any(day not in dates[1:] or a+b!=c or (a,b,c)!=r for day,a,b,c,r in checks):return False
 h=dict(holdings);cs={d:(a,b,c) for d,a,b,c,r in checks};delta={}
 for day,b,s in rows:
  if day not in range(dates[0]+1,dates[-1]+1) or b<0 or s<0:return False
  k=dates[bisect_left(dates,day)];delta[k]=delta.get(k,0)+b-s
 prior=h.get(dates[0],0)
 if opening!=prior:return False
 for k in dates[1:]:
  cl=h.get(k,0);de=delta.get(k,0)
  if prior+de!=cl:return False
  if k in cs and cs[k]!=(prior,de,cl):return False
  if k not in cs and (prior or cl or k in delta):return False
  prior=cl
 return prior==closing
def check(d,p,de,c):return d,p,de,c,(p,de,c)
for start,a,b,dense in product(range(4),range(-3,4),range(-3,4),[False,True]):
 mid=start+a;end=mid+b
 if min(start,mid,end)<0:continue
 h=[(d,q) for d,q in [(0,start),(4,mid),(9,end)] if q or dense]
 rows=[(d,max(de,0),max(-de,0)) for d,de in [(2,a),(7,b)] if de]
 cs=[check(d,p,de,cl) for d,p,de,cl in [(4,start,a,mid),(9,mid,b,end)] if p or de or cl]
 valid=(start,end,h,rows,cs,len(rows))
 assert chain(*valid)
 counts['full_chain_normal']+=1
 for modified in [(start+1,end,h,rows,cs,len(rows)),(start,end+1,h,rows,cs,len(rows)),(start,end,h,rows,cs,len(rows)+1)]:
  assert not chain(*modified);counts['full_chain_reject']+=1
 for i,x in enumerate(cs):
  d,p,de,cl,r=x
  altered=cs[:i]+[check(d,p+1,de,cl+1)]+cs[i+1:]
  assert not chain(start,end,h,rows,altered,len(rows))
  assert not chain(start,end,h,rows,cs[:i]+cs[i+1:],len(rows))
  counts['selected_chain_changed_reject']+=2
 # One code's valid checks must not substitute for another's invalid chain.
 if cs:
  assert not chain(start,end,h,rows,[],len(rows))
  counts['target_missing_check_reject']+=1
assert chain(0,0,[],[],[],0)
assert not chain(1,2,[(0,1),(9,2)],[(7,1,0)],[check(9,51,1,52)],1)
# Separate pin model over exact ordered JSON representations; not CLR encoding.
# Changed inputs must not match the unchanged digest; repin is still HOLD.
from copy import deepcopy
version='MMF_FX_TYPED_EVIDENCE_V2'
manifest={'Version':version,'Scope':{'owner':'A','custodian':'B','code':'SYN','currency':'USD','unit':'stock'},
'Originals':[{'id':1,'rawSHA':sha(b'A'),'custody':101},{'id':2,'rawSHA':sha(b'B'),'custody':102}],
'Parse':{'receipt':200,'rawSHA':sha(b'W'),'projection':sha(b'P'),'sheet':2},
'HoldingBindings':[{'code':'SYN','raw':'a','original':1,'page':1,'receipt':301},{'code':'SYN','raw':'b','original':2,'page':1,'receipt':302}],
'TradeBindings':[{'row':11,'raw':'a','original':1,'page':2,'pdfrow':4,'receipt':401},{'row':12,'raw':'b','original':2,'page':2,'pdfrow':5,'receipt':402}],
'DeclaredGlobalHead':[3,'GLOBAL'],'DeclaredActiveReceipts':[[1,61,1,'ONE'],[2,62,3,'GLOBAL']],
'Proofs':[{'role':'debit','doc':9,'page':3,'receipt':501},{'role':'credit','doc':9,'page':4,'receipt':502}],
'IndependentCompleteDeclarations':True,'MappingReceiptId':1000}
def mp(m,domain='TypedMapping'):
 return sha((version+' / '+domain+'\0').encode()+json.dumps(m,separators=(',',':'),ensure_ascii=True).encode())
pin=mp(manifest)
assert pin!=mp(manifest,'NativePreview')
for doc_swap,holding_row,trade_row,scope,declared_head,active_op,receipt,proof_swap,order in product([0,1],repeat=9):
 m=deepcopy(manifest)
 if doc_swap:
  for group in ['HoldingBindings','TradeBindings']:
   for v in m[group]:v['original']=3-v['original']
 if holding_row:m['HoldingBindings'][0]['page']+=1
 if trade_row:m['TradeBindings'][0]['pdfrow']+=1
 if scope:m['Scope']['owner']='other'
 if declared_head:m['DeclaredGlobalHead'][1]='altered'
 if active_op:m['DeclaredActiveReceipts'][0][1]=60
 if receipt:m['MappingReceiptId']+=1
 if proof_swap:m['Proofs'][0]['page'],m['Proofs'][1]['page']=m['Proofs'][1]['page'],m['Proofs'][0]['page']
 if order:m['Originals'].reverse()
 ok=not any([doc_swap,holding_row,trade_row,scope,declared_head,active_op,receipt,proof_swap,order])
 assert (mp(m)==pin)==ok
 counts['mapping_pin_cases']+=1
 counts['mapping_pin_preserved' if ok else 'mapping_pin_reject']+=1
 # Even matching independent or self-created pin cannot assert data authenticity.
 assert 'Disposition=>"HOLD_EXTERNAL_AUTHENTICITY"' in c and 'ExecutionAuthority=>"NONE"' in c
 counts['always_authority_none']+=1
evidence=dict(review='REVIEWED_LIMITED_DETACHED_TYPED_V2',fixed_parent='b752869910dee69a2116cd07750fb626fc1dcaef',patch_sha256=sha(patch.read_bytes()),pins=pins,counts=dict(counts),v1_counterexamples={'missing_selected_quantity_chain':'V2 shared InventoryChain plus all known check codes','self_matching_wrong_quantity':'V2 recomputes every code from actual rows and holdings, rejects internally matched but inconsistent check','label_document_swap':'V2 unchanged independently retained pin rejects swapping binding IDs, re-pinning changed evidence cannot authenticate anything'},limitations=['Python source contract model only; .NET/Windows/C# NOT_RUN','No CLR serializer portability/canonical byte guarantee across versions','No raw PDF/XLSX parse, complete document lineage, authenticity, independent receipt acquisition or physical-source independence proof','Product connection NOT_WIRED; HOLD_EXTERNAL_AUTHENTICITY / NONE always'])
(root/'D_V2.json').write_text(json.dumps(evidence,indent=2)+'\n')
print(json.dumps(evidence))
