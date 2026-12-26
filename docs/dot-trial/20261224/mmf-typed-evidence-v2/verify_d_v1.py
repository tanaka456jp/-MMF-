"""Independent structural policy model on synthetic records and byte strings.
Not .NET canonical JSON; never actual documents. Explicitly models blind spots."""
from pathlib import Path
from itertools import product
from dataclasses import dataclass,replace
import hashlib,json,tempfile,shutil,subprocess
from collections import Counter
root=Path(__file__).resolve().parent;src=root.parent/'mmf-typed-evidence-contract-20261224'
patch=src/'TYPED_MANIFEST.patch'
sha=lambda b:hashlib.sha256(b).hexdigest()
blob=lambda p:hashlib.sha1(f'blob {len(p.read_bytes())}\0'.encode()+p.read_bytes()).hexdigest()
assert sha(patch.read_bytes())=='6f8660bca5804025a5016663348a742fbf21e47238d60d912ee57a0d6fdead5e'
pins={'Mmf.Core/FxTypedEvidenceManifest.cs':'5b291c02c01e9c6517af7553f6b863edb1fc8941','Mmf.Tests/FxTypedEvidenceManifestFixture.cs':'8cac5c6de0753220e0da423663f00f405588a349','Mmf.Tests/FxMixedProductPeriodTests.cs':'63d0b40a17aa0775f7cc576a5a6337035a82c537'}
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
# Counterexamples: all labels assigned consistently, but typed input lacks an
# independently pinned label-to-document mapping or receipt-content digest.
ordinary=[('holding','a',1,1,0,'1','a'),('holding','b',2,1,0,'1','b')]
swapped=[('holding','a',2,1,0,'1','a'),('holding','b',1,1,0,'1','b')]
assert docs_ok([d0,d1]) and coords_ok(ordinary) and coords_ok(swapped)
# Freeze's reported matches can have missing target proof or contradictory quantity.
# Remaining other-code check still satisfies CheckComplete, no issues, nonempty,
# Matches. Entire modified NativePreview projection can be externally declared.
def freeze_flags(complete,issues,checks):
 return complete and not issues and bool(checks) and all(a+b==c and (a,b,c)==rp for a,b,c,rp in checks)
assert freeze_flags(True,[],[(1,1,2,(1,1,2))]) # OTHER only
assert freeze_flags(True,[],[(51,1,52,(51,1,52)),(1,1,2,(1,1,2))]) # selected ledger actually 1+1=2
evidence=dict(review='HOLD_STRUCTURAL_CHAIN_AND_UNPINNED_MAPPING_OR_LIMIT_SCOPE',patch_sha256=sha(patch.read_bytes()),pins=pins,counts=dict(counts),counterexamples={
'missing_selected_quantity_chain':'Remove all SYN quantity checks, preserve matching OTHER; recompute declared full projection pin. Freeze accepts; participant proof slots still supplied.',
'wrong_selected_quantity_chain':'SYN holdings1/2/trades+1 vs check51+1=52 internally matching; Freeze accepts if pin matches declaration.',
'label_document_swap':'Two distinct valid byte-pinned artifacts and two declared labels A/B each on page1, swapping original IDs across all respective bindings passes raw-site map uniqueness and usage; original declaration and independent receipt UUID lack assignment content pin.',
'serializer_domain':'Default JsonSerializer order/serialization semantics; no portable canonical byte format guaranteed across .NET versions. Treat as same-runtime structural projection only.'},limitations=['Source-bound Python only; .NET/Windows NOT_RUN','No actual documents or external authentication; product connection NOT_WIRED','HOLD_EXTERNAL_AUTHENTICITY / NONE always preserved'])
(root/'D_V1.json').write_text(json.dumps(evidence,indent=2)+'\n');print(json.dumps(evidence))
