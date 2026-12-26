"""Synthetic source-bound contract tests; NOT C# execution or document authentication."""
from pathlib import Path
from hashlib import sha256,sha1
from itertools import product
import json,subprocess,tempfile,shutil,unicodedata
root=Path(__file__).resolve().parent
source=(root/'candidate/desktop/Mmf.Core/FxTypedEvidenceManifest.cs').read_text()
fixture=(root/'candidate/desktop/Mmf.Tests/FxTypedEvidenceManifestFixture.cs').read_text()
def digest(x):return sha256(x).hexdigest().upper()
def blob(x):return sha1(b'blob '+str(len(x)).encode()+b'\0'+x).hexdigest()
for exact in [
 'var detached=bytes!.ToArray();','SHA256.HashData(detached)','observed==d!.ExpectedBytes.Sha256',
 'docs.TryAdd(d.OriginalId,d)&&rawDigests.Add(observed)','parse.WorkbookBytes==workbook.ExpectedBytes',
 'Projection(p)==parse.ExpectedProjection.Sha256','Securities=Bound(p.Securities','Holdings=Bound(p.Holdings',
 'rawPage==l.PhysicalPage.ToString(CultureInfo.InvariantCulture)','labels[raw]=l.OriginalId',
 'pdfRows.Add((l.OriginalId,l.PhysicalPage,l.Row))','completePages.Add(page)',
 'l.OriginalId!=parse.WorkbookOriginalId&&workbookRows.Add','required.Remove(proof.Key)',
 'proof.DeclaredOperationId==receipt.OperationId&&proof.DeclaredPin==receipt.Operation',
 'usedOriginals.SetEquals(docs.Keys)','Disposition=>"HOLD_EXTERNAL_AUTHENTICITY"','ExecutionAuthority=>"NONE"',
 'char.IsSurrogatePair(s,i)'
]:
 assert exact in source,exact
assert not any(x in source for x in ['File.Open','FileStream','RestoreFxReview','ReadVerified(','TransferEvent(','AppendFxReview(','File.Write','Directory.Create'])
assert all(x in fixture for x in ('different source labels cannot reuse same raw document physical page','same raw bytes under another filename','same native workbook cannot supply independent proof','whole projection includes other securities','raw byte pin not a parsed projection pin','physical receipt claim must bind exact individual operation cursor'))
# Raw artifact equality, independently supplied byte hash/len and uniqueness.
raw_a=b'fictional bytes A';raw_b=b'fictional bytes B';ra=digest(raw_a);rb=digest(raw_b)
raw_total=raw_ok=0
for ids,bytes_pair,declared,lns,claims,receipts in product(product(range(2),repeat=2),product([raw_a,raw_b],repeat=2),product([ra,rb],repeat=2),product([len(raw_a),len(raw_a)+1],repeat=2),product([False,True],repeat=2),product(range(2),repeat=2)):
    got=all(claims) and len(set(ids))==2 and len(set(receipts))==2 and len({digest(b) for b in bytes_pair})==2 and all(digest(b)==d and len(b)==l for b,d,l in zip(bytes_pair,declared,lns))
    exp=all(claims) and all(digest(b)==d and len(b)==l for b,d,l in zip(bytes_pair,declared,lns)) and ids[0]!=ids[1] and receipts[0]!=receipts[1] and bytes_pair[0]!=bytes_pair[1]
    assert got==exp
    raw_total+=1;raw_ok+=int(got)
# Page-collision oracle: complete holding/proof role occupies whole physical
# page. Only two distinct ordinary rows on one page may coexist.
loc_total=loc_ok=0
for roles,docs,pages,rows,labels in product(product(('holding','trade','proof'),repeat=2),product((0,1),repeat=2),product((1,2),repeat=2),product((0,1,2),repeat=2),product(('label alpha','label alias'),repeat=2)):
    occupied=set();trade_pages=set();trade_rows=set();seen_labels={};got=True
    for role,d,p,r,label in zip(roles,docs,pages,rows,labels):
        if role!='proof':
            if label in seen_labels and seen_labels[label]!=d:got=False;break
            seen_labels[label]=d
        k=(d,p)
        if role=='trade':
            v=(d,p,r)
            if not r>0 or k in occupied or v in trade_rows:got=False;break
            trade_rows.add(v);trade_pages.add(k)
        else:
            if r!=0 or k in occupied or k in trade_pages:got=False;break
            occupied.add(k)
    proper=all((r>0 if role=='trade' else r==0) for r,role in zip(rows,roles))
    bind=not (roles[0]!='proof' and roles[1]!='proof' and labels[0]==labels[1] and docs[0]!=docs[1])
    samepage=docs[0]==docs[1] and pages[0]==pages[1]
    noncollide=not samepage or roles==('trade','trade') and rows[0]!=rows[1]
    exp=proper and bind and noncollide
    assert got==exp,(roles,docs,pages,rows,labels)
    loc_total+=1;loc_ok+=int(got)
# Actual raw string equality to typed canonical integer; impossible to
# use "P.1", "01", lexical aliases or Unicode digit lookalikes as new locations.
page_total=page_ok=0
for typed,token in product(range(1,9),[str(i) for i in range(1,9)]+['01','P.1','p.1','１',' 1','1 ','+1','1.0','']):
    got=token==str(typed)
    exp=token.isascii() and token.isdecimal() and token==str(int(token)) and int(token)==typed
    assert got==exp
    page_total+=1;page_ok+=int(got)
# Projection domain and all-content/order separation: JSON is only a Python
# stand-in, not the exact CLR encoding. No claim of source parser fidelity.
def projection(obj):return digest(b'MMF_FX_TYPED_EVIDENCE_V2 / NativePreview\0'+json.dumps(obj,separators=(',',':')).encode())
whole={'securities':['SYN','OTHER'],'rows':[1,2],'holdings':[1,2,3,4],'checks':[1,2],'complete':True}
baseline=projection(whole)
project_total=project_ok=0
for field in whole:
    for mode in ('same','empty','reorder','replace'):
        x=dict(whole);v=whole[field]
        if mode=='empty':x[field]=[] if isinstance(v,list) else False
        elif mode=='reorder':x[field]=list(reversed(v)) if isinstance(v,list) else v
        elif mode=='replace':x[field]=['different'] if isinstance(v,list) else False
        got=projection(x)==baseline
        assert got==(x==whole)
        project_total+=1;project_ok+=int(got)
assert baseline!=digest(json.dumps(whole,separators=(',',':')).encode()) and baseline not in (ra,rb)
# Proof slot uniqueness/exact coverage and per-operation receipt binding.
required=['terms','custody','global']+[f'{i}/{role}' for i in ('a','b') for role in ('receipt','inventory','debit','credit','carry','continuity')]+[f'{d}/{role}' for d in ('begin','end') for role in ('count','general','specific')]+['settlement/11']
assert len(required)==22
slot_total=slot_ok=0
for index,v,remove,append in product(range(22),required,[False,True],[False,True]):
    roles=list(required);roles[index]=v
    if remove:roles.pop(index)
    if append:roles.append('other')
    left=set(required);got=len(roles)==len(left)
    if got:
        for role in roles:
            if role not in left:got=False;break
            left.remove(role)
    got=got and not left
    assert got==(len(roles)==22 and sorted(roles)==sorted(required))
    slot_total+=1;slot_ok+=int(got)
receipt_total=receipt_ok=0
for r1,r2,id1,id2,h in product((1,3),(1,3),('op1','op2'),('op1','op2'),(1,3)):
    # Original claimed active receipt set has A=(r1/op1), B=(r3/op2).
    got=r1==1 and r2==3 and id1=='op1' and id2=='op2' and h==3
    assert got==((r1,id1,r2,id2,h)==(1,'op1',3,'op2',3))
    receipt_total+=1;receipt_ok+=int(got)
# Source-shared chain: exact unchanged body, plus every indexed code.
base_chain=(root/'base/desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
new_chain=(root/'candidate/desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
assert new_chain==base_chain.replace('    static bool InventoryChain(','    internal static bool InventoryChain(',1)
assert 'foreach(var v in sec)' in source and 'WorkStore.InventoryChain([v]' in source and 'p.Checks.All(c=>sec.Any(s=>s.Code==c.Code))' in source
chain_total=chain_ok=0
# Independent replay model: quantities 0,1,2 across two exact source dates,
# optional sparse zeros, missing/extra/incorrect internally balanced checks.
for opening,closing,delta,holding0,holding1,trade_present,reported,unknown in product(range(3),range(3),[-1,0,1],[0,1],[0,1],[0,1],[None,(0,0,0),(1,1,2),(51,1,52),(1,0,1),(0,1,1),(2,-1,1)],[0,1]):
    q0=opening if holding0 else 0;q1=closing if holding1 else 0
    movement=delta if trade_present else 0
    got=not unknown and q0==opening and q1==closing and q0+movement==q1 and (reported==(q0,movement,q1) if reported is not None else q0==q1==0 and not trade_present)
    expected=not unknown and opening==(opening if holding0 else 0) and closing==(closing if holding1 else 0) and closing-opening==movement and ((reported is not None and reported==(opening,movement,closing)) or reported is None and opening==closing==0 and not trade_present)
    assert got==expected
    chain_total+=1;chain_ok+=int(got)
# Separate typed mapping pin: exact raw doc/receipt IDs, parse declaration,
# all role and per-operation bindings. Changed doc association with same raw
# byte pins and projection digest must differ unless new external pin supplied.
assert 'MappingReceiptId=x.Mapping.ReceiptId' in source and 'mappingHash.AppendData(manifestBytes)' in source
assert '==x.Mapping.ExpectedMapping.Sha256' in source
assert 'Originals=artifacts.Select(a=>a.Declaration).ToArray()' in source and 'HoldingBindings=hb,TradeBindings=tb' in source
assert 'DeclaredActiveReceipts=active' in source and 'Proofs=proofs' in source
def mapping_pin(m):return digest(b'MMF_FX_TYPED_EVIDENCE_V2 / TypedMapping\0'+json.dumps(m,separators=(',',':')).encode())
whole_mapping={'raw_pins':[ra,rb],'original_ids':['A','B'],'scope':'SYN','parse_pin':baseline,
    'holding':[{'label':'alpha','id':'A','page':1,'receipt':11},{'label':'beta','id':'B','page':1,'receipt':12}],
    'trade':[{'label':'alpha','id':'A','page':2,'row':1,'receipt':13},{'label':'beta','id':'B','page':2,'row':1,'receipt':14}],
    'proof':[{'role':'global','pin':'g','receipt':15},{'role':'op-A','pin':'a','receipt':16}],
    'global':'g','active':['A','B'],'mapping_receipt':17}
expected=mapping_pin(whole_mapping)
mapping_total=mapping_ok=0
for hswap,tswap,rswap,oswap,global_swap,receipt_swap in product([0,1],repeat=6):
    m=json.loads(json.dumps(whole_mapping))
    if hswap:
        for t in m['holding']:t['id']='B' if t['id']=='A' else 'A'
    if tswap:
        for t in m['trade']:t['id']='B' if t['id']=='A' else 'A'
    if rswap:m['proof'][1]['receipt']=18
    if oswap:m['original_ids'].reverse()
    if global_swap:m['global']='other'
    if receipt_swap:m['mapping_receipt']=19
    got=mapping_pin(m)==expected
    assert got==(not any((hswap,tswap,rswap,oswap,global_swap,receipt_swap)))
    mapping_total+=1;mapping_ok+=int(got)
# Byte-exact patch replay
a=subprocess.run(['git','diff','--no-index','--','base/desktop','candidate/desktop'],cwd=root,capture_output=True)
assert a.returncode==1
patch=a.stdout.replace(b'a/base/desktop/',b'a/desktop/').replace(b'a/candidate/desktop/',b'a/desktop/').replace(b'b/candidate/desktop/',b'b/desktop/')
(root/'TYPED_MANIFEST.patch').write_bytes(patch)
with tempfile.TemporaryDirectory(dir=root) as t:
    d=Path(t)/'tree';shutil.copytree(root/'base',d)
    subprocess.run(['git','apply','--check',str(root/'TYPED_MANIFEST.patch')],cwd=d,check=True)
    subprocess.run(['git','apply',str(root/'TYPED_MANIFEST.patch')],cwd=d,check=True)
    for f in (root/'candidate').rglob('*.cs'):assert (d/f.relative_to(root/'candidate')).read_bytes()==f.read_bytes()
counts={k:{'total':n,'allowed_structurally':o,'held':n-o} for k,n,o in [('raw_sha_and_receipt',raw_total,raw_ok),('typed_role_location',loc_total,loc_ok),('canonical_page',page_total,page_ok),('projection_domain',project_total,project_ok),('proof_slot_coverage',slot_total,slot_ok),('effective_receipt_binding',receipt_total,receipt_ok),('full_quantity_chain',chain_total,chain_ok),('separate_mapping_pin',mapping_total,mapping_ok)]}
payload={'fixed_parent':'b752869910dee69a2116cd07750fb626fc1dcaef','model':counts,'patch_sha256':sha256(patch).hexdigest(),'pins':{str(f.relative_to(root/'candidate')):blob(f.read_bytes()) for f in (root/'candidate').rglob('*.cs')},'fixed_blobs':{f.name:blob(f.read_bytes()) for f in (root/'fixed').glob('*')},'native_csharp':'NOT_RUN','windows':'NOT_RUN','external_authenticity':'HOLD','product_connection':'NOT_WIRED','execution_authority':'NONE'}
(root/'AUTHOR.json').write_text(json.dumps(payload,indent=2)+'\n')
print(json.dumps(payload,indent=2))
