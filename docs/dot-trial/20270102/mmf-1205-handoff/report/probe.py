"""Independent materialized SQLite/OOXML model of review-publication semantics.
Not Mmf.Core or WPF execution; C# fixture runs production entry points separately.
All data synthetic, unique temp directories, no external I/O."""
from pathlib import Path
import sqlite3, hashlib, json, tempfile, copy, collections, re
from decimal import Decimal as D
from openpyxl import Workbook, load_workbook

ROOT=Path(__file__).resolve().parent
BRANCHES=('dedicated','formal')
P=(Path('desktop/Mmf.Core/CustomerGeneralUnits.cs'),Path('desktop/Mmf.App/Program.cs'),Path('desktop/Mmf.Tests/Program.cs'))
PINS={'dedicated':['7a03c676','1782cb9c','77e8fb65'],'formal':['614e5500','75346674','7336d8ce']}
def blob(p):return hashlib.sha1(b'blob '+str(len(v:=p.read_bytes())).encode()+b'\0'+v).hexdigest()
def exact_source(k):
    b=ROOT/k/'base';n=ROOT/k/'candidate'
    for p,pin in zip(P,PINS[k]): assert blob(b/p).startswith(pin)
    old=(b/P[0]).read_text(); new=(n/P[0]).read_text()
    assert new.startswith(old[:-2]) # old method + all previous logic unchanged
    old_tail=old.split('    public ReportBook BuildCustomerGeneralUnitReport(',1)[1]
    assert 'PrepareCustomerGeneralUnits(customer,asOf,choices)' in old_tail
    assert 'CustomerGeneralUnitInventory(customer,asOf,rows)' in old_tail
    gate=new.split('    public ReportBook BuildReviewedCustomerGeneralUnitReport(',1)[1]
    compare=gate.index('if(!expectedRows.SequenceEqual(rows)||!expectedInventory.SequenceEqual(inventory))')
    assert gate.index('PrepareCustomerGeneralUnits(customer,asOf,expectedRows.Select(x=>x.Choice))')<compare
    assert gate.index('CustomerGeneralUnitInventory(customer,asOf,rows)')<compare
    assert compare<gate.index('throw new InvalidDataException("照合後')<gate.index('return ReferenceReports.BuildCustomerGeneralUnits(customer,asOf,rows,inventory)')
    assert gate.count('CustomerGeneralUnitInventory(')==1 and gate.count('PrepareCustomerGeneralUnits(')==1
    a=(n/P[1]).read_text().split('    void CustomerUnitsScreen(',1)[1].split('    void SpecialAnnualScreen(',1)[0]
    assert 'report.IsEnabled=check.IsEnabled&&verified!=null&&verifiedInventory!=null&&confirm.IsChecked==true' in a
    assert 'verified=null;verifiedInventory=null;' in a
    assert 'verified=checkedRows;verifiedInventory=inventoryRows;' in a
    assert 'workStore.BuildReviewedCustomerGeneralUnitReport(code,day,reviewedRows,reviewedInventory)' in a
    assert 'BuildCustomerGeneralUnitReport(code,day,chosen)' not in a
    assert '{Reset();status.Text="帳票を作成できません："+ex.Message;}' in a
    assert a.index('ShowInventory(inventoryRows);')<a.index('verified=checkedRows;verifiedInventory=inventoryRows;')
    t=(n/P[2]).read_text()
    assert 'peerReviewStore.Save(batchHoldingSnapshot with {CustomerCode=reviewCustomer})' in t
    assert t.index('var reviewedBook=annualStore.BuildReviewedCustomerGeneralUnitReport')<t.index('peerReviewStore.Save(batchHoldingSnapshot with {CustomerCode=reviewCustomer})')<t.index('var choiceOnlyBook=annualStore.BuildCustomerGeneralUnitReport')
    assert 'ReferenceReports.WriteExcel(newReviewedBook,reviewedOutput)' in t
    ws=(b/'desktop/Mmf.Core/WorkStore.cs').read_text()
    schema=re.search(r'cmd.CommandText="(CREATE TABLE work\(.*?PRAGMA user_version=1;)";',ws)[1]
    return schema

def n(s):
    if s is None:return "—"
    if isinstance(s, int):return f'{s:,}'
    d=D(s)
    text=format(d,',f')
    return text.rstrip('0').rstrip('.') if '.' in text else text
def digest(data):return hashlib.sha256(data).hexdigest().upper()
def add(con,rec):
    payload=json.dumps(rec,sort_keys=True,separators=(',',':'),ensure_ascii=False).encode()
    con.execute('INSERT INTO work VALUES(?,?,?,?,?,?,?,?)',(rec['id'],'SYN-C',rec['id'],'2023-07-01','2026-09-30',0,payload,digest(payload)))
    con.commit()
def read(con,ids):
    recs=[]
    for i,p,h in con.execute('SELECT id,payload,digest FROM work WHERE customer=? ORDER BY id',('SYN-C',)):
        assert digest(p)==h
        recs.append(json.loads(p))
    rows=tuple(sorted((r for rec in recs for r in rec['rows'] if rec['id'] in ids),key=lambda r:(r['name'],r['currency'])))
    by=collections.defaultdict(list)
    for rec in recs:
        for h in rec['holdings']:by[h['code']].append(h)
    inv=[]
    for c,h in sorted(by.items()):
        totals={x['total'] for x in h};names={x['name'] for x in h}
        matches=[r for r in rows if r['code']==c]
        total=next(iter(totals)) if len(totals)==1 else None
        status=('原本残高・照合要確認' if total is None or len(names)!=1 else
                '未照合（未計算・未選択を含む）' if not matches else
                '選択履歴・数量要確認' if len(matches)!=1 or D(matches[0]['qty'])>D(total) else
                '一般口座数量ゼロ・選択済' if D(matches[0]['qty'])==0 else '選択済・全口座数量範囲内')
        inv.append(dict(code=c,name=h[0]['name'],total=total,status=status))
    return rows,tuple(inv)
def scope(snapshot):
    rows,inv=snapshot
    matched=sum(x['status'] in ('選択済・全口座数量範囲内','一般口座数量ゼロ・選択済') for x in inv)
    return "原本残高照合：対象"+str(len(inv))+"件・範囲確認"+str(matched)+"件・要確認"+str(len(inv)-matched)+"件"
def publish(snapshot,path):
    rows,inv=snapshot
    w=Workbook();s=w.active;s.title='P001'
    s['A1']='検証用・申告不可'
    s['A4']=scope(snapshot)
    for i,r in enumerate(rows,6):
        s.cell(i,1,r['name']+'\n'+r['currency'])
        s.cell(i,2,'数量 '+n(r['qty'])+'\n円貨 '+n(r['yen']))
        s.cell(i,3,n(r['unit'])+' 円\n基準数量 '+str(r['quote'])+'\n小数 '+str(r['decimals'])+' 桁')
        s.cell(i,4,r['status']+'\n'+r['id'])
    w.save(path)
    wb=load_workbook(path);out=wb['P001']
    assert out['A1'].value=='検証用・申告不可' and out['A4'].value==scope(snapshot)
    for i,r in enumerate(rows,6):
        assert out.cell(i,2).value=='数量 '+n(r['qty'])+'\n円貨 '+n(r['yen'])
        assert out.cell(i,3).value.startswith(n(r['unit'])+' 円')
        assert all(out.cell(i,c).data_type=='s' for c in range(1,5))
    wb.close()
def old_publish(current,path):publish(current,path);return True
def new_publish(review,current,path):
    if review!=current:return False
    publish(current,path);return True

def run(k):
    schema=exact_source(k)
    row=dict(id='00000000-0000-0000-0000-000000000001',code='Z',name='Synthetic holding [Z]',currency='JPY',qty='40',yen='8000',unit='200',quote=1,decimals=0,status='株式・一般 / fixture')
    holding=dict(code='Z',name='Synthetic holding',total='100')
    a=dict(id=row['id'],rows=[row],holdings=[holding])
    results=collections.Counter()
    with tempfile.TemporaryDirectory(prefix='mmf-reviewed-syn-') as td:
        tmp=Path(td)
        # Both independent connections use the exact fixed source's work DDL;
        # payload here is deliberately a model, NOT a full WorkSnapshot.
        db=tmp/'synth.sqlite'
        con=sqlite3.connect(db);con.executescript(schema)
        add(con,a);peer=sqlite3.connect(db)
        review=read(con,[a['id']]);assert len(review[1])==1
        variants=[]
        # legitimate same-customer append: adds Y to viewed scope
        variants.append(('peer-append',{'id':'00000000-0000-0000-0000-000000000002','rows':[],'holdings':[holding,dict(code='Y',name='Synthetic holding',total='100')]}))
        # another valid source has conflicting original Z quantity
        variants.append(('peer-conflict',{'id':'00000000-0000-0000-0000-000000000003','rows':[],'holdings':[dict(holding,total='101')]}))
        # another source duplicates the identical finding, user display unchanged
        variants.append(('peer-identical',{'id':'00000000-0000-0000-0000-000000000004','rows':[],'holdings':[holding]}))
        template=tmp/'review.xlsx'
        assert new_publish(review,review,template)
        original=template.read_bytes();results['unchanged_review_publish']+=1
        for label,rec in variants:
            add(peer,rec)
            current=read(con,[a['id']]);assert current[0]==review[0]
            old=tmp/(label+'-old.xlsx');new=tmp/(label+'-new.xlsx')
            old_publish(current,old)
            results['old_publish']+=1
            allowed=new_publish(review,current,new)
            assert allowed==(label=='peer-identical')
            if allowed:results['unchanged_display_after_append_publish']+=1
            else:
                assert not new.exists()
                results['changed_inventory_hold']+=1
                corrected=tmp/(label+'-rechecked.xlsx')
                assert new_publish(current,current,corrected)
                results['fresh_review_publish']+=1
                assert template.read_bytes()==original
            peer.execute('DELETE FROM work WHERE id=?',(rec['id'],));peer.commit()
        for field,value in [('qty','41'),('yen','8001'),('unit','201'),('quote',100),('decimals',1),('status','other'),('currency','USD'),('id','different'),('code','Y'),('name','renamed')]:
            current=read(con,[a['id']]); altered=copy.deepcopy(review)
            altered[0][0][field]=value
            assert not new_publish(altered,current,tmp/('changed-'+field+'.xlsx'))
            results['changed_row_hold']+=1
        for field,value in [('total','99'),('status','different'),('code','Y'),('name','different')]:
            current=read(con,[a['id']]); altered=copy.deepcopy(review)
            altered[1][0][field]=value
            assert not new_publish(altered,current,tmp/('inventory-'+field+'.xlsx'))
            results['changed_inventory_hold']+=1
        assert not new_publish((review[0],()),review,tmp/'missing-inventory.xlsx')
        results['changed_inventory_hold']+=1
        peer.close();con.close()
    return dict(results)

report={k:{'checks':run(k),'pins':{str(p):{'before':blob(ROOT/k/'base'/p),'after':blob(ROOT/k/'candidate'/p)} for p in P}} for k in BRANCHES}
report['limitation']='Physical SQLite + XLSX independent MODEL only: no real C#/ClosedXML/WPF/Windows, no product DB. Exact source route and patch checked. Production C# fixture added but NOT_RUN.'
print(json.dumps(report,indent=2,ensure_ascii=False))
