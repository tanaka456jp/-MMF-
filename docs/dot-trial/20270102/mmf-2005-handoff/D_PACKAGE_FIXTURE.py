import shutil,tempfile,json,subprocess,sys,copy,hashlib
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook
ROOT=Path(__file__).resolve().parent
base=ROOT/'root/old'
new=ROOT/'root/new'
ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
def run(root,script,*args):
 return subprocess.run([sys.executable,str(root/script),*map(str,args)],cwd=root,capture_output=True,text=True,timeout=30)
def setup(root):
 for item in ('LedgerSchema_v1.json','LedgerGenerator.py','LedgerValidator.py'):shutil.copyfile(base/item,root/item)
 sch=json.loads((root/'LedgerSchema_v1.json').read_text())
 rid="9fc35bd5-2685-4638-bdfc-15a819772354"
 source=b"independent synthetic"
 (root/'sources').mkdir();(root/'sources/0001.csv').write_bytes(source)
 (root/'request.json').write_text(json.dumps(dict(schema_id=sch['schema_id'],schema_version=sch['version'],request_id=rid,sources=[dict(archive_path='sources/0001.csv',sha256=hashlib.sha256(source).hexdigest().upper(),bytes=len(source))])))
 wb=Workbook();wb.remove(wb.active)
 for name,columns in sch['sheets'].items():wb.create_sheet(name).append(columns)
 for key,val in [('schema_id',sch['schema_id']),('schema_version',sch['version']),('request_id',rid)]:wb['_MMF_SCHEMA'].append([key,val])
 wb.create_sheet('Ordinary').append(['hello'])
 template=root/'LedgerTemplate_v1.xlsx';wb.save(template)
 rows=[]
 for i in (1,2):
  row=dict.fromkeys(sch['sheets']['_MMF_TRANSACTIONS'],'')
  row.update(trade_id='fiction'+str(i),security_id='SYN-GROWTH',security_name='Synthetic Fund',security_type='MMF',account_type='GENERAL',trade_date='2024-02-29',settlement_date='2024-03-01',transaction_type='BUY',currency='USD',quantity='2.1',foreign_amount='50.35',yen_amount='8000',fee_foreign='0',fee_yen='0',source_file='sources/0001.csv',source_page='alpha',source_row=str(i),note='safe synthetic')
  rows.append(row)
 (root/'extracted.json').write_text(json.dumps(dict(request_id=rid,transactions=rows,balances=[],issues=[])))
 delivery=root/'delivery.xlsx';p=run(root,'LedgerGenerator.py',root/'extracted.json',delivery);assert p.returncode==0,p.stderr
 return template.read_bytes(),delivery.read_bytes()
def mutation(source,out,part,coord,kind):
 with ZipFile(source) as z,ZipFile(out,'w') as target:
  for info in z.infolist():
   data=z.read(info)
   if info.filename==part:
    tree=ET.fromstring(data);sheet=tree.find(ns+'sheetData')
    cell=next((c for row in sheet for c in row if c.get('r')==coord),None)
    assert cell is not None,(part,coord)
    orig=cell.find('.//'+ns+'t').text
    if kind=='duplicate-is-first-empty':
     cell.insert(0,ET.Element(ns+'is'))
    elif kind=='duplicate-is-identical':
     cell.append(copy.deepcopy(cell.find(ns+'is')))
    elif kind=='inline-mixed-v-empty':
     ET.SubElement(cell,ns+'v')
    elif kind in ('duplicate-v-first-empty','duplicate-v-identical','str-only','numeric-empty','str-inline-only'):
     cell.remove(cell.find(ns+'is'))
     cell.set('t','str')
     if kind=='str-inline-only':
      ET.SubElement(ET.SubElement(cell,ns+'is'),ns+'t').text=orig
     elif kind=='numeric-empty':
      cell.set('t','n')
     else:
      if kind=='duplicate-v-first-empty':ET.SubElement(cell,ns+'v')
      ET.SubElement(cell,ns+'v').text=orig
      if kind=='duplicate-v-identical':ET.SubElement(cell,ns+'v').text=orig
    elif kind=='rich':
     c=cell.find(ns+'is');c.remove(c.find(ns+'t'))
     for x in (orig[:1],orig[1:]):
      r=ET.SubElement(c,ns+'r'); ET.SubElement(r,ns+'t').text=x
    elif kind=='rich-phonetic':
     c=cell.find(ns+'is');ph=ET.SubElement(c,ns+'rPh');ph.set('sb','0');ph.set('eb','1');ET.SubElement(ph,ns+'t').text='Fiction phonetic'
    elif kind=='nested-v':
     ET.SubElement(ET.SubElement(cell,ns+'extLst'),ns+'v').text='alternate'
    elif kind=='nested-is':
     ET.SubElement(ET.SubElement(cell,ns+'extLst'),ns+'is')
    elif kind=='raw-direct':
     cell.text='fiction alternate'
    elif kind=='mixed-rich-plain':
     ET.SubElement(ET.SubElement(cell.find(ns+'is'),ns+'r'),ns+'t').text='alternate'
    elif kind=='duplicate-simple-t':
     ET.SubElement(cell.find(ns+'is'),ns+'t').text='alternate'
    elif kind=='normal':pass
    else:raise AssertionError(kind)
    data=ET.tostring(tree)
   target.writestr(copy.copy(info),data)
def main():
 records=[]
 with tempfile.TemporaryDirectory(dir=ROOT) as td:
  root=Path(td);template,delivery=setup(root)
  cases=['duplicate-is-first-empty','duplicate-is-identical','inline-mixed-v-empty','duplicate-v-first-empty','duplicate-v-identical','str-only','str-inline-only','rich','rich-phonetic','nested-v','nested-is','raw-direct','mixed-rich-plain','duplicate-simple-t','normal']
  for mode,body in [('template',template),('delivery',delivery)]:
   original=root/'original.xlsx';original.write_bytes(body)
   # additional optional cell note for delivery
   targets=[('xl/worksheets/sheet2.xml','C1' if mode=='template' else 'C2'),('xl/worksheets/sheet5.xml','A1')] 
   if mode=='delivery':
    with ZipFile(original) as z:
     sheet=ET.fromstring(z.read(targets[0][0])).find(ns+'sheetData')
     note=next(c for c in sheet[0] if c.find('.//'+ns+'t').text=='note').get('r')
    targets.append((targets[0][0],note[:-1]+'2'))
   for part,coord in targets:
    for kind in cases+(['numeric-empty'] if mode=='delivery' and coord==targets[-1][1] else []):
     changed=root/'changed.xlsx';mutation(original,changed,part,coord,kind);sha=hashlib.sha256(changed.read_bytes()).hexdigest()
     rec=dict(mode=mode,part=part,coord=coord,kind=kind)
     for lane,src in [('old',base),('new',new)]:
      shutil.copyfile(src/'LedgerValidator.py',root/'LedgerValidator.py')
      if mode=='delivery':p=run(root,'LedgerValidator.py',changed,'--explain-preview')
      else:
       (root/'LedgerTemplate_v1.xlsx').write_bytes(changed.read_bytes())
       output=root/'out.xlsx';output.unlink(missing_ok=True)
       p=run(root,'LedgerGenerator.py',root/'extracted.json',output)
       assert output.exists()==(p.returncode==0)
       assert hashlib.sha256((root/'LedgerTemplate_v1.xlsx').read_bytes()).hexdigest()==sha
      assert hashlib.sha256(changed.read_bytes()).hexdigest()==sha
      rec[lane]=dict(PASS=p.returncode==0,reason=p.stderr.splitlines()[-1] if p.stderr else '')
     records.append(rec);print(rec,flush=True)
 (ROOT/'root_literal_independent.json').write_text(json.dumps(records,indent=2))
if __name__=='__main__':main()
