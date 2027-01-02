"""Independent physical synthetic XLSX template ambiguity + exact CLI generator.
Uses actual authored template and extracted/manifest docs, not customer data.
"""
import sys,pathlib,tempfile,shutil,json,hashlib,copy,subprocess
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from openpyxl import Workbook
ROOT=pathlib.Path(__file__).resolve().parents[1]
tools=pathlib.Path(sys.argv[1]).resolve()
generator=pathlib.Path(sys.argv[2]).resolve()
validator=pathlib.Path(sys.argv[3]).resolve()
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
ID='7abcd010-1234-4234-8234-abcdef123456'
schema=json.loads((tools/'LedgerSchema_v1.json').read_text())
records=[]
for case in ('normal','blank_style_cell','omit_row_refs','omit_cell_refs','partial_implicit','duplicate_wrong_cell_then_correct',
             'duplicate_wrong_row_then_correct','descending_unique_header','wrong_row_ref_then_correct','duplicate_schema_value','width_excess'):
 with tempfile.TemporaryDirectory(prefix='mmf-template-d-') as tmp:
  d=pathlib.Path(tmp)
  for name,path in [('LedgerSchema_v1.json',tools/'LedgerSchema_v1.json'),('LedgerGenerator.py',generator),('LedgerValidator.py',validator)]:shutil.copyfile(path,d/name)
  (d/'sources').mkdir();raw=b'fictional source from independent fixture'
  (d/'sources/0001.csv').write_bytes(raw)
  (d/'request.json').write_text(json.dumps(dict(schema_id=schema['schema_id'],schema_version=schema['version'],request_id=ID,
   sources=[dict(archive_path='sources/0001.csv',sha256=hashlib.sha256(raw).hexdigest().upper(),bytes=len(raw))])))
  wb=Workbook();wb.remove(wb.active)
  for name,h in schema['sheets'].items():wb.create_sheet(name).append(h)
  for key,val in [('schema_id',schema['schema_id']),('schema_version',schema['version']),('request_id',ID)]:wb['_MMF_SCHEMA'].append([key,val])
  if case=='blank_style_cell':wb['_MMF_TRANSACTIONS']['A2'].number_format='@'
  original=d/'original-template.xlsx';wb.save(original);wb.close()
  template=d/'LedgerTemplate_v1.xlsx'
  ix=list(schema['sheets']).index('_MMF_SCHEMA' if case=='duplicate_schema_value' else '_MMF_TRANSACTIONS')+1
  member=f'xl/worksheets/sheet{ix}.xml'
  with ZipFile(original) as src, ZipFile(template,'w') as dst:
   for info in src.infolist():
    payload=src.read(info.filename)
    if case!='normal' and info.filename==member:
     tree=ET.fromstring(payload);data=tree.find(NS+'sheetData');row=data[0]
     if case=='omit_row_refs':
      for r in data:r.attrib.pop('r',None)
     elif case=='omit_cell_refs':
      for r in data:
       for c in r:c.attrib.pop('r',None)
     elif case=='partial_implicit':
      row[1].attrib.pop('r',None)
     elif case=='duplicate_wrong_cell_then_correct':
      bad=copy.deepcopy(row[0]);bad.find('.//'+NS+'t').text='fictional contradictory header';row.insert(0,bad)
     elif case=='duplicate_wrong_row_then_correct':
      bad=copy.deepcopy(row);bad[0].find('.//'+NS+'t').text='fictional contradictory row';data.insert(0,bad)
     elif case=='descending_unique_header':
      last=row[-1];row.remove(last);row.insert(len(row)-1,last)
     elif case=='wrong_row_ref_then_correct':
      bad=ET.Element(NS+'row',{'r':'2'});c=copy.deepcopy(row[0]);c.find('.//'+NS+'t').text='fictional wrong row';bad.append(c);data.insert(0,bad)
     elif case=='duplicate_schema_value':
      r=data[1];bad=copy.deepcopy(r[-1]);bad.find('.//'+NS+'t').text='fictional contradictory schema value';r.insert(1,bad)
     elif case=='width_excess':
      bad=copy.deepcopy(row[-1]);bad.set('r','XFD1');row.append(bad)
     payload=ET.tostring(tree,encoding='utf-8')
    dst.writestr(info,payload)
  row=dict.fromkeys(schema['sheets']['_MMF_TRANSACTIONS'],'')
  row.update(trade_id='t1',security_id='SYN',security_name='Synthetic fixture',security_type='MMF',account_type='GENERAL',trade_date='2026-12-01',settlement_date='2026-12-02',transaction_type='BUY',currency='USD',quantity='1',foreign_amount='2',yen_amount='300',fee_foreign='0',fee_yen='0',source_file='sources/0001.csv',source_page='synthetic',source_row='1',note='fixture note')
  (d/'extracted.json').write_text(json.dumps(dict(request_id=ID,transactions=[row],balances=[],issues=[])))
  before=hashlib.sha256(template.read_bytes()).hexdigest()
  out=d/'generated.xlsx'
  proc=subprocess.run([sys.executable,str(d/'LedgerGenerator.py'),str(d/'extracted.json'),str(out)],cwd=d,text=True,capture_output=True,timeout=20)
  assert hashlib.sha256(template.read_bytes()).hexdigest()==before
  validation=None
  if out.exists():
   result=subprocess.run([sys.executable,str(d/'LedgerValidator.py'),str(out),'--explain-preview'],cwd=d,text=True,capture_output=True,timeout=20)
   validation=result.returncode
  records.append(dict(case=case,rc=proc.returncode,output=out.exists(),validation=validation,diagnostic=proc.stderr.strip().splitlines()[-1:]))
print(json.dumps(records,ensure_ascii=False,indent=2))
