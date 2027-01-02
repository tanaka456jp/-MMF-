import shutil, tempfile,json,subprocess,sys,copy,hashlib
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook
from openpyxl.chart import BarChart,Reference
ROOT=Path(__file__).resolve().parent
base=ROOT/'old/desktop/Mmf.Core/Exchange'
current=Path(sys.argv[1]).resolve()
typeNS='{http://schemas.openxmlformats.org/package/2006/content-types}'
wbNS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
relNS='{http://schemas.openxmlformats.org/package/2006/relationships}'
relType='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
relattr='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
ctsheet='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
ctchart='application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml'
def setup(root):
 for item in ('LedgerSchema_v1.json','LedgerGenerator.py','LedgerValidator.py'):
  shutil.copyfile(base/item,root/item)
 sch=json.loads((root/'LedgerSchema_v1.json').read_text())
 rId="8b502fe7-a33d-45c9-b567-beb4798bb905"
 source=b'synthetic only'
 (root/'sources').mkdir();(root/'sources/0001.csv').write_bytes(source)
 (root/'request.json').write_text(json.dumps(dict(schema_id=sch['schema_id'],schema_version=sch['version'],request_id=rId,sources=[dict(archive_path='sources/0001.csv',sha256=hashlib.sha256(source).hexdigest().upper(),bytes=len(source))])))
 w=Workbook();w.remove(w.active)
 for name,columns in sch['sheets'].items():w.create_sheet(name).append(columns)
 for key,val in [('schema_id',sch['schema_id']),('schema_version',sch['version']),('request_id',rId)]:w['_MMF_SCHEMA'].append([key,val])
 ordinary=w.create_sheet('Source Notes');ordinary.append([1,2]);ordinary.append([3,4])
 chart=w.create_chartsheet('Plot');ch=BarChart();ch.add_data(Reference(ordinary,min_col=1,max_col=2,min_row=1,max_row=2));chart.add_chart(ch)
 template=root/'LedgerTemplate_v1.xlsx';w.save(template)
 row=dict.fromkeys(sch['sheets']['_MMF_TRANSACTIONS'],'')
 row.update(trade_id='independent',security_id='TEST-FUND',security_name='Synthetic',security_type='MMF',account_type='GENERAL',trade_date='2026-05-03',settlement_date='2026-05-04',transaction_type='BUY',currency='USD',quantity='2',foreign_amount='23',yen_amount='3000',fee_foreign='0',fee_yen='0',source_file='sources/0001.csv',source_page='a',source_row='2')
 (root/'extracted.json').write_text(json.dumps(dict(request_id=rId,transactions=[row],balances=[],issues=[])))
 original=root/'delivery.xlsx'; p=run(root,'LedgerGenerator.py',root/'extracted.json',original);assert p.returncode==0,p.stderr
 return template.read_bytes(),original.read_bytes()
def run(root,script,*args):
 return subprocess.run([sys.executable,str(root/script),*map(str,args)],cwd=root,capture_output=True,text=True,timeout=30)
def mutate(source,dest,variant,select):
 with ZipFile(source) as z,ZipFile(dest,'w') as out:
  book=ET.fromstring(z.read('xl/workbook.xml'))
  relations=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
  types=ET.fromstring(z.read('[Content_Types].xml'))
  match=next(x for x in book.find(wbNS+'sheets') if x.get('name')==select)
  r=next(x for x in relations if x.get('Id')==match.get(relattr))
  part=r.get('Target').lstrip('/')
  assert part in z.namelist(),part
  override=next(x for x in types if x.get('PartName')=='/'+part)
  if variant=='unknown-rel':r.set('Type',relType+'customXml')
  elif variant=='wrong-chart-rel':r.set('Type',relType+'chartsheet')
  elif variant=='wrong-sheet-rel':r.set('Type',relType+'worksheet')
  elif variant=='missing-rel-type':r.attrib.pop('Type')
  elif variant=='wrong-sheet-content':override.set('ContentType',ctsheet)
  elif variant=='wrong-chart-content':override.set('ContentType',ctchart)
  elif variant=='foreign-content':override.set('ContentType','application/xml')
  elif variant=='missing-override':types.remove(override)
  elif variant=='duplicate-override':types.append(copy.deepcopy(override))
  elif variant=='conflict-override':
   d=copy.deepcopy(override);d.set('ContentType','application/xml');types.append(d)
  elif variant=='default-type':
   types.remove(override);d=next(x for x in types if x.get('Extension')=='xml');d.set('ContentType',override.get('ContentType'))
  elif variant=='relative-target':r.set('Target',part.removeprefix('xl/'))
  elif variant in ('wrong-root','wrong-root-ns','normal'):pass
  else:raise AssertionError(variant)
  for info in z.infolist():
   data={'xl/_rels/workbook.xml.rels':ET.tostring(relations),'[Content_Types].xml':ET.tostring(types)}.get(info.filename,z.read(info))
   if info.filename==part and variant in ('wrong-root','wrong-root-ns'):
    x=ET.fromstring(data);x.tag='worksheet' if variant=='wrong-root-ns' else wbNS+'notWorksheet';data=ET.tostring(x)
   out.writestr(copy.copy(info),data)
def main():
 records=[]
 with tempfile.TemporaryDirectory(dir=ROOT) as td:
  root=Path(td); template,delivery=setup(root)
  cases=[('normal','Source Notes'),('normal','Plot'),('relative-target','Source Notes'),('relative-target','Plot')]+[(v,s) for s in ('_MMF_TRANSACTIONS','Source Notes','Plot') for v in ['unknown-rel','missing-rel-type','foreign-content','missing-override','duplicate-override','conflict-override','default-type','wrong-root','wrong-root-ns']]+[('wrong-chart-rel','_MMF_TRANSACTIONS'),('wrong-chart-rel','Source Notes'),('wrong-sheet-rel','Plot'),('wrong-chart-content','_MMF_TRANSACTIONS'),('wrong-chart-content','Source Notes'),('wrong-sheet-content','Plot')]
  for src,data in [('delivery',delivery),('template',template)]:
   source=root/'original.xlsx';source.write_bytes(data)
   for i,(v,s) in enumerate(cases):
    malformed=root/f'modified{i}.xlsx';mutate(source,malformed,v,s); sha=hashlib.sha256(malformed.read_bytes()).hexdigest()
    result=dict(source=src,variant=v,sheet=s)
    for lane,validator in [('old',base/'LedgerValidator.py'),('new',current)]:
     shutil.copyfile(validator,root/'LedgerValidator.py')
     if src=='delivery':out=run(root,'LedgerValidator.py',malformed,'--explain-preview')
     else:
      target=root/'candidate.xlsx';target.unlink(missing_ok=True);(root/'LedgerTemplate_v1.xlsx').write_bytes(malformed.read_bytes());out=run(root,'LedgerGenerator.py',root/'extracted.json',target);assert target.exists()==(out.returncode==0);assert hashlib.sha256((root/'LedgerTemplate_v1.xlsx').read_bytes()).hexdigest()==sha
     assert sha==hashlib.sha256(malformed.read_bytes()).hexdigest()
     result[lane]=dict(pass_=out.returncode==0,reason=out.stderr.splitlines()[-1] if out.stderr else '')
    records.append(result)
 (ROOT/'package_type_exact.json').write_text(json.dumps(records,indent=2))
 from collections import Counter
 print(len(records),Counter((r['old']['pass_'],r['new']['pass_']) for r in records))
 for r in records:print(r['source'],r['sheet'],r['variant'],r['old']['pass_'],r['new']['pass_'],r['new']['reason'])
main()
