from pathlib import Path
import sys,os,json,copy
from zipfile import ZipFile
from xml.etree import ElementTree as E
from openpyxl import load_workbook
from openpyxl.chart import BarChart,Reference
ROOT=Path(__file__).parent;P=ROOT.parent/'mmf-jan2-1705-root'
sys.path.insert(0,str(P));os.environ['MMF_TEST_EXCHANGE']=str(ROOT/'root-v4')
os.environ['MMF_TEST_VALIDATOR']=str(ROOT/'root-v4/LedgerValidator.py')
import test_ledger_physical_coordinates as fx
NS=fx.NS
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
f=fx.LedgerPhysicalCoordinates();result={}
try:
 f.setUp()
 for path in [f.original,f.root/'LedgerTemplate_v1.xlsx']:
  w=load_workbook(path)
  normal=w.create_sheet('ordinary');normal.append(['n']);normal.append([1]);normal.append([2])
  chart=BarChart();chart.add_data(Reference(normal,min_col=1,min_row=1,max_row=3),titles_from_data=True)
  w.create_chartsheet('ordinarychart').add_chart(chart)
  w.save(path);w.close()
 # Real supported ordinary chartsheet accepted and preserved in both routes.
 template=(f.root/'LedgerTemplate_v1.xlsx').read_bytes()
 def mutate(src,dest,sname,twist):
  with ZipFile(src) as old,ZipFile(dest,'w') as new:
   names={x.get('name'):x.get(RID) for x in E.fromstring(old.read('xl/workbook.xml')).find(NS+'sheets')}
   for item in old.infolist():
    data=old.read(item)
    if item.filename=='xl/_rels/workbook.xml.rels':
     xml=E.fromstring(data);rel=next(x for x in xml if x.get('Id')==names[sname]);rel.set('Type',R+twist);data=E.tostring(xml,encoding='utf8')
    new.writestr(copy.copy(item),data)
 for tag,sname,twist in [('normal',None,None),('reserved-style','_MMF_TRANSACTIONS','styles'),('reserved-unknown','_MMF_TRANSACTIONS','synthetic'),('ordinary-style','ordinary','styles'),('ordinary-unknown','ordinary','synthetic')]:
  d=f.root/f'{tag}.xlsx'
  if sname:mutate(f.original,d,sname,twist)
  else:d=f.original
  run=f.run_cli('LedgerValidator.py',d,'--explain-preview')
  result[tag]={'delivery':[run.returncode,run.stderr[-200:],run.stdout[-120:]]}
  t=f.root/'LedgerTemplate_v1.xlsx';t.write_bytes(template)
  if sname:
   temp=f.root/f'{tag}-temp.xlsx';mutate(t,temp,sname,twist);temp.replace(t)
  out=f.root/f'{tag}-gen.xlsx';run=f.run_cli('LedgerGenerator.py',f.root/'extracted.json',out)
  result[tag]['template']=[run.returncode,run.stderr[-200:],run.stdout[-120:]]
 print({k:[v['delivery'][0],v['template'][0]] for k,v in result.items()})
 (ROOT/'PACKAGE_RELTYPE_RESIDUAL.json').write_text(json.dumps(result,indent=2,ensure_ascii=False))
finally:f.doCleanups()
