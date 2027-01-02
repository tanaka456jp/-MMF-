import sys,os,json,copy,hashlib
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as E
from openpyxl import load_workbook
ROOT=Path(__file__).parent
P=ROOT.parent/'mmf-jan2-1705-root'
sys.path.insert(0,str(P))
os.environ['MMF_TEST_EXCHANGE']=str(P/'base')
import test_ledger_physical_coordinates as fx
NS=fx.NS
R='{http://schemas.openxmlformats.org/package/2006/relationships}'
CT='{http://schemas.openxmlformats.org/package/2006/content-types}'
OFF='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
TYPE='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
def mutate(src,dest,tag):
 with ZipFile(src) as old,ZipFile(dest,'w') as new:
  names={x.get('name'):x.get(RID) for x in E.fromstring(old.read('xl/workbook.xml')).find(NS+'sheets')}
  for item in old.infolist():
   data=old.read(item)
   if item.filename=='[Content_Types].xml':
    xml=E.fromstring(data)
    work=next(x for x in xml if x.get('ContentType')==TYPE)
    if tag=='exact-override-repeat':xml.append(copy.deepcopy(work))
    if tag=='default-conflicting-extension':
     xml.remove(work)
     E.SubElement(xml,CT+'Default',Extension='xml',ContentType=TYPE)
    if tag=='default-exact-repeat':
     xml.remove(work);d=next(x for x in xml if x.get('Extension')=='xml')
     d.set('ContentType',TYPE);xml.append(copy.deepcopy(d))
    if tag=='manifest-case-part':
     w=copy.deepcopy(work);w.set('PartName','/XL/workbook.xml');xml.append(w)
    if tag=='manifest-root-qname':xml.tag=CT+'SyntheticEnvelope'
    data=E.tostring(xml,encoding='utf8')
   if item.filename=='_rels/.rels':
    xml=E.fromstring(data);doc=next(x for x in xml if x.get('Type')==OFF)
    if tag=='root-wrapper':xml.tag=R+'SyntheticEnvelope'
    if tag=='root-dot-chain':doc.set('Target','/xl/./workbook.xml')
    if tag=='root-parent-chain':doc.set('Target','aux/../xl/workbook.xml')
    if tag=='root-empty-id':doc.set('Id','')
    if tag=='root-query':doc.set('Target','xl/workbook.xml?synthetic')
    if tag=='root-wrong-case':doc.set('Target','XL/workbook.xml')
    if tag=='root-duplicate-unrelated-id':
      n=[x for x in xml if x.get('Type')!=OFF];n[1].set('Id',n[0].get('Id'))
    data=E.tostring(xml,encoding='utf8')
   if item.filename=='xl/workbook.xml' and tag=='workbook-wrapper':
    xml=E.fromstring(data);xml.tag=NS+'SyntheticEnvelope';data=E.tostring(xml,encoding='utf8')
   if item.filename=='xl/_rels/workbook.xml.rels':
    xml=E.fromstring(data)
    r1=next(x for x in xml if x.get('Id')==names['ordinary'])
    r2=next(x for x in xml if x.get('Id')==names['_MMF_TRANSACTIONS'])
    if tag=='sheet-wrapper':xml.tag=R+'SyntheticEnvelope'
    if tag=='sheet-relative-dot-alias':r1.set('Target','./'+r2.get('Target').removeprefix('/xl/'))
    if tag=='sheet-parent-alias':r1.set('Target','../xl/'+r2.get('Target').removeprefix('/xl/'))
    if tag=='sheet-relative-normal':r1.set('Target','./'+r1.get('Target').removeprefix('/xl/'))
    if tag=='sheet-absolute-dot-alias':r1.set('Target','/xl/./'+r2.get('Target').removeprefix('/xl/'))
    if tag=='sheet-external':r1.set('TargetMode','External')
    data=E.tostring(xml,encoding='utf8')
   new.writestr(copy.copy(item),data)
TAGS=['workbook-wrapper','exact-override-repeat','default-conflicting-extension','default-exact-repeat','manifest-case-part','manifest-root-qname','root-wrapper','root-dot-chain','root-parent-chain','root-empty-id','root-query','root-wrong-case','root-duplicate-unrelated-id','sheet-wrapper','sheet-relative-dot-alias','sheet-parent-alias','sheet-relative-normal','sheet-absolute-dot-alias','sheet-external']
# Physical original established by each exact validator+generator; preserve input bytes across real subprocess.
cases={}
for lane in ['base','new']:
 fx.EXCHANGE=P/lane if lane=='base' else ROOT/'root-v4';fx.VALIDATOR=fx.EXCHANGE/'LedgerValidator.py'
 print('product',lane,hashlib.sha256(fx.VALIDATOR.read_bytes()).hexdigest(),flush=True)
 f=fx.LedgerPhysicalCoordinates()
 try:
  f.setUp()
  for path in [f.original,f.root/'LedgerTemplate_v1.xlsx']:
   w=load_workbook(path);w.create_sheet('ordinary').append(['only synthetic']);w.save(path);w.close()
  template0=(f.root/'LedgerTemplate_v1.xlsx').read_bytes()
  for tag in TAGS:
   dest=f.root/f'delivery-{tag}.xlsx';mutate(f.original,dest,tag)
   h=hashlib.sha256(dest.read_bytes()).hexdigest()
   result=f.run_cli('LedgerValidator.py',dest,'--explain-preview')
   assert hashlib.sha256(dest.read_bytes()).hexdigest()==h
   entry=cases.setdefault(tag,{})
   entry[lane+'-delivery']=[result.returncode,result.stderr[-240:],result.stdout[-150:]]
   templ=f.root/'LedgerTemplate_v1.xlsx';templ.write_bytes(template0)
   temp=f.root/f'template-{tag}.xlsx';mutate(templ,temp,tag);temp.replace(templ)
   h=hashlib.sha256(templ.read_bytes()).hexdigest()
   out=f.root/f'generated-{tag}.xlsx'
   result=f.run_cli('LedgerGenerator.py',f.root/'extracted.json',out)
   assert hashlib.sha256(templ.read_bytes()).hexdigest()==h
   assert out.exists()==(result.returncode==0)
   entry[lane+'-template']=[result.returncode,result.stderr[-240:],result.stdout[-150:]]
  print(lane,'done',flush=True)
 finally:f.doCleanups()
print({k:{v:a[0] for v,a in x.items()} for k,x in cases.items()})
(ROOT/'PACKAGE_V4_ACTUAL.json').write_text(json.dumps(cases,ensure_ascii=False,indent=2))
