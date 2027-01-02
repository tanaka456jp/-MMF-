"""Actual synthetic ledger delivery/template package root and sheet target integrity."""
import copy,hashlib,json,unittest
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
import test_ledger_physical_coordinates as fixtures

ROOT_RELS='_rels/.rels'; CT='[Content_Types].xml'; WB='xl/workbook.xml'; WB_RELS='xl/_rels/workbook.xml.rels'
OFFICE='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
WORKBOOK_TYPE='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
ALT_TYPE='application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml'
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
NS=fixtures.NS

def add_ordinary(path):
    b=load_workbook(path);b.create_sheet('ordinary').append(['synthetic']);b.save(path);b.close()

def changed(src,target,kind):
    with ZipFile(src) as before,ZipFile(target,'w') as after:
        if kind.startswith('sheet_'):
            sheets=ET.fromstring(before.read(WB)).find(NS+'sheets')
            ordinary=next(x for x in sheets if x.get('name')=='ordinary').get(RID)
            selected=next(x for x in sheets if x.get('name')=='_MMF_TRANSACTIONS').get(RID)
        decoy = (before.read(WB), before.read(WB_RELS)) if kind in ('root_mismatch','manifest_second','manifest_second_type') else None
        for entry in before.infolist():
            data=before.read(entry)
            if entry.filename==ROOT_RELS:
                xml=ET.fromstring(data);doc=next(r for r in xml if r.get('Type')==OFFICE)
                if kind=='root_mismatch':doc.set('Target','xl/decoy.xml')
                elif kind=='root_dup_doc':
                    dup=copy.deepcopy(doc);dup.set('Id','rId99');xml.append(dup)
                elif kind=='root_dup_id':
                    dup=next(r for r in xml if r.get('Type')!=OFFICE);dup.set('Id',doc.get('Id'))
                elif kind=='root_external':doc.set('TargetMode','External')
                elif kind=='root_missing':xml.remove(doc)
                elif kind=='root_wrapper':xml.tag='InvalidRoot'
                elif kind=='root_dup_unrelated':
                    other=[r for r in xml if r.get('Type')!=OFFICE];other[1].set('Id',other[0].get('Id'))
                elif kind=='root_abs':doc.set('Target','/xl/workbook.xml')
                elif kind=='root_dot':doc.set('Target','./xl/workbook.xml')
                data=ET.tostring(xml,encoding='utf8')
            if entry.filename==CT:
                xml=ET.fromstring(data);workbook=next(r for r in xml if r.get('ContentType')==WORKBOOK_TYPE)
                if kind=='manifest_second':
                    dup=copy.deepcopy(workbook);dup.set('PartName','/xl/decoy.xml');xml.append(dup)
                elif kind=='manifest_duplicate':xml.append(copy.deepcopy(workbook))
                elif kind=='manifest_wrapper':xml.tag='InvalidManifest'
                elif kind=='manifest_conflict':
                    dup=copy.deepcopy(workbook);dup.set('ContentType','application/xml');xml.append(dup)
                elif kind=='manifest_second_type':
                    dup=copy.deepcopy(workbook);dup.set('PartName','/xl/decoy.xml');dup.set('ContentType',ALT_TYPE);xml.append(dup)
                elif kind in ('manifest_default_fallback','manifest_wrong_extension','manifest_conflicting_default'):
                    xml.remove(workbook)
                    row=next(x for x in xml if x.get('Extension')=='xml')
                    if kind=='manifest_wrong_extension':
                        dup=copy.deepcopy(row);dup.set('Extension','fake');dup.set('ContentType',WORKBOOK_TYPE);xml.append(dup)
                    elif kind=='manifest_conflicting_default':
                        dup=copy.deepcopy(row);dup.set('ContentType',WORKBOOK_TYPE);xml.append(dup)
                    else:row.set('ContentType',WORKBOOK_TYPE)
                data=ET.tostring(xml,encoding='utf8')
            if entry.filename==WB and kind=='workbook_wrapper':
                xml=ET.fromstring(data);xml.tag='InvalidWorkbook';data=ET.tostring(xml,encoding='utf8')
            if entry.filename==WB_RELS and kind=='rels_wrapper':
                xml=ET.fromstring(data);xml.tag='InvalidRelationships';data=ET.tostring(xml,encoding='utf8')
            if entry.filename==WB_RELS and kind.startswith('sheet_'):
                xml=ET.fromstring(data)
                regular=next(x for x in xml if x.get('Id')==ordinary)
                ledger=next(x for x in xml if x.get('Id')==selected)
                actual=ledger.get('Target')
                if kind=='sheet_alias_abs':regular.set('Target',actual)
                elif kind=='sheet_alias_relative':regular.set('Target',actual.removeprefix('/xl/'))
                elif kind=='sheet_alias_dot':regular.set('Target','worksheets/../'+actual.removeprefix('/xl/'))
                elif kind=='sheet_normal_relative':regular.set('Target',regular.get('Target').removeprefix('/xl/'))
                data=ET.tostring(xml,encoding='utf8')
            after.writestr(copy.copy(entry),data)
        if decoy is not None:
            alternate=decoy[0]
            if kind in ('root_mismatch','manifest_second'):
                # The alternate registration is actually different, not just
                # two physical filenames for otherwise equal sheet metadata.
                book=ET.fromstring(alternate)
                ledger=next(s for s in book.find(NS+'sheets') if s.get('name')=='_MMF_TRANSACTIONS')
                ledger.set('name','AlternateSynthetic')
                alternate=ET.tostring(book,encoding='utf8')
            after.writestr('xl/decoy.xml',alternate)
            after.writestr('xl/_rels/decoy.xml.rels',decoy[1])

class PackageBinding(unittest.TestCase):
    faults=('root_mismatch','root_dup_doc','root_dup_id','root_external','root_missing',
            'root_wrapper','root_dup_unrelated','manifest_wrapper','workbook_wrapper','rels_wrapper',
            'manifest_second','manifest_conflict','manifest_second_type','manifest_duplicate',
            'manifest_wrong_extension','manifest_conflicting_default','sheet_alias_abs','sheet_alias_relative','sheet_alias_dot')
    controls=('root_abs','root_dot','manifest_default_fallback','sheet_normal_relative')
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates();self.f.setUp()
        self.addCleanup(self.f.doCleanups)
    def test_delivery(self):
        add_ordinary(self.f.original)
        for kind in self.faults+self.controls:
            with self.subTest(kind=kind):
                path=self.f.root/f'delivery-{kind}.xlsx'
                changed(self.f.original,path,kind)
                self.f.validate(path,kind in self.controls)
        self.f.validate(self.f.original,True)
    def test_template(self):
        template=self.f.root/'LedgerTemplate_v1.xlsx';add_ordinary(template)
        original=template.read_bytes()
        for i,kind in enumerate(self.faults+self.controls):
            with self.subTest(kind=kind):
                template.write_bytes(original)
                temp=self.f.root/f'template-{kind}.xlsx';changed(template,temp,kind);temp.replace(template)
                before=template.read_bytes();out=self.f.root/f'candidate-{i}.xlsx'
                result=self.f.run_cli('LedgerGenerator.py',self.f.root/'extracted.json',out)
                self.assertEqual(result.returncode==0,kind in self.controls,result.stdout+result.stderr)
                self.assertEqual(out.exists(),kind in self.controls)
                self.assertEqual(template.read_bytes(),before)
                if kind in self.controls:self.f.validate(out,True)
        template.write_bytes(original)
        out=self.f.root/'valid.xlsx'
        self.assertEqual(self.f.run_cli('LedgerGenerator.py',self.f.root/'extracted.json',out).returncode,0)
        self.f.validate(out,True)
if __name__=='__main__':unittest.main()
