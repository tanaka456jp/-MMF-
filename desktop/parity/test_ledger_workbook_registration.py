"""Actual workbook package registration ambiguity; synthetic only."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import copy,hashlib,unittest
import test_ledger_physical_coordinates as fixtures
NS=fixtures.NS
W='xl/workbook.xml';R='xl/_rels/workbook.xml.rels'
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

def changed(src,target,kind):
    with ZipFile(src) as before,ZipFile(target,'w') as after:
        for entry in before.infolist():
            data=before.read(entry)
            if entry.filename==W:
                xml=ET.fromstring(data);sheets=xml.find(NS+'sheets')
                if kind=='duplicate_sheet_same':sheets.append(copy.deepcopy(sheets[1]))
                elif kind=='duplicate_sheet_new_id':
                    dup=copy.deepcopy(sheets[1]);dup.set('sheetId','99');sheets.append(dup)
                elif kind=='duplicate_sheetId':sheets[2].set('sheetId',sheets[1].get('sheetId'))
                elif kind=='duplicate_sheetId_lexical':sheets[2].set('sheetId','0'+sheets[1].get('sheetId'))
                elif kind=='duplicate_sheet_rel':sheets[2].set(RID,sheets[1].get(RID))
                elif kind=='second_container':xml.append(copy.deepcopy(sheets))
                data=ET.tostring(xml,encoding='utf8')
            elif entry.filename==R and kind.startswith('duplicate_rel'):
                xml=ET.fromstring(data);original=next(x for x in xml if x.get('Id')=='rId2');dup=copy.deepcopy(original)
                if 'conflicting' in kind:dup.set('Target','/xl/worksheets/sheet3.xml')
                if kind.endswith('before'):xml.insert(0,dup)
                else:xml.append(dup)
                data=ET.tostring(xml,encoding='utf8')
            after.writestr(entry,data)


class WorkbookRegistration(unittest.TestCase):
    cases=('duplicate_sheet_same','duplicate_sheet_new_id','duplicate_sheetId',
           'duplicate_sheetId_lexical','duplicate_sheet_rel','second_container',
           'duplicate_rel_same','duplicate_rel_conflicting_before','duplicate_rel_conflicting_after')
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates();self.f.setUp()
        self.addCleanup(self.f.doCleanups)
    def test_delivery_registration_refused(self):
        for kind in self.cases:
            with self.subTest(kind=kind):
                path=self.f.root/f'delivery-{kind}.xlsx'
                changed(self.f.original,path,kind)
                self.f.validate(path,False)
        self.f.validate(self.f.original,True)
    def test_template_registration_refused(self):
        template=self.f.root/'LedgerTemplate_v1.xlsx';original=template.read_bytes()
        for i,kind in enumerate(self.cases):
            with self.subTest(kind=kind):
                template.write_bytes(original)
                temp=self.f.root/f'template-{kind}.xlsx'
                changed(template,temp,kind);temp.replace(template)
                before=template.read_bytes();out=self.f.root/f'candidate-{i}.xlsx'
                result=self.f.run_cli('LedgerGenerator.py',self.f.root/'extracted.json',out)
                self.assertNotEqual(result.returncode,0)
                self.assertFalse(out.exists())
                self.assertEqual(template.read_bytes(),before)
        template.write_bytes(original)
        out=self.f.root/'valid.xlsx'
        self.assertEqual(self.f.run_cli('LedgerGenerator.py',self.f.root/'extracted.json',out).returncode,0)
        self.f.validate(out,True)
if __name__=='__main__':unittest.main()
