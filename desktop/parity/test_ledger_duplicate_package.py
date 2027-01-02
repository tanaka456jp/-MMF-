"""Physical XLSX duplicate package-member regression, all synthetic."""
import hashlib, warnings
from pathlib import Path
from unittest import TestCase,main
from zipfile import ZipFile
import test_ledger_physical_coordinates as fixtures
class DuplicatePackage(TestCase):
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates();self.f.setUp()
        self.addCleanup(self.f.doCleanups)
    def duplicate(self,source,target,name,altered):
        warnings.simplefilter("ignore",UserWarning)
        with ZipFile(source) as z,ZipFile(target,"w") as w:
            contents=z.read(name)
            if altered:w.writestr(name,b"synthetic conflicting package member")
            for entry in z.infolist():w.writestr(entry,z.read(entry))
            if not altered:w.writestr(name,contents)
    def test_delivery_exact_duplicate_rejected(self):
        for i,name in enumerate(("xl/worksheets/sheet2.xml","xl/workbook.xml","[Content_Types].xml","xl/_rels/workbook.xml.rels")):
            for altered in (False,True):
                with self.subTest(name=name,altered=altered):
                    path=self.f.root/f"duplicate-{i}-{altered}.xlsx"
                    self.duplicate(self.f.original,path,name,altered)
                    self.f.validate(path,False)
        self.f.validate(self.f.original,True)
    def test_template_duplicate_rejected_and_unchanged(self):
        template=self.f.root/"LedgerTemplate_v1.xlsx";original=template.read_bytes()
        for i,name in enumerate(("xl/worksheets/sheet1.xml","xl/worksheets/sheet2.xml","xl/workbook.xml","[Content_Types].xml")):
            for altered in (False,True):
                with self.subTest(name=name,altered=altered):
                    template.write_bytes(original)
                    path=self.f.root/f"temp-{i}-{altered}.xlsx"
                    self.duplicate(template,path,name,altered);path.replace(template)
                    expected=hashlib.sha256(template.read_bytes()).hexdigest()
                    result=self.f.run_cli("LedgerGenerator.py",self.f.root/"extracted.json",path)
                    self.assertNotEqual(result.returncode,0)
                    self.assertFalse(path.exists())
                    self.assertEqual(hashlib.sha256(template.read_bytes()).hexdigest(),expected)
        template.write_bytes(original)
        path=self.f.root/"healthy.xlsx"
        self.assertEqual(self.f.run_cli("LedgerGenerator.py",self.f.root/"extracted.json",path).returncode,0)
        self.f.validate(path,True)
if __name__=="__main__":main()
