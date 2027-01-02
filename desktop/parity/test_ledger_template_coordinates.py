"""Actual generated synthetic template/ledger paths, no customer data."""
import copy
import hashlib
from pathlib import Path
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile
from openpyxl import load_workbook

import test_ledger_physical_coordinates as fixtures

NS=fixtures.NS

class LedgerTemplateCoordinates(unittest.TestCase):
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates()
        self.f.setUp()
        self.addCleanup(self.f.doCleanups)
        self.template=self.f.root/"LedgerTemplate_v1.xlsx"

    def change(self, sheet, edit):
        altered=self.f.root/"altered.xlsx"
        with ZipFile(self.template) as source,ZipFile(altered,"w") as target:
            for item in source.infolist():
                payload=source.read(item.filename)
                if item.filename==sheet:
                    root=ET.fromstring(payload)
                    edit(root.find(NS+"sheetData"))
                    payload=ET.tostring(root,encoding="utf-8")
                target.writestr(item,payload)
        altered.replace(self.template)

    def generate(self, expected, preserve=False):
        sha=hashlib.sha256(self.template.read_bytes()).hexdigest()
        target=self.f.root/"second.xlsx"
        if preserve:target.write_bytes(b"existing synthetic")
        result=self.f.run_cli("LedgerGenerator.py",self.f.root/"extracted.json",target)
        self.assertEqual(result.returncode==0,expected,result.stdout+result.stderr)
        if expected:
            self.f.validate(target,True)
        elif preserve:
            self.assertEqual(target.read_bytes(),b"existing synthetic")
        else:
            self.assertFalse(target.exists())
        self.assertEqual(hashlib.sha256(self.template.read_bytes()).hexdigest(),sha)

    def test_normal(self):self.generate(True)
    def test_implicit(self):
        def edit(data):
            for row in data:
                row.attrib.pop("r",None)
                for cell in row:cell.attrib.pop("r",None)
        self.change("xl/worksheets/sheet1.xml",edit)
        self.generate(True)
    def test_no_overwrite(self):self.generate(False,preserve=True)

    def test_human_sheet_preserved(self):
        book=load_workbook(self.template)
        sheet=book.create_sheet("Human guide")
        sheet["A1"]="synthetic human note"
        sheet["B1"]="=1+1"
        book.save(self.template)
        book.close()
        self.generate(True)
        with (self.f.root/"second.xlsx").open("rb") as file:
            output=load_workbook(file,data_only=False)
            self.assertEqual(output["Human guide"]["A1"].value,"synthetic human note")
            self.assertEqual(output["Human guide"]["B1"].value,"=1+1")
            output.close()

    def test_oversized_template_refused_without_publication(self):
        with self.template.open("r+b") as file:
            file.truncate(200_000_001)
        # Avoid reading the entire sparse oversized template in this check.
        result=self.f.run_cli("LedgerGenerator.py",self.f.root/"extracted.json",self.f.root/"second.xlsx")
        self.assertNotEqual(result.returncode,0)
        self.assertFalse((self.f.root/"second.xlsx").exists())
        self.assertEqual(self.template.stat().st_size,200_000_001)


    def test_duplicate_metadata_cell(self):
        def edit(data):
            row=data[-1]
            cell=copy.deepcopy(row[-1])
            cell.find(".//"+NS+"t").text="different synthetic request"
            row.insert(len(row)-1,cell)
        self.change("xl/worksheets/sheet1.xml",edit)
        self.generate(False)

    def test_duplicate_header_cell(self):
        def edit(data):
            row=data[0]
            cell=copy.deepcopy(row[0])
            cell.find(".//"+NS+"t").text="different synthetic header"
            row.insert(0,cell)
        self.change("xl/worksheets/sheet2.xml",edit)
        self.generate(False)

    def test_duplicate_metadata_row(self):
        def edit(data):data.insert(len(data)-1,copy.deepcopy(data[-1]))
        self.change("xl/worksheets/sheet1.xml",edit)
        self.generate(False)

    def test_descending_unique_header_cell(self):
        def edit(data):
            row=data[0]
            cell=row[-1]
            row.remove(cell)
            row.insert(0,cell)
        self.change("xl/worksheets/sheet2.xml",edit)
        self.generate(False)

    def test_wrong_physical_row(self):
        def edit(data):
            row=data[0]
            cell=row[-1]
            cell.set("r",cell.get("r")[:-1]+"2")
        self.change("xl/worksheets/sheet2.xml",edit)
        self.generate(False)

if __name__=="__main__":unittest.main()
