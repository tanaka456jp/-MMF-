"""Reserved ledger worksheets must have unambiguous actual OPC type and root."""
import copy
import unittest
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from pathlib import PurePosixPath

import test_ledger_physical_coordinates as fixtures
from test_ledger_package_binding import add_ordinary, NS, CT, WB, WB_RELS, RID

WORKSHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
RESERVED = ("_MMF_SCHEMA", "_MMF_TRANSACTIONS", "_MMF_BALANCES", "_MMF_ISSUES")

def changed(src, dest, name, variant):
    with ZipFile(src) as prior, ZipFile(dest,"w") as out:
        workbook=ET.fromstring(prior.read(WB)); rels=ET.fromstring(prior.read(WB_RELS))
        sheet=next(s for s in workbook.find(NS+"sheets") if s.get("name")==name)
        rel=next(r for r in rels if r.get("Id")==sheet.get(RID))
        target=rel.get("Target")
        path=target.lstrip("/") if target.startswith("/") else str(PurePosixPath("xl") / target)
        for entry in prior.infolist():
            raw=prior.read(entry)
            if entry.filename==WB_RELS and variant.startswith("rel_"):
                if variant=="rel_unknown": rel.set("Type","urn:synthetic-not-a-worksheet")
                elif variant=="rel_styles": rel.set("Type",WORKSHEET_REL.replace("worksheet","styles"))
                elif variant=="rel_missing": rel.attrib.pop("Type",None)
                elif variant=="rel_normal": rel.set("Type",WORKSHEET_REL)
                raw=ET.tostring(rels,encoding="utf-8")
            if entry.filename==CT and variant.startswith("ct_"):
                root=ET.fromstring(raw)
                reg=next(r for r in root if r.get("PartName")=="/"+path)
                if variant=="ct_wrong": reg.set("ContentType","application/xml")
                elif variant=="ct_duplicate": root.append(copy.deepcopy(reg))
                elif variant=="ct_missing": root.remove(reg)
                elif variant=="ct_normal": reg.set("ContentType",WORKSHEET_TYPE)
                raw=ET.tostring(root,encoding="utf-8")
            if entry.filename==path and variant=="xml_wrapper":
                wrapper=ET.fromstring(raw);wrapper.tag=NS+"unexpected";raw=ET.tostring(wrapper,encoding="utf-8")
            out.writestr(entry,raw)

class SheetTypeBinding(unittest.TestCase):
    faults=("rel_unknown","rel_styles","ct_wrong","ct_duplicate","ct_missing","xml_wrapper")
    controls=("rel_normal","ct_normal")
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates();self.f.setUp();self.addCleanup(self.f.doCleanups)
    def test_delivery(self):
        add_ordinary(self.f.original)
        for name in RESERVED:
            for variant in self.faults+self.controls:
                with self.subTest(name=name,variant=variant):
                    path=self.f.root/f"delivery-{name}-{variant}.xlsx"
                    changed(self.f.original,path,name,variant)
                    self.f.validate(path,variant in self.controls)
        self.f.validate(self.f.original,True)
    def test_template(self):
        template=self.f.root/"LedgerTemplate_v1.xlsx";add_ordinary(template);original=template.read_bytes()
        for name in RESERVED:
            for variant in self.faults+self.controls:
                with self.subTest(name=name,variant=variant):
                    template.write_bytes(original);temp=self.f.root/"modified.xlsx"
                    changed(template,temp,name,variant);temp.replace(template);before=template.read_bytes()
                    out=self.f.root/f"candidate-{name}-{variant}.xlsx"
                    result=self.f.run_cli("LedgerGenerator.py",self.f.root/"extracted.json",out)
                    self.assertEqual(result.returncode==0,variant in self.controls,result.stdout+result.stderr)
                    self.assertEqual(out.exists(),variant in self.controls)
                    self.assertEqual(template.read_bytes(),before)
                    if variant in self.controls: self.f.validate(out,True)
if __name__=="__main__":unittest.main()
