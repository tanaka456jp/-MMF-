"""Actual XLSX: inner text carrier cannot silently discard a value."""
import unittest
from xml.etree import ElementTree as ET
import test_ledger_physical_coordinates as fixtures
NS=fixtures.NS

class InnerLiteral(unittest.TestCase):
    cases=("duplicate_plain","duplicate_run","nested_t","nested_v","reordered_rich","normal_mixed","normal_plain","normal_rich","normal_value","phonetic")
    good={"normal_plain","normal_rich","normal_value","phonetic","normal_mixed"}
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates()
        self.f.setUp()
        self.addCleanup(self.f.doCleanups)
    @staticmethod
    def variant(data,kind,row,col):
        cell=data[row][col]
        inline=cell.find(NS+"is")
        plain=inline.find(NS+"t")
        old=plain.text
        if kind=="duplicate_plain":
            plain.text="wrong"; ET.SubElement(inline,NS+"t").text=old
        elif kind=="duplicate_run":
            inline.remove(plain)
            run=ET.SubElement(inline,NS+"r")
            ET.SubElement(run,NS+"t").text="wrong"
            ET.SubElement(run,NS+"t").text=old
        elif kind=="nested_t":
            ET.SubElement(plain,NS+"t").text="wrong"
        elif kind in {"nested_v","normal_value"}:
            cell.remove(inline);cell.set("t","str")
            v=ET.SubElement(cell,NS+"v");v.text=old
            if kind=="nested_v": ET.SubElement(v,NS+"t").text="wrong"
        elif kind in {"normal_mixed","reordered_rich"}:
            plain.text=old[:1];run=ET.SubElement(inline,NS+"r")
            ET.SubElement(run,NS+"t").text=old[1:]
            if kind=="reordered_rich":
                inline.remove(plain);inline.append(plain)
        elif kind=="normal_rich":
            inline.remove(plain)
            for part in [old[:1],old[1:]]:
                run=ET.SubElement(inline,NS+"r")
                ET.SubElement(run,NS+"rPr")
                ET.SubElement(run,NS+"t").text=part
        elif kind=="phonetic":
            p=ET.SubElement(inline,NS+"rPh",sb="0",eb="1")
            ET.SubElement(p,NS+"t").text="reading"
    def test_actual_delivery(self):
        for row,col in [(1,0),(1,2)]:
            for kind in self.cases:
                with self.subTest(row=row,col=col,kind=kind):
                    path=self.f.variant(f"{row}-{col}-{kind}",lambda _,d:self.variant(d,kind,row,col))
                    self.f.validate(path,kind in self.good)
    def test_actual_template(self):
        template=self.f.root/"LedgerTemplate_v1.xlsx"
        original=template.read_bytes()
        for kind in self.cases:
            with self.subTest(kind=kind):
                self.f.original=template;template.write_bytes(original)
                path=self.f.variant("template-"+kind,lambda _,d:self.variant(d,kind,0,0))
                path.replace(template);before=template.read_bytes()
                output=self.f.root/("generated-"+kind+".xlsx")
                result=self.f.run_cli("LedgerGenerator.py",self.f.root/"extracted.json",output)
                self.assertEqual(result.returncode==0,kind in self.good,result.stdout+result.stderr)
                self.assertEqual(output.exists(),kind in self.good)
                self.assertEqual(template.read_bytes(),before)
                if output.exists(): self.f.validate(output,True)
if __name__=="__main__":unittest.main()
