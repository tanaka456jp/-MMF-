"""Reserved ledger XML must represent a cell's literal without competing payloads."""
import copy
import unittest
from xml.etree import ElementTree as ET
import test_ledger_physical_coordinates as fixtures

NS = fixtures.NS

class LiteralPayload(unittest.TestCase):
    cases = ("duplicate_inline", "duplicate_value", "inline_with_value",
             "string_with_inline", "normal_inline", "normal_value", "rich_text")
    controls = {"normal_inline", "normal_value", "rich_text"}
    def setUp(self):
        self.f = fixtures.LedgerPhysicalCoordinates()
        self.f.setUp()
        self.addCleanup(self.f.doCleanups)

    def variant(self, data, kind, row_index, col_index):
        cell = data[row_index][col_index]
        original = cell.find(".//" + NS + "t").text
        if kind == "duplicate_inline":
            second = copy.deepcopy(cell.find(NS + "is"))
            second.find(".//" + NS + "t").text = "different"
            cell.append(second)
        elif kind == "inline_with_value":
            ET.SubElement(cell, NS + "v").text = "different"
        elif kind in {"duplicate_value", "string_with_inline", "normal_value"}:
            cell.set("t", "str")
            cell.remove(cell.find(NS + "is"))
            ET.SubElement(cell, NS + "v").text = original
            if kind == "duplicate_value":
                ET.SubElement(cell, NS + "v").text = "different"
            elif kind == "string_with_inline":
                ET.SubElement(ET.SubElement(cell, NS + "is"), NS + "t").text = "different"
        elif kind == "rich_text":
            inline = cell.find(NS + "is")
            inline.remove(inline.find(NS + "t"))
            mid = len(original)//2
            for piece in (original[:mid], original[mid:]):
                ET.SubElement(ET.SubElement(inline, NS + "r"), NS + "t").text = piece

    def test_actual_delivery(self):
        for row, col in ((1, 0), (1, 2), (2, -1)):
            for kind in self.cases:
                with self.subTest(row=row,col=col,kind=kind):
                    path = self.f.variant(f"{row}-{col}-{kind}", lambda _,d: self.variant(d,kind,row,col))
                    self.f.validate(path, kind in self.controls)

    def test_actual_template(self):
        # Header contains required literal and is re-read before generator writes.
        template = self.f.root / "LedgerTemplate_v1.xlsx"
        original = template.read_bytes()
        for kind in self.cases:
            with self.subTest(kind=kind):
                self.f.original = template
                template.write_bytes(original)
                path = self.f.variant("template-"+kind, lambda _,d: self.variant(d,kind,0,0))
                path.replace(template)
                before = template.read_bytes()
                output = self.f.root / ("generated-"+kind+".xlsx")
                result = self.f.run_cli("LedgerGenerator.py", self.f.root / "extracted.json", output)
                self.assertEqual(result.returncode == 0, kind in self.controls, result.stdout + result.stderr)
                self.assertEqual(output.exists(), kind in self.controls)
                self.assertEqual(template.read_bytes(), before)
                if output.exists():
                    self.f.validate(output, True)
if __name__ == "__main__":
    unittest.main()
