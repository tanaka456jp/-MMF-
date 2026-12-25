import unittest
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment
from review_xlsx_geometry import inspect

class GeometryTests(unittest.TestCase):
    def test_cases(self):
        for case in ("normal","split","newline","wrap","equal","wrong","duplicate","hidden","merged","formula"):
            with self.subTest(case=case):
                book=Workbook()
                s=book.active
                e=dict(sheet=s.title,marker="A2",yen="B2",foreign="C2",marker_value="EV1",yen_value="45123",foreign_value="300")
                if case=="split": e["foreign"]="C3"
                for k in ("marker","yen","foreign"):
                    s[e[k]]=e[k+"_value"]
                s["B2"].font=Font(size=11)
                s[e["foreign"]].font=Font(size=11 if case=="equal" else 8)
                if case=="newline": s["C2"]="300\n"
                if case=="wrap": s["C2"].alignment=Alignment(wrap_text=True)
                if case=="wrong": s["B2"]="45124"
                if case=="hidden": s.row_dimensions[2].hidden=True
                if case=="merged": s.merge_cells("C2:D2")
                if case=="formula": s["B2"]="=45123"
                with BytesIO() as stream:
                    book.save(stream)
                    stream.seek(0)
                    reopened=load_workbook(stream)
                    try:
                        errors=inspect(reopened,[e,e] if case=="duplicate" else [e])
                    finally:
                        reopened.close()
                book.close()
                self.assertEqual(bool(errors),case!="normal",errors)

if __name__=="__main__": unittest.main()
