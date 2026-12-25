import unittest
import pymupdf
from review_pdf_geometry import inspect

class GeometryTests(unittest.TestCase):
    def test_cases(self):
        event = dict(marker='EV001', yen='JPY45123', foreign='USD300')
        for case in ('normal','split','equal','duplicate','missing','overlap','page'):
            with self.subTest(case=case), pymupdf.open() as doc:
                p=doc.new_page(width=595.276,height=841.89)
                p.insert_text((40,100),event['marker'],fontsize=10)
                p.insert_text((150,100),event['yen'],fontsize=11)
                if case=='duplicate': p.insert_text((40,150),event['marker'],fontsize=10)
                if case=='page': p=doc.new_page(width=595.276,height=841.89)
                if case!='missing':
                    p.insert_text((155 if case=='overlap' else 300,120 if case=='split' else 100),event['foreign'],fontsize=11 if case=='equal' else 8)
                with pymupdf.open(stream=doc.tobytes(),filetype='pdf') as reopened:
                    errors=inspect(reopened,[event])
                print(case,errors)
                self.assertEqual(bool(errors),case!='normal')

if __name__=='__main__': unittest.main()
