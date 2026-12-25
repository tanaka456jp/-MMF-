import unittest
import xml.etree.ElementTree as ET
from review_xps_geometry import inspect

class GeometryTests(unittest.TestCase):
    def test_cases(self):
        for case in ("normal","split","equal","duplicate","missing","page","transform","clip","nan","same_x"):
            with self.subTest(case=case):
                p=ET.Element("FixedPage")
                q=ET.Element("FixedPage")
                def glyph(root,token,x,y,size,**kw):
                    return ET.SubElement(root,"Glyphs",UnicodeString=token,OriginX=str(x),OriginY=str(y),FontRenderingEmSize=str(size),**kw)
                glyph(p,"EV1",40,100,12)
                glyph(p,"JPY45123",150,100,14)
                if case=="duplicate": glyph(p,"EV1",40,150,12)
                parent=q if case=="page" else p
                if case=="transform": parent=ET.SubElement(parent,"Canvas",RenderTransform="1,0,0,1,0,10")
                if case=="clip": parent=ET.SubElement(parent,"Canvas",Clip="M 0,0 L 1,1")
                if case!="missing":
                    glyph(parent,"USD300",150 if case=="same_x" else 300,120 if case=="split" else 100,float("nan") if case=="nan" else 14 if case=="equal" else 10)
                pages=[ET.fromstring(ET.tostring(root)) for root in (p,q)]
                errors=inspect(pages,[dict(marker="EV1",yen="JPY45123",foreign="USD300")])
                self.assertEqual(bool(errors),case!="normal",errors)

if __name__=="__main__": unittest.main()
