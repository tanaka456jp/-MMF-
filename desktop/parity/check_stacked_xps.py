"""Independent synthetic page-2 typography gate; not a physical print test."""
import io
import sys
import zipfile
import xml.etree.ElementTree as ET
import math

EXPECTED = [("(300)", "45,123"), ("(300)", "45,123"),
            ("(100)", "16,789"), ("(200)", "30,082")]

def verify(path):
    with zipfile.ZipFile(path) as package:
        root = ET.fromstring(package.read("Documents/1/Pages/2.fpage"))
    pairs = []
    for parent in root.iter():
        glyphs = [e for e in parent if e.tag.endswith("}Glyphs")]
        for a, b in zip(glyphs, glyphs[1:]):
            if not a.get("UnicodeString", "").startswith("("):
                continue
            pairs.append((a.get("UnicodeString"), b.get("UnicodeString")))
            if not float(a.attrib["OriginY"]) < float(b.attrib["OriginY"]):
                raise AssertionError("Foreign amount must precede yen vertically")
            for element, points in ((a, 8), (b, 11)):
                if not math.isclose(float(element.attrib["FontRenderingEmSize"])*72/96, points, abs_tol=.001):
                    raise AssertionError("Unexpected amount font size")
    if pairs != EXPECTED:
        raise AssertionError("Unexpected synthetic amount pairs")
    print("STACKED_XPS_PAGE2=PASS")

if __name__ == "__main__":
    verify(sys.argv[1])
