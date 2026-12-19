"""Inspect a synthetic WPF XPS package independently, without installing a printer."""
import pathlib
import posixpath
import sys
import zipfile
import xml.etree.ElementTree as ET
from print_evidence_tokens import require, required_token_present

def local(tag):
    return tag.rsplit("}", 1)[-1]

def resolve(part, target):
    if not target or ":" in target or "\\" in target:
        raise AssertionError("Unexpected package path")
    if target.startswith("/"):
        path = posixpath.normpath(target.lstrip("/"))
    else:
        path = posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
    require(not path.startswith("../"), "Unexpected package path")
    return path

EXPECTED = [
    ("30082", "7891", "150.41", "一般口座", "特定口座"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "一般口座"),
    ("SYNSPEC", "7891", "特定口座"),
    ("30082", "15041", "1748", "一般口座"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "15041"),
    ("30082", "15041", "一般口座"),
]
def verify(source):
    with zipfile.ZipFile(source) as z:
        names = z.namelist()
        require(len(names) == len(set(names)), "Duplicate XPS part")
        sequences = [n for n in names if n.lower().endswith(".fdseq")]
        require(len(sequences) == 1, "Unexpected XPS sequence count")
        seq = sequences[0]
        root = ET.fromstring(z.read(seq))
        pages = []
        for ref in root.iter():
            if local(ref.tag) != "DocumentReference":
                continue
            part = resolve(seq, ref.attrib["Source"])
            doc = ET.fromstring(z.read(part))
            for content in doc.iter():
                if local(content.tag) == "PageContent":
                    pages.append(resolve(part, content.attrib["Source"]))
        require(len(pages) == len(set(pages)) == 6, "Unexpected XPS page count")
        require(set(pages) == {n for n in names if n.lower().endswith(".fpage")},
                "Unreferenced XPS page")
        for i, (name, tokens) in enumerate(zip(pages, EXPECTED, strict=True), 1):
            page = ET.fromstring(z.read(name))
            require(local(page.tag) == "FixedPage", f"Wrong XPS element on page {i}")
            require(abs(float(page.attrib["Width"]) - 793.7008) < 1
                    and abs(float(page.attrib["Height"]) - 1122.5197) < 1,
                    f"Wrong page size on page {i}")
            # Adjacent runs may be from different cells; never merge their digits.
            text = "\n".join(el.attrib.get("UnicodeString", "") for el in page.iter()
                             if local(el.tag) == "Glyphs")
            require(all(required_token_present(text, marker) for marker in
                        ("SYNPRINT", "検証用・申告不可")), f"Marker missing on page {i}")
            for token in tokens:
                require(required_token_present(text, token), f"Missing fixture token on page {i}: {token}")
    for i in range(1, len(EXPECTED) + 1):
        print(f"WPF_XPS_PAGE_{i}=PASS")
    print("MMF_WPF_XPS_STRUCTURE=PASS")


if __name__ == "__main__":
    verify(pathlib.Path(sys.argv[1]))
