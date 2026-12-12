"""Inspect a synthetic WPF XPS package independently, without installing a printer."""
import pathlib
import posixpath
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

def local(tag):
    return tag.rsplit("}", 1)[-1]

def resolve(part, target):
    if not target or ":" in target or "\\" in target:
        raise AssertionError("Unexpected package path")
    if target.startswith("/"):
        path = posixpath.normpath(target.lstrip("/"))
    else:
        path = posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
    assert not path.startswith("../")
    return path

expected = [
    ("30082", "7891", "150.41", "一般口座", "特定口座"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "一般口座"),
    ("SYNSPEC", "7891", "特定口座"),
    ("30082", "15041", "1748", "一般口座"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "15041"),
    ("30082", "15041", "一般口座"),
]
with zipfile.ZipFile(pathlib.Path(sys.argv[1])) as z:
    names = z.namelist()
    assert len(names) == len(set(names))
    sequences = [n for n in names if n.lower().endswith(".fdseq")]
    assert len(sequences) == 1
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
    assert len(pages) == len(set(pages)) == 6
    assert set(pages) == {n for n in names if n.lower().endswith(".fpage")}
    for i, (name, tokens) in enumerate(zip(pages, expected), 1):
        page = ET.fromstring(z.read(name))
        assert local(page.tag) == "FixedPage"
        assert abs(float(page.attrib["Width"]) - 793.7008) < 1
        assert abs(float(page.attrib["Height"]) - 1122.5197) < 1
        text = re.sub(r"\s+", "", "".join(el.attrib.get("UnicodeString", "") for el in page.iter() if local(el.tag) == "Glyphs"))
        assert "SYNPRINT" in text and "検証用・申告不可" in text, f"Marker missing page {i}"
        for token in tokens:
            assert token in text, f"Missing fixture token page {i}: {token}"
        print(f"WPF_XPS_PAGE_{i}=PASS")
print("MMF_WPF_XPS_STRUCTURE=PASS")
