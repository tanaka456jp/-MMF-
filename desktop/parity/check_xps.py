"""Inspect a synthetic WPF XPS package independently, without installing a printer."""
import pathlib
import posixpath
import re
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal
from print_evidence_tokens import NUMBER, _decimal_token, require, required_token_present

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

# A standalone sign/accounting marker or exponent fragment beside a positive
# fixture amount can change its meaning. Document order does not prove these
# runs share a cell. Hold this evidence instead of merging or guessing.
NUMERIC_FIXTURE = re.compile(r"[0-9]+(?:\.[0-9]+)?\Z")
LEFT_DECORATION = re.compile(r"(?:[-−△▲(]|[0-9][0-9.,]*[Ee][+−-]?)\Z")
LEFT_EXPONENT = re.compile(r"[0-9][0-9.,]*[Ee]\Z")
EXPONENT_MARKER = re.compile(r"[Ee][+−-]?\Z")
PLAIN_MANTISSA = re.compile(r"[0-9]+(?:\.[0-9]+)?\Z")
EXPONENT_DIGITS = re.compile(r"[0-9]+\Z")
RIGHT_DECORATION = re.compile(r"(?:[-−)]|[Ee](?:[+−-]?[0-9]+)?)\Z")


def hold_ambiguous_numeric_runs(runs, tokens, page_number):
    normalized = [unicodedata.normalize("NFKC", run).strip() for run in runs]
    nonempty = [run for run in normalized if run]
    for token in tokens:
        if not NUMERIC_FIXTURE.fullmatch(token):
            continue
        expected = Decimal(token)
        found = clear = False
        for index, run in enumerate(nonempty):
            left = nonempty[index - 1] if index else ""
            before_left = nonempty[index - 2] if index > 1 else ""
            right = nonempty[index + 1] if index + 1 < len(nonempty) else ""
            after_right = nonempty[index + 2] if index + 2 < len(nonempty) else ""
            split_left = LEFT_DECORATION.fullmatch(left) or (
                left == "+" and LEFT_EXPONENT.fullmatch(before_left)
            ) or (EXPONENT_MARKER.fullmatch(left) and PLAIN_MANTISSA.fullmatch(before_left))
            split_right = RIGHT_DECORATION.fullmatch(right) or (
                EXPONENT_MARKER.fullmatch(right) and EXPONENT_DIGITS.fullmatch(after_right)
            )
            for amount in NUMBER.finditer(run):
                if _decimal_token(amount) != expected:
                    continue
                found = True
                if not ((amount.start() == 0 and split_left) or
                        (amount.end() == len(run) and split_right)):
                    clear = True
        require(not found or clear,
                f"Ambiguous split numeric decoration on page {page_number}; visual review required")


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
            runs = [el.attrib.get("UnicodeString", "") for el in page.iter() if local(el.tag) == "Glyphs"]
            hold_ambiguous_numeric_runs(runs, tokens, i)
            text = "\n".join(runs)
            require(all(required_token_present(text, marker) for marker in
                        ("SYNPRINT", "検証用・申告不可")), f"Marker missing on page {i}")
            for token in tokens:
                require(required_token_present(text, token), f"Missing fixture token on page {i}: {token}")
    for i in range(1, len(EXPECTED) + 1):
        print(f"WPF_XPS_PAGE_{i}=PASS")
    print("MMF_WPF_XPS_STRUCTURE=PASS")


if __name__ == "__main__":
    verify(pathlib.Path(sys.argv[1]))
