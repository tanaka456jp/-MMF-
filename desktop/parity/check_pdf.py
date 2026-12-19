"""Verify synthetic Excel PDF, not a tax or visual-acceptance certification."""
from decimal import Decimal
import pathlib
import re
import sys
import unicodedata
import pymupdf

EXPECTED = [
    ("30082", "7891", "150.41"),
    ("SYNBUY", "SYNSELL", "45123", "16789"),
    ("SYNSPEC", "7891"),
    ("30082", "15041", "1748"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "15041"),
    ("30082", "15041"),
]
# Keep line boundaries: amounts split across unrelated cells are not a token.
# Thousands separators are accepted only in correctly grouped numbers.
NUMBER = re.compile(r"(?<![\d.,])[-+−]?(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?(?!\d|[.,]\d|[eE][+-]?\d)")


def required_token_present(text, token):
    normalized = unicodedata.normalize("NFKC", text)
    if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", token):
        expected = Decimal(token)
        return any(Decimal(m[0].replace(",", "").replace("−", "-")) == expected
                   for m in NUMBER.finditer(normalized))
    return token in re.sub(r"\s+", "", normalized)


def require(condition, detail):
    if not condition:
        raise AssertionError(detail)


def verify(source, out):
    with pymupdf.open(source) as doc:
        require(len(doc) == len(EXPECTED), "Unexpected PDF page count")
        # Check all pages before emitting acceptance renders or PASS markers.
        for i, (page, tokens) in enumerate(zip(doc, EXPECTED, strict=True), 1):
            require(abs(page.rect.width - 595.276) < 3 and abs(page.rect.height - 841.89) < 3,
                    f"Not A4 portrait: {i}")
            text = page.get_text()
            require(required_token_present(text, "SYNPRINT"), f"Customer marker missing: {i}")
            for token in tokens:
                require(required_token_present(text, token),
                        f"Missing expected fixture token on page {i}: {token}")
        out.mkdir(parents=True, exist_ok=False)
        for i, page in enumerate(doc, 1):
            page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False).save(out / f"page-{i:02}.png")
            print(f"PDF_PAGE_{i}=PASS")
    print("MMF_EXCEL_PDF_STRUCTURE=PASS")


if __name__ == "__main__":
    verify(pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]))
