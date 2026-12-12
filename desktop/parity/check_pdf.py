"""Verify synthetic Excel PDF, not a tax or visual-acceptance certification."""
import pathlib
import re
import sys
import pymupdf

source = pathlib.Path(sys.argv[1])
out = pathlib.Path(sys.argv[2])
out.mkdir(parents=True, exist_ok=False)
expected = [
    ("30082", "7891", "150.41"),
    ("SYNBUY", "SYNSELL", "45123", "16789"),
    ("SYNSPEC", "7891"),
    ("30082", "15041", "1748"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "15041"),
    ("30082", "15041"),
]
with pymupdf.open(source) as doc:
    assert len(doc) == len(expected), "Unexpected PDF page count"
    for i, (page, tokens) in enumerate(zip(doc, expected), 1):
        assert abs(page.rect.width - 595.276) < 3 and abs(page.rect.height - 841.89) < 3, f"Not A4 portrait: {i}"
        text = re.sub(r"\s+", "", page.get_text())
        assert "SYNPRINT" in text, f"Customer marker missing: {i}"
        for token in tokens:
            assert token in text, f"Missing expected fixture token on page {i}: {token}"
        page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False).save(out / f"page-{i:02}.png")
        print(f"PDF_PAGE_{i}=PASS")
print("MMF_EXCEL_PDF_STRUCTURE=PASS")
