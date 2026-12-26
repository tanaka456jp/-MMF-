"""Verify synthetic Excel PDF, not a tax or visual-acceptance certification."""
import pathlib
import os
from tempfile import TemporaryDirectory
import sys
import pymupdf
from print_evidence_tokens import require, required_token_present

EXPECTED = [
    ("30082", "7891", "150.41"),
    ("SYNBUY", "SYNSELL", "45123", "16789"),
    ("SYNSPEC", "7891"),
    ("30082", "15041", "1748"),
    ("SYNBUY", "SYNSELL", "45123", "16789", "15041"),
    ("30082", "15041"),
]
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
        if out.exists() or out.is_symlink():
            raise FileExistsError("PDF evidence target already exists")
        out.parent.mkdir(parents=True, exist_ok=True)
        # A late render failure must leave neither a partial evidence directory
        # nor per-page PASS lines suggesting that a whole run succeeded.
        with TemporaryDirectory(prefix=".mmf-pdf-renders-", dir=out.parent) as temp:
            scratch = pathlib.Path(temp)
            rendered = []
            for i, page in enumerate(doc, 1):
                v = scratch / f"page-{i:02}.png"
                page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False).save(v)
                require(v.is_file() and v.stat().st_size > 0, f"Empty evidence render: {i}")
                rendered.append(v)
            out.mkdir(exist_ok=False)
            published = []
            try:
                for source_render in rendered:
                    target = out / source_render.name
                    os.link(source_render, target)
                    published.append((source_render, target))
            except OSError:
                for source_render, target in reversed(published):
                    try:
                        if os.path.samestat(source_render.stat(), target.lstat()):
                            target.unlink()
                    except FileNotFoundError:
                        pass
                raise
        for i in range(1, len(EXPECTED) + 1):
            print(f"PDF_PAGE_{i}=PASS")
    print("MMF_EXCEL_PDF_STRUCTURE=PASS")


if __name__ == "__main__":
    verify(pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]))
