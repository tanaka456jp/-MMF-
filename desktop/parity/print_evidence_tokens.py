"""Numeric and textual fixture matching shared by synthetic print checkers."""
from decimal import Decimal
import re
import unicodedata

# Keep line boundaries: amounts split across unrelated cells are not a token.
# Thousands separators are accepted only in correctly grouped numbers.
UNSIGNED = r"(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?"
NUMBER = re.compile(
    rf"(?<![\d.,])(?:\([ \t]*(?P<accounting>{UNSIGNED})[ \t]*\)"
    rf"|(?P<signed>(?:[-+−△▲][ \t]*)?{UNSIGNED}))"
    r"(?P<exponent>[eE][+−-]?[0-9]+)?(?P<trailing>[-−])?(?!\d|[.,]\d)"
)


def _decimal_token(match):
    if match["exponent"] is not None:
        return None  # Stable print fixtures use literal amounts, not exponents.
    accounting = match["accounting"]
    if accounting is not None:
        return -Decimal(accounting.replace(",", ""))
    # Only horizontal spacing following an explicit sign is recognized.
    signed = match["signed"].replace(",", "").replace("−", "-").replace("△", "-").replace("▲", "-")
    value = Decimal(signed.replace(" ", "").replace("\t", ""))
    return -abs(value) if match["trailing"] else value


def required_token_present(text, token):
    normalized = unicodedata.normalize("NFKC", text)
    if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", token):
        expected = Decimal(token)
        return any(_decimal_token(m) == expected for m in NUMBER.finditer(normalized))
    if re.fullmatch(r"SYN[A-Z0-9]+", token):
        # Marker IDs must be complete in the extracted text. Substrings or
        # fragments spanning cells/glyph runs are not evidence of placement.
        return re.search(r"(?<![A-Za-z0-9_-])" + re.escape(token)
                         + r"(?![A-Za-z0-9_-])", normalized) is not None
    return token in re.sub(r"\s+", "", normalized)


def require(condition, detail):
    if not condition:
        raise AssertionError(detail)


