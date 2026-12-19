"""Numeric and textual fixture matching shared by synthetic print checkers."""
from decimal import Decimal
import re
import unicodedata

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


