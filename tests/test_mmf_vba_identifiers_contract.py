"""Reject known VBA reserved words in parameter/declaration positions.

This is a lexical regression guard, not a VBA compiler.
"""
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
# Type names and the Scale statement are invalid VBA identifiers.
TYPES = r"Currency|Date|String|Integer|Long|Double|Boolean|Object|Variant|Byte|Single|Decimal|Scale"
PARAM = re.compile(r"\b(?:ByVal|ByRef|Optional|ParamArray)\s+(" + TYPES + r")\s+(?:As\b|\()", re.I)
DECL = re.compile(r"^\s*(?:Dim|Static|Private|Public|Const)\s+(" + TYPES + r")\s+(?:As\b|\()", re.I)

def violations(source):
    hits = []
    for number, line in enumerate(source.splitlines(), 1):
        # Remove quoted strings and comments so descriptive text isn't scanned.
        code = re.sub(r'"(?:[^"]|"")*"', '""', line).split("'", 1)[0]
        for pattern in (PARAM, DECL):
            for match in pattern.finditer(code):
                hits.append((number, match.group(1)))
    return hits

class VBAIdentifierContracts(unittest.TestCase):
    def test_all_managed_text_modules(self):
        for path in (ROOT / "source").rglob("*"):
            if path.suffix.lower() in (".bas", ".cls", ".frm"):
                with self.subTest(path=path.name):
                    self.assertEqual([], violations(path.read_text(encoding="utf-8-sig")))

    def test_detect_previous_currency_compile_regressions(self):
        self.assertEqual([(1,"currency")], violations("Public Function FX(ByVal currency As Variant) As Variant"))
        self.assertEqual([(1,"Currency")], violations("Private Function F(ByRef Currency As String) As String"))
        self.assertEqual([], violations("Public Function FX(ByVal currencyCode As String) As Currency"))
        self.assertEqual([(1, "scale")], violations("Private Function F(ByVal scale As Long) As Double"))
        self.assertEqual([], violations("' ByVal currency As Variant"))

    def test_transfer_chronology_parameters_and_references(self):
        code = (ROOT / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")
        section = code.split("Public Function MMF移管_時系列試算(",1)[1]
        # Scope production signature checks separately from the synthetic test helpers.
        production = section.split("Public Function MMF移管_時系列自己試験()", 1)[0]
        self.assertEqual(2, production.count("ByVal currencyCode As String"))
        self.assertNotRegex(section, r"(?i)\bcurrency\b")
        self.assertIn('If currencyCode = "JPY" And fx <> yen Then GoTo Invalid', section)
        self.assertIn("MMF移管_試算残高検証(g, currencyCode)", section)

if __name__ == "__main__":
    unittest.main()
