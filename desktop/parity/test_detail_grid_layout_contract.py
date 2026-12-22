"""Synthetic Linux-side source/layout contract, not WPF execution or visual acceptance."""
from pathlib import Path
import re
import unittest

ROOT = Path(__file__).resolve().parents[2]
APP = ROOT / "desktop" / "Mmf.App"
PROGRAM = (APP / "Program.cs").read_text(encoding="utf-8")
LAYOUT = (APP / "DetailGridLayout.cs").read_text(encoding="utf-8")
SMOKE = (APP / "DetailGridSmoke.cs").read_text(encoding="utf-8")


def grids():
    # A tuple is a literal (caption, property path); capture every complete factory invocation.
    token = re.compile(r'"(?:[^"\\]|\\.)*"|//[^\n]*|/\*.*?\*/|[()]', re.S)
    pairs = re.compile(r'\("([^"]+)","(\w+(?:\.\w+)*)"\)')
    calls = []
    for start in re.finditer(r'(?<![.\w])Grid\(', PROGRAM):
        depth = 1
        for m in token.finditer(PROGRAM, start.end()):
            depth += (m[0] == "(") - (m[0] == ")")
            if depth == 0:
                columns = pairs.findall(PROGRAM[start.end():m.start()])
                if columns:
                    calls.append(columns)
                break
    return calls


def policies():
    result = {}
    for line in LAYOUT.splitlines():
        entry = re.search(r' => new\((\d+),(\d+)(,true)?(,true)?\),', line)
        if entry:
            for path in re.findall(r'"(\w+)"', line):
                if path in result:
                    raise ValueError("Duplicate layout path")
                result[path] = (int(entry[1]), int(entry[2]), bool(entry[3]), bool(entry[4]))
    return result


class DetailGridContract(unittest.TestCase):
    def test_all_product_tables_use_the_configured_factory(self):
        self.assertEqual(PROGRAM.count("new DataGrid {"), 1)
        self.assertEqual(PROGRAM.count("DetailGridLayout.Configure(grid,"), 1)
        self.assertNotIn("DataGridLengthUnitType.Star", PROGRAM)
        self.assertGreaterEqual(len(grids()), 44)
        paths = {p for columns in grids() for _, p in columns}
        self.assertGreaterEqual(len(paths), 79)
        self.assertIn("Trade.Date", paths)
        self.assertIn("Choice.Label", paths)
        self.assertFalse({p for p in paths if p.split(".")[-1] not in policies()})

    def test_raw_fields_id_codes_and_counts_not_reformatted(self):
        ps = policies()
        for path in ("Code", "CustomerCode", "Page", "Row", "OutRow", "InRow", "OutRows",
                     "InRows", "Sequence", "TradeCount", "Trades", "Count", "Decimals"):
            self.assertFalse(ps[path][3], path)
        self.assertIn("_ => value", LAYOUT)
        self.assertNotIn("TryParse", LAYOUT)
        self.assertNotIn("Double.Parse", LAYOUT)
        for path in ("Quantity", "Yen", "Unit", "Buy", "Sell", "Quote", "Prior", "Delta", "Difference",
                     "ForeignCost", "Gain", "GeneralCost", "Rate", "SaleCost", "BeforeYenRounding"):
            self.assertEqual(ps[path][2:], (True, True), path)
        self.assertIn('decimal d when parameter is true', LAYOUT)
        self.assertIn('((decimal.GetBits(d)[3]>>16)&0xff)', LAYOUT)
        self.assertNotIn('double.Parse', LAYOUT)
        self.assertIn('ConverterParameter=spec.GroupValue', LAYOUT)

    def test_compact_geometry_does_not_distribute_width_to_starve_columns(self):
        ps = policies()
        widest = max(grids(),key=len)
        self.assertGreaterEqual(len(widest), 13)
        # Physical-to-logical bounds; no claim about how a Windows font renders.
        for px in (1024, 1280, 1366, 1920):
            for scale in (1, 1.25, 1.5, 1.75, 2):
                max_width = min(px/scale - 16,1100) - 40
                total_min = sum(ps[p.split(".")[-1]][1] for _,p in widest)
                self.assertGreater(total_min, max_width)
        for preferred,minimum,_,_ in ps.values():
            self.assertGreaterEqual(preferred,minimum)
            self.assertGreaterEqual(minimum,70)
        self.assertGreaterEqual(ps["Name"][1],160)
        self.assertGreaterEqual(ps["Date"][1],116)
        self.assertGreaterEqual(ps["Yen"][1],150)
        self.assertIn("title.DesiredSize.Width)+32", LAYOUT)
        self.assertIn("Math.Max(spec.Preferred,minimum)", LAYOUT)
        self.assertIn("nameof(ScrollViewer.ViewportWidth)", LAYOUT)
        self.assertIn("bodyMargin.Left+bodyMargin.Right", LAYOUT)
        self.assertIn("nameof(ScrollViewer.ViewportHeight)", LAYOUT)
        self.assertIn("Math.Clamp(d-20d,110d,360d)", LAYOUT)
        self.assertIn("grid.HorizontalScrollBarVisibility=ScrollBarVisibility.Auto", LAYOUT)

    def test_real_tab_viewport_is_bounded_before_its_template_measures_content(self):
        self.assertIn("DetailGridLayout.Tabs(pageScroll,body.Margin,", PROGRAM)
        self.assertIn("tabs.SetBinding(FrameworkElement.WidthProperty,ViewportWidth(outer,bodyMargin))", LAYOUT)
        for token in ("tabs.SelectedIndex=1", "DetailGridLayout.Tabs(outer,bodyMargin", "bar.TransformToAncestor(port)",
                      "header.TransformToAncestor(port)", "barBox.Right>port.ActualWidth+1", "barBox.Bottom>port.ActualHeight+1",
                      "outer.ScrollToLeftEnd()", "headerBox.Top< -1", "厳格特定・円貨額不足件数",
                      "label.TransformToAncestor(longHead)", "label.ActualWidth+1<headerProbe.DesiredSize.Width"):
            self.assertIn(token, SMOKE)
        self.assertIn("compact,Grid,false);", PROGRAM)
        self.assertIn("compact,Grid,true);", PROGRAM)

    def test_full_value_and_windows_observations_remain_in_existing_smoke(self):
        for token in ("TextWrapping.Wrap", "FrameworkElement.ToolTipProperty", "TextAlignment.Right",
                      "CanUserResize=true","Mode=BindingMode.OneWay","SortMemberPath=path"):
            self.assertIn(token, LAYOUT)
        self.assertIn("grid.CanUserResizeColumns=true", LAYOUT)
        self.assertIn("HeadersVisibility=DataGridHeadersVisibility.Column", PROGRAM)
        self.assertIn("window.RunSmoke();", PROGRAM)
        self.assertIn("DetailGridSmoke.Check(content,pageScroll,", PROGRAM)
        for token in ("GetCellContent", "inner.ScrollToBottom()", "inner.ScrollToRightEnd()",
                      "probe.DesiredSize.Height", "header.TranslatePoint", "name.ActualWidth", "000001.2000",
                      "-1,234,567.010200", "0.0000000000000000000000000001"):
            self.assertIn(token, SMOKE)


if __name__ == "__main__":
    unittest.main()
