"""Static WPF/UI control-flow and data-minimisation contracts; not a Windows visual test."""
from pathlib import Path
import re
import unittest

root=Path(__file__).resolve().parents[2]/"desktop"
outer=(root/"Mmf.App/TransferBalanceDialog.cs").read_text()
form=(root/"Mmf.App/ManualTransferDraftDialog.cs").read_text()
book=(root/"Mmf.Core/ManualTransferDraft.cs").read_text()
layout=(root/"Mmf.App/DetailGridLayout.cs").read_text()
cs=(root/"Mmf.Tests/Program.cs").read_text()
manual=outer.split("manual.Click+=",1)[1].split("window.ShowDialog",1)[0]


class ManualPanel(unittest.TestCase):
    def test_hold_cannot_open_or_store(self):
        check=manual.index("drafts.InspectEntry(first,last,confirm.IsChecked==true)")
        stop=manual.index("return;")
        show=manual.index("ManualTransferDraftDialog.Show")
        self.assertLess(check,stop);self.assertLess(stop,show)
        self.assertRegex(manual[check:show],r'if\(entry.HoldReason is string reason\).*仮登録保留')
        self.assertNotIn("drafts.Register(",outer)
        self.assertIn('manual.IsEnabled=false;Label("仮登録保留："+currencyWarning)',outer)
        inspect=book.split('InspectEntry(',1)[1].split('public string[] ReviewSummaries',1)[0]
        for guard in ('TransferBalanceEvidence.Assess(', 'review.From is null','review.To is null','review.NetQuantity<=0',
                      'CurrencyEntryHoldReason','TryLocatorKey(start.Evidence','TryLocatorKey(end.Evidence','startKey==endKey'):
            self.assertIn(guard,inspect)
        self.assertIn('t.Code==code&&t.Currency!="JPY"',book)
        self.assertNotIn('drafts.Add',inspect)

    def test_source_locator_normalization_fails_closed_without_losing_legitimate_pairs(self):
        helper=book.split("static bool TryLocatorKey(",1)[1].split("public string[] ReviewSummaries",1)[0]
        self.assertIn("char.IsSurrogatePair(s,i)",helper)
        self.assertIn("return false;i++;",helper)
        self.assertIn("try{key=Norm(s);return true;}catch(ArgumentException){return false;}",helper)
        for token in ("(char)0xD800","(char)0xDC00","char.ConvertFromUtf32(0x20BB7)",'Evidence="ＳＹＮ"'):
            self.assertIn(token,cs)

    def test_projection_is_sorted_all_periods_not_entered_sources(self):
        projection=book.split("ReviewRows()=>",1)[1].split(".ToArray();",1)[0]
        self.assertIn("drafts.OrderBy(e=>e.Begin.Date).ThenBy(e=>e.End.Date)",projection)
        self.assertIn("ManualDraftReviewRow(e.Begin.Date,e.End.Date,e.Basis.Date,e.Basis.Code",projection)
        for field in ("e.Basis.From","e.Basis.To","e.Basis.Units","e.Basis.Yen"):
            self.assertIn(field,projection)
        for forbidden in ("OwnerKey","Evidence","Source",".Where(",".Take("):
            self.assertNotIn(forbidden,projection)
        self.assertIn('drafts.Count<64',book)
        self.assertNotIn("ReviewSummaries()",outer)
        self.assertIn('table.ItemsSource=drafts.ReviewRows()',outer)
        self.assertIn('上限64件。現在選択中の区間に限定しません',outer)

    def test_common_table_constrained_scrollable_and_close_fixed(self):
        for token in ("HeadersVisibility=DataGridHeadersVisibility.Column","Height=205","ClipboardCopyMode=DataGridClipboardCopyMode.None",
                      "CanUserDeleteRows=false","IsReadOnly=true","DetailGridLayout.Configure(table,scroll,body.Margin"):
            self.assertIn(token,outer)
        for header,path in (("区間開始（直後から）","Start"),("区間終了（当日まで）","End"),("資料記載移管日","Date"),("資料記載数量","Quantity"),("記載簿価（円）","Yen")):
            self.assertIn(f'("{header}","{path}")',outer)
        for token in ("grid.VerticalScrollBarVisibility=ScrollBarVisibility.Auto","grid.HorizontalScrollBarVisibility=ScrollBarVisibility.Auto",
                      "grid.CanUserResizeColumns=true","TextAlignment.Right","MinWidth=minimum"):
            self.assertIn(token,layout)
        for dlg in (outer,form):
            self.assertIn("DockPanel.SetDock(close,Dock.Bottom);frame.Children.Add(close);",dlg)
            self.assertNotIn("body.Children.Add(close)",dlg)

    def test_input_change_never_masquerades_as_current_or_erases_book(self):
        self.assertIn("現在選択中の区間は未照合",outer)
        self.assertIn("全区間一覧にある仮登録は今回の照合結果ではありません",outer)
        reset=re.search(r'void Reset\(\)\{(.*?)\}',outer).group(1)
        self.assertIn("confirm.IsChecked=false",reset);self.assertIn("result.Text=pending",reset)
        for tok in ("drafts","registered","table."):
            self.assertNotIn(tok,reset)
        for e in ("cut.Day.SelectionChanged","cut.General.TextChanged","cut.Specific.TextChanged","cut.Ref.TextChanged"):
            self.assertIn(e+"+=(_,_)=>Reset()",outer)
        self.assertIn("table.ItemsSource=drafts.ReviewRows()",manual)
        self.assertIn("book.Register(",form)
        self.assertIn("transfer",cs.lower())
        self.assertIn("accepted",cs)
        for tok in ("draftUiNeutral","draftUiRows","draftUiFxBook","draftUiSorted","draftUiValid"):
            self.assertIn(tok,cs)

if __name__=="__main__":unittest.main()
