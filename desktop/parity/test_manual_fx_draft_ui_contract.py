"""Static FX draft WPF contracts; the product --smoke validates real controls only on Windows."""
import re,unittest
from pathlib import Path
root=Path(__file__).resolve().parents[1]
app=root/"Mmf.App"
dialog=(app/"ManualForeignTransferDraftDialog.cs").read_text()
outer=(app/"TransferBalanceDialog.cs").read_text()
smoke=(app/"ManualForeignTransferSmoke.cs").read_text()
program=(app/"Program.cs").read_text()

class FxDraftUI(unittest.TestCase):
 def test_unchanged_yen_and_separate_fx(self):
  self.assertIn("ManualTransferDraftDialog.Show(window,security.Code,first,last,drafts)",outer)
  self.assertIn("drafts.InspectEntry(first,last,confirm.IsChecked==true)",outer)
  self.assertIn("ManualForeignTransferDraftDialog.CheckCanOpen(ledger,security.Code,first,last,confirm.IsChecked==true)",outer)
  self.assertIn("review.From!=Account.Specific||review.To!=Account.General||review.NetQuantity<=0",dialog)
  self.assertEqual(dialog.count("book.RegisterForeign("),1)
  self.assertNotIn("book.Register(",dialog)
 def test_three_independent_sources_and_no_guessed_values(self):
  for field in ('Required(c.Doc,title+"の資料")', 'CustodianKey=Required(c.Bank','Required(basis.Doc,third+"の資料")',
     "NoFeesOrAdjustments=fees.IsChecked==true","TaxableInternalTransfer=taxable.IsChecked==true","HistoricalCarryConfirmed=carry.IsChecked==true",
     "ContinuitySource=Required(termsRef","proof.Carried!.Value,cert.Yen"):
   self.assertIn(field,dialog)
  self.assertIn("SelectedIndex=-1",dialog);self.assertNotRegex(dialog,r'new TextBox\{[^}]*\bText\s*=')
  self.assertIn('new ManualTransferEvidence(start,end,outSide,inSide,cert)',dialog)
  self.assertIn("ReadOrigin(basis.Origin",dialog);self.assertIn("ReadOrigin(c.Origin",dialog)
 def test_reset_on_all_data_mutation(self):
  self.assertIn("foreach(var check in attestations)check.IsChecked=false",dialog)
  self.assertIn("field.TextChanged+=(_,_)=>Invalidate()",dialog)
  self.assertIn("field.SelectionChanged+=(_,_)=>Invalidate()",dialog)
  self.assertIn("useBuy.Checked+=(_,_)=>{buyPane.Visibility=Visibility.Visible;Invalidate();}",dialog)
  self.assertIn("useBuy.Unchecked+=(_,_)=>{buyPane.Visibility=Visibility.Collapsed;Invalidate();}",dialog)
  for v in ("fees","taxable","carry","original","excluded","bFee"):self.assertRegex(dialog,rf'var {v}=Attestation\(')
 def test_optional_purchase_has_exact_source_and_document_payment(self):
  for token in ('Required(bLedger,"買付の台帳資料")',"OriginalRow(bRow)","Date(bSettle,","Amount(bF,","Amount(bY,","bFee.IsChecked==true",
                "PriorSpecificPurchase=Buy()","useBuy.IsChecked!=true?null:"):
   self.assertIn(token,dialog)
 def test_projection_and_separate_explicit_history(self):
  shape=dialog.split("record ManualForeignDraftRow(",1)[1].split(");",1)[0]
  self.assertEqual(set(re.findall(r'(?:DateOnly|string|decimal) (\w+)',shape)),set("Start End Date Code Currency QuantityUnit Quantity ForeignCost Yen".split()))
  for column in ("Currency","QuantityUnit","Quantity","ForeignCost","Yen"):
   self.assertIn('","'+column+'")',outer)
  self.assertIn("ClipboardCopyMode=DataGridClipboardCopyMode.None",outer)
  self.assertIn("localProofs.Add(answer.Row,answer.LocalEvidence)",outer);self.assertIn("ReferenceEqualityComparer.Instance",outer)
  self.assertNotRegex(outer,r'ItemsSource\s*=\s*localProofs');self.assertNotIn("ItemsSource=answer",outer)
  self.assertEqual(outer.count("reviewStorage(window,ledger,security.Code,proof)"),1)
  history=outer.split("history.Click+=",1)[1].split("foreign.Click+=",1)[0]
  self.assertIn("foreignTable.SelectedItem is ManualForeignDraftRow selected",history)
  self.assertIn("localProofs.TryGetValue(selected,out var proof)",history)
  self.assertIn("foreignTable.SelectedItem=null;history.IsEnabled=false",outer)
  for term in ("WorkStore","OpenFileDialog","SaveFileDialog","SqliteConnection","Source.Save","Process.Start","HttpClient"):self.assertNotIn(term,dialog)
 def test_preflight_uses_same_readonly_fx_identity_rule(self):
  gate=(root/"Mmf.Core/ManualForeignEntrySources.cs").read_text()
  self.assertEqual(gate.count("ManualTransferDraftBook.TryForeignIdentityKey("),2)
  self.assertIn("a!=b",gate);self.assertNotIn("Register(",gate)
  self.assertLess(dialog.index("ManualForeignEntrySources.AreDistinct"),dialog.index("TransferBalanceEvidence.Assess"))
  self.assertIn('"ＣＵＴ　１"',smoke)
 def test_new_selection_does_not_keep_previous_scope_success(self):
  summary=outer.split('foreignStatus.Text=',1)[1].split('result.Foreground=',1)[0]
  self.assertIn("全区間の外貨仮登録一覧",summary)
  self.assertNotIn("仮登録しました",summary);self.assertNotIn("既に仮登録済み",summary)
  self.assertIn("result.Text=answer.Result",outer);self.assertIn("clearHistorySelection?.Invoke();",outer)
  self.assertIn("clearHistorySelection=()=>{foreignTable.SelectedItem=null;history.IsEnabled=false;}",outer)
 def test_explicit_existing_history_never_auto_opens(self):
  self.assertEqual(outer.count("inspectStorage(window,ledger,security.Code)"),1)
  self.assertIn("existing.Click+=(_,_)=>inspectStorage(window,ledger,security.Code)",outer)
  self.assertIn("ledger.CheckIssues.Count==0",outer);self.assertIn("ledger.Checks.All(c=>c.Matches)",outer)
 def test_invalid_entry_points_user_to_the_source_field(self):
  self.assertIn("control.BringIntoView();control.Focus();",dialog)
  self.assertLess(dialog.index("var outSide=debit();var inSide=credit();"),dialog.index("var cert=new ManualCarryBasis"))
 def test_real_windows_smoke_hook(self):
  self.assertIn("ManualForeignTransferSmoke.Check(compact);",program)
  for token in ("ManualForeignTransferDraftDialog.Build(","submit.RaiseEvent(","原本に明記された取得簿価（両通貨）","600.126",
                "ManualDraftResult.AlreadyRecordedForReviewOnly","row.ForeignCost==600.125m","row.Yen==79500.01m","incorrect purchase yen cannot alter the first transfer",
                "purchase edit revokes attestations","documented intervening purchase and second transfer"):
   self.assertIn(token,smoke)
if __name__=="__main__":unittest.main()
