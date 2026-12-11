"""Static regression for MMF FX import lookup with workbook formula migration.

The original XLSM remains unchanged in Git. VBAUpdater imports the new
module; Workbook_Open installs formulas in the local user's XLSM.
"""
import json
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
CODE = (ROOT / "source/standard/ModuleMMFFX.bas").read_text(encoding="utf-8")
WB = (ROOT / "source/document/ThisWorkbook.cls").read_text(encoding="utf-8")
CONFIG = json.loads((ROOT / "project.json").read_text(encoding="utf-8"))
NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def read_legacy_formulas():
    target = ROOT / CONFIG["target"]["directory"] / CONFIG["target"]["file"]
    with zipfile.ZipFile(target) as z:
        book = ET.fromstring(z.read("xl/workbook.xml"))
        links_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        links = {x.get("Id"): x.get("Target") for x in links_xml}
        sh = next(s for s in book.findall("x:sheets/x:sheet", NS)
                  if s.get("name") == "MMF取引台帳")
        p = links[sh.get("{" + NS["r"] + "}id")].lstrip("/")
        if not p.startswith("xl/"):
            p = "xl/" + p
        xml = ET.fromstring(z.read(p))
        cells = xml.findall(".//x:sheetData/x:row/x:c", NS)
        return {c.get("r"): c.find("x:f", NS).text for c in cells
                if c.find("x:f", NS) is not None}


class FXContractTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.legacy = read_legacy_formulas()

    def test_old_formula_can_block_loaded_fx_data(self):
        y12 = self.legacy["Y12"]
        self.assertIn("COUNTIF(為替データ!$A$5:$A$10000,A12)<>1", y12)
        self.assertIn("MATCH($F$3,為替データ!$C$3:$CL$3,0)", y12)
        self.assertIn("FX取得(A12,H12,$F$3)", self.legacy["L12"])

    def test_fx_udf_arguments_do_not_use_vba_reserved_identifiers(self):
        # Currency is a VBA built-in type/reserved identifier. Using
        # 'ByVal currency As Variant' causes 'Expected: identifier' in VBE.
        import re
        self.assertRegex(CODE, r"ByVal\s+currencyLabel\s+As\s+Variant")
        self.assertIn("IsError(currencyLabel)", CODE)
        self.assertIn("CStr(currencyLabel)", CODE)
        self.assertNotRegex(CODE, r"(?i)\bByVal\s+Currency\s+As\b")
        self.assertNotRegex(CODE, r"(?i)\bByRef\s+Currency\s+As\b")

    def test_excel_value2_date_serials_are_accepted(self):
        # Excel Range.Value2 returns a Double for a date formatted cell;
        # direct IsDate(value2) is not a reliable numeric-date validator.
        import datetime
        excel_serial = (datetime.date(2020, 5, 15) -
                        datetime.date(1899, 12, 30)).days
        self.assertEqual(43966, excel_serial)
        self.assertIn('Private Function MMF為替_日付シリアル(', CODE)
        self.assertIn('ElseIf IsNumeric(cellDate) Then', CODE)
        self.assertIn('numericDay = CDbl(cellDate)', CODE)
        self.assertIn('If ThisWorkbook.Date1904 Then numericDay = numericDay + 1462#', CODE)
        self.assertIn('dayNumber = CLng(Fix(numericDay))', CODE)
        self.assertIn('If Not MMF為替_日付シリアル(tradeDate, targetDay)', CODE)
        self.assertIn('If MMF為替_日付シリアル(cellValue, sourceDay)', CODE)
        self.assertIn('If Not MMF為替_日付シリアル(dayValue, targetDay)', CODE)
        self.assertNotIn('If Not IsDate(tradeDate)', CODE)
        self.assertNotIn('If Not IsDate(dayValue)', CODE)

    def test_fx_date_single_row_array_shape(self):
        self.assertIn('If lastRow = 5 Then', CODE)
        self.assertIn('ReDim datesData(1 To 1, 1 To 1)', CODE)
        self.assertIn('ReDim ratesData(1 To 1, 1 To 1)', CODE)

    def test_currency_code_normalized_and_merged_3_column_headers(self):
        self.assertIn('Replace(textLabel, "（", "(")', CODE)
        self.assertIn('Replace(textLabel, "）", ")")', CODE)
        self.assertIn('For col = 3 To lastCol Step 3', CODE)
        self.assertIn('Case "TTS": rateOffset = 0', CODE)
        self.assertIn('Case "TTB": rateOffset = 1', CODE)
        self.assertIn('Case "TTM": rateOffset = 2', CODE)

    def test_duplicate_date_conflicts_not_silently_accepted(self):
        self.assertIn('If Abs(CDbl(rawRate) - foundRate) > 0.00000001 Then GoTo AmbiguousRate', CODE)
        self.assertIn('MMF為替_取得 = CVErr(xlErrNum)', CODE)
        self.assertIn('MMF為替_取得 = foundRate', CODE)
        self.assertIn('If sourceDay = targetDay Then', CODE)
        self.assertIn('If CDbl(rawRate) <= 0 Then GoTo InvalidInput', CODE)

    def test_rate_lookup_bulk_reads_without_changing_other_forex_macros(self):
        self.assertIn('datesData = fx.Range("A5:A" & lastRow).Value2', CODE)
        self.assertIn('ratesData = fx.Range(fx.Cells(5, sourceCol)', CODE)
        old = (ROOT / "source/standard/Module1.bas").read_text(encoding="utf-8")
        self.assertIn('Function FX取得(', old)
        self.assertIn('Set ws = ThisWorkbook.Worksheets("為替データ")', old)

    def test_update_has_backup_and_is_idempotent(self):
        for term in (
            'Public Sub MMF為替_参照式更新()',
            'Public Sub MMF為替_起動時設定()',
            'If changed Then',
            'If writeStarted Then',
            'ledger.Range("L" & FIRST_ROW & ":L" & lastRow).Formula = origL',
            'ledger.Range("Y" & FIRST_ROW & ":Y" & lastRow).Formula = origY',
            'IFERROR(MMF為替_取得(',
            'MMF為替_参照式更新本体 = True',
        ):
            with self.subTest(term=term):
                self.assertIn(term, CODE)

    def test_installer_is_registered(self):
        self.assertEqual(1, WB.count("Call MMF為替_起動時設定"))
        components = {(x["type"], x["name"]) for x in CONFIG["components"]}
        managed = {(x["type"], x["name"]) for x in CONFIG["sync"]["managedComponents"]}
        self.assertIn(("standard", "ModuleMMFFX"), components)
        self.assertIn(("standard", "ModuleMMFFX"), managed)

    def test_auto_fx_only_for_missing_yen_and_override(self):
        policy = CODE.split("Private Function MMF為替_自動換算対象(", 1)[1].split("End Function", 1)[0]
        self.assertIn('If ccy = "JPY" Then Exit Function', policy)
        self.assertIn('If CDbl(yen) > 0# Then Exit Function', policy)
        self.assertIn('If CDbl(specifiedRate) > 0# Then Exit Function', policy)
        self.assertIn('MMF為替_自動換算対象 = True', policy)
        self.assertIn('MMFAutoFXPolicySelfTest', CODE)
        securities = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
        flow = securities.split("Public Sub MMF銘柄_開始残高から計算()", 1)[1].split("End Sub", 1)[0]
        self.assertLess(flow.index('Call MMF為替_必要年取得(review)'), flow.index('Call MMF銘柄_確認済計算'))

    def test_delta_fx_reuses_acquisition_only_for_added_rows(self):
        auto = CODE.split("Public Sub MMF為替_必要年取得(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('currencyCol = 4: yenCol = 20: typeCol = 21: specifiedCol = 22', auto)
        self.assertEqual(auto.count('If Not delta Or CStr(review.Cells(r, 1).Value2) = "追加候補・未確認" Then'), 2)
        securities = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
        trial = securities.split("Private Sub MMF銘柄_差分試算本体(", 1)[1].split("End Sub", 1)[0]
        self.assertLess(trial.index('If additions.Count = 0 Then'), trial.index('Call MMF為替_必要年取得(candidate, True)'))
        self.assertIn('If Not mSmokeMode And injectStage = 0 Then', trial)
        self.assertIn('"MMF_StartAnnualAdd"', securities)

    def test_auto_fx_years_deduplicated_and_cache_preserved(self):
        auto = CODE.split("Public Sub MMF為替_必要年取得(", 1)[1].split("End Sub", 1)[0]
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('years(CStr(Year(CDate(tradeDay)))) = True', auto)
        self.assertIn('For Each yearKey In years.Keys', auto)
        self.assertIn('If IsError(rate) Then GoTo MissingRate', auto)
        self.assertIn('Application.Goto review.Cells(r, typeCol)', auto)
        self.assertIn('If Not existing.Exists(CStr(dayNo)) Then', loader)
        self.assertIn('Set sourceView = MMF原本_保護ビューで開く(tempPath, True)', loader)
        self.assertIn('If Not downloaded.ReadOnly Then', loader)
        self.assertLess(loader.index('Call MMF原本_保護ビューを閉じる(sourceView)'), loader.index('Call MMF為替_限定保全記録(fx.Range(fx.Cells(3, 1), fx.Cells(4, lastCol)))'))
        self.assertNotIn('Application.Workbooks.Open(', loader)
        protected = (ROOT / "source/standard/ModuleMMFInput.bas").read_text(encoding="utf-8")
        self.assertIn('Optional ByVal allowProviderXls As Boolean = False', protected)
        self.assertIn('If Not allowProviderXls Then Err.Raise', protected)
        self.assertIn('expectedFormat = xlExcel8', protected)
        self.assertIn('book.Excel4MacroSheets.Count > 0 Or book.Excel4IntlMacroSheets.Count > 0', protected)
        self.assertIn('Application.AutomationSecurity = 3', loader)
        self.assertIn('If wroteRows Then fx.Cells(destStart, 1).Resize(n, lastCol).ClearContents', loader)
        self.assertNotIn('fx.Cells.Clear', loader)
        self.assertIn('Application.AutomationSecurity = oldSecurity', loader)
        self.assertIn('Set http = MMF為替_HTTP取得(yearNo)', loader)
        transport = CODE.split("Private Function MMF為替_HTTP取得(", 1)[1].split("End Function", 1)[0]
        self.assertIn('murc-kawasesouba.jp/fx/xls/murc_', transport)
        self.assertIn('If errorNo = 0 And status = 200 Then', transport)

    def test_scoped_fx_transaction_records_all_writes_before_mutation(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        for recorded, mutation in (
            ("Call MMF為替_限定保全記録(fx.Range(fx.Cells(3, 1), fx.Cells(4, lastCol)))", "wroteHeader = True"),
            ("Call MMF為替_限定保全記録(fx.Cells(destStart, 1).Resize(n, lastCol), True)", "wroteRows = True"),
            ("Call MMF為替_限定保全記録(fx.Cells(CLng(fill(0)), CLng(fill(1))))", "wroteFill = wroteFill + 1"),
        ):
            self.assertLess(loader.index(recorded), loader.index(mutation))
        master = CODE.split("Private Sub MMF為替_通貨マスタ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertLess(master.index("Call MMF為替_限定保全記録("), master.index("wrote = True"))
        rollback = CODE.split("Public Sub MMF為替_限定保全復元()", 1)[1].split("End Sub", 1)[0]
        self.assertIn("For i = mFXScopedJournal.Count To 1 Step -1", rollback)
        self.assertIn("area.ClearContents", rollback)
        self.assertIn("area.Cells(r, 1).NumberFormat = formats(r)", rollback)
        self.assertIn("Application.CountA(area) <> 0", rollback)
        record = CODE.split("Private Sub MMF為替_限定保全記録(", 1)[1].split("End Sub", 1)[0]
        self.assertLess(record.index("Application.CountA(area) <> 0"), record.index("mFXScopedJournal.Add"))
        securities = (ROOT / "source/standard/ModuleMMFSecurities.bas").read_text(encoding="utf-8")
        scoped = securities.split("Private Function MMF銘柄_限定追加試算(", 1)[1].split("End Function", 1)[0]
        self.assertLess(scoped.index("Call MMF為替_限定保全開始"), scoped.index("Call MMF銘柄_限定必要為替(history)"))
        self.assertLess(scoped.index("Call MMF銘柄_差分複製出力("), scoped.index("Call MMF為替_限定保全復元"))
        self.assertIn("If fxRestoreFailed Then Err.Raise", scoped)

    def test_ado_stream_closes_once_and_preserves_failure_stage(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('If stream.State <> 1 Then Err.Raise', loader)
        self.assertIn('stream.Close\n    Set stream = Nothing', loader)
        self.assertIn('If stream.State <> 0 Then stream.Close', loader)
        self.assertIn('mFXLoadStage = loadStage: mFXLoadError = sourceError', loader)
        self.assertLess(loader.index('sourceError = Err.Number'), loader.index('CleanUp:'))
        self.assertIn('Err.Clear\n    On Error GoTo 0', loader)
        for stage in ("stream_open", "stream_write", "stream_save", "stream_close"):
            self.assertIn('loadStage = "' + stage + '"', loader)
        native = CODE.split("Public Function MMFAutoFXPublicSelfTest()", 1)[1].split("End Function", 1)[0]
        self.assertIn('stage = "acquire_" & mFXLoadStage', native)
        self.assertIn('errorNo = mFXLoadError', native)

    def test_provider_layout_failure_has_specific_stage_before_cache_writes(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        checks = (
            ("layout_date_system", "If downloaded.Date1904"),
            ("layout_columns", "If last < 3 Or rawLastCol < 5"),
            ("layout_rate_headers", "If lastCol < 5 Then"),
            ("layout_row_limit", "If last > 400 Then"),
            ("layout_start_date", "If startRow = 0 Then"),
            ("layout_destination_header", "If emptyHeader And Application.CountA"),
            ("layout_currency_header", 'If code = "" Then Err.Raise'),
            ("layout_source_dates", "If Year(CDate(dayNo)) <> yearNo Or dayNo <= priorDay"),
            ("layout_source_count", "If sourceCount = 0 Then"),
        )
        for stage, guard in checks:
            mark = loader.index('loadStage = "' + stage + '"')
            self.assertLess(mark, loader.index(guard, mark))
            self.assertLess(mark, loader.index("wroteHeader = True"))
        self.assertIn("mFXLoadStage = loadStage: mFXLoadError = sourceError", loader)

    def test_annual_header_groups_exclude_trailing_annotation_and_reject_ambiguity(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        header = CODE.split("Private Function MMF為替_年次見出し末列(", 1)[1].split("End Function", 1)[0]
        self.assertIn("lastCol = MMF為替_年次見出し判定(src, rawLastCol, rateRow)", loader)
        self.assertNotIn("(lastCol - 2) Mod 3", loader)
        self.assertIn("If ended Or codes.Exists(code) Or c + 2 > rawLastCol Then Exit Function", header)
        self.assertIn('If rateHead1 <> "TTS" Or rateHead2 <> "TTB" Or rateHead3 <> "TTM" Then Exit Function', header)
        self.assertIn("lastRateCol = c + 2", header)
        fixture = CODE.split("Private Function MMF為替_合成見出し試験(", 1)[1].split("End Function", 1)[0]
        self.assertIn('ws.Range("I2").Value2 = "annotation"', fixture)
        self.assertIn("MMF為替_年次見出し末列(ws, 9) <> 8", fixture)
        self.assertIn("MMF為替_年次見出し末列(ws, 7) <> 0", fixture)
        self.assertIn("MMF為替_年次見出し末列(ws, 11) <> 0", fixture)
        self.assertIn("If Not MMF為替_合成見出し試験(review) Then GoTo Failed", CODE)

    def test_observed_provider_third_row_header_is_normalized(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        select = CODE.split("Private Function MMF為替_年次見出し判定(", 1)[1].split("End Function", 1)[0]
        self.assertIn("row2End = MMF為替_年次見出し末列(src, rawLastCol, 2)", select)
        self.assertIn("row3End = MMF為替_年次見出し末列(src, rawLastCol, 3)", select)
        self.assertIn("If row2End > 0 And row3End > 0 Then Exit Function", select)
        self.assertIn("src.Cells(3, src.Columns.Count).End(xlToLeft).Column", loader)
        self.assertIn("headerData = MMF為替_年次見出し転記値(src, lastCol, rateRow)", loader)
        self.assertIn("For r = rateRow + 1 To Application.Min(10, last)", loader)
        normalize = CODE.split("Private Function MMF為替_年次見出し転記値(", 1)[1].split("End Function", 1)[0]
        self.assertIn("result(2, c) = rateValues(1, c)", normalize)
        self.assertIn("headerRow <> 3 Then Exit Function", CODE)
        self.assertIn('headerData(2, 8) <> "TTM"', CODE)

    def test_seven_year_public_acceptance_preserves_preloaded_year(self):
        native = CODE.split("Public Function MMFAutoFXPublicSelfTest()", 1)[1].split("End Function", 1)[0]
        for year in range(2019, 2026):
            self.assertIn(f"DateSerial({year}, 12,", native)
        self.assertIn('stage = "annual_compare"', native)
        self.assertIn("annualRates = annualExpected(y)", native)
        self.assertIn("Abs(CDbl(actual) - CDbl(annualRates(i)))", native)
        self.assertIn("fixtureRow = 11 + y * 6 + i", native)
        self.assertIn('stage = "annual_cache_reuse"', native)
        self.assertLess(native.index('stage = "annual_cache_reuse"'), native.rindex("Abs(CDbl(actual) - CDbl(expected(i)))"))
        self.assertLess(native.index('stage = "annual_compare"'), native.rindex('MMFAutoFXPublicSelfTest = "PASS"'))

    def test_annual_failure_identifies_source_year_and_reason_without_accepting_invalid_dates(self):
        native = CODE.split("Public Function MMFAutoFXPublicSelfTest()", 1)[1].split("End Function", 1)[0]
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("mFXLoadYear = yearNo", loader)
        self.assertIn('mFXSourceDiagnostic = ""', loader)
        self.assertIn("If Year(CDate(dayNo)) <> yearNo Or dayNo <= priorDay Then", loader)
        for reason in ("wrong_year", "duplicate_date", "descending_date", "rate_error"):
            self.assertIn("FX_SOURCE=" + reason, loader)
        self.assertIn("CStr(startRow + r - 1)", loader)
        self.assertIn('"; FX_YEAR=" & CStr(mFXLoadYear)', native)
        self.assertIn('"; FX_REFERENCE=" & CStr(i + 1)', native)
        self.assertLess(loader.index("FX_SOURCE=rate_error"), loader.index("wroteHeader = True"))
        smoke = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
        self.assertIn("FX_SOURCE=(wrong_year|duplicate_date|descending_date|rate_error|appendix_mismatch)", smoke)

    def test_existing_rate_gaps_are_planned_and_rolled_back_without_overwrite(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        policy = CODE.split("Private Function MMF為替_既存セル補完候補(", 1)[1].split("End Function", 1)[0]
        self.assertIn("If IsEmpty(oldValue) Then", policy)
        self.assertIn("Abs(CDbl(oldValue) - newValue) > 0.00000001", policy)
        self.assertIn("existing.Add CStr(dayNo), r", loader)
        self.assertIn("fillPlan.Add Array(targetRow, c, rateValue)", loader)
        self.assertLess(loader.index("fillPlan.Add Array"), loader.index("wroteHeader = True"))
        self.assertLess(loader.index("If IsError(data(r, c))"), loader.index("fillPlan.Add Array"))
        self.assertIn("For r = wroteFill To 1 Step -1", loader)
        self.assertIn("fx.Cells(CLng(fill(0)), CLng(fill(1))).ClearContents", loader)
        self.assertIn('If injectAfterFill Then Err.Raise', loader)
        native = CODE.split("Private Function MMF為替_欠損補完実機試験(", 1)[1].split("End Function", 1)[0]
        self.assertIn("usd + 1#", native)
        self.assertIn('mFXLoadStage <> "fill_missing"', native)
        self.assertIn("Call MMF為替_年データ追記(Year(CDate(dayValue)), True)", native)
        self.assertIn("If Not MMF為替_欠損補完実機試験", CODE)

    def test_provider_date_failure_keeps_strict_order_and_bounded_public_shape(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertIn("dayNo <= priorDay", loader)
        self.assertIn("MMF為替_配信元日付周辺(src, startRow + r - 1, last, lastCol)", loader)
        diag = CODE.split("Private Function MMF為替_配信元日付周辺(", 1)[1].split("End Function", 1)[0]
        self.assertIn("badRow - 8", diag)
        self.assertIn("badRow + 4", diag)
        self.assertNotIn('shape = shape & label', diag)

    def test_observed_2024_appendix_requires_completed_calendar_and_full_final_reference(self):
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        comparator = CODE.split("Private Function MMF為替_再掲差異列(", 1)[1].split("End Function", 1)[0]
        marker = CODE.split("Private Function MMF為替_年末集計行(", 1)[1].split("End Function", 1)[0]
        self.assertIn("priorDay <> CLng(DateSerial(yearNo, 12, 31))", marker)
        self.assertIn('InStr(label, "平均") > 0', marker)
        self.assertIn("footerSeen And yearNo = 2024 And dayNo = CLng(DateSerial(2024, 8, 7)) And Not repeated", loader)
        self.assertIn("If sourceRows.Exists(CStr(dayNo)) Then", loader)
        self.assertIn("For c = 2 To lastCol", comparator)
        self.assertIn("If CDbl(a) <> CDbl(b) Then GoTo Different", comparator)
        self.assertIn("If IsEmpty(a) Xor IsEmpty(b) Then GoTo Different", comparator)
        self.assertIn("FX_SOURCE=appendix_mismatch", loader)
        self.assertLess(loader.index("If chosenRow = 0 Then"), loader.index("GoTo NextSourceRow"))
        self.assertLess(loader.index("data(mainRow, c) = data(r, c)"), loader.index("fillPlan.Add Array"))
        self.assertIn("If r <> appendixRow Then", loader)
        policy = CODE.split("Private Function MMF為替_再掲公表一致(", 1)[1].split("End Function", 1)[0]
        self.assertIn("If seen.Count <> reference.Count Then Exit Function", policy)
        self.assertIn("If Not reference.Exists(code) Then Exit Function", policy)
        self.assertIn("Abs(CDbl(x) - CDbl(expected(i)))", policy)
        selector = CODE.split("Private Function MMF為替_再掲採用行(", 1)[1].split("End Function", 1)[0]
        self.assertIn("mainMatches = MMF為替_再掲公表一致", selector)
        self.assertIn("repeatMatches = MMF為替_再掲公表一致", selector)
        self.assertIn("ElseIf repeatMatches Then", selector)
        self.assertIn("reference.Count <> 30", CODE)
        self.assertIn("If Year(CDate(dayNo)) <> yearNo Or dayNo <= priorDay Then", loader)
        self.assertIn("If Not MMF為替_再掲合成試験() Then GoTo Failed", CODE)
        self.assertIn('stage = "appendix_reference"', CODE)
        self.assertIn("Array(148.04, 146.04, 147.04, 98.12, 94.12, 96.12)", CODE)

    def test_provider_shape_diagnostic_is_bounded_and_value_free(self):
        diagnostic = CODE.split("Private Function MMF為替_配信元構造診断(", 1)[1].split("End Function", 1)[0]
        self.assertIn("Application.Min(80, Application.Max(1, rawLastCol))", diagnostic)
        self.assertIn("For r = 1 To 4", diagnostic)
        self.assertIn("shape = shape & token", diagnostic)
        self.assertNotIn("shape = shape & s", diagnostic)
        self.assertIn("FX_LAYOUT=2,9,9:..U..A.../..SBMSBMX/........./.........", CODE)
        loader = CODE.split("Private Sub MMF為替_年データ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertLess(loader.index("sourceError = Err.Number"), loader.index("mFXLayoutDiagnostic = MMF為替_配信元構造診断"))
        self.assertLess(loader.index("mFXLayoutDiagnostic = MMF為替_配信元構造診断"), loader.index("CleanUp:"))
        smoke = (ROOT / "scripts/Test-MmfExcel.ps1").read_text(encoding="utf-8")
        self.assertIn("[.ESBMUACNX/]{1,323}", smoke)

    def test_legacy_manual_and_auto_use_same_annual_downloader(self):
        legacy = WB.split("Sub DownloadMurcFX_MultiYear_Final()", 1)[1].split("End Sub", 1)[0]
        manual = CODE.split("Public Sub MMF為替_指定年取得(", 1)[1].split("End Sub", 1)[0]
        auto = CODE.split("Public Sub MMF為替_必要年取得(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('InputBox(', legacy)
        self.assertIn('Call MMF為替_指定年取得(yearInput)', legacy)
        self.assertNotIn('Cells.Clear', legacy)
        self.assertNotIn('MSXML2', legacy)
        self.assertIn('years(CStr(yearNo - 1)) = True', manual)
        self.assertIn('years(CStr(yearNo)) = True', manual)
        self.assertIn('Call MMF為替_年データ追記(CLng(yy))', manual)
        self.assertIn('Call MMF為替_年データ追記(CLng(yearKey))', auto)
        self.assertEqual(CODE.count('murc-kawasesouba.jp/fx/xls/murc_'), 1)
        self.assertIn('For r = rateRow + 1 To Application.Min(10, last)', CODE)
        self.assertIn('Call MMF為替_通貨マスタ追記(fx)', CODE)
        master = CODE.split("Private Sub MMF為替_通貨マスタ追記(", 1)[1].split("End Sub", 1)[0]
        self.assertIn('If additions.Count = 0 Then Exit Sub', master)
        self.assertIn('firstWrite = last + 1', master)
        self.assertNotIn('B2:B1000', master)

    def test_legacy_prior_date_lookup_survives_nonchronological_append(self):
        old = (ROOT / "source/standard/Module1.bas").read_text(encoding="utf-8")
        self.assertIn('If selectedRow = 0 Or candidateDay > selectedDay Then', old)
        self.assertIn('FX取得 = ws.Cells(selectedRow, col).Value', old)
        rows = [(20251230, 156.56), (20241230, 157.89)]
        self.assertEqual(max((x for x in rows if x[0] <= 20251231), key=lambda x: x[0])[1], 156.56)

    def test_diagnostic_macro_exposes_reason(self):
        self.assertIn('Public Sub MMF為替_初回取引診断()', CODE)
        for term in ('"通貨コード："', '"取引日のデータ行数："',
                     '"為替ヘッダー列："', '"取得レート："'):
            self.assertIn(term, CODE)



    def test_cache_conflict_diagnostic_and_bounded_transport_retry(self):
        for token in ('mFXLoadStage <> "cache_conflict"', 'mFXCacheTestStage = "rollback_preservation"',
                      'mFXCacheTestStage = "refill_compare"', 'mFXCacheTestError = mFXLoadError',
                      'stage = stage & "_" & mFXCacheTestStage', 'loadStage = "cache_conflict"'):
            self.assertIn(token, CODE)
        http = CODE.split("Private Function MMF為替_HTTP取得(", 1)[1].split("End Function", 1)[0]
        self.assertIn("For attempt = 1 To 2", http)
        self.assertIn("If attempt = 2 Or Not MMF為替_HTTP再試行対象(errorNo, status)", http)
        self.assertNotIn("SaveToFile", http)
        self.assertNotIn("Worksheets", http)
        self.assertIn('If errorNo = 0 And status = 200 Then', http)
        self.assertIn('If MMF為替_HTTP再試行対象(0, 404) Then Exit Function', CODE)

if __name__ == "__main__":
    unittest.main()
