Attribute VB_Name = "ModuleMMFFX"
Option Explicit

' MMF専用の為替参照。元の出納帳で使用する FX取得 は変更しない。
' 米ドル(USD) / 米ドル（USD）のような括弧表記差を通貨コードで吸収する。
' 同日の重複は同一レートのみ許容し、異なるレートならエラー扱い。
Private Const MMF_LEDGER As String = "MMF取引台帳"
Private Const MMF_FX_DATA As String = "為替データ"
Private Const FIRST_ROW As Long = 12
Private Const BASE_LAST_ROW As Long = 511
Private mFXInstalling As Boolean
Private mFXLoadStage As String
Private mFXLoadError As Long
Private mFXLayoutDiagnostic As String
Private mFXLoadYear As Long
Private mFXSourceDiagnostic As String
Private mFXCacheTestStage As String
Private mFXCacheTestError As Long
Private mFXScopedJournal As Collection

' The scoped rehearsal is a transaction: only previously empty cells may be
' written, and the exact date formats are restored as well as their contents.
Public Sub MMF為替_限定保全開始()
    If Not mFXScopedJournal Is Nothing Then Err.Raise vbObjectError + 708, , "為替保全が既に実行中です。"
    Set mFXScopedJournal = New Collection
End Sub

Private Sub MMF為替_限定保全記録(ByVal area As Range, Optional ByVal dateFormat As Boolean = False)
    Dim formats As Variant, r As Long
    If mFXScopedJournal Is Nothing Then Exit Sub
    If Not (area.Parent.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 708, , "為替保全対象が不正です。"
    If area.Parent.Name <> MMF_FX_DATA And area.Parent.Name <> "マスタ" Then Err.Raise vbObjectError + 708, , "為替保全対象が不正です。"
    If Application.CountA(area) <> 0 Then Err.Raise vbObjectError + 708, , "為替追記先に既存値があります。"
    If dateFormat Then
        ReDim formats(1 To area.Rows.Count)
        For r = 1 To area.Rows.Count
            formats(r) = area.Cells(r, 1).NumberFormat
        Next r
    End If
    mFXScopedJournal.Add Array(area.Parent.Name, area.Address, formats)
End Sub

Public Sub MMF為替_限定保全復元()
    Dim i As Long, r As Long, item As Variant, formats As Variant, area As Range, failed As Boolean
    If mFXScopedJournal Is Nothing Then Err.Raise vbObjectError + 708, , "為替保全が開始されていません。"
    On Error Resume Next
    For i = mFXScopedJournal.Count To 1 Step -1
        Err.Clear
        item = mFXScopedJournal(i): Set area = Nothing
        Set area = ThisWorkbook.Worksheets(CStr(item(0))).Range(CStr(item(1)))
        If Err.Number <> 0 Or area Is Nothing Then
            failed = True
        Else
            area.ClearContents
            If Err.Number <> 0 Then failed = True
            Err.Clear
            formats = item(2)
            If IsArray(formats) Then
                For r = 1 To UBound(formats)
                    Err.Clear
                    area.Cells(r, 1).NumberFormat = formats(r)
                    If Err.Number <> 0 Then failed = True
                    If CStr(area.Cells(r, 1).NumberFormat) <> CStr(formats(r)) Then failed = True
                Next r
            End If
            Err.Clear
            If Application.CountA(area) <> 0 Or Err.Number <> 0 Then failed = True
        End If
    Next i
    Set mFXScopedJournal = Nothing
    On Error GoTo 0
    If failed Then Err.Raise vbObjectError + 708, , "為替保全の復元に失敗しました。元ブックを保存せず閉じてください。"
End Sub

Public Function MMF為替_取得(ByVal tradeDate As Variant, ByVal rateType As Variant, _
                              ByVal currencyLabel As Variant) As Variant
    Dim fx As Worksheet
    Dim targetCode As String, headCode As String
    Dim sourceCol As Long, lastCol As Long, lastRow As Long
    Dim col As Long, rowNo As Long, rateOffset As Long
    Dim targetDay As Long, sourceDay As Long
    Dim cellValue As Variant, rawRate As Variant
    Dim datesData As Variant, ratesData As Variant
    Dim found As Boolean, foundRate As Double

    On Error GoTo InvalidInput

    If IsError(tradeDate) Or IsError(rateType) Or IsError(currencyLabel) Then GoTo InvalidInput
    If Not MMF為替_日付シリアル(tradeDate, targetDay) Then GoTo InvalidInput
    targetCode = MMF為替_通貨コード(CStr(currencyLabel))
    If targetCode = "" Then GoTo MissingValue

    Select Case UCase$(Trim$(CStr(rateType)))
        Case "TTS": rateOffset = 0
        Case "TTB": rateOffset = 1
        Case "TTM": rateOffset = 2
        Case Else: GoTo MissingValue
    End Select

    Set fx = ThisWorkbook.Worksheets(MMF_FX_DATA)
    lastCol = fx.Cells(3, fx.Columns.Count).End(xlToLeft).Column
    For col = 3 To lastCol Step 3
        headCode = MMF為替_通貨コード(CStr(fx.Cells(3, col).Value2))
        If headCode = targetCode Then
            sourceCol = col + rateOffset
            Exit For
        End If
    Next col
    If sourceCol = 0 Then GoTo MissingValue

    lastRow = fx.Cells(fx.Rows.Count, 1).End(xlUp).Row
    If lastRow < 5 Then GoTo MissingValue
    ' Excelとの往復アクセスを避け、通貨列と日付列を一括読み込みする。
    ' 大量の明細行での数式再計算を高速化する。
    If lastRow = 5 Then
        ReDim datesData(1 To 1, 1 To 1)
        ReDim ratesData(1 To 1, 1 To 1)
        datesData(1, 1) = fx.Cells(5, 1).Value2
        ratesData(1, 1) = fx.Cells(5, sourceCol).Value2
    Else
        datesData = fx.Range("A5:A" & lastRow).Value2
        ratesData = fx.Range(fx.Cells(5, sourceCol), fx.Cells(lastRow, sourceCol)).Value2
    End If

    For rowNo = 1 To UBound(datesData, 1)
        cellValue = datesData(rowNo, 1)
        If MMF為替_日付シリアル(cellValue, sourceDay) Then
                If sourceDay = targetDay Then
                    rawRate = ratesData(rowNo, 1)
                    If IsError(rawRate) Then GoTo InvalidInput
                    If Not IsNumeric(rawRate) Then GoTo InvalidInput
                    If CDbl(rawRate) <= 0 Then GoTo InvalidInput
                    If found Then
                        ' 複数回の取込で同じ日付・同じ値の場合は正しいものと認める。
                        ' 同日で異なる為替レートがあれば自動選択しない。
                        If Abs(CDbl(rawRate) - foundRate) > 0.00000001 Then GoTo AmbiguousRate
                    Else
                        found = True
                        foundRate = CDbl(rawRate)
                    End If
                End If
        End If
    Next rowNo

    If found Then
        MMF為替_取得 = foundRate
        Exit Function
    End If

MissingValue:
    MMF為替_取得 = CVErr(xlErrNA)
    Exit Function

AmbiguousRate:
    MMF為替_取得 = CVErr(xlErrNum)
    Exit Function

InvalidInput:
    MMF為替_取得 = CVErr(xlErrValue)
End Function


' Range.Value2 ではExcel日付は Double のシリアル値で渡される。
' IsDate(Double) の結果に依存せず、日付型・数値・日付文字列を統一する。
' 1904日付システムの場合はExcelシリアル値をVBA側に補正する。
Private Function MMF為替_日付シリアル(ByVal cellDate As Variant, ByRef dayNumber As Long) As Boolean
    Dim numericDay As Double
    On Error GoTo NotDate

    If IsError(cellDate) Or IsNull(cellDate) Or IsEmpty(cellDate) Then Exit Function

    If VarType(cellDate) = vbString Then
        If Len(Trim$(CStr(cellDate))) = 0 Then Exit Function
        If Not IsDate(cellDate) Then Exit Function
        numericDay = CDbl(CDate(cellDate))
    ElseIf VarType(cellDate) = vbDate Then
        numericDay = CDbl(cellDate)
    ElseIf IsNumeric(cellDate) Then
        numericDay = CDbl(cellDate)
        If ThisWorkbook.Date1904 Then numericDay = numericDay + 1462#
    Else
        Exit Function
    End If

    ' Excelの1900日付システムで1900年3月1日以降の有効日付だけを受理。
    If numericDay < 61# Or numericDay >= 2958466# Then Exit Function
    dayNumber = CLng(Fix(numericDay))
    MMF為替_日付シリアル = True
    Exit Function

NotDate:
    MMF為替_日付シリアル = False
End Function

Private Function MMF為替_通貨コード(ByVal rawLabel As String) As String
    Dim textLabel As String
    Dim beginAt As Long, endAt As Long
    Dim code As String

    textLabel = UCase$(Trim$(rawLabel))
    textLabel = Replace(textLabel, "（", "(")
    textLabel = Replace(textLabel, "）", ")")
    beginAt = InStr(1, textLabel, "(", vbBinaryCompare)

    If beginAt > 0 Then
        endAt = InStr(beginAt + 1, textLabel, ")", vbBinaryCompare)
        If endAt > beginAt Then
            code = Trim$(Mid$(textLabel, beginAt + 1, endAt - beginAt - 1))
        End If
    Else
        code = textLabel
    End If

    If Len(code) <> 3 Then Exit Function
    If Not code Like "[A-Z][A-Z][A-Z]" Then Exit Function
    MMF為替_通貨コード = code
End Function


' Automatic acquisition shares the existing MURC provider and the MMF lookup table.
' Only missing dates and truly empty rate cells are filled; existing/manual values are never replaced.
Public Sub MMF為替_必要年取得(ByVal review As Worksheet, Optional ByVal delta As Boolean = False)
    Dim years As Object, yearKey As Variant, r As Long, last As Long, rate As Variant
    Dim ccy As String, fxType As String, tradeDay As Long
    Dim currencyCol As Long, yenCol As Long, typeCol As Long, specifiedCol As Long
    currencyCol = 3: yenCol = 11: typeCol = 12: specifiedCol = 13
    If delta Then
        currencyCol = 4: yenCol = 20: typeCol = 21: specifiedCol = 22
    End If
    Set years = CreateObject("Scripting.Dictionary")
    last = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        If Not delta Or CStr(review.Cells(r, 1).Value2) = "追加候補・未確認" Then
            ccy = UCase$(Trim$(CStr(review.Cells(r, currencyCol).Value2)))
            If MMF為替_自動換算対象(ccy, review.Cells(r, yenCol).Value2, review.Cells(r, specifiedCol).Value2) Then
                fxType = UCase$(Trim$(CStr(review.Cells(r, typeCol).Value2)))
                If fxType <> "TTS" And fxType <> "TTB" And fxType <> "TTM" Then GoTo MissingRate
                If Not MMF為替_日付シリアル(review.Cells(r, 5).Value2, tradeDay) Then GoTo MissingRate
                rate = MMF為替_取得(review.Cells(r, 5).Value2, fxType, ccy)
                If IsError(rate) Then years(CStr(Year(CDate(tradeDay)))) = True
            End If
        End If
    Next r
    For Each yearKey In years.Keys
        Call MMF為替_年データ追記(CLng(yearKey))
    Next yearKey
    For r = 5 To last
        If Not delta Or CStr(review.Cells(r, 1).Value2) = "追加候補・未確認" Then
            ccy = UCase$(Trim$(CStr(review.Cells(r, currencyCol).Value2)))
            If MMF為替_自動換算対象(ccy, review.Cells(r, yenCol).Value2, review.Cells(r, specifiedCol).Value2) Then
                rate = MMF為替_取得(review.Cells(r, 5).Value2, review.Cells(r, typeCol).Value2, ccy)
                If IsError(rate) Then GoTo MissingRate
            End If
        End If
    Next r
    Exit Sub
MissingRate:
    review.Activate
    Application.Goto review.Cells(r, typeCol), True
    Err.Raise vbObjectError + 707, , "為替レートを確認できません。" & review.Name & " の " & r & " 行の通貨・日付・為替区分を確認し、必要なら指定レートを入力してください。"
End Sub

Private Function MMF為替_自動換算対象(ByVal ccy As String, ByVal yen As Variant, ByVal specifiedRate As Variant) As Boolean
    If IsError(yen) Or IsError(specifiedRate) Then Err.Raise vbObjectError + 707, , "円貨額または指定レートにエラーがあります。"
    If Len(Trim$(CStr(yen))) > 0 Then
        If Not IsNumeric(yen) Then Err.Raise vbObjectError + 707, , "円貨額が数値ではありません。"
        If CDbl(yen) < 0# Then Err.Raise vbObjectError + 707, , "円貨額が負です。"
    End If
    If Len(Trim$(CStr(specifiedRate))) > 0 Then
        If Not IsNumeric(specifiedRate) Then Err.Raise vbObjectError + 707, , "指定レートが数値ではありません。"
        If CDbl(specifiedRate) < 0# Then Err.Raise vbObjectError + 707, , "指定レートが負です。"
    End If
    If ccy = "JPY" Then Exit Function
    If IsNumeric(yen) Then
        If CDbl(yen) > 0# Then Exit Function
    End If
    If IsNumeric(specifiedRate) Then
        If CDbl(specifiedRate) > 0# Then Exit Function
    End If
    MMF為替_自動換算対象 = True
End Function

Public Function MMFAutoFXPolicySelfTest() As String
    If MMF為替_自動換算対象("JPY", 0#, 0#) Then Exit Function
    If MMF為替_自動換算対象("USD", 12345#, Empty) Then Exit Function
    If MMF為替_自動換算対象("AUD", Empty, 96.25) Then Exit Function
    If Not MMF為替_自動換算対象("USD", Empty, Empty) Then Exit Function
    If Not MMF為替_自動換算対象("AUD", 0#, 0#) Then Exit Function
    If Not MMF為替_HTTP再試行対象(-2147012744, 0) Then Exit Function
    If Not MMF為替_HTTP再試行対象(0, 503) Then Exit Function
    If MMF為替_HTTP再試行対象(0, 404) Then Exit Function
    If MMF為替_HTTP再試行対象(0, 200) Then Exit Function
    If MMF為替_HTTP再試行対象(5, 0) Then Exit Function
    MMFAutoFXPolicySelfTest = "PASS"
End Function

' Public-provider acceptance only in the disposable, dedicated runner workbook.
' This entry point never saves the workbook. All guards run before any write.
Public Function MMFAutoFXPublicSelfTest() As String
    Dim fs As Object, fx As Worksheet, review As Worksheet, ws As Worksheet
    Dim i As Long, dayValue As Double, rates As Variant, codes As Variant, expected As Variant
    Dim actual As Variant, lastRow As Long, stage As String, errorNo As Long
    Dim yearEnds As Variant, annualExpected As Variant, annualRates As Variant, y As Long, fixtureRow As Long
    On Error GoTo Failed
    stage = "isolation"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.ReadOnly Or ThisWorkbook.Name <> "smoke.xlsm" Or _
        Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    stage = "workbook_count"
    If Application.Workbooks.Count <> 1 Then
        MMFAutoFXPublicSelfTest = "FX_FAILURE=workbook_count; COUNT=" & CStr(Application.Workbooks.Count)
        Exit Function
    End If
    stage = "isolation_settings"
    If Application.EnableEvents Or Application.DisplayAlerts Or ThisWorkbook.Date1904 Then GoTo Failed
    If Application.AutomationSecurity <> 3 Then GoTo Failed
    Application.Calculation = xlCalculationManual
    stage = "destination"
    Set fx = ThisWorkbook.Worksheets(MMF_FX_DATA)
    If fx.ProtectContents Or fx.UsedRange.CountLarge > 2000000# Then GoTo Failed
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = "SyntheticFXReview" Then GoTo Failed
    Next ws
    stage = "fixture"
    fx.UsedRange.ClearContents
    Set review = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    review.Name = "SyntheticFXReview"
    stage = "header_policy"
    If Not MMF為替_合成見出し試験(review) Then GoTo Failed
    If Not MMF為替_再掲合成試験() Then GoTo Failed
    stage = "fixture"
    dayValue = CDbl(DateSerial(2025, 12, 30))
    codes = Array("USD", "USD", "USD", "AUD", "AUD", "AUD")
    rates = Array("TTS", "TTB", "TTM", "TTS", "TTB", "TTM")
    ' Independent reference: https://www.murc-kawasesouba.jp/fx/past/index.php?id=251230
    expected = Array(157.56, 155.56, 156.56, 106.82, 102.82, 104.82)
    For i = 0 To 5
        review.Cells(i + 5, 1).Value2 = "synthetic"
        review.Cells(i + 5, 3).Value2 = codes(i)
        review.Cells(i + 5, 5).Value2 = dayValue
        review.Cells(i + 5, 12).Value2 = rates(i)
    Next i
    stage = "policy"
    If MMFAutoFXPolicySelfTest() <> "PASS" Then GoTo Failed
    stage = "acquire"
    mFXLoadStage = "": mFXLoadError = 0: mFXLayoutDiagnostic = ""
    Call MMF為替_必要年取得(review)
    stage = "compare"
    For i = 0 To 5
        actual = MMF為替_取得(dayValue, rates(i), codes(i))
        If IsError(actual) Then GoTo Failed
        If Not IsNumeric(actual) Then GoTo Failed
        If Abs(CDbl(actual) - CDbl(expected(i))) > 0.00000001 Then GoTo Failed
    Next i
    stage = "cache_reuse"
    lastRow = fx.Cells(fx.Rows.Count, 1).End(xlUp).Row
    Call MMF為替_必要年取得(review)
    If fx.Cells(fx.Rows.Count, 1).End(xlUp).Row <> lastRow Then GoTo Failed
    For i = 0 To 5
        actual = MMF為替_取得(dayValue, rates(i), codes(i))
        If IsError(actual) Then GoTo Failed
        If Not IsNumeric(actual) Then GoTo Failed
        If Abs(CDbl(actual) - CDbl(expected(i))) > 0.00000001 Then GoTo Failed
    Next i
    stage = "cache_fill_rollback"
    If Not MMF為替_欠損補完実機試験(fx, CLng(dayValue), lastRow) Then
        stage = stage & "_" & mFXCacheTestStage
        GoTo Failed
    End If
    ' 2019-2024 year-end public quotes, independently checked against daily
    ' or year-end HTML tables. TTM is the arithmetic mean of TTS and TTB.
    ' https://www.murc-kawasesouba.jp/fx/yearend/index.php?id=2019
    ' https://www.murc-kawasesouba.jp/fx/yearend/index.php?id=2020
    ' https://www.murc-kawasesouba.jp/fx/past/index.php?id=211230
    ' https://www.murc-kawasesouba.jp/fx/past/index.php?id=221230
    ' https://www.murc-kawasesouba.jp/fx/past/index.php?id=231229
    ' https://www.murc-kawasesouba.jp/fx/past_3month_result.php?d=30&m=12&y=2024
    yearEnds = Array(DateSerial(2019, 12, 30), DateSerial(2020, 12, 30), _
                     DateSerial(2021, 12, 30), DateSerial(2022, 12, 30), _
                     DateSerial(2023, 12, 29), DateSerial(2024, 12, 30))
    annualExpected = Array( _
        Array(110.56, 108.56, 109.56, 78.52, 74.52, 76.52), _
        Array(104.5, 102.5, 103.5, 80.84, 76.84, 78.84), _
        Array(116.02, 114.02, 115.02, 85.42, 81.42, 83.42), _
        Array(133.7, 131.7, 132.7, 91.57, 87.57, 89.57), _
        Array(142.83, 140.83, 141.83, 98.94, 94.94, 96.94), _
        Array(159.18, 157.18, 158.18, 100.5, 96.5, 98.5))
    stage = "scoped_cache_transaction"
    Call MMF為替_限定保全開始
    Call MMF為替_年データ追記(2019)
    Call MMF為替_年データ追記(2020)
    actual = MMF為替_取得(CDbl(yearEnds(0)), "TTS", "USD")
    If IsError(actual) Then GoTo Failed
    If Abs(CDbl(actual) - 110.56) > 0.00000001 Then GoTo Failed
    Call MMF為替_限定保全復元
    If fx.Cells(fx.Rows.Count, 1).End(xlUp).Row <> lastRow Then GoTo Failed
    actual = MMF為替_取得(CDbl(yearEnds(0)), "TTS", "USD")
    If Not IsError(actual) Then GoTo Failed
    actual = MMF為替_取得(CDbl(yearEnds(1)), "TTS", "USD")
    If Not IsError(actual) Then GoTo Failed
    actual = MMF為替_取得(dayValue, "TTS", "USD")
    If IsError(actual) Then GoTo Failed
    If Abs(CDbl(actual) - 157.56) > 0.00000001 Then GoTo Failed
    stage = "annual_fixture"
    For y = 0 To UBound(yearEnds)
        For i = 0 To 5
            fixtureRow = 11 + y * 6 + i
            review.Cells(fixtureRow, 1).Value2 = "synthetic"
            review.Cells(fixtureRow, 3).Value2 = codes(i)
            review.Cells(fixtureRow, 5).Value2 = CDbl(yearEnds(y))
            review.Cells(fixtureRow, 12).Value2 = rates(i)
        Next i
    Next y
    stage = "acquire"
    mFXLoadStage = "": mFXLoadError = 0: mFXLayoutDiagnostic = ""
    Call MMF為替_必要年取得(review)
    stage = "annual_compare"
    For y = 0 To UBound(yearEnds)
        annualRates = annualExpected(y)
        For i = 0 To 5
            actual = MMF為替_取得(CDbl(yearEnds(y)), rates(i), codes(i))
            If IsError(actual) Then GoTo Failed
            If Not IsNumeric(actual) Then GoTo Failed
            If Abs(CDbl(actual) - CDbl(annualRates(i))) > 0.00000001 Then GoTo Failed
        Next i
    Next y
    ' Independently published final daily quotes: https://www.murc-kawasesouba.jp/fx/past/index.php?id=240807
    stage = "appendix_reference"
    annualRates = Array(148.04, 146.04, 147.04, 98.12, 94.12, 96.12)
    For i = 0 To 5
        actual = MMF為替_取得(CDbl(DateSerial(2024, 8, 7)), rates(i), codes(i))
        If IsError(actual) Then GoTo Failed
        If Not IsNumeric(actual) Then GoTo Failed
        If Abs(CDbl(actual) - CDbl(annualRates(i))) > 0.00000001 Then GoTo Failed
    Next i
    stage = "annual_cache_reuse"
    lastRow = fx.Cells(fx.Rows.Count, 1).End(xlUp).Row
    Call MMF為替_必要年取得(review)
    If fx.Cells(fx.Rows.Count, 1).End(xlUp).Row <> lastRow Then GoTo Failed
    For i = 0 To 5
        actual = MMF為替_取得(dayValue, rates(i), codes(i))
        If IsError(actual) Then GoTo Failed
        If Not IsNumeric(actual) Then GoTo Failed
        If Abs(CDbl(actual) - CDbl(expected(i))) > 0.00000001 Then GoTo Failed
    Next i
    MMFAutoFXPublicSelfTest = "PASS"
    Exit Function
Failed:
    errorNo = Err.Number
    If Not mFXScopedJournal Is Nothing Then
        On Error Resume Next
        Call MMF為替_限定保全復元
        On Error GoTo 0
    End If
    If Left$(stage, 20) = "cache_fill_rollback_" Then errorNo = mFXCacheTestError
    If stage = "acquire" And mFXLoadError <> 0 Then
        stage = "acquire_" & mFXLoadStage
        errorNo = mFXLoadError
    End If
    MMFAutoFXPublicSelfTest = "FX_FAILURE=" & stage & "; VBA_ERROR=" & CStr(errorNo)
    If Left$(stage, 8) = "acquire_" Then
        MMFAutoFXPublicSelfTest = MMFAutoFXPublicSelfTest & "; FX_YEAR=" & CStr(mFXLoadYear)
        If mFXSourceDiagnostic <> "" Then MMFAutoFXPublicSelfTest = MMFAutoFXPublicSelfTest & "; " & mFXSourceDiagnostic
    ElseIf stage = "annual_compare" Then
        MMFAutoFXPublicSelfTest = MMFAutoFXPublicSelfTest & "; FX_YEAR=" & CStr(Year(CDate(yearEnds(y)))) & "; FX_REFERENCE=" & CStr(i + 1)
    End If
    If Left$(stage, 15) = "acquire_layout_" And mFXLayoutDiagnostic <> "" Then
        MMFAutoFXPublicSelfTest = MMFAutoFXPublicSelfTest & "; " & mFXLayoutDiagnostic
    End If
End Function

' Exercise a real provider, with a deliberately conflicting manual cell and
' an injected write failure, in the already-guarded disposable test workbook.
Private Function MMF為替_欠損補完実機試験(ByVal fx As Worksheet, ByVal dayValue As Long, ByVal lastRow As Long) As Boolean
    Dim r As Long, c As Long, d As Long, rowNo As Long, usdCol As Long, audCol As Long
    Dim usd As Double, aud As Double, errorNo As Long
    mFXCacheTestStage = "find_date": mFXCacheTestError = 0
    On Error GoTo Failed
    For r = 5 To lastRow
        If MMF為替_日付シリアル(fx.Cells(r, 1).Value2, d) Then
            If d = dayValue Then rowNo = r: Exit For
        End If
    Next r
    If rowNo = 0 Then Exit Function
    mFXCacheTestStage = "find_columns"
    For c = 3 To fx.Cells(3, fx.Columns.Count).End(xlToLeft).Column Step 3
        Select Case MMF為替_通貨コード(CStr(fx.Cells(3, c).Value2))
            Case "USD": usdCol = c
            Case "AUD": audCol = c + 2
        End Select
    Next c
    If usdCol = 0 Or audCol = 0 Then Exit Function
    usd = CDbl(fx.Cells(rowNo, usdCol).Value2): aud = CDbl(fx.Cells(rowNo, audCol).Value2)
    fx.Cells(rowNo, audCol).ClearContents
    fx.Cells(rowNo, usdCol).Value2 = usd + 1#
    mFXCacheTestStage = "conflict_request"
    mFXLoadStage = "": mFXLoadError = 0
    On Error Resume Next
    Call MMF為替_年データ追記(Year(CDate(dayValue)))
    errorNo = Err.Number: Err.Clear
    On Error GoTo Failed
    If errorNo = 0 Or mFXLoadStage <> "cache_conflict" Then
        mFXCacheTestStage = "conflict_unexpected"
        If mFXLoadStage <> "" Then mFXCacheTestStage = mFXCacheTestStage & "_" & mFXLoadStage
        mFXCacheTestError = mFXLoadError
        GoTo Failed
    End If
    mFXCacheTestStage = "conflict_preservation"
    If Not IsEmpty(fx.Cells(rowNo, audCol).Value2) Then GoTo Failed
    If CDbl(fx.Cells(rowNo, usdCol).Value2) <> usd + 1# Then GoTo Failed
    fx.Cells(rowNo, usdCol).Value2 = usd
    mFXCacheTestStage = "injection_request"
    mFXLoadStage = "": mFXLoadError = 0
    On Error Resume Next
    Call MMF為替_年データ追記(Year(CDate(dayValue)), True)
    errorNo = Err.Number: Err.Clear
    On Error GoTo Failed
    If errorNo = 0 Or mFXLoadStage <> "fill_missing" Then
        mFXCacheTestStage = "injection_unexpected"
        If mFXLoadStage <> "" Then mFXCacheTestStage = mFXCacheTestStage & "_" & mFXLoadStage
        mFXCacheTestError = mFXLoadError
        GoTo Failed
    End If
    mFXCacheTestStage = "rollback_preservation"
    If Not IsEmpty(fx.Cells(rowNo, audCol).Value2) Then GoTo Failed
    If CDbl(fx.Cells(rowNo, usdCol).Value2) <> usd Then GoTo Failed
    mFXCacheTestStage = "refill_request"
    mFXLoadStage = "": mFXLoadError = 0
    Call MMF為替_年データ追記(Year(CDate(dayValue)))
    mFXCacheTestStage = "refill_compare"
    If fx.Cells(fx.Rows.Count, 1).End(xlUp).Row <> lastRow Then GoTo Failed
    If Abs(CDbl(fx.Cells(rowNo, audCol).Value2) - aud) > 0.00000001 Then GoTo Failed
    If CDbl(fx.Cells(rowNo, usdCol).Value2) <> usd Then GoTo Failed
    mFXLoadStage = "": mFXLoadError = 0: mFXSourceDiagnostic = ""
    MMF為替_欠損補完実機試験 = True
    Exit Function
Failed:
    If Err.Number <> 0 Then
        mFXCacheTestError = Err.Number
        If mFXLoadError <> 0 Then mFXCacheTestError = mFXLoadError
        If mFXCacheTestStage = "refill_request" And mFXLoadStage <> "" Then _
            mFXCacheTestStage = mFXCacheTestStage & "_" & mFXLoadStage
    End If
End Function

' Retain the legacy manual year selection (previous year + selected year).
' Both the legacy entry point and automatic calculation now use one downloader.
Public Sub MMF為替_指定年取得(ByVal yearInput As String)
    Dim years As Object, y As Variant, yy As Variant, yearNo As Long, item As String
    Set years = CreateObject("Scripting.Dictionary")
    yearInput = Replace(Replace(yearInput, "，", ","), "、", ",")
    For Each y In Split(yearInput, ",")
        item = Trim$(CStr(y))
        If item <> "" Then
            If Not item Like "####" Then Err.Raise vbObjectError + 708, , "西暦4桁で入力してください。"
            yearNo = CLng(item)
            If yearNo < 1901 Or yearNo > Year(Date) Then Err.Raise vbObjectError + 708, , "取得年が対象範囲外です。"
            years(CStr(yearNo - 1)) = True
            years(CStr(yearNo)) = True
        End If
    Next y
    If years.Count = 0 Then Exit Sub
    For Each yy In years.Keys
        Call MMF為替_年データ追記(CLng(yy))
    Next yy
    Application.CalculateFull
End Sub

' The caller has already verified the isolated synthetic workbook.
Private Function MMF為替_合成見出し試験(ByVal ws As Worksheet) As Boolean
    Dim headerRow As Long, headerData As Variant
    ws.Range("C1").Value2 = "USD"
    ws.Range("F1").Value2 = "AUD"
    ws.Range("C2:H2").Value = Array("TTS", "TTB", "TTM", "TTS", "TTB", "TTM")
    ws.Range("I2").Value2 = "annotation"
    If MMF為替_年次見出し末列(ws, 9) <> 8 Then Exit Function
    If MMF為替_配信元構造診断(ws, 2, 9) <> "FX_LAYOUT=2,9,9:..U..A.../..SBMSBMX/........./........." Then Exit Function
    If MMF為替_年次見出し末列(ws, 7) <> 0 Then Exit Function
    ws.Range("D2").Value2 = "TTM"
    If MMF為替_年次見出し末列(ws, 9) <> 0 Then Exit Function
    ws.Range("D2").Value2 = "TTB"
    ws.Range("F1").Value2 = "USD"
    If MMF為替_年次見出し末列(ws, 9) <> 0 Then Exit Function
    ws.Range("F1").ClearContents
    ws.Range("I1").Value2 = "AUD"
    ws.Range("I2:K2").Value = Array("TTS", "TTB", "TTM")
    If MMF為替_年次見出し末列(ws, 11) <> 0 Then Exit Function
    ws.Range("A1:K2").ClearContents
    ' Actual 2025 provider shape: currency row 1, annotations row 2, rates row 3.
    ws.Range("C1").Value2 = "USD"
    ws.Range("F1").Value2 = "AUD"
    ws.Range("G2").Value2 = "annotation"
    ws.Range("C3:H3").Value = Array("TTS", "TTB", "TTM", "TTS", "TTB", "TTM")
    ws.Range("I3").Value2 = "annotation"
    If MMF為替_年次見出し判定(ws, 9, headerRow) <> 8 Or headerRow <> 3 Then Exit Function
    headerData = MMF為替_年次見出し転記値(ws, 8, headerRow)
    If headerData(1, 3) <> "USD" Or headerData(1, 6) <> "AUD" Then Exit Function
    If headerData(2, 3) <> "TTS" Or headerData(2, 8) <> "TTM" Then Exit Function
    ws.Range("C2:H2").Value = Array("TTS", "TTB", "TTM", "TTS", "TTB", "TTM")
    If MMF為替_年次見出し判定(ws, 9, headerRow) <> 0 Then Exit Function
    ws.Range("C2:H2").ClearContents
    ws.Range("D3").Value2 = "TTM"
    If MMF為替_年次見出し判定(ws, 9, headerRow) <> 0 Then Exit Function
    ws.Range("A1:K3").ClearContents
    MMF為替_合成見出し試験 = True
End Function

Private Function MMF為替_年次見出し末列(ByVal src As Worksheet, ByVal rawLastCol As Long, Optional ByVal rateRow As Long = 2) As Long
    Dim c As Long, code As String, codes As Object, lastRateCol As Long
    Dim ended As Boolean, rateHead1 As String, rateHead2 As String, rateHead3 As String
    Set codes = CreateObject("Scripting.Dictionary")
    For c = 3 To rawLastCol Step 3
        code = MMF為替_通貨コード(CStr(src.Cells(1, c).Value2))
        If code = "" Then
            ended = True
        Else
            ' Do not skip an unknown/missing group or silently reorder rates.
            If ended Or codes.Exists(code) Or c + 2 > rawLastCol Then Exit Function
            rateHead1 = UCase$(Trim$(CStr(src.Cells(rateRow, c).Value2)))
            rateHead2 = UCase$(Trim$(CStr(src.Cells(rateRow, c + 1).Value2)))
            rateHead3 = UCase$(Trim$(CStr(src.Cells(rateRow, c + 2).Value2)))
            If rateHead1 <> "TTS" Or rateHead2 <> "TTB" Or rateHead3 <> "TTM" Then Exit Function
            codes.Add code, True
            lastRateCol = c + 2
        End If
    Next c
    If codes.Count = 0 Then Exit Function
    MMF為替_年次見出し末列 = lastRateCol
End Function

' Select exactly one complete rate header row. Never combine partial rows.
Private Function MMF為替_年次見出し判定(ByVal src As Worksheet, ByVal rawLastCol As Long, ByRef rateRow As Long) As Long
    Dim row2End As Long, row3End As Long
    rateRow = 0
    row2End = MMF為替_年次見出し末列(src, rawLastCol, 2)
    row3End = MMF為替_年次見出し末列(src, rawLastCol, 3)
    If row2End > 0 And row3End > 0 Then Exit Function
    If row2End > 0 Then
        rateRow = 2
        MMF為替_年次見出し判定 = row2End
    ElseIf row3End > 0 Then
        rateRow = 3
        MMF為替_年次見出し判定 = row3End
    End If
End Function

' Keep the cache's existing two-row layout regardless of source annotations.
Private Function MMF為替_年次見出し転記値(ByVal src As Worksheet, ByVal lastCol As Long, ByVal rateRow As Long) As Variant
    Dim result() As Variant, currencyValues As Variant, rateValues As Variant, c As Long
    currencyValues = src.Range(src.Cells(1, 1), src.Cells(1, lastCol)).Value2
    rateValues = src.Range(src.Cells(rateRow, 1), src.Cells(rateRow, lastCol)).Value2
    ReDim result(1 To 2, 1 To lastCol)
    For c = 1 To lastCol
        result(1, c) = currencyValues(1, c)
        result(2, c) = rateValues(1, c)
    Next c
    MMF為替_年次見出し転記値 = result
End Function

' Bounded, value-free shape of the public provider sheet. Never emit raw cells,
' file paths, rates, dates or any ledger content to CI logs.
Private Function MMF為替_配信元構造診断(ByVal src As Worksheet, ByVal last As Long, ByVal rawLastCol As Long) As String
    Dim cellsData As Variant, r As Long, c As Long, width As Long
    Dim v As Variant, s As String, token As String, code As String, shape As String
    On Error GoTo NoDiagnostic
    If src Is Nothing Then Exit Function
    width = Application.Min(80, Application.Max(1, rawLastCol))
    cellsData = src.Range(src.Cells(1, 1), src.Cells(4, width)).Value2
    For r = 1 To 4
        If r > 1 Then shape = shape & "/"
        For c = 1 To width
            v = cellsData(r, c)
            token = "X"
            If IsError(v) Then
                token = "E"
            ElseIf IsNull(v) Or IsEmpty(v) Then
                token = "."
            Else
                s = UCase$(Trim$(CStr(v)))
                Select Case s
                    Case "": token = "."
                    Case "TTS": token = "S"
                    Case "TTB": token = "B"
                    Case "TTM": token = "M"
                    Case Else
                        code = MMF為替_通貨コード(s)
                        If code = "USD" Then
                            token = "U"
                        ElseIf code = "AUD" Then
                            token = "A"
                        ElseIf code <> "" Then
                            token = "C"
                        ElseIf IsNumeric(v) Then
                            token = "N"
                        End If
                End Select
            End If
            shape = shape & token
        Next c
    Next r
    MMF為替_配信元構造診断 = "FX_LAYOUT=" & CStr(last) & "," & CStr(rawLastCol) & "," & CStr(width) & ":" & shape
NoDiagnostic:
End Function

' Bounded diagnostic of the PUBLIC provider only; no arbitrary text or ledger values.
Private Function MMF為替_配信元日付周辺(ByVal src As Worksheet, ByVal badRow As Long, ByVal last As Long, ByVal lastCol As Long) As String
    Dim r As Long, c As Long, d As Long, countRates As Long, a As Variant, b As Variant, x As Variant
    Dim label As String, kind As String, dayText As String, shape As String
    On Error GoTo Done
    For r = Application.Max(1, badRow - 8) To Application.Min(last, badRow + 4)
        a = src.Cells(r, 1).Value2: b = src.Cells(r, 2).Value2
        dayText = "0": kind = "X": label = ""
        If MMF為替_日付シリアル(a, d) Then dayText = Format$(CDate(d), "yyyymmdd")
        If Not IsError(a) And Not IsNull(a) Then label = CStr(a)
        If Not IsError(b) And Not IsNull(b) Then label = label & " " & CStr(b)
        If InStr(label, "平均") > 0 Then
            kind = "A"
        ElseIf InStr(label, "最高") > 0 Then
            kind = "H"
        ElseIf InStr(label, "最安") > 0 Or InStr(label, "最低") > 0 Then
            kind = "L"
        ElseIf InStr(label, "月末") > 0 Or InStr(label, "年末") > 0 Then
            kind = "E"
        ElseIf Not IsError(b) And Not IsNull(b) Then
            Select Case Trim$(CStr(b))
                Case "月", "火", "水", "木", "金", "土", "日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日", "日曜日": kind = "W"
                Case "": kind = "B"
            End Select
        End If
        countRates = 0
        For c = 3 To lastCol
            x = src.Cells(r, c).Value2
            If Not IsError(x) Then
                If IsNumeric(x) Then
                    If CDbl(x) > 0# Then countRates = countRates + 1
                End If
            End If
        Next c
        If shape <> "" Then shape = shape & "/"
        shape = shape & CStr(r) & "," & dayText & "," & kind & "," & CStr(countRates)
    Next r
Done:
    MMF為替_配信元日付周辺 = shape
End Function

' Plan only genuinely empty cells. A different manual value is preserved but
' explicitly blocks the acquisition; it is never silently overwritten.
Private Function MMF為替_既存セル補完候補(ByVal oldValue As Variant, ByVal newValue As Double) As Boolean
    If IsEmpty(oldValue) Then
        MMF為替_既存セル補完候補 = True
        Exit Function
    End If
    If IsError(oldValue) Or IsNull(oldValue) Then GoTo Conflict
    If Not IsNumeric(oldValue) Then GoTo Conflict
    If CDbl(oldValue) <= 0# Then GoTo Conflict
    If Abs(CDbl(oldValue) - newValue) > 0.00000001 Then GoTo Conflict
    Exit Function
Conflict:
    Err.Raise vbObjectError + 708, , "既存為替レートと公表値が一致しません。手入力値は保持しました。"
End Function

' The 2024 provider has a conflicting 2024-08-07 row after the annual average.
' Resolve only this observed date against the independently published final
' quotations for every quoted currency, not by position or a USD-only match.
' Source: https://www.murc-kawasesouba.jp/fx/past/index.php?id=240807
Private Function MMF為替_再掲公表基準() As Object
    Dim result As Object, entry As Variant, fields As Variant, encoded As String
    Set result = CreateObject("Scripting.Dictionary")
    encoded = _
        "USD:148.04:146.04|EUR:162.20:159.20|CAD:108.31:105.11|GBP:190.77:182.77|CHF:173.10:171.30|DKK:21.83:21.23|" & _
        "NOK:13.77:13.17|SEK:14.36:13.56|AUD:98.12:94.12|NZD:90.19:86.19|HKD:19.29:18.43|SGD:111.78:110.12|" & _
        "SAR:40.03:38.43|AED:40.78:39.42|CNY:20.83:20.23|THB:4.22:4.06|INR:1.91:1.61|PKR:0.68:0.38|" & _
        "KWD:489.94:473.94|QAR:41.08:39.72|IDR:1.03:0.79|MXN:8.53:6.53|KRW:10.91:10.51|PHP:2.70:2.42|" & _
        "ZAR:9.45:6.45|CZK:6.49:6.25|RUB:1.97:1.47|HUF:0.42:0.38|PLN:38.46:36.06|TRY:6.88:1.88"
    For Each entry In Split(encoded, "|")
        fields = Split(CStr(entry), ":")
        result.Add fields(0), Array(Val(fields(1)), Val(fields(2)), (Val(fields(1)) + Val(fields(2))) / 2#)
    Next entry
    Set MMF為替_再掲公表基準 = result
End Function

Private Function MMF為替_再掲公表一致(ByRef data As Variant, ByVal r As Long, ByRef headers As Variant, ByVal lastCol As Long, ByVal reference As Object) As Boolean
    Dim c As Long, i As Long, code As String, expected As Variant, x As Variant, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For c = 3 To lastCol Step 3
        code = MMF為替_通貨コード(CStr(headers(1, c)))
        If seen.Exists(code) Then Exit Function
        seen.Add code, True
        If code = "MYR" Then
            ' The daily public reference explicitly says unquoted.
            For i = 0 To 2
                x = data(r, c + i)
                If IsError(x) Or IsNull(x) Then Exit Function
                If Not IsEmpty(x) Then
                    Select Case LCase$(Trim$(CStr(x)))
                        Case "", "-", "--", "---", "―", "－", "unquoted", "未公表", "0"
                        Case Else: Exit Function
                    End Select
                End If
            Next i
        Else
            If Not reference.Exists(code) Then Exit Function
            expected = reference(code)
            For i = 0 To 2
                x = data(r, c + i)
                If IsError(x) Or IsNull(x) Or IsEmpty(x) Then Exit Function
                If Not IsNumeric(x) Then Exit Function
                If Abs(CDbl(x) - CDbl(expected(i))) > 0.00000001 Then Exit Function
            Next i
        End If
    Next c
    If seen.Exists("MYR") Then seen.Remove "MYR"
    If seen.Count <> reference.Count Then Exit Function
    MMF為替_再掲公表一致 = True
End Function

Private Function MMF為替_再掲採用行(ByRef data As Variant, ByVal mainRow As Long, ByVal repeatRow As Long, ByRef headers As Variant, ByVal lastCol As Long) As Long
    Dim reference As Object, mainMatches As Boolean, repeatMatches As Boolean
    Set reference = MMF為替_再掲公表基準()
    mainMatches = MMF為替_再掲公表一致(data, mainRow, headers, lastCol, reference)
    repeatMatches = MMF為替_再掲公表一致(data, repeatRow, headers, lastCol, reference)
    If mainMatches And repeatMatches Then
        If MMF為替_再掲差異列(data, mainRow, repeatRow, lastCol) = 0 Then MMF為替_再掲採用行 = mainRow
    ElseIf mainMatches Then
        MMF為替_再掲採用行 = mainRow
    ElseIf repeatMatches Then
        MMF為替_再掲採用行 = repeatRow
    End If
End Function

' Compare both candidates, including non-rate cells, when both match the reference.
Private Function MMF為替_再掲差異列(ByRef data As Variant, ByVal mainRow As Long, ByVal repeatRow As Long, ByVal lastCol As Long) As Long
    Dim c As Long, a As Variant, b As Variant
    For c = 2 To lastCol
        a = data(mainRow, c): b = data(repeatRow, c)
        If IsError(a) Or IsError(b) Or IsNull(a) Or IsNull(b) Then GoTo Different
        If IsEmpty(a) Xor IsEmpty(b) Then GoTo Different
        If Not IsEmpty(a) Then
            If IsNumeric(a) And IsNumeric(b) Then
                If CDbl(a) <> CDbl(b) Then GoTo Different
            Else
                If VarType(a) <> VarType(b) Then GoTo Different
                If CStr(a) <> CStr(b) Then GoTo Different
            End If
        End If
    Next c
    Exit Function
Different:
    MMF為替_再掲差異列 = c
End Function

Private Function MMF為替_年末集計行(ByRef data As Variant, ByVal r As Long, ByVal priorDay As Long, ByVal yearNo As Long) As Boolean
    Dim a As Variant, b As Variant, label As String
    If priorDay <> CLng(DateSerial(yearNo, 12, 31)) Then Exit Function
    a = data(r, 1): b = data(r, 2)
    If IsError(a) Or IsError(b) Or IsNull(a) Or IsNull(b) Then Exit Function
    label = CStr(a) & " " & CStr(b)
    MMF為替_年末集計行 = (InStr(label, "平均") > 0)
End Function

Private Function MMF為替_再掲合成試験() As Boolean
    Dim fixture As Variant, headers As Variant, reference As Object, key As Variant, values As Variant
    Dim col As Long, i As Long, width As Long
    ReDim fixture(1 To 3, 1 To 5)
    fixture(1, 2) = "水": fixture(1, 3) = 148.04: fixture(1, 4) = 146.04: fixture(1, 5) = 147.04
    fixture(2, 2) = "水": fixture(2, 3) = 148.04: fixture(2, 4) = 146.04: fixture(2, 5) = 147.04
    If MMF為替_再掲差異列(fixture, 1, 2, 5) <> 0 Then Exit Function
    fixture(2, 4) = 146.05
    If MMF為替_再掲差異列(fixture, 1, 2, 5) <> 4 Then Exit Function
    fixture(2, 4) = Empty
    If MMF為替_再掲差異列(fixture, 1, 2, 5) <> 4 Then Exit Function
    fixture(2, 4) = CVErr(xlErrValue)
    If MMF為替_再掲差異列(fixture, 1, 2, 5) <> 4 Then Exit Function
    fixture(3, 1) = "年間平均"
    If MMF為替_年末集計行(fixture, 3, CLng(DateSerial(2024, 12, 30)), 2024) Then Exit Function
    If Not MMF為替_年末集計行(fixture, 3, CLng(DateSerial(2024, 12, 31)), 2024) Then Exit Function
    Set reference = MMF為替_再掲公表基準()
    If reference.Count <> 30 Then Exit Function
    width = 2 + reference.Count * 3
    ReDim fixture(1 To 2, 1 To width)
    ReDim headers(1 To 2, 1 To width)
    col = 3
    For Each key In reference.Keys
        headers(1, col) = key
        values = reference(key)
        For i = 0 To 2
            fixture(1, col + i) = values(i)
            fixture(2, col + i) = values(i)
        Next i
        col = col + 3
    Next key
    If MMF為替_再掲採用行(fixture, 1, 2, headers, width) <> 1 Then Exit Function
    fixture(1, 3) = CDbl(fixture(1, 3)) + 1#
    If MMF為替_再掲採用行(fixture, 1, 2, headers, width) <> 2 Then Exit Function
    fixture(2, 4) = CDbl(fixture(2, 4)) + 1#
    If MMF為替_再掲採用行(fixture, 1, 2, headers, width) <> 0 Then Exit Function
    fixture(1, 3) = fixture(2, 3)
    If MMF為替_再掲採用行(fixture, 1, 2, headers, width) <> 1 Then Exit Function
    MMF為替_再掲合成試験 = True
End Function

' Retry only transient HTTP failures, before opening or modifying any workbook.
Private Function MMF為替_HTTP再試行対象(ByVal errorNo As Long, ByVal status As Long) As Boolean
    Select Case errorNo
        Case -2147012894, -2147012889, -2147012867, -2147012744
            MMF為替_HTTP再試行対象 = True
    End Select
    If errorNo <> 0 Then Exit Function
    Select Case status
        Case 408, 429, 500, 502, 503, 504
            MMF為替_HTTP再試行対象 = True
    End Select
End Function

Private Function MMF為替_HTTP取得(ByVal yearNo As Long) As Object
    Dim http As Object, attempt As Long, status As Long, errorNo As Long, message As String
    For attempt = 1 To 2
        status = 0: errorNo = 0: message = ""
        On Error Resume Next
        Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        If Err.Number = 0 Then http.setTimeouts 10000, 10000, 15000, 30000
        If Err.Number = 0 Then http.Open "GET", "https://www.murc-kawasesouba.jp/fx/xls/murc_" & yearNo & ".xls", False
        If Err.Number = 0 Then http.send
        If Err.Number = 0 Then status = http.Status
        errorNo = Err.Number: message = Err.Description: Err.Clear
        On Error GoTo 0
        If errorNo = 0 And status = 200 Then
            Set MMF為替_HTTP取得 = http
            Exit Function
        End If
        Set http = Nothing
        If attempt = 2 Or Not MMF為替_HTTP再試行対象(errorNo, status) Then Exit For
    Next attempt
    If errorNo <> 0 Then Err.Raise errorNo, , message
    Err.Raise vbObjectError + 708, , "配信元のHTTP応答：" & status
End Function

Private Sub MMF為替_年データ追記(ByVal yearNo As Long, Optional ByVal injectAfterFill As Boolean = False)
    Dim fx As Worksheet, src As Worksheet, downloaded As Workbook, priorSheet As Object
    Dim sourceView As ProtectedViewWindow, loadStage As String, sourceError As Long
    Dim http As Object, stream As Object, fso As Object, existing As Object
    Dim tempPath As String, errorText As String, dayNo As Long
    Dim last As Long, lastCol As Long, rawLastCol As Long, destLastCol As Long, destStart As Long, startRow As Long, rateRow As Long
    Dim r As Long, c As Long, n As Long, data As Variant, output() As Variant, finalRows() As Variant
    Dim oldSecurity As Long, oldEvents As Boolean, oldScreen As Boolean
    Dim wroteHeader As Boolean, wroteRows As Boolean, emptyHeader As Boolean, headerData As Variant
    Dim code As String, priorDay As Long, sourceCount As Long
    Dim fillPlan As New Collection, fill As Variant, wroteFill As Long, targetRow As Long, rateValue As Double
    Dim sourceRows As Object, footerSeen As Boolean, repeated As Boolean, diffCol As Long
    Dim mainRow As Long, chosenRow As Long, appendixRow As Long

    oldSecurity = Application.AutomationSecurity
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    mFXLayoutDiagnostic = ""
    mFXSourceDiagnostic = ""
    mFXLoadYear = yearNo
    Set priorSheet = ActiveSheet
    Set fx = ThisWorkbook.Worksheets(MMF_FX_DATA)
    If yearNo < 1900 Or yearNo > Year(Date) Then Err.Raise vbObjectError + 708, , "取得年が対象範囲外です。"
    If fx.ProtectContents Then Err.Raise vbObjectError + 708, , "為替データが保護されています。"
    Application.AutomationSecurity = 3
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Set fso = CreateObject("Scripting.FileSystemObject")
    tempPath = fso.BuildPath(fso.GetSpecialFolder(2).Path, fso.GetTempName & ".xls")
    loadStage = "http"
    Set http = MMF為替_HTTP取得(yearNo)
    loadStage = "stream_open"
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    If stream.State <> 1 Then Err.Raise vbObjectError + 708, , "為替取得用ストリームを開けません。"
    loadStage = "stream_write"
    stream.Write http.responseBody
    loadStage = "stream_save"
    stream.SaveToFile tempPath, 2
    loadStage = "stream_close"
    stream.Close
    Set stream = Nothing
    ' Use the same read-only, no-edit protected-view path as ledger imports.
    ' AutomationSecurity alone does not reliably suppress Excel 4.0 macro prompts.
    loadStage = "protected_view"
    Set sourceView = MMF原本_保護ビューで開く(tempPath, True)
    Set downloaded = sourceView.Workbook
    If Not downloaded.ReadOnly Then Err.Raise vbObjectError + 708, , "配信元を読み取り専用で開けません。"
    loadStage = "layout_date_system"
    If downloaded.Date1904 Then Err.Raise vbObjectError + 708, , "配信元の日付方式が異なります。"
    loadStage = "layout_sheet"
    Set src = downloaded.Worksheets(1)
    last = src.Cells(src.Rows.Count, 1).End(xlUp).Row
    rawLastCol = Application.Max(src.Cells(1, src.Columns.Count).End(xlToLeft).Column, _
                                src.Cells(2, src.Columns.Count).End(xlToLeft).Column, _
                                src.Cells(3, src.Columns.Count).End(xlToLeft).Column)
    loadStage = "layout_columns"
    If last < 3 Or rawLastCol < 5 Or rawLastCol > 200 Then Err.Raise vbObjectError + 708, , "配信元の列構成が異なります。"
    ' Determine the rate region from complete currency/TTS/TTB/TTM groups.
    ' A provider annotation after the last group is not itself a rate column.
    loadStage = "layout_rate_headers"
    lastCol = MMF為替_年次見出し判定(src, rawLastCol, rateRow)
    If lastCol < 5 Then Err.Raise vbObjectError + 708, , "配信元の通貨・為替区分の見出しが不正です。"
    loadStage = "layout_row_limit"
    If last > 400 Then Err.Raise vbObjectError + 708, , "配信元の日付件数が想定外です。"
    ' Legacy downloader searched the first ten rows for the first trading date.
    loadStage = "layout_start_date"
    For r = rateRow + 1 To Application.Min(10, last)
        If MMF為替_日付シリアル(src.Cells(r, 1).Value2, dayNo) Then
            If Year(CDate(dayNo)) = yearNo Then
                startRow = r
                Exit For
            End If
        End If
    Next r
    If startRow = 0 Then Err.Raise vbObjectError + 708, , "配信元の開始日を確認できません。"
    loadStage = "layout_destination_header"
    headerData = MMF為替_年次見出し転記値(src, lastCol, rateRow)
    destLastCol = fx.Cells(3, fx.Columns.Count).End(xlToLeft).Column
    emptyHeader = (destLastCol < 3)
    If emptyHeader And Application.CountA(fx.UsedRange) > 0 Then Err.Raise vbObjectError + 708, , "既存為替データの見出しを確認してください。"
    If Not emptyHeader And destLastCol + 2 <> lastCol Then Err.Raise vbObjectError + 708, , "既存為替データと通貨列数が異なります。"
    loadStage = "layout_currency_header"
    For c = 3 To lastCol Step 3
        code = MMF為替_通貨コード(CStr(headerData(1, c)))
        If code = "" Then Err.Raise vbObjectError + 708, , "配信元の通貨見出しが不明です。"
        If Not emptyHeader Then
            If code <> MMF為替_通貨コード(CStr(fx.Cells(3, c).Value2)) Then Err.Raise vbObjectError + 708, , "既存為替データの通貨順が異なります。"
        End If
    Next c
    loadStage = "layout_existing_dates"
    Set existing = CreateObject("Scripting.Dictionary")
    destStart = Application.Max(5, fx.Cells(fx.Rows.Count, 1).End(xlUp).Row + 1)
    For r = 5 To destStart - 1
        If MMF為替_日付シリアル(fx.Cells(r, 1).Value2, dayNo) Then
            If existing.Exists(CStr(dayNo)) Then Err.Raise vbObjectError + 708, , "既存為替データの日付が重複しています。"
            existing.Add CStr(dayNo), r
        End If
    Next r
    loadStage = "layout_source_dates"
    data = src.Range(src.Cells(startRow, 1), src.Cells(last, lastCol)).Value2
    ReDim output(1 To UBound(data, 1), 1 To lastCol)
    Set sourceRows = CreateObject("Scripting.Dictionary")
    For r = 1 To UBound(data, 1)
        If MMF為替_日付シリアル(data(r, 1), dayNo) Then
            ' Validate dates first; do not plan any cache changes until the
            ' observed 2024 appendix has been reconciled to the final reference.
            If footerSeen And yearNo = 2024 And dayNo = CLng(DateSerial(2024, 8, 7)) And Not repeated Then
                If sourceRows.Exists(CStr(dayNo)) Then
                    mainRow = CLng(sourceRows(CStr(dayNo)))
                    chosenRow = MMF為替_再掲採用行(data, mainRow, r, headerData, lastCol)
                    If chosenRow = 0 Then
                        diffCol = MMF為替_再掲差異列(data, mainRow, r, lastCol)
                        If diffCol = 0 Then diffCol = 3
                        mFXSourceDiagnostic = "FX_SOURCE=appendix_mismatch," & CStr(startRow + r - 1) & "," & CStr(diffCol) & "," & CStr(yearNo)
                        mFXSourceDiagnostic = mFXSourceDiagnostic & "; FX_DETAIL=" & MMF為替_配信元日付周辺(src, startRow + r - 1, last, lastCol)
                        Err.Raise vbObjectError + 708, , "配信元の日次行と再掲行を最終公表相場で確定できません。"
                    End If
                    If chosenRow = r Then
                        For c = 3 To lastCol
                            data(mainRow, c) = data(r, c)
                        Next c
                    End If
                    appendixRow = r
                    repeated = True
                    GoTo NextSourceRow
                End If
            End If
            If Year(CDate(dayNo)) <> yearNo Or dayNo <= priorDay Then
                If Year(CDate(dayNo)) <> yearNo Then
                    mFXSourceDiagnostic = "FX_SOURCE=wrong_year"
                ElseIf dayNo = priorDay Then
                    mFXSourceDiagnostic = "FX_SOURCE=duplicate_date"
                Else
                    mFXSourceDiagnostic = "FX_SOURCE=descending_date"
                End If
                mFXSourceDiagnostic = mFXSourceDiagnostic & "," & CStr(startRow + r - 1) & ",1," & CStr(Year(CDate(dayNo)))
                mFXSourceDiagnostic = mFXSourceDiagnostic & "; FX_DETAIL=" & MMF為替_配信元日付周辺(src, startRow + r - 1, last, lastCol)
                Err.Raise vbObjectError + 708, , "配信元の日付が不正です。"
            End If
            priorDay = dayNo
            sourceRows.Add CStr(dayNo), r
            sourceCount = sourceCount + 1
        ElseIf MMF為替_年末集計行(data, r, priorDay, yearNo) Then
            footerSeen = True
        End If
NextSourceRow:
    Next r
    ' Cache planning is a separate pass; selected final row is normalized in
    ' memory before any conflict check, fill plan, or append.
    For r = 1 To UBound(data, 1)
        If r <> appendixRow Then
        If MMF為替_日付シリアル(data(r, 1), dayNo) Then
            targetRow = 0
            If Not existing.Exists(CStr(dayNo)) Then
                n = n + 1
                output(n, 1) = dayNo
            Else
                targetRow = CLng(existing(CStr(dayNo)))
            End If
            ' Validate provider values even when the date is already in the cache.
            For c = 3 To lastCol
                If IsError(data(r, c)) Then
                    mFXSourceDiagnostic = "FX_SOURCE=rate_error," & CStr(startRow + r - 1) & "," & CStr(c) & "," & CStr(yearNo)
                    Err.Raise vbObjectError + 708, , "配信元にエラー値があります。"
                End If
                If IsNumeric(data(r, c)) Then
                    rateValue = CDbl(data(r, c))
                    If rateValue > 0# Then
                        If targetRow = 0 Then
                            output(n, c) = rateValue
                        Else
                            loadStage = "cache_conflict"
                            If MMF為替_既存セル補完候補(fx.Cells(targetRow, c).Value2, rateValue) Then
                                If fx.Cells(targetRow, c).HasFormula Or fx.Cells(targetRow, c).MergeCells Then Err.Raise vbObjectError + 708, , "既存為替セルを安全に補完できません。"
                                fillPlan.Add Array(targetRow, c, rateValue)
                            End If
                            loadStage = "layout_source_dates"
                        End If
                    End If
                End If
            Next c
        End If
        End If
    Next r
    loadStage = "layout_source_count"
    If sourceCount = 0 Then Err.Raise vbObjectError + 708, , "配信元の日付データがありません。"
    loadStage = "close_source"
    Set downloaded = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    loadStage = "append"
    If emptyHeader Then
        Call MMF為替_限定保全記録(fx.Range(fx.Cells(3, 1), fx.Cells(4, lastCol)))
        wroteHeader = True
        For c = 1 To lastCol
            If Not IsEmpty(headerData(1, c)) Then fx.Cells(3, c).Value2 = headerData(1, c)
            If Not IsEmpty(headerData(2, c)) Then fx.Cells(4, c).Value2 = headerData(2, c)
        Next c
    End If
    If n > 0 Then
        Call MMF為替_限定保全記録(fx.Cells(destStart, 1).Resize(n, lastCol), True)
        wroteRows = True
        ReDim finalRows(1 To n, 1 To lastCol)
        For r = 1 To n
            For c = 1 To lastCol
                finalRows(r, c) = output(r, c)
            Next c
        Next r
        fx.Cells(destStart, 1).Resize(n, lastCol).Value2 = finalRows
        fx.Cells(destStart, 1).Resize(n, 1).NumberFormat = "yyyy/m/d"
    End If
    loadStage = "fill_missing"
    For Each fill In fillPlan
        Call MMF為替_限定保全記録(fx.Cells(CLng(fill(0)), CLng(fill(1))))
        wroteFill = wroteFill + 1
        fx.Cells(CLng(fill(0)), CLng(fill(1))).Value2 = CDbl(fill(2))
    Next fill
    If injectAfterFill Then Err.Raise vbObjectError + 708, , "synthetic rollback injection"
    Call MMF為替_通貨マスタ追記(fx)
    GoTo CleanUp
Failed:
    sourceError = Err.Number
    errorText = Err.Description
    mFXLoadStage = loadStage: mFXLoadError = sourceError
    On Error Resume Next
    If loadStage = "layout_columns" Or loadStage = "layout_rate_headers" Or loadStage = "layout_start_date" Then
        mFXLayoutDiagnostic = MMF為替_配信元構造診断(src, last, rawLastCol)
    End If
    For r = wroteFill To 1 Step -1
        fill = fillPlan(r)
        fx.Cells(CLng(fill(0)), CLng(fill(1))).ClearContents
    Next r
    If wroteRows Then fx.Cells(destStart, 1).Resize(n, lastCol).ClearContents
    If wroteHeader Then fx.Range(fx.Cells(3, 1), fx.Cells(4, lastCol)).ClearContents
CleanUp:
    On Error Resume Next
    Set downloaded = Nothing
    If Not sourceView Is Nothing Then sourceView.Close
    If Not stream Is Nothing Then
        If stream.State <> 0 Then stream.Close
        Set stream = Nothing
    End If
    If tempPath <> "" Then Kill tempPath
    If Not priorSheet Is Nothing Then priorSheet.Activate
    Application.AutomationSecurity = oldSecurity
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    Err.Clear
    On Error GoTo 0
    If sourceError <> 0 Then Err.Raise vbObjectError + 708, , yearNo & "年の為替データ取得を中止しました：" & errorText & "。既存データは保持しています。（" & loadStage & "／" & sourceError & "）"
End Sub

' Preserve the legacy currency master used by the currency selection lists.
' Add missing labels only; never delete user settings or existing labels.
Private Sub MMF為替_通貨マスタ追記(ByVal fx As Worksheet)
    Dim master As Worksheet, known As Object, additions As New Collection
    Dim c As Long, r As Long, last As Long, label As String, v As Variant, data() As Variant
    Dim firstWrite As Long, wrote As Boolean, savedError As Long, savedMessage As String
    On Error GoTo Failed
    Set master = ThisWorkbook.Worksheets("マスタ")
    Set known = CreateObject("Scripting.Dictionary")
    last = Application.Max(1, master.Cells(master.Rows.Count, 2).End(xlUp).Row)
    For r = 2 To last
        label = Trim$(CStr(master.Cells(r, 2).Value2))
        If label <> "" Then known(label) = True
    Next r
    For c = 3 To fx.Cells(3, fx.Columns.Count).End(xlToLeft).Column Step 3
        label = Trim$(CStr(fx.Cells(3, c).Value2))
        If label <> "" And Not known.Exists(label) Then
            known(label) = True
            additions.Add label
        End If
    Next c
    If additions.Count = 0 Then Exit Sub
    If master.ProtectContents Or last + additions.Count > 1000 Then Err.Raise vbObjectError + 708, , "通貨マスタの保護・上限を確認してください。"
    ReDim data(1 To additions.Count, 1 To 1)
    r = 0
    For Each v In additions
        r = r + 1
        data(r, 1) = v
    Next v
    firstWrite = last + 1
    Call MMF為替_限定保全記録(master.Cells(firstWrite, 2).Resize(additions.Count, 1))
    wrote = True
    master.Cells(firstWrite, 2).Resize(additions.Count, 1).Value2 = data
    Exit Sub
Failed:
    savedError = Err.Number: savedMessage = Err.Description
    On Error Resume Next
    If wrote Then master.Cells(firstWrite, 2).Resize(additions.Count, 1).ClearContents
    On Error GoTo 0
    Err.Raise savedError, , savedMessage
End Sub

' 更新プログラムからの起動と Alt+F8 からの手動適用に共通。
Public Sub MMF為替_参照式更新()
    Call MMF為替_参照式更新本体
End Sub

Public Sub MMF為替_起動時設定()
    Call MMF為替_参照式更新本体
End Sub

Private Function MMF為替_参照式更新本体() As Boolean
    Dim ledger As Worksheet
    Dim lastRow As Long, dataRow As Long
    Dim rowNo As Long, pos As Long
    Dim origL As Variant, origY As Variant
    Dim destL() As Variant, destY() As Variant
    Dim formulaY As String, formulaL As String
    Dim q As String, changed As Boolean, writeStarted As Boolean
    Dim wasEvents As Boolean, wasScreen As Boolean
    Dim errorMessage As String

    If mFXInstalling Then Exit Function
    mFXInstalling = True
    wasEvents = Application.EnableEvents
    wasScreen = Application.ScreenUpdating
    On Error GoTo Failure

    Set ledger = ThisWorkbook.Worksheets(MMF_LEDGER)
    If ledger.ProtectContents Then
        Err.Raise vbObjectError + 701, , "MMF取引台帳が保護されています。保護解除後に再実行してください。"
    End If
    If CStr(ledger.Range("L11").Value2) <> "換算レート" Or _
       CStr(ledger.Range("Y11").Value2) <> "" Then
        ' Y列は既存の自動参照補助列。変更されている場合は推測で編集しない。
        Err.Raise vbObjectError + 702, , "換算レートの列構成が想定と異なるため更新を中止しました。"
    End If

    lastRow = Application.Max(BASE_LAST_ROW, ledger.Cells(ledger.Rows.Count, "K").End(xlUp).Row)
    dataRow = Application.Max(ledger.Cells(ledger.Rows.Count, "A").End(xlUp).Row, _
                              ledger.Cells(ledger.Rows.Count, "J").End(xlUp).Row)
    If dataRow > lastRow Then
        Err.Raise vbObjectError + 703, , "計算式のない入力行があります。元台帳の計算式を確認してください。"
    End If
    If lastRow - FIRST_ROW + 1 > 5000 Then
        Err.Raise vbObjectError + 704, , "対象の計算行数が上限を超えました。"
    End If

    origL = ledger.Range("L" & FIRST_ROW & ":L" & lastRow).Formula
    origY = ledger.Range("Y" & FIRST_ROW & ":Y" & lastRow).Formula
    ReDim destL(1 To lastRow - FIRST_ROW + 1, 1 To 1)
    ReDim destY(1 To lastRow - FIRST_ROW + 1, 1 To 1)

    q = Chr$(34)
    For rowNo = FIRST_ROW To lastRow
        pos = rowNo - FIRST_ROW + 1
        If Left$(CStr(origL(pos, 1)), 1) <> "=" Or _
           Left$(CStr(origY(pos, 1)), 1) <> "=" Then
            Err.Raise vbObjectError + 705, , "L" & rowNo & "またはY" & rowNo & "に計算式がありません。"
        End If

        If InStr(1, CStr(origY(pos, 1)), "MMF為替_取得(", vbTextCompare) = 0 Then
            If InStr(1, CStr(origY(pos, 1)), "COUNTIF(為替データ!", vbTextCompare) = 0 Then
                Err.Raise vbObjectError + 706, , "Y" & rowNo & "に未対応の計算式があるため更新を中止しました。"
            End If
        End If

        formulaY = "=IF(COUNTA(A" & rowNo & ":J" & rowNo & ")=0," & q & q & _
                   ",IF(OR(A" & rowNo & "=" & q & q & ",H" & rowNo & "=" & q & q & _
                   ",$F$3=" & q & q & ")," & q & q & _
                   ",IFERROR(MMF為替_取得(A" & rowNo & ",H" & rowNo & ",$F$3)," & q & q & ")))"
        formulaL = "=IF(COUNTA(A" & rowNo & ":J" & rowNo & ")=0," & q & q & _
                   ",IF(I" & rowNo & "<>" & q & q & ",I" & rowNo & ",Y" & rowNo & "))"

        destY(pos, 1) = formulaY
        destL(pos, 1) = formulaL
        If CStr(origY(pos, 1)) <> formulaY Or CStr(origL(pos, 1)) <> formulaL Then
            changed = True
        End If
    Next rowNo

    If changed Then
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        writeStarted = True
        ledger.Range("Y" & FIRST_ROW & ":Y" & lastRow).Formula = destY
        ledger.Range("L" & FIRST_ROW & ":L" & lastRow).Formula = destL
        ledger.Calculate
    End If
    MMF為替_参照式更新本体 = True

CleanUp:
    On Error Resume Next
    Application.EnableEvents = wasEvents
    Application.ScreenUpdating = wasScreen
    mFXInstalling = False
    On Error GoTo 0
    Exit Function

Failure:
    errorMessage = Err.Description
    If writeStarted Then
        On Error Resume Next
        Application.EnableEvents = False
        ledger.Range("Y" & FIRST_ROW & ":Y" & lastRow).Formula = origY
        ledger.Range("L" & FIRST_ROW & ":L" & lastRow).Formula = origL
        On Error GoTo 0
    End If
    MsgBox "MMFの為替参照式を更新できませんでした。" & vbCrLf & _
           errorMessage, vbExclamation, "外貨建MMF"
    Resume CleanUp
End Function

' 1行目のFXが取得できない原因を、日付・通貨・重複・指定レートに分けて示す。
Public Sub MMF為替_初回取引診断()
    Dim ledger As Worksheet, fx As Worksheet
    Dim dayValue As Variant, typeValue As String, ccy As String
    Dim n As Long, col As Long, dateMatches As Long, headerMatch As Long
    Dim lastCol As Long, lastRow As Long, targetDay As Long, sourceDay As Long
    Dim cellValue As Variant, rateValue As Variant, result As Variant
    Dim msg As String

    On Error GoTo DiagnosticFailed
    Set ledger = ThisWorkbook.Worksheets(MMF_LEDGER)
    Set fx = ThisWorkbook.Worksheets(MMF_FX_DATA)
    dayValue = ledger.Range("A12").Value2
    typeValue = CStr(ledger.Range("H12").Value2)
    ccy = MMF為替_通貨コード(CStr(ledger.Range("F3").Value2))
    If Not MMF為替_日付シリアル(dayValue, targetDay) Then
        MsgBox "A12を日付に変換できませんでした。" & vbCrLf & _
               "セル値の型：" & TypeName(dayValue) & vbCrLf & _
               "入力値：" & CStr(ledger.Range("A12").Text), vbExclamation
        Exit Sub
    End If
    lastCol = fx.Cells(3, fx.Columns.Count).End(xlToLeft).Column
    lastRow = fx.Cells(fx.Rows.Count, 1).End(xlUp).Row
    For col = 3 To lastCol Step 3
        If MMF為替_通貨コード(CStr(fx.Cells(3, col).Value2)) = ccy Then
            headerMatch = col
            Exit For
        End If
    Next col
    For n = 5 To lastRow
        cellValue = fx.Cells(n, 1).Value2
        If MMF為替_日付シリアル(cellValue, sourceDay) Then
            If targetDay = sourceDay Then dateMatches = dateMatches + 1
        End If
    Next n
    result = MMF為替_取得(dayValue, typeValue, ledger.Range("F3").Value2)
    msg = "取引日：" & Format$(CDate(targetDay), "yyyy/m/d") & vbCrLf & _
          "入力値の型：" & TypeName(dayValue) & vbCrLf & _
          "為替区分：" & typeValue & vbCrLf & "通貨コード：" & ccy & vbCrLf & _
          "為替ヘッダー列：" & CStr(headerMatch) & vbCrLf & _
          "取引日のデータ行数：" & CStr(dateMatches) & vbCrLf
    If IsError(result) Then
        msg = msg & "取得結果：取得不可（同日レートの相違・入力不備等を確認）"
    Else
        msg = msg & "取得レート：" & CStr(result)
    End If
    MsgBox msg, vbInformation, "MMF 為替データ診断"
    Exit Sub

DiagnosticFailed:
    MsgBox "為替データを診断できませんでした：" & Err.Description, vbExclamation, "外貨建MMF"
End Sub
