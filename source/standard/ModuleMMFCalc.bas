Attribute VB_Name = "ModuleMMFCalc"
Option Explicit

' 外貨建MMFの取引区分（B列）は表示・備考用途のみ。
' 買付は C列>0、売付は E列>0 で判定する。
' この移行では元の計算・丸め・為替換算ロジックは維持し、
' K列の入力判定、M:X列の売買判定、空行の残高引継ぎを更新する。
Private Const LEDGER_SHEET As String = "MMF取引台帳"
Private Const FIRST_ROW As Long = 12
Private Const MIN_LAST_ROW As Long = 511
Private Const MAX_ROWS As Long = 5000
Private Const MAX_EXCEL_INTEGER As Double = 999999999999999#
Private mApplying As Boolean

Public Function MMF台帳_空行ひな形確認(ByVal ws As Worksheet) As Boolean
    Dim row As Long, c As Long, f As String, prefix As String, quote As String
    f = CStr(ws.Range("K13").Formula)
    If InStr(1, f, MMF台帳_残高確認条件(13), vbBinaryCompare) = 0 Then Exit Function
    If InStr(1, f, MMF台帳_日付確認条件(13), vbBinaryCompare) = 0 Then Exit Function
    quote = Chr$(34)
    For row = FIRST_ROW To FIRST_ROW + 1
        For c = 8 To 10
            f = CStr(ws.Cells(row, c + 12).Formula)
            prefix = MMF台帳_空行残高接頭式(row, c, quote)
            If Left$(f, Len(prefix)) <> prefix Then Exit Function
        Next c
    Next row
    MMF台帳_空行ひな形確認 = True
End Function

Private Function MMF台帳_残高確認条件(ByVal row As Long) As String
    MMF台帳_残高確認条件 = "IF(COUNT(T" & (row - 1) & ":V" & (row - 1) & ")<>3,"
End Function

' VBAUpdater反映後にブックを閉じずに適用したい場合に使用する。
Public Sub MMF数量判定_適用()
    ' 手動実行時も取引区分B列の入力規則を解除する。
    Call MMF取引区分_起動時設定
    If MMF数量判定_変更本体() Then
        MsgBox "取引区分と計算区分を分離しました。" & vbCrLf & _
               "買付数量(C列)>0は買付、売付数量(E列)>0は売付として計算します。" & vbCrLf & _
               "取引区分(B列)の文字は計算に影響しません。" & vbCrLf & _
               "両方の数量に正数が入力された場合は入力エラーとして扱います。", _
               vbInformation, "外貨建MMF"
    End If
End Sub

' ThisWorkbook.Workbook_Openから呼び出す。更新済みなら再変更しない。
Public Sub MMF数量判定_起動時設定()
    Call MMF数量判定_変更本体
End Sub

Private Function MMF数量判定_変更本体() As Boolean
    Dim ws As Worksheet
    Dim lastRow As Long, inputLast As Long
    Dim r As Long, p As Long, c As Long
    Dim oldK As Variant, newK As Variant
    Dim oldMX As Variant, newMX As Variant
    Dim f As String, oldSale As String
    Dim oldType As String, newType As String
    Dim oldSellCondition As String, newSellCondition As String
    Dim oldBuyCondition As String, newBuyCondition As String
    Dim changed As Boolean, writeStarted As Boolean
    Dim oldEvents As Boolean, oldScreen As Boolean
    Dim errorText As String
    Dim quote As String

    If mApplying Then Exit Function
    mApplying = True
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed

    Set ws = ThisWorkbook.Worksheets(LEDGER_SHEET)
    If ws.ProtectContents Then
        Err.Raise vbObjectError + 601, , "元台帳が保護されています。保護解除後に実行してください。"
    End If
    If CStr(ws.Range("B11").Value2) <> "取引区分" _
       Or CStr(ws.Range("C11").Value2) <> "買付数量" _
       Or CStr(ws.Range("E11").Value2) <> "売付数量" _
       Or CStr(ws.Range("K11").Value2) <> "入力判定" Then
        Err.Raise vbObjectError + 602, , "MMF取引台帳の列構成が変更されています。更新を中止しました。"
    End If

    lastRow = Application.Max(MIN_LAST_ROW, _
               ws.Cells(ws.Rows.Count, "K").End(xlUp).Row)
    inputLast = Application.Max(ws.Cells(ws.Rows.Count, "A").End(xlUp).Row, _
                ws.Cells(ws.Rows.Count, "C").End(xlUp).Row, _
                ws.Cells(ws.Rows.Count, "E").End(xlUp).Row)
    If inputLast > lastRow Then
        Err.Raise vbObjectError + 603, , _
                  "入力済みの行に計算式が不足しています。計算式を複写してから再実行してください。"
    End If
    If lastRow - FIRST_ROW + 1 > MAX_ROWS Then
        Err.Raise vbObjectError + 604, , "対象行が上限を超えています。"
    End If

    quote = Chr$(34)
    oldK = ws.Range("K" & FIRST_ROW & ":K" & lastRow).Formula
    oldMX = ws.Range("M" & FIRST_ROW & ":X" & lastRow).Formula
    newK = oldK
    newMX = oldMX

    ' すべての数式を先に検証・変換してから、一括書込みする。
    ' 不明な旧式数式は推測して書き換えず停止する。
    For r = FIRST_ROW To lastRow
        p = r - FIRST_ROW + 1
        oldSale = "B" & r & "=" & quote & "売" & quote
        oldType = "IF(AND(B" & r & "<>" & quote & "売" & quote & _
                  ",B" & r & "<>" & quote & "買" & quote & _
                  ",B" & r & "<>" & quote & "累投" & quote & _
                  ")," & quote & "区分を確認" & quote & ","
        newType = "IF(AND(C" & r & ">0,E" & r & ">0)," & _
                  quote & "売買数量が重複" & quote & ","
        oldSellCondition = "OR(E" & r & "<=0,C" & r & "<>" & quote & quote & _
                           ",D" & r & "<>" & quote & quote & _
                           ",F" & r & "=" & quote & quote & ")"
        newSellCondition = "OR(E" & r & "<=0,C" & r & ">0," & _
                           "D" & r & "<>" & quote & quote & _
                           ",F" & r & "=" & quote & quote & ")"
        oldBuyCondition = "OR(C" & r & "<=0,E" & r & "<>" & quote & quote & _
                          ",AND(F" & r & "=" & quote & quote & ",D" & r & "<=0))"
        newBuyCondition = "OR(C" & r & "<=0,E" & r & ">0," & _
                          "AND(F" & r & "=" & quote & quote & ",D" & r & "<=0))"

        f = CStr(oldK(p, 1))
        If Left$(f, 1) <> "=" Then
            Err.Raise vbObjectError + 605, , "K" & r & "に入力判定の計算式がありません。"
        End If

        If InStr(1, f, oldType, vbBinaryCompare) > 0 Then
            If InStr(1, f, oldSale, vbBinaryCompare) = 0 _
               Or InStr(1, f, oldSellCondition, vbBinaryCompare) = 0 _
               Or InStr(1, f, oldBuyCondition, vbBinaryCompare) = 0 Then
                Err.Raise vbObjectError + 606, , "K" & r & "の旧計算式が想定外です。"
            End If
            f = Replace(f, oldType, newType, , , vbBinaryCompare)
            f = Replace(f, oldSellCondition, newSellCondition, , , vbBinaryCompare)
            f = Replace(f, oldBuyCondition, newBuyCondition, , , vbBinaryCompare)
            f = Replace(f, oldSale, "E" & r & ">0", , , vbBinaryCompare)
        ElseIf InStr(1, f, newType, vbBinaryCompare) = 0 _
               Or InStr(1, f, oldSale, vbBinaryCompare) > 0 Then
            Err.Raise vbObjectError + 607, , _
                      "K" & r & "の計算式を安全に判定できません。変更を中止しました。"
        End If

        If r > FIRST_ROW Then f = MMF台帳_前行判定式(f, r, quote)
        If f <> CStr(oldK(p, 1)) Then
            newK(p, 1) = f
            changed = True
        End If

        For c = 1 To 12
            f = CStr(oldMX(p, c))
            If Left$(f, 1) <> "=" Then
                Err.Raise vbObjectError + 608, , _
                          ws.Cells(r, c + 12).Address(False, False) & _
                          "に計算式がありません。"
            End If
            f = Replace(f, oldSale, "E" & r & ">0", , , vbBinaryCompare)
            If c >= 8 And c <= 10 Then f = MMF台帳_空行残高式(f, r, c, quote)
            If f <> CStr(oldMX(p, c)) Then
                newMX(p, c) = f
                changed = True
            End If
        Next c
    Next r

    If changed Then
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        writeStarted = True
        ws.Range("K" & FIRST_ROW & ":K" & lastRow).Formula = newK
        ws.Range("M" & FIRST_ROW & ":X" & lastRow).Formula = newMX
        ws.Calculate
    End If

    MMF数量判定_変更本体 = True

CleanUp:
    On Error Resume Next
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    mApplying = False
    On Error GoTo 0
    Exit Function

Failed:
    errorText = Err.Description
    If writeStarted Then
        On Error Resume Next
        Application.EnableEvents = False
        ws.Range("K" & FIRST_ROW & ":K" & lastRow).Formula = oldK
        ws.Range("M" & FIRST_ROW & ":X" & lastRow).Formula = oldMX
        On Error GoTo 0
    End If
    MsgBox "数量判定への移行を中止しました。変更内容を確認してください。" & vbCrLf & _
           errorText, vbExclamation, "外貨建MMF"
    Resume CleanUp
End Function

' 空行をまたいでも、最後に入力した取引の日付順と直前の残高を確認する。
Private Function MMF台帳_前行判定式(ByVal f As String, ByVal r As Long, ByVal quote As String) As String
    Dim prev As Long, oldBalance As String, oldDate As String, newDate As String
    prev = r - 1
    oldBalance = "IF(K" & prev & "<>" & quote & "OK" & quote & ","
    oldDate = ",A" & r & "<A" & prev & ")"
    newDate = MMF台帳_日付確認条件(r)
    If InStr(1, f, MMF台帳_残高確認条件(r), vbBinaryCompare) > 0 _
       And InStr(1, f, newDate, vbBinaryCompare) > 0 Then
        MMF台帳_前行判定式 = f
    ElseIf InStr(1, f, oldBalance, vbBinaryCompare) > 0 And InStr(1, f, oldDate, vbBinaryCompare) > 0 Then
        f = Replace(f, oldBalance, MMF台帳_残高確認条件(r), , , vbBinaryCompare)
        MMF台帳_前行判定式 = Replace(f, oldDate, newDate, , , vbBinaryCompare)
    Else
        Err.Raise vbObjectError + 609, , "K" & r & "の前行判定を安全に更新できません。"
    End If
End Function

Private Function MMF台帳_日付確認条件(ByVal r As Long) As String
    Dim prev As Long
    prev = r - 1
    MMF台帳_日付確認条件 = ",A" & r & "<IF(COUNTA(A" & prev & ":J" & prev & ")=0," & _
                            "MAX($A$12:A" & prev & "),A" & prev & "))"
End Function

' T:Vの空行だけ、前の取引から数量・外貨額・円貨額を引き継ぐ。
' 入力エラー行の空文字は後続の空行にも引き継がれ、残高確認で停止する。
Private Function MMF台帳_空行残高接頭式(ByVal r As Long, ByVal columnIndex As Long, ByVal quote As String) As String
    Dim prior As String
    If r = FIRST_ROW Then
        prior = "$" & Mid$("BDF", columnIndex - 7, 1) & "$4"
    Else
        prior = Mid$("TUV", columnIndex - 7, 1) & (r - 1)
    End If
    MMF台帳_空行残高接頭式 = "=IF(COUNTA(A" & r & ":J" & r & ")=0,IF(ISNUMBER(" & prior & ")," & _
                              prior & "," & quote & quote & "),IF(K" & r & "=" & quote & "OK" & quote & ","
End Function

Private Function MMF台帳_空行残高式(ByVal f As String, ByVal r As Long, ByVal columnIndex As Long, _
                                  ByVal quote As String) As String
    Dim prefix As String, balancePrefix As String
    prefix = MMF台帳_空行残高接頭式(r, columnIndex, quote)
    balancePrefix = "IF(K" & r & "=" & quote & "OK" & quote & ","
    If Left$(f, Len(prefix)) = prefix Then
        MMF台帳_空行残高式 = f
    ElseIf Left$(f, Len(balancePrefix) + 1) = "=" & balancePrefix Then
        MMF台帳_空行残高式 = Left$(prefix, Len(prefix) - Len(balancePrefix)) & Mid$(f, 2) & ")"
    Else
        Err.Raise vbObjectError + 611, , Mid$("TUV", columnIndex - 7, 1) & r & "の残高式を安全に更新できません。"
    End If
End Function

' No.1466 の国内株式（1株単位、取得・譲渡費用を反映済みの整数円）。
' 直前の譲渡で再評価した残存株式の円価を、以後の買付費用と合算してから呼び出す。
' 結果は税務単価、売却取得費、残存取得費、売却損益。
Public Function MMFDomesticShareDisposal(ByVal heldQuantity As Double, ByVal heldCost As Double, _
                                        ByVal soldQuantity As Double, ByVal netProceeds As Double) As Variant
    Dim quantity As Variant, cost As Variant, sold As Variant, unit As Variant
    Dim basis As Variant, carried As Variant
    If heldQuantity < 1# Or heldCost < 1# Or soldQuantity < 1# Or netProceeds < 0# Then GoTo Invalid
    If heldQuantity > MAX_EXCEL_INTEGER Or heldCost > MAX_EXCEL_INTEGER Or netProceeds > MAX_EXCEL_INTEGER Then GoTo Invalid
    If soldQuantity > heldQuantity Then GoTo Invalid
    If heldQuantity <> Fix(heldQuantity) Or heldCost <> Fix(heldCost) Then GoTo Invalid
    If soldQuantity <> Fix(soldQuantity) Or netProceeds <> Fix(netProceeds) Then GoTo Invalid

    quantity = CDec(heldQuantity): cost = CDec(heldCost): sold = CDec(soldQuantity)
    unit = Fix(cost / quantity)
    If unit * quantity < cost Then unit = unit + CDec(1)
    basis = unit * sold
    carried = unit * (quantity - sold)
    If basis > CDec(MAX_EXCEL_INTEGER) Or carried > CDec(MAX_EXCEL_INTEGER) Then GoTo Invalid
    MMFDomesticShareDisposal = Array(CDbl(unit), CDbl(basis), CDbl(carried), CDbl(CDec(netProceeds) - basis))
    Exit Function
Invalid:
    Err.Raise vbObjectError + 610, , "国内株式の数量と円貨額を、整数の確認済み金額で指定してください。"
End Function

' 1株単位の商品について、確定済みの円貨額から一般口座の税務取得費を計算する。
' 既存台帳の丸めや移管試算の参考損益は使用せず、順序、数量、対価を読み直す。
Public Function MMF商品別取得費明細(ByVal history As Collection, ByVal opening As Variant, _
        Optional ByVal profile As String = "株式", Optional ByVal account As String = "一般口座", _
        Optional ByVal receiptDates As Object = Nothing, Optional ByVal fundQuote As Long = 0, _
        Optional ByVal fundDecimals As Long = -1) As Collection
    Dim detail As New Collection, evt As Variant, result As Variant, before As Variant
    Dim qty As Double, yen As Variant, traded As Double, amount As Variant, action As String
    Dim unit As Variant, basis As Variant, gain As Variant, day As Double, priorDay As Double, receipt As Variant
    Dim priorReceipt As Double
    Dim row As Long, startKind As String, accountIndex As Long, quoteQuantity As Long, unitScale As Long, costScale As Long
    costScale = 10000
    Select Case profile
        Case "株式"
            If account <> "一般口座" Then GoTo Invalid
            quoteQuantity = 1: unitScale = 1: costScale = 1
        Case "上場株式・野村特定口座"
            If account <> "特定口座" Then GoTo Invalid
            If receiptDates Is Nothing Then GoTo MissingReceipt
            quoteQuantity = 1: unitScale = 1: costScale = 1
            Set history = MMF商品別同日順(history, account, receiptDates, True)
        Case "外貨建MMF・野村特定口座"
            If account <> "特定口座" Then GoTo Invalid
            If receiptDates Is Nothing Then GoTo MissingReceipt
            If fundQuote <> 1 And fundQuote <> 100 And fundQuote <> 10000 Then GoTo Invalid
            If fundDecimals < 0 Or fundDecimals > 4 Then GoTo Invalid
            quoteQuantity = fundQuote: unitScale = CLng(10 ^ fundDecimals)
            costScale = CLng(Application.Max(costScale, quoteQuantity * unitScale))
            Set history = MMF商品別同日順(history, account, receiptDates, False)
        Case "投資信託・1万口"
            If account <> "一般口座" Then GoTo Invalid
            quoteQuantity = 10000: unitScale = 1
        Case "外貨建MMF・一般口座"
            If account <> "一般口座" Then GoTo Invalid
            If receiptDates Is Nothing Then GoTo MissingReceipt
            If fundQuote <> 1 And fundQuote <> 100 And fundQuote <> 10000 Then GoTo Invalid
            If fundDecimals < 0 Or fundDecimals > 4 Then GoTo Invalid
            quoteQuantity = fundQuote: unitScale = CLng(10 ^ fundDecimals)
            costScale = CLng(Application.Max(costScale, quoteQuantity * unitScale))
            ' General-account trial follows confirmed ledger order, not a broker-specific priority.
        Case "外貨建MMF・SBI特定口座"
            If account <> "特定口座" Then GoTo Invalid
            quoteQuantity = 1: unitScale = 10000
        Case Else
            GoTo Invalid
    End Select
    If account = "一般口座" Then accountIndex = 5 Else accountIndex = 4
    If history.Count > 0 Then
        evt = history(1)
        If UBound(evt) <> 5 Then GoTo Invalid
        before = evt(accountIndex)
        If before(0) <> opening(0) Or before(2) <> opening(2) Then GoTo Invalid
        startKind = CStr(evt(2))
        If startKind <> "期首残高（初回取引前）" And startKind <> "移管開始残高" Then GoTo Invalid
    End If
    qty = CDbl(MMF取得費数値(opening(0)))
    yen = MMF取得費数値(opening(2), costScale)
    If (qty = 0#) <> (yen = CDec(0)) Then GoTo Invalid
    For Each evt In history
        row = row + 1
        If UBound(evt) = 13 Then
            action = CStr(evt(2))
            If CStr(evt(3)) = account Or action = "TRANSFER" Then
                day = CDbl(evt(0))
                If day < 61# Or day > 2958465# Or day <> Fix(day) Or day < priorDay Then GoTo Invalid
                priorDay = day
                receipt = Empty
                If Not receiptDates Is Nothing Then
                    receipt = MMF商品別受渡日(evt, receiptDates)
                    If IsEmpty(receipt) Then GoTo MissingReceipt
                    If CDbl(receipt) < day Or CDbl(receipt) < priorReceipt Then _
                        Err.Raise vbObjectError + 610, , "受渡日と台帳順が一致しません。年次区分を原本で確認してください。"
                    priorReceipt = CDbl(receipt)
                End If
                traded = CDbl(MMF取得費数値(evt(9)))
                If action = "TRANSFER" Then
                    amount = MMF取得費数値(evt(11), costScale)
                Else
                    amount = MMF取得費数値(evt(11))
                End If
                If traded < 1# Then GoTo Invalid
                unit = Empty: basis = Empty: gain = Empty
                Select Case action
                    Case "既存買付", "BUY", "TRANSFER"
                        If amount <= CDec(0) Then GoTo Invalid
                        If action = "TRANSFER" And account = "特定口座" Then
                            If traded > qty Or CDec(amount) > yen Then GoTo Invalid
                            qty = qty - traded: yen = yen - CDec(amount)
                            If (qty = 0#) <> (yen = CDec(0)) Then GoTo Invalid
                            action = "移管払出"
                        Else
                            If qty + traded > MAX_EXCEL_INTEGER Or yen + CDec(amount) > CDec(MAX_EXCEL_INTEGER) Then GoTo Invalid
                            qty = qty + traded: yen = yen + CDec(amount)
                            If action = "TRANSFER" Then action = "移管受入" Else action = "買付"
                        End If
                    Case "既存売付", "SELL"
                        If profile = "株式" Or profile = "上場株式・野村特定口座" Then
                            result = MMFDomesticShareDisposal(qty, CDbl(yen), traded, amount)
                        Else
                            result = MMF口数基準譲渡(qty, yen, traded, amount, quoteQuantity, unitScale)
                        End If
                        qty = qty - traded: yen = CDec(result(2))
                        unit = result(0): basis = result(1): gain = result(3)
                        action = "譲渡"
                    Case Else
                        GoTo Invalid
                End Select
                detail.Add Array(day, action, traded, CDbl(amount), unit, basis, gain, qty, CDbl(yen), CStr(evt(12)), receipt)
            End If
        End If
    Next evt
    Set MMF商品別取得費明細 = detail
    Exit Function
Invalid:
    Err.Raise vbObjectError + 610, , "商品の期首・確定円貨額・日時順・数量を確認してください。履歴行：" & row
MissingReceipt:
    Err.Raise vbObjectError + 610, , "原本の受渡日を確認できない取引があります。履歴行：" & row
End Function

Private Function MMF商品別受渡日(ByVal evt As Variant, ByVal dates As Object) As Variant
    Dim key As String
    Select Case CStr(evt(2))
        Case "既存買付", "既存売付"
            key = CStr(CLng(evt(1)))
        Case "BUY", "SELL"
            key = MMF移管_追加受渡日キー(evt)
        Case "TRANSFER"
            MMF商品別受渡日 = CDbl(evt(0))
            Exit Function
        Case Else
            Exit Function
    End Select
    If dates.Exists(key) Then MMF商品別受渡日 = dates(key)
End Function

Private Function MMF商品別同日順(ByVal history As Collection, ByVal account As String, _
        ByVal receiptDates As Object, ByVal buyFirst As Boolean) As Collection
    Dim ordered As New Collection, deferred As New Collection, rec As Variant, later As Variant
    Dim day As Double, prior As Double, moved As Boolean, traded As Boolean, action As String, sale As Boolean
    Dim receipt As Variant, lastReceipt As Double, tradeAtLastReceipt As Double
    For Each rec In history
        day = CDbl(rec(0))
        If day < prior Then Err.Raise vbObjectError + 610, , "台帳の約定日順が不正です。"
        If day > prior Then
            For Each later In deferred
                ordered.Add later
            Next later
            Set deferred = New Collection
            moved = False: traded = False: prior = day
        End If
        If UBound(rec) = 5 Then
            ordered.Add rec
        Else
            action = CStr(rec(2))
            If Not receiptDates Is Nothing Then
                If action = "TRANSFER" Or CStr(rec(3)) = account Then
                    receipt = MMF商品別受渡日(rec, receiptDates)
                    If Not IsEmpty(receipt) Then
                        If CDbl(receipt) < lastReceipt Then GoTo UnclearOrder
                        If lastReceipt > 0# Then
                            If (tradeAtLastReceipt = day) <> (lastReceipt = CDbl(receipt)) Then GoTo UnclearOrder
                        End If
                        lastReceipt = CDbl(receipt): tradeAtLastReceipt = day
                    End If
                End If
            End If
            If action = "TRANSFER" Then
                If traded Then GoTo MixedTransfer
                moved = True
                ordered.Add rec
            ElseIf CStr(rec(3)) = account Then
                If moved Then GoTo MixedTransfer
                traded = True
                sale = (action = "SELL" Or action = "既存売付")
                If sale = buyFirst Then
                    deferred.Add rec
                Else
                    ordered.Add rec
                End If
            End If
        End If
    Next rec
    For Each later In deferred
        ordered.Add later
    Next later
    Set MMF商品別同日順 = ordered
    Exit Function
MixedTransfer:
    Err.Raise vbObjectError + 610, , "同日に移管と売買があるため、証券会社資料で処理順を確認してください。"
UnclearOrder:
    Err.Raise vbObjectError + 610, , "約定日と受渡日で同日になる取引が異なります。証券会社資料で処理順を確認してください。"
End Function

' 最終取引年は年末とせず、元の台帳日時点の残高を表示する。
Public Function MMF商品別年次確認(ByVal detail As Collection, Optional ByVal noTradeDate As Double = 0#, _
                                         Optional ByVal opening As Variant, Optional ByVal receiptMode As Boolean = False) As Collection
    Dim periods As New Collection, rec As Variant, day As Double, lastDay As Variant
    Dim currentYear As Long, eventYear As Long, held As Double, yen As Double, yearGain As Variant
    yearGain = CDec(0)
    For Each rec In detail
        If receiptMode Then
            If IsEmpty(rec(10)) Then Err.Raise vbObjectError + 610, , "年次確認に必要な受渡日を確認できません。"
            day = CDbl(rec(10))
        Else
            day = CDbl(rec(0))
        End If
        eventYear = Year(CDate(day))
        If currentYear = 0 Then
            currentYear = Year(CDate(rec(0)))
            If currentYear < eventYear Then
                If IsMissing(opening) Then Err.Raise vbObjectError + 610, , "最初の受渡前の期首残高が確認できません。"
                held = CDbl(opening(0)): yen = CDbl(opening(2))
            End If
        End If
        Do While currentYear < eventYear
            periods.Add Array(CDbl(DateSerial(currentYear, 12, 31)), "年末残高", held, yen, CDbl(yearGain), lastDay)
            currentYear = currentYear + 1
            yearGain = CDec(0)
        Loop
        held = CDbl(rec(7)): yen = CDbl(rec(8)): lastDay = day
        If Not IsEmpty(rec(6)) Then yearGain = yearGain + CDec(rec(6))
    Next rec
    If currentYear > 0 Then
        periods.Add Array(lastDay, IIf(receiptMode, "最終受渡日・移管日現在", "最終取引日現在"), held, yen, CDbl(yearGain), lastDay)
    ElseIf noTradeDate > 0# And Not IsMissing(opening) Then
        periods.Add Array(noTradeDate, "無取引・原本基準日", opening(0), opening(2), Empty, Empty)
    End If
    Set MMF商品別年次確認 = periods
End Function

Private Function MMF口数基準譲渡(ByVal held As Double, ByVal cost As Variant, ByVal sold As Double, _
                                ByVal proceeds As Double, ByVal quoteQuantity As Long, ByVal decimalMultiplier As Long) As Variant
    Dim scaledCost As Variant, scaledUnit As Variant, unit As Variant, basis As Variant, carry As Variant
    If held <= 0# Or sold <= 0# Or sold > held Or cost <= 0# Then _
        Err.Raise vbObjectError + 610, , "譲渡口数と取得費残高を確認してください。"
    scaledCost = cost * CDec(quoteQuantity) * CDec(decimalMultiplier)
    scaledUnit = Fix(scaledCost / CDec(held))
    If scaledUnit * CDec(held) < scaledCost Then scaledUnit = scaledUnit + CDec(1)
    unit = scaledUnit / CDec(decimalMultiplier)
    basis = unit * CDec(sold) / CDec(quoteQuantity)
    carry = unit * CDec(held - sold) / CDec(quoteQuantity)
    If basis > CDec(MAX_EXCEL_INTEGER) Or carry > CDec(MAX_EXCEL_INTEGER) Then _
        Err.Raise vbObjectError + 610, , "譲渡取得費または残存取得費が数値上限を超えています。"
    MMF口数基準譲渡 = Array(CDbl(unit), CDbl(basis), carry, CDbl(CDec(proceeds) - basis))
End Function

Private Function MMF取得費数値(ByVal value As Variant, Optional ByVal decimalMultiplier As Long = 1) As Variant
    Dim amount As Variant, scaled As Variant
    Select Case VarType(value)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            amount = CDec(value)
        Case Else
            GoTo Invalid
    End Select
    If amount < CDec(0) Or amount > CDec(MAX_EXCEL_INTEGER) Then GoTo Invalid
    scaled = amount * CDec(decimalMultiplier)
    If scaled <> Fix(scaled) Then GoTo Invalid
    MMF取得費数値 = amount
    Exit Function
Invalid:
    Err.Raise vbObjectError + 610, , "商品の数量単位または円貨額の小数桁数が不正です。"
End Function

Public Function MMFGeneralEquityTaxSelfTest() As String
    Dim history As New Collection, detail As Collection, rec As Variant, opening As Variant
    On Error GoTo Failed
    opening = Array(0#, 0#, 0#)
    history.Add Array(44900#, 0#, "期首残高（初回取引前）", "", Empty, opening)
    history.Add Array(44900#, 12#, "既存買付", "一般口座", Empty, Empty, Empty, Empty, Empty, 5000#, 4000000#, 4000000#, "synthetic", "")
    history.Add Array(44901#, 1#, "TRANSFER", "特定口座", Empty, Empty, Empty, Empty, Empty, 2000#, 1700000#, 1700000#, "synthetic transfer", "")
    history.Add Array(44902#, 1#, "BUY", "特定口座", Empty, Empty, Empty, Empty, Empty, 1#, 1000#, 1000#, "synthetic", "")
    history.Add Array(44902#, 2#, "SELL", "一般口座", Empty, Empty, Empty, Empty, Empty, 3000#, 2700000#, 2700000#, "synthetic", "")
    history.Add Array(45300#, 1#, "BUY", "一般口座", Empty, Empty, Empty, Empty, Empty, 5000#, 29000#, 4350000#, "synthetic FX", "")
    history.Add Array(45300#, 2#, "SELL", "一般口座", Empty, Empty, Empty, Empty, Empty, 6000#, 38000#, 5700000#, "synthetic FX", "")
    history.Add Array(45301#, 1#, "SELL", "一般口座", Empty, Empty, Empty, Empty, Empty, 3000#, 13000#, 2000000#, "synthetic FX", "")
    Set detail = MMF商品別取得費明細(history, opening)
    If detail.Count <> 6 Then Exit Function
    rec = detail(2)
    If CStr(rec(1)) <> "移管受入" Or Not IsEmpty(rec(6)) Or rec(8) <> 5700000# Then Exit Function
    rec = detail(3)
    If rec(4) <> 815# Or rec(5) <> 2445000# Or rec(6) <> 255000# Or rec(8) <> 3260000# Then Exit Function
    rec = detail(5)
    If rec(4) <> 846# Or rec(5) <> 5076000# Or rec(6) <> 624000# Or rec(8) <> 2538000# Then Exit Function
    rec = detail(6)
    If rec(5) <> 2538000# Or rec(6) <> -538000# Or rec(7) <> 0# Or rec(8) <> 0# Then Exit Function
    MMFGeneralEquityTaxSelfTest = "PASS"
    Exit Function
Failed:
    MMFGeneralEquityTaxSelfTest = "FAIL"
End Function

Public Function MMFFundTaxProfileSelfTest() As String
    Dim domestic As New Collection, foreign As New Collection, carried As New Collection, detail As Collection, rec As Variant
    Dim zero As Variant, opening As Variant, periods As Collection, noTrade As New Collection, transfer As New Collection
    On Error GoTo Failed
    zero = Array(0#, 0#, 0#)
    domestic.Add Array(45000#, 0#, "期首残高（初回取引前）", "", zero, zero)
    domestic.Add Array(45000#, 1#, "BUY", "一般口座", Empty, Empty, Empty, Empty, Empty, 10003#, 10000#, 10000#, "synthetic", "")
    domestic.Add Array(45001#, 1#, "SELL", "一般口座", Empty, Empty, Empty, Empty, Empty, 3#, 4#, 4#, "synthetic", "")
    Set detail = MMF商品別取得費明細(domestic, zero, "投資信託・1万口", "一般口座")
    rec = detail(2)
    If rec(4) <> 9998# Or rec(5) <> 2.9994 Or rec(6) <> 1.0006 Or rec(7) <> 10000# Or rec(8) <> 9998# Then Exit Function

    foreign.Add Array(45000#, 0#, "期首残高（初回取引前）", "", zero, zero)
    foreign.Add Array(45000#, 1#, "BUY", "特定口座", Empty, Empty, Empty, Empty, Empty, 9999#, 99.99, 15000#, "synthetic", "")
    foreign.Add Array(45001#, 1#, "SELL", "特定口座", Empty, Empty, Empty, Empty, Empty, 5000#, 50#, 7600#, "synthetic", "")
    Set detail = MMF商品別取得費明細(foreign, zero, "外貨建MMF・SBI特定口座", "特定口座")
    rec = detail(2)
    If rec(4) <> 1.5002 Or rec(5) <> 7501# Or rec(6) <> 99# Or rec(7) <> 4999# Or rec(8) <> 7499.4998 Then Exit Function
    opening = Array(rec(7), 49.99, rec(8))
    foreign.Add Array(45660#, 1#, "SELL", "特定口座", Empty, Empty, Empty, Empty, Empty, 4999#, 49.99, 8000#, "synthetic later year", "")
    Set detail = MMF商品別取得費明細(foreign, zero, "外貨建MMF・SBI特定口座", "特定口座")
    Set periods = MMF商品別年次確認(detail)
    If periods.Count <> 3 Then Exit Function
    rec = periods(1): If rec(3) <> 7499.4998 Or rec(4) <> 99# Then Exit Function
    rec = periods(2): If rec(3) <> 7499.4998 Or rec(4) <> 0# Then Exit Function
    rec = periods(3): If rec(3) <> 0# Or rec(4) <> 500.5002 Then Exit Function
    carried.Add Array(45400#, 0#, "期首残高（初回取引前）", "", opening, zero)
    carried.Add Array(45401#, 1#, "SELL", "特定口座", Empty, Empty, Empty, Empty, Empty, 4999#, 49.99, 8000#, "synthetic carry", "")
    Set detail = MMF商品別取得費明細(carried, opening, "外貨建MMF・SBI特定口座", "特定口座")
    rec = detail(1)
    If rec(5) <> 7499.4998 Or rec(6) <> 500.5002 Or rec(7) <> 0# Or rec(8) <> 0# Then Exit Function
    Set periods = MMF商品別年次確認(noTrade, 45291#, opening)
    If periods.Count <> 1 Then Exit Function
    rec = periods(1)
    If rec(3) <> 7499.4998 Or Not IsEmpty(rec(4)) Or Not IsEmpty(rec(5)) Then Exit Function
    transfer.Add Array(45000#, 0#, "移管開始残高", "", Array(10000#, 8000#, 8000#), zero)
    transfer.Add Array(45001#, 1#, "TRANSFER", "特定口座", Empty, Empty, Empty, Empty, Empty, 1#, 0.8, 0.8, "synthetic transfer", "")
    Set detail = MMF商品別取得費明細(transfer, zero, "投資信託・1万口", "一般口座")
    rec = detail(1)
    If rec(7) <> 1# Or rec(8) <> 0.8 Or Not IsEmpty(rec(6)) Then Exit Function
    Dim generalFund As New Collection, receipts As Object, rejected As Boolean
    Set receipts = CreateObject("Scripting.Dictionary")
    generalFund.Add Array(45000#, 0#, "期首残高（初回取引前）", "", zero, zero)
    generalFund.Add Array(45000#, 12#, "既存買付", "一般口座", Empty, Empty, Empty, Empty, Empty, 300#, 3#, 400#, "synthetic", "")
    generalFund.Add Array(45001#, 13#, "既存売付", "一般口座", Empty, Empty, Empty, Empty, Empty, 100#, 1#, 150#, "synthetic", "")
    receipts.Add "12", 45001#: receipts.Add "13", 45002#
    Set detail = MMF商品別取得費明細(generalFund, zero, "外貨建MMF・一般口座", "一般口座", receipts, 100, 2)
    rec = detail(2)
    If rec(4) <> 133.34 Or rec(5) <> 133.34 Or rec(6) <> 16.66 Or rec(7) <> 200# Or rec(8) <> 266.68 Then Exit Function
    On Error Resume Next
    Set detail = MMF商品別取得費明細(generalFund, zero, "外貨建MMF・一般口座", "一般口座", receipts, 0, 2)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then Exit Function
    On Error Resume Next
    Set detail = MMF商品別取得費明細(generalFund, zero, "外貨建MMF・一般口座", "一般口座", receipts, 100, -1)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then Exit Function
    MMFFundTaxProfileSelfTest = "PASS"
    Exit Function
Failed:
    MMFFundTaxProfileSelfTest = "FAIL"
End Function

Public Function MMFReceiptYearProfileSelfTest() As String
    Dim history As New Collection, carryOnly As New Collection, appended As New Collection
    Dim details As Collection, periods As Collection, dates As Object
    Dim opening As Variant, rec As Variant, rejected As Long
    On Error GoTo Failed
    Set dates = CreateObject("Scripting.Dictionary")
    opening = Array(0#, 0#, 0#)
    history.Add Array(CDbl(DateSerial(2024, 12, 27)), 0#, "期首残高（初回取引前）", "", opening, opening)
    history.Add Array(CDbl(DateSerial(2024, 12, 27)), 12#, "既存買付", "一般口座", Empty, Empty, Empty, Empty, Empty, 10#, 10000#, 10000#, "synthetic", "")
    history.Add Array(CDbl(DateSerial(2024, 12, 30)), 13#, "既存売付", "一般口座", Empty, Empty, Empty, Empty, Empty, 5#, 6000#, 6000#, "synthetic", "")
    dates.Add "12", CDbl(DateSerial(2024, 12, 30))
    dates.Add "13", CDbl(DateSerial(2025, 1, 6))
    Set details = MMF商品別取得費明細(history, opening, "株式", "一般口座", dates)
    Set periods = MMF商品別年次確認(details, 0#, opening, True)
    If periods.Count <> 2 Then Exit Function
    rec = periods(1)
    If rec(0) <> CDbl(DateSerial(2024, 12, 31)) Or rec(2) <> 10# Or rec(3) <> 10000# Or rec(4) <> 0# Then Exit Function
    rec = periods(2)
    If rec(0) <> CDbl(DateSerial(2025, 1, 6)) Or rec(2) <> 5# Or rec(3) <> 5000# Or rec(4) <> 1000# Then Exit Function
    dates.Remove "13"
    On Error Resume Next
    Set details = MMF商品別取得費明細(history, opening, "株式", "一般口座", dates)
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function
    dates.Add "13", CDbl(DateSerial(2024, 12, 31))
    dates("12") = CDbl(DateSerial(2025, 1, 6))
    On Error Resume Next
    Set details = MMF商品別取得費明細(history, opening, "株式", "一般口座", dates)
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function

    opening = Array(10#, 10000#, 10000#)
    carryOnly.Add Array(CDbl(DateSerial(2024, 12, 30)), 0#, "期首残高（初回取引前）", "", opening, opening)
    carryOnly.Add history(3)
    dates("13") = CDbl(DateSerial(2025, 1, 6))
    Set details = MMF商品別取得費明細(carryOnly, opening, "株式", "一般口座", dates)
    Set periods = MMF商品別年次確認(details, 0#, opening, True)
    If periods.Count <> 2 Then Exit Function
    rec = periods(1)
    If rec(0) <> CDbl(DateSerial(2024, 12, 31)) Or rec(2) <> 10# Or rec(3) <> 10000# Then Exit Function
    If Not IsEmpty(rec(5)) Then Exit Function
    appended.Add carryOnly(1)
    rec = history(3): rec(2) = "SELL"
    rec(12) = "synthetic / p.1"
    appended.Add rec
    dates.Add MMF移管_追加受渡日キー(rec), CDbl(DateSerial(2025, 1, 6))
    Set details = MMF商品別取得費明細(appended, opening, "株式", "一般口座", dates)
    Set periods = MMF商品別年次確認(details, 0#, opening, True)
    If periods.Count <> 2 Then Exit Function
    rec = periods(2)
    If rec(0) <> CDbl(DateSerial(2025, 1, 6)) Or rec(4) <> 1000# Then Exit Function
    dates.Remove MMF移管_追加受渡日キー(appended(2))
    On Error Resume Next
    Set details = MMF商品別取得費明細(appended, opening, "株式", "一般口座", dates)
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function
    MMFReceiptYearProfileSelfTest = "PASS"
    Exit Function
Failed:
    MMFReceiptYearProfileSelfTest = "FAIL"
End Function


Public Function MMFNomuraListedSharesSelfTest() As String
    Dim history As New Collection, detail As Collection, opening As Variant, rec As Variant, rejected As Long
    Dim dates As Object
    On Error GoTo Failed
    Set dates = CreateObject("Scripting.Dictionary")
    opening = Array(100#, 1000#, 1000#)
    history.Add Array(45000#, 0#, "期首残高（初回取引前）", "", opening, Array(0#, 0#, 0#))
    history.Add Array(45000#, 1#, "SELL", "特定口座", Empty, Empty, Empty, Empty, Empty, 50#, 1200#, 1200#, "synthetic sale", "")
    history.Add Array(45000#, 2#, "BUY", "特定口座", Empty, Empty, Empty, Empty, Empty, 100#, 3000#, 3000#, "synthetic buy", "")
    dates.Add MMF移管_追加受渡日キー(history(2)), 45003#
    dates.Add MMF移管_追加受渡日キー(history(3)), 45003#
    Set detail = MMF商品別取得費明細(history, opening, "上場株式・野村特定口座", "特定口座", dates)
    If detail.Count <> 2 Then Exit Function
    rec = detail(2)
    If CStr(rec(1)) <> "譲渡" Or rec(4) <> 20# Or rec(5) <> 1000# Or rec(6) <> 200# Or rec(8) <> 3000# Then Exit Function
    If rec(10) <> 45003# Then Exit Function
    On Error Resume Next
    Set detail = MMF商品別取得費明細(history, opening, "上場株式・野村特定口座", "特定口座")
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function
    rec = history(3)
    history.Remove 3
    rec(0) = 45001#
    history.Add rec
    dates.Add MMF移管_追加受渡日キー(history(3)), 45003#
    On Error Resume Next
    Set detail = MMF商品別取得費明細(history, opening, "上場株式・野村特定口座", "特定口座", dates)
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function
    rec = history(3)
    history.Remove 3
    rec(0) = 45000#
    history.Add rec
    history.Add Array(45000#, 3#, "TRANSFER", "特定口座", Empty, Empty, Empty, Empty, Empty, 20#, 200#, 200#, "synthetic transfer", "")
    dates(MMF移管_追加受渡日キー(history(2))) = 45000#
    dates(MMF移管_追加受渡日キー(history(3))) = 45000#
    On Error Resume Next
    Set detail = MMF商品別取得費明細(history, opening, "上場株式・野村特定口座", "特定口座", dates)
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function
    MMFNomuraListedSharesSelfTest = "PASS"
    Exit Function
Failed:
    MMFNomuraListedSharesSelfTest = "FAIL"
End Function

Public Function MMFNomuraFundProfileSelfTest() As String
    Dim history As New Collection, opening As Variant, detail As Collection, rec As Variant, dates As Object
    Dim periods As Collection, rejected As Long
    On Error GoTo Failed
    Set dates = CreateObject("Scripting.Dictionary")
    opening = Array(300#, 3#, 400#)
    history.Add Array(45000#, 0#, "期首残高（初回取引前）", "", opening, Array(0#, 0#, 0#))
    history.Add Array(45000#, 1#, "BUY", "特定口座", Empty, Empty, Empty, Empty, Empty, 200#, 2#, 331#, "synthetic buy", "")
    history.Add Array(45000#, 2#, "SELL", "特定口座", Empty, Empty, Empty, Empty, Empty, 100#, 1#, 150#, "synthetic sale", "")
    dates.Add MMF移管_追加受渡日キー(history(2)), 45002#
    dates.Add MMF移管_追加受渡日キー(history(3)), 45002#
    Set detail = MMF商品別取得費明細(history, opening, "外貨建MMF・野村特定口座", "特定口座", dates, 100, 2)
    If detail.Count <> 2 Then Exit Function
    rec = detail(1)
    If rec(1) <> "譲渡" Or rec(4) <> 133.34 Or rec(5) <> 133.34 Or rec(6) <> 16.66 Or rec(8) <> 266.68 Then Exit Function
    rec = detail(2)
    If rec(1) <> "買付" Or rec(7) <> 400# Or rec(8) <> 597.68 Then Exit Function
    Set periods = MMF商品別年次確認(detail, 0#, opening, True)
    rec = periods(1)
    If rec(0) <> 45002# Or rec(3) <> 597.68 Or rec(4) <> 16.66 Then Exit Function
    rec = history(3)
    history.Remove 3
    rec(9) = 300#: rec(10) = 3#: rec(11) = 450#
    history.Add rec
    Set detail = MMF商品別取得費明細(history, opening, "外貨建MMF・野村特定口座", "特定口座", dates, 100, 2)
    rec = detail(1)
    If rec(5) <> 400.02 Or rec(6) <> 49.98 Or rec(7) <> 0# Or rec(8) <> 0# Then Exit Function
    rec = detail(2)
    If rec(7) <> 200# Or rec(8) <> 331# Then Exit Function
    On Error Resume Next
    Set detail = MMF商品別取得費明細(history, opening, "外貨建MMF・野村特定口座", "特定口座", dates)
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 610 Then Exit Function
    MMFNomuraFundProfileSelfTest = "PASS"
    Exit Function
Failed:
    MMFNomuraFundProfileSelfTest = "FAIL"
End Function
