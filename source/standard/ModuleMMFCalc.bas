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
Public Function MMF一般株式明細(ByVal history As Collection, ByVal opening As Variant) As Collection
    Dim detail As New Collection, evt As Variant, result As Variant, before As Variant
    Dim qty As Double, yen As Double, traded As Double, amount As Double, action As String
    Dim unit As Variant, basis As Variant, gain As Variant, day As Double, priorDay As Double
    Dim row As Long, startKind As String
    If history.Count > 0 Then
        evt = history(1)
        If UBound(evt) <> 5 Then GoTo Invalid
        before = evt(5)
        If before(0) <> opening(0) Or before(2) <> opening(2) Then GoTo Invalid
        startKind = CStr(evt(2))
        If startKind <> "期首残高（初回取引前）" And startKind <> "移管開始残高" Then GoTo Invalid
    End If
    qty = MMF株式整数(opening(0)): yen = MMF株式整数(opening(2))
    If (qty = 0#) <> (yen = 0#) Then GoTo Invalid
    For Each evt In history
        row = row + 1
        If UBound(evt) = 13 Then
            action = CStr(evt(2))
            If CStr(evt(3)) = "一般口座" Or action = "TRANSFER" Then
                day = CDbl(evt(0))
                If day < 61# Or day > 2958465# Or day <> Fix(day) Or day < priorDay Then GoTo Invalid
                priorDay = day
                traded = MMF株式整数(evt(9)): amount = MMF株式整数(evt(11))
                If traded < 1# Then GoTo Invalid
                unit = Empty: basis = Empty: gain = Empty
                Select Case action
                    Case "既存買付", "BUY", "TRANSFER"
                        If amount < 1# Or qty + traded > MAX_EXCEL_INTEGER Or yen + amount > MAX_EXCEL_INTEGER Then GoTo Invalid
                        qty = qty + traded: yen = yen + amount
                        If action = "TRANSFER" Then action = "移管受入" Else action = "買付"
                    Case "既存売付", "SELL"
                        result = MMFDomesticShareDisposal(qty, yen, traded, amount)
                        qty = qty - traded: yen = result(2)
                        unit = result(0): basis = result(1): gain = result(3)
                        action = "譲渡"
                    Case Else
                        GoTo Invalid
                End Select
                detail.Add Array(day, action, traded, amount, unit, basis, gain, qty, yen, CStr(evt(12)))
            End If
        End If
    Next evt
    Set MMF一般株式明細 = detail
    Exit Function
Invalid:
    Err.Raise vbObjectError + 610, , "株式の期首・確定円貨額・日時順・数量を確認してください。履歴行：" & row
End Function

Private Function MMF株式整数(ByVal value As Variant) As Double
    Dim amount As Double
    Select Case VarType(value)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            amount = CDbl(value)
        Case Else
            GoTo Invalid
    End Select
    If amount < 0# Or amount > MAX_EXCEL_INTEGER Or amount <> Fix(amount) Then GoTo Invalid
    MMF株式整数 = amount
    Exit Function
Invalid:
    Err.Raise vbObjectError + 610, , "株式の数量・円貨額には確認済みの非負整数が必要です。"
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
    Set detail = MMF一般株式明細(history, opening)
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
