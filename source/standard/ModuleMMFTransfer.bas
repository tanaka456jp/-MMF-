Attribute VB_Name = "ModuleMMFTransfer"
Option Explicit

' 取得価額を引き継ぐ特定口座から一般口座への払出しを試算する。
' 通常売買に変換せず、原本・取引行・確定済みまとめ表へ一切書き込まない。
' 証券会社の払出し資料の取得費を使用。費用・NISA・他社・異名義等は対象外。
Private Const INDEX_NAME As String = "銘柄一覧"
Private Const PREVIEW_NAME As String = "移管試算"
Private Const PREVIEW_TITLE As String = "移管試算（未反映・申告資料不可）"

Private Function MMF移管_数値(ByVal v As Variant, ByVal caption As String) As Double
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then GoTo Invalid
    If VarType(v) = vbBoolean Then GoTo Invalid
    If Not IsNumeric(v) Then GoTo Invalid
    MMF移管_数値 = CDbl(v)
    If MMF移管_数値 < 0# Then GoTo Invalid
    Exit Function
Invalid:
    Err.Raise vbObjectError + 981, , caption & "：ゼロ以上の数値が必要です。"
End Function

' 配列は数量、外貨取得費、円貨取得費。引継額は払出資料で確認した実額。
Public Function MMF移管_試算本体(ByVal specific As Variant, ByVal general As Variant, _
                              ByVal movedQty As Double, ByVal movedFX As Double, ByVal movedJPY As Double) As Variant
    Dim sq As Double, sf As Double, sy As Double, gq As Double, gf As Double, gy As Double
    Dim afterS As Variant, afterG As Variant, estimate As Variant
    sq = MMF移管_数値(specific(0), "特定数量")
    sf = MMF移管_数値(specific(1), "特定外貨簿価")
    sy = MMF移管_数値(specific(2), "特定円貨簿価")
    gq = MMF移管_数値(general(0), "一般数量")
    gf = MMF移管_数値(general(1), "一般外貨簿価")
    gy = MMF移管_数値(general(2), "一般円貨簿価")
    If sq <= 0# Or sf <= 0# Or sy <= 0# Then GoTo Invalid
    If gq = 0# And (gf <> 0# Or gy <> 0#) Then GoTo Invalid
    If gq > 0# And (gf <= 0# Or gy <= 0#) Then GoTo Invalid
    If movedQty <= 0# Or movedQty > sq Or movedFX <= 0# Or movedFX > sf Or movedJPY <= 0# Or movedJPY > sy Then GoTo Invalid
    If movedQty = sq Then
        If movedFX <> sf Or movedJPY <> sy Then GoTo Invalid
    Else
        If movedFX >= sf Or movedJPY >= sy Then GoTo Invalid
    End If
    afterS = Array(sq - movedQty, sf - movedFX, sy - movedJPY)
    afterG = Array(gq + movedQty, gf + movedFX, gy + movedJPY)
    ' 丸めは勝手に決定しない。参考比例値と証券会社の取得費を別表示する。
    estimate = Array(movedQty, sf * (movedQty / sq), sy * (movedQty / sq))
    MMF移管_試算本体 = Array(afterS, afterG, estimate)
    Exit Function
Invalid:
    Err.Raise vbObjectError + 982, , "移管数量・取得費が特定口座残高と整合しません。払出資料と簿価を再確認してください。"
End Function

' 最新残高のみを取得し、既存売買の時系列途中に移管を挿入したかのような試算を防止する。
Private Function MMF移管_最新残高(ByVal ws As Worksheet, ByRef lastDate As Double) As Variant
    Dim qty As Double, fx As Double, yen As Double, day As Double, buy As Double, sell As Double
    Dim lastRow As Long, r As Long, c As Long, expected As Double, v As Variant, kind As String
    If ws.Range("T11").Value2 <> "残高数量" Or ws.Range("V11").Value2 <> "残高・円" Then _
        Err.Raise vbObjectError + 983, , "台帳の計算列が想定と異なります。"
    If ThisWorkbook.Date1904 Then Err.Raise vbObjectError + 983, , "1904日付方式は未対応です。"
    qty = MMF移管_数値(ws.Range("B4").Value2, "期首数量")
    fx = MMF移管_数値(ws.Range("D4").Value2, "期首外貨簿価")
    yen = MMF移管_数値(ws.Range("F4").Value2, "期首円貨簿価")
    If qty = 0# And (fx <> 0# Or yen <> 0#) Then GoTo Invalid
    If qty > 0# And (fx <= 0# Or yen <= 0#) Then GoTo Invalid
    lastDate = 0#
    lastRow = 11
    For c = 1 To 10
        lastRow = Application.Max(lastRow, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
    Next c
    If lastRow > 5011 Then GoTo Invalid
    ws.Calculate
    For r = 12 To lastRow
        If Application.CountA(ws.Range("A" & r & ":J" & r)) > 0 Then
            kind = CStr(ws.Cells(r, "B").Value2)
            If MMF移管_要別処理(kind) Then GoTo Invalid
            If Not ws.Cells(r, "K").HasFormula Then GoTo Invalid
            If CStr(ws.Cells(r, "K").Value2) <> "OK" Then GoTo Invalid
            day = MMF移管_数値(ws.Cells(r, "A").Value2, "取引日")
            If day < 61# Or day > 2958465# Or day <> Fix(day) Or day < lastDate Then GoTo Invalid
            lastDate = day
            buy = 0#: sell = 0#
            v = ws.Cells(r, "C").Value2
            If Not IsEmpty(v) Then buy = MMF移管_数値(v, "買付数量")
            v = ws.Cells(r, "E").Value2
            If Not IsEmpty(v) Then sell = MMF移管_数値(v, "売付数量")
            If (buy > 0#) = (sell > 0#) Then GoTo Invalid
            expected = qty + buy - sell
            For c = 20 To 22
                If Not ws.Cells(r, c).HasFormula Then GoTo Invalid
            Next c
            qty = MMF移管_数値(ws.Cells(r, "T").Value2, "残高数量")
            fx = MMF移管_数値(ws.Cells(r, "U").Value2, "外貨残高")
            yen = MMF移管_数値(ws.Cells(r, "V").Value2, "円貨残高")
            If Abs(qty - expected) > Application.Max(0.0000001, Abs(expected) * 0.000000000001) Then GoTo Invalid
            If qty = 0# And (fx <> 0# Or yen <> 0#) Then GoTo Invalid
            If qty > 0# And (fx <= 0# Or yen <= 0#) Then GoTo Invalid
        End If
    Next r
    MMF移管_最新残高 = Array(qty, fx, yen)
    Exit Function
Invalid:
    Err.Raise vbObjectError + 983, , ws.Name & "!" & r & "：残高・日付・計算式または未対応取引を確認してください。"
End Function

' 翌年繰越候補の取得。既存計算の簿価をそのまま使用し、税務丸めを変更しない。
' 期末以降の取引がある場合、最新版を過年度末残高に流用しない。
Public Function MMF繰越_口座残高(ByVal ws As Worksheet, ByVal closingDay As Double, ByRef lastDate As Double) As Variant
    Dim state As Variant, ccy As String
    If MMF銘柄_口座種別(ws) = "" Then Err.Raise vbObjectError + 988, , "登録口座ではありません。"
    If closingDay < 61# Or closingDay > 2958465# Or closingDay <> Fix(closingDay) Then Err.Raise vbObjectError + 988, , "基準日が不正です。"
    If Month(CDate(closingDay)) <> 12 Or Day(CDate(closingDay)) <> 31 Then Err.Raise vbObjectError + 988, , "年末基準日が必要です。"
    state = MMF移管_最新残高(ws, lastDate)
    If MMF銘柄_無取引基準日(ws) > 0# Then
        If MMF銘柄_無取引基準日(ws) <> closingDay Then Err.Raise vbObjectError + 988, , "無取引銘柄は前年末当日の原本残高が必要です。"
    End If
    If lastDate > closingDay Then Err.Raise vbObjectError + 988, , "基準日より後の取引があります。過年度末残高への流用を中止しました。"
    ccy = CStr(ws.Range("F3").Value2)
    If Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 988, , "通貨コードが不正です。"
    If ccy = "JPY" And state(1) <> state(2) Then Err.Raise vbObjectError + 988, , "円建ての簿価が不一致です。"
    MMF繰越_口座残高 = state
End Function

Public Sub MMF移管_試算表示()
    Dim ix As Worksheet, spec As Worksheet, gen As Worksheet, out As Worksheet
    Dim r As Long, c As Long, ds As Double, dg As Double, day As Double
    Dim s As Variant, g As Variant, v As Variant, result As Variant, afterS As Variant, afterG As Variant, est As Variant
    Dim q As Double, fx As Double, yen As Double, evidence As String, label As String, ccy As String
    Dim oldEvents As Boolean, captured As Boolean, created As Boolean, oldAlerts As Boolean, message As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    If Not (ActiveSheet Is ix) Then GoTo SelectRow
    If TypeName(Selection) <> "Range" Then GoTo SelectRow
    r = ActiveCell.Row
    If r < 5 Or r > 204 Then GoTo SelectRow
    If Len(CStr(ix.Cells(r, 4).Value2)) = 0 Or Len(CStr(ix.Cells(r, 5).Value2)) = 0 Then GoTo SelectRow
    Set gen = ThisWorkbook.Worksheets(CStr(ix.Cells(r, 4).Value2))
    Set spec = ThisWorkbook.Worksheets(CStr(ix.Cells(r, 5).Value2))
    If MMF銘柄_口座種別(gen) <> "一般口座" Or MMF銘柄_口座種別(spec) <> "特定口座" Then GoTo SelectRow
    If MMF銘柄_関連名("一般口座", spec) <> gen.Name Then GoTo SelectRow
    label = CStr(spec.Range("B3").Value2): ccy = CStr(spec.Range("F3").Value2)
    If label = "" Or ccy = "" Or label <> CStr(gen.Range("B3").Value2) Or ccy <> CStr(gen.Range("F3").Value2) Then GoTo SelectRow
    If MsgBox("対象：" & label & vbCrLf & _
        "同一名義・同一金融機関の特定口座から一般口座への実際の払出しで、" & vbCrLf & _
        "取得価額引継ぎを証券会社の資料で確認でき、移管費用がない場合のみ対象です。" & vbCrLf & _
        "一般→特定、NISA、他社、贈与、分割、単なる売買は対象外です。" & vbCrLf & _
        "試算のみ行いますか？", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    s = MMF移管_最新残高(spec, ds)
    g = MMF移管_最新残高(gen, dg)
    If s(0) <= 0# Then Err.Raise vbObjectError + 984, , "特定口座に残高がありません。"
    v = Application.InputBox("払出日（例：2026/11/30）。両口座の最終取引日の翌日以降に限ります。", "移管試算", Type:=2)
    If VarType(v) = vbBoolean Then Exit Sub
    If Not IsDate(v) Then Err.Raise vbObjectError + 984, , "払出日が不正です。"
    day = CDbl(CDate(v))
    If day <> Fix(day) Or day < 61# Or day <= Application.Max(ds, dg) Then _
        Err.Raise vbObjectError + 984, , "履歴途中・同日の移管は未対応です。"
    v = Application.InputBox("移管数量（特定口座残高：" & s(0) & "）", "移管試算", Type:=1)
    If VarType(v) = vbBoolean Then Exit Sub
    q = CDbl(v)
    v = Application.InputBox("引き継ぐ外貨取得費（" & ccy & "）。証券会社資料の確認額を入力。", "移管試算", Type:=1)
    If VarType(v) = vbBoolean Then Exit Sub
    fx = CDbl(v)
    v = Application.InputBox("引き継ぐ円貨取得費（円）。証券会社資料の確認額を入力。", "移管試算", Type:=1)
    If VarType(v) = vbBoolean Then Exit Sub
    yen = CDbl(v)
    If ccy = "JPY" And fx <> yen Then Err.Raise vbObjectError + 984, , "円建ての外貨欄と円貨額が一致しません。"
    v = Application.InputBox("払出資料名・日付・番号等（根拠を記録）", "移管試算", Type:=2)
    If VarType(v) = vbBoolean Then Exit Sub
    evidence = Trim$(CStr(v))
    If evidence = "" Then Err.Raise vbObjectError + 984, , "根拠資料の記載が必要です。"
    result = MMF移管_試算本体(s, g, q, fx, yen)
    afterS = result(0): afterG = result(1): est = result(2)
    On Error Resume Next
    Set out = ThisWorkbook.Worksheets(PREVIEW_NAME)
    On Error GoTo Failed
    If Not out Is Nothing Then
        If CStr(out.Range("A1").Value2) <> PREVIEW_TITLE Then Err.Raise vbObjectError + 984, , "既存シートを上書きしません。"
        If MsgBox("前回の試算を置き換えますか？ 取引台帳は変更しません。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    End If
    oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts
    captured = True
    Application.EnableEvents = False
    If out Is Nothing Then
        Set out = ThisWorkbook.Worksheets.Add(After:=ix)
        created = True
        out.Name = PREVIEW_NAME
    End If
    With out
        .Cells.Clear
        .Range("A1").Value2 = PREVIEW_TITLE
        .Range("A2").Value2 = "銘柄：" & label & "／" & ccy
        .Range("A3").Value2 = "特定口座 → 一般口座（同一名義・同一金融機関、費用なし）"
        .Range("A4").Value2 = "資料：" & evidence
        .Range("A5").Value2 = "払出日"
        .Range("B5").Value2 = day
        .Range("B5").NumberFormat = "yyyy/mm/dd"
        .Range("A7:D7").Value = Array("項目", "数量", "外貨取得費", "円貨取得費")
        .Range("A8").Value2 = "特定・移管前"
        .Range("B8:D8").Value = s
        .Range("A9").Value2 = "一般・移管前"
        .Range("B9:D9").Value = g
        .Range("A10").Value2 = "移管額（資料確認値）"
        .Range("B10:D10").Value = Array(q, fx, yen)
        .Range("A11").Value2 = "特定・移管後"
        .Range("B11:D11").Value = afterS
        .Range("A12").Value2 = "一般・移管後"
        .Range("B12:D12").Value = afterG
        .Range("A13").Value2 = "合計・移管前"
        .Range("A14").Value2 = "合計・移管後"
        .Range("A15").Value2 = "差額（後－前）"
        For c = 2 To 4
            .Cells(13, c).Value2 = CDbl(s(c - 2)) + CDbl(g(c - 2))
            .Cells(14, c).Value2 = CDbl(afterS(c - 2)) + CDbl(afterG(c - 2))
            .Cells(15, c).Value2 = CDbl(.Cells(14, c).Value2) - CDbl(.Cells(13, c).Value2)
        Next c
        .Range("A17").Value2 = "参考：比例取得費（丸め前）"
        .Range("B17:D17").Value = est
        .Range("A18").Value2 = "資料確認値－比例参考値"
        .Range("B18:D18").Value = Array(0#, fx - CDbl(est(1)), yen - CDbl(est(2)))
        .Range("A20").Value2 = "売却代金・譲渡損益は計上しません。台帳未反映の参考資料です。"
        .Range("A21").Value2 = "実際の払出し・取得費は証券会社の資料と照合してください。履歴途中・同日・費用ありは未対応。"
        .Range("A1:D1").Interior.Color = RGB(159, 39, 33)
        .Range("A1:D1").Font.Color = vbWhite
        .Range("A1:D1").Font.Bold = True
        .Range("A7:D7").Interior.Color = RGB(31, 70, 95)
        .Range("A7:D7").Font.Color = vbWhite
        .Range("A13:D15").Interior.Color = RGB(238, 247, 251)
        .Columns("A").ColumnWidth = 39
        .Columns("B:D").ColumnWidth = 22
        .Range("B8:D18").NumberFormat = "#,##0.########"
        .PageSetup.PrintArea = "$A$1:$D$21"
        .PageSetup.Orientation = xlLandscape
        .PageSetup.PaperSize = xlPaperA4
        .PageSetup.Zoom = False
        .PageSetup.FitToPagesWide = 1
        .PageSetup.FitToPagesTall = 1
        .Activate
    End With
    message = "試算を表示しました。一般・特定口座の実台帳と確定まとめは変更していません。"
    GoTo Finish
SelectRow:
    MsgBox "銘柄一覧の計算済み銘柄行を選択してから移管試算を押してください。", vbExclamation
    Exit Sub
Failed:
    message = "移管試算を中止しました：" & Err.Description
    If created Then
        On Error Resume Next
        Application.DisplayAlerts = False
        out.Delete
        On Error GoTo 0
    End If
Finish:
    On Error Resume Next
    If captured Then
        Application.EnableEvents = oldEvents
        Application.DisplayAlerts = oldAlerts
    End If
    On Error GoTo 0
    If message <> "" Then MsgBox message, vbInformation
End Sub

' 既知の特殊区分の明記は注意停止にのみ使う。売買の数量判定は変更しない。
Public Function MMF移管_要別処理(ByVal label As Variant) As Boolean
    Dim kind As String
    If IsError(label) Or IsNull(label) Then Exit Function
    kind = Trim$(Replace(CStr(label), "　", " "))
    Select Case kind
        Case "移管", "移管入庫", "移管出庫", "移管入", "移管出", "口座移管", "口座振替", _
             "払出", "払出し", "払い出し", "振替", "分割", "株式分割", "併合", "株式併合", _
             "特定→一般", "一般→特定", "特定口座→一般口座", "一般口座→特定口座", _
             "NISA移管", "贈与", "相続"
            MMF移管_要別処理 = True
    End Select
End Function

Public Function MMF移管_未対応行(ByVal ws As Worksheet) As Long
    Dim r As Long, lastRow As Long
    If MMF銘柄_口座種別(ws) = "" Then Exit Function
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    For r = 12 To Application.Min(5011, lastRow)
        If MMF移管_要別処理(ws.Cells(r, "B").Value2) Then
            MMF移管_未対応行 = r
            Exit Function
        End If
    Next r
End Function


' 実台帳の最新残高を起点とする専用入力・独立試算。通常台帳の登録は未実装。
Private Sub MMF移管_登録口座取得(ByVal code As String, ByRef spec As Worksheet, ByRef gen As Worksheet, ByRef label As String, ByRef ccy As String)
    Dim ix As Worksheet, r As Long, hits As Long
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    If code = "" Then Err.Raise vbObjectError + 994, , "銘柄コードがありません。"
    For r = 5 To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        If CStr(ix.Cells(r, 1).Value2) = code Then
            hits = hits + 1
            Set gen = ThisWorkbook.Worksheets(CStr(ix.Cells(r, 4).Value2))
            Set spec = ThisWorkbook.Worksheets(CStr(ix.Cells(r, 5).Value2))
            label = CStr(ix.Cells(r, 2).Value2): ccy = CStr(ix.Cells(r, 3).Value2)
        End If
    Next r
    If hits <> 1 Or gen Is Nothing Or spec Is Nothing Then Err.Raise vbObjectError + 994, , "登録銘柄が一意ではありません。"
    If MMF銘柄_口座種別(gen) <> "一般口座" Or MMF銘柄_口座種別(spec) <> "特定口座" Then Err.Raise vbObjectError + 994, , "口座の登録が不正です。"
    If MMF銘柄_関連名("一般口座", spec) <> gen.Name Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 994, , "銘柄の関連付けが不正です。"
End Sub

Private Function MMF移管_時系列基準(ByVal spec As Worksheet, ByVal gen As Worksheet, ByRef s As Variant, ByRef g As Variant) As Double
    Dim ds As Double, dg As Double
    Call MMF銘柄_移管開始照合
    s = MMF移管_最新残高(spec, ds)
    g = MMF移管_最新残高(gen, dg)
    MMF移管_時系列基準 = Application.Max(ds, dg, MMF銘柄_無取引基準日(spec), MMF銘柄_無取引基準日(gen))
End Function

Public Sub MMF移管_時系列入力作成()
    Dim ix As Worksheet, spec As Worksheet, gen As Worksheet, out As Worksheet
    Dim code As String, label As String, ccy As String, baseline As Double, s As Variant, g As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, msg As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    If Not (ActiveSheet Is ix) Then Err.Raise vbObjectError + 994, , "銘柄一覧で銘柄行を選択してください。"
    If ActiveCell.Row < 5 Or ActiveCell.Row > 204 Then Err.Raise vbObjectError + 994, , "銘柄行を選択してください。"
    code = CStr(ix.Cells(ActiveCell.Row, 1).Value2)
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    baseline = MMF移管_時系列基準(spec, gen, s, g)
    On Error Resume Next
    Set out = ThisWorkbook.Worksheets("移管売買入力")
    On Error GoTo Failed
    If Not out Is Nothing Then
        Set out = Nothing
        Err.Raise vbObjectError + 994, , "既存入力表を上書きしません。"
    End If
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set out = ThisWorkbook.Worksheets.Add(After:=ix)
    out.Name = "移管売買入力"
    With out
        .Range("A1").Value2 = "移管・売買時系列入力（未反映・申告資料不可）"
        .Range("A2").Value2 = "銘柄コード": .Range("B2").Value2 = "'" & code
        .Range("A3").Value2 = "銘柄名": .Range("B3").Value2 = "'" & label
        .Range("A4").Value2 = "通貨": .Range("B4").Value2 = ccy
        .Range("A5").Value2 = "開始基準日": .Range("B5").Value2 = baseline
        .Range("B5").NumberFormat = "yyyy/mm/dd"
        .Range("A6:D6").Value = Array("開始残高", "数量", "外貨取得費", "円貨取得費")
        .Range("A7").Value2 = "特定口座": .Range("B7:D7").Value = s
        .Range("A8").Value2 = "一般口座": .Range("B8:D8").Value = g
        .Range("A9").Value2 = "基準日より後の取引のみ。日付・同日順に入力。移管は特定→一般、資料確認済み、費用なしに限定。"
        .Range("A10:I10").Value = Array("日付", "同日順序", "取引種別", "口座", "数量", "外貨額", "円貨額", "確認資料・明細番号", "確認")
        .Cells.Locked = True
        .Range("A11:I510").Locked = False
        .Range("A11:I510").Interior.Color = RGB(255, 244, 202)
        .Range("A11:A510").NumberFormat = "yyyy/mm/dd"
        .Range("H11:H510").NumberFormat = "@"
        .Range("C11:C510").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="買付,売付,移管"
        .Range("D11:D510").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="一般口座,特定口座"
        .Range("I11:I510").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="確認済"
        .Columns("A:I").ColumnWidth = 19
        .Columns("H").ColumnWidth = 38
        .Range("A10:I10").Interior.Color = RGB(31, 70, 95)
        .Range("A10:I10").Font.Color = vbWhite
        .Protect Password:="1234"
        .Activate
    End With
    msg = "入力表を作成しました。各行を確認後、銘柄一覧の「移管後の連続試算」を実行してください。"
    GoTo Finish
Failed:
    msg = "移管入力表の作成中止：" & Err.Description
    If captured Then
        On Error Resume Next
        Application.DisplayAlerts = False
        If Not out Is Nothing Then out.Delete
    End If
Finish:
    On Error Resume Next
    If captured Then
        Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    End If
    On Error GoTo 0
    MsgBox msg, vbInformation
End Sub

' 入力表の行を厳密に確認してエンジン用イベントへ変換する。
Private Function MMF移管_入力イベント(ByVal inputWs As Worksheet, ByVal baseline As Double) As Collection
    Dim ev As New Collection, r As Long, c As Long, last As Long, day As Double, seq As Double
    Dim kind As String, acct As String, evidence As String, q As Double, fx As Double, yen As Double
    Dim hasTransfer As Boolean, seen As Object, key As String
    Set seen = CreateObject("Scripting.Dictionary")
    last = 10
    For c = 1 To 9
        last = Application.Max(last, inputWs.Cells(inputWs.Rows.Count, c).End(xlUp).Row)
    Next c
    If last < 11 Or last > 510 Then Err.Raise vbObjectError + 994, , "入力件数が不正です。"
    For r = 11 To last
        For c = 1 To 9
            If inputWs.Cells(r, c).HasFormula Or IsError(inputWs.Cells(r, c).Value2) Then Err.Raise vbObjectError + 994, , "入力数式・エラーは使用できません。"
        Next c
        day = MMF移管_数値(inputWs.Cells(r, 1).Value2, "日付")
        seq = MMF移管_数値(inputWs.Cells(r, 2).Value2, "同日順序")
        If day <= baseline Then Err.Raise vbObjectError + 994, , "開始基準日以前の取引は対象外です。"
        acct = CStr(inputWs.Cells(r, 4).Value2)
        evidence = Trim$(CStr(inputWs.Cells(r, 8).Value2))
        If evidence = "" Or CStr(inputWs.Cells(r, 9).Value2) <> "確認済" Then Err.Raise vbObjectError + 994, , "資料・金額・順序の確認が必要です。"
        q = MMF移管_数値(inputWs.Cells(r, 5).Value2, "数量")
        fx = MMF移管_数値(inputWs.Cells(r, 6).Value2, "外貨額")
        yen = MMF移管_数値(inputWs.Cells(r, 7).Value2, "円貨額")
        Select Case CStr(inputWs.Cells(r, 3).Value2)
            Case "買付": kind = "BUY"
            Case "売付": kind = "SELL"
            Case "移管"
                kind = "TRANSFER": hasTransfer = True
                If acct <> "特定口座" Then Err.Raise vbObjectError + 994, , "移管元は特定口座に限ります。"
                key = CStr(day) & Chr$(30) & CStr(q) & Chr$(30) & CStr(fx) & Chr$(30) & CStr(yen) & Chr$(30) & evidence
                If seen.Exists(key) Then Err.Raise vbObjectError + 994, , "同一移管の重複候補があります。"
                seen.Add key, True
            Case Else: Err.Raise vbObjectError + 994, , "未対応取引です。"
        End Select
        ev.Add Array(day, seq, kind, acct, q, fx, yen, evidence)
    Next r
    If Not hasTransfer Then Err.Raise vbObjectError + 994, , "移管イベントがありません。通常売買は従来の取込を使用してください。"
    Set MMF移管_入力イベント = ev
End Function

Public Sub MMF移管_時系列入力試算()
    Dim inputWs As Worksheet, out As Worksheet, spec As Worksheet, gen As Worksheet
    Dim code As String, label As String, ccy As String, msg As String, baseline As Double
    Dim s As Variant, g As Variant, rec As Variant, a As Variant, b As Variant, item As Variant
    Dim ev As Collection, result As Collection, r As Long, c As Long, i As Long, data() As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    Set inputWs = ThisWorkbook.Worksheets("移管売買入力")
    If Not inputWs.ProtectContents Or CStr(inputWs.Range("A1").Value2) <> "移管・売買時系列入力（未反映・申告資料不可）" Then Err.Raise vbObjectError + 994, , "保護済み専用入力表が必要です。"
    If MsgBox("各移管は同一名義・同一金融機関の特定→一般で、取得費引継額を資料で確認済み、費用なしですか？売買の金額・同日順序も確認済みの場合だけ試算します。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    code = CStr(inputWs.Range("B2").Value2)
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    baseline = MMF移管_時系列基準(spec, gen, s, g)
    For r = 2 To 5
        If inputWs.Cells(r, 2).HasFormula Or Not inputWs.Cells(r, 2).Locked Then Err.Raise vbObjectError + 994, , "開始証跡の保護が不正です。"
    Next r
    If CStr(inputWs.Range("B3").Value2) <> label Or CStr(inputWs.Range("B4").Value2) <> ccy Or MMF移管_数値(inputWs.Range("B5").Value2, "基準日") <> baseline Then Err.Raise vbObjectError + 994, , "開始情報が変化しました。入力表を再作成してください。"
    For c = 2 To 4
        For r = 7 To 8
            If inputWs.Cells(r, c).HasFormula Or Not inputWs.Cells(r, c).Locked Then Err.Raise vbObjectError + 994, , "開始残高の保護が不正です。"
        Next r
        If MMF移管_数値(inputWs.Cells(7, c).Value2, "特定開始残高") <> CDbl(s(c - 2)) Or MMF移管_数値(inputWs.Cells(8, c).Value2, "一般開始残高") <> CDbl(g(c - 2)) Then Err.Raise vbObjectError + 994, , "開始残高が変化しました。"
    Next c
    Set ev = MMF移管_入力イベント(inputWs, baseline)
    Set result = MMF移管_時系列試算(s, g, ev, ccy)
    On Error Resume Next
    Set out = ThisWorkbook.Worksheets("移管売買連続試算")
    On Error GoTo Failed
    If Not out Is Nothing Then
        Set out = Nothing
        Err.Raise vbObjectError + 994, , "既存試算結果を上書きしません。"
    End If
    ReDim data(1 To result.Count, 1 To 16)
    i = 0
    For Each rec In result
        i = i + 1: a = rec(4): b = rec(5): item = ev(i)
        data(i, 1) = rec(0): data(i, 2) = rec(1): data(i, 3) = rec(2): data(i, 4) = rec(3)
        For c = 0 To 2
            data(i, 5 + c) = a(c): data(i, 8 + c) = b(c)
        Next c
        data(i, 11) = rec(8): data(i, 12) = rec(6): data(i, 13) = rec(7)
        data(i, 14) = CDbl(a(0)) + CDbl(b(0)): data(i, 15) = CDbl(a(2)) + CDbl(b(2))
        data(i, 16) = "'" & CStr(item(7))
    Next rec
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set out = ThisWorkbook.Worksheets.Add(After:=inputWs)
    out.Name = "移管売買連続試算"
    With out
        .Range("A1").Value2 = "移管・売買連続試算（未反映・申告資料不可）"
        .Range("A2").Value2 = "銘柄：" & label & "／" & ccy
        .Range("A3").Value2 = "売買は丸め前の参考値。移管損益は空欄。正式台帳・履歴・まとめには未反映。"
        .Range("A5:P5").Value = Array("日付", "同日順序", "種別", "口座", "特定数量", "特定外貨簿価", "特定円貨簿価", "一般数量", "一般外貨簿価", "一般円貨簿価", "一般取得単価（円）", "外貨譲渡損益", "円貨譲渡損益", "合計数量", "合計円貨簿価", "確認資料")
        .Range("A6").Resize(result.Count, 16).Value2 = data
        .Range("A6:A" & 5 + result.Count).NumberFormat = "yyyy/mm/dd"
        .Range("E6:O" & 5 + result.Count).NumberFormat = "#,##0.########"
        .Columns("A:P").ColumnWidth = 19
        .Columns("P").ColumnWidth = 38
        .Range("A5:P5").Interior.Color = RGB(31, 70, 95)
        .Range("A5:P5").Font.Color = vbWhite
        .Protect Password:="1234"
        .Activate
    End With
    msg = "連続試算を作成しました。正式台帳は変更していません。"
    GoTo Finish
Failed:
    msg = "連続試算中止：" & Err.Description
    If captured Then
        On Error Resume Next
        Application.DisplayAlerts = False
        If Not out Is Nothing Then out.Delete
    End If
Finish:
    On Error Resume Next
    If captured Then
        Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    End If
    On Error GoTo 0
    MsgBox msg, vbInformation
End Sub

' 時系列試算エンジン。シートには書き込まない。正式な税務丸めは未実装。
' events の各項目: Array(日付, 同日順序, 種別, 口座, 数量, 外貨額, 円貨額, 確認根拠)
' BUY/SELL: 費用反映済み実額。TRANSFER: 特定→一般の資料確認済み引継簿価、費用なし。
' 呼出側は同日順序と移管の適用条件を資料で確認すること。推定や自動整列はしない。
Public Function MMF移管_時系列試算(ByVal specific As Variant, ByVal general As Variant, _
                                 ByVal events As Collection, ByVal currencyCode As String) As Collection
    Dim snapshots As New Collection, ev As Variant, s As Variant, g As Variant, state As Variant, moved As Variant
    Dim day As Double, seq As Double, prevDay As Double, prevSeq As Double
    Dim q As Double, fx As Double, yen As Double, removedFX As Double, removedJPY As Double
    Dim profitFX As Variant, profitJPY As Variant, generalUnit As Variant
    Dim kind As String, account As String, i As Long

    If events Is Nothing Then GoTo Invalid
    If Not currencyCode Like "[A-Z][A-Z][A-Z]" Or currencyCode <> UCase$(currencyCode) Then GoTo Invalid
    s = MMF移管_試算残高検証(specific, currencyCode)
    g = MMF移管_試算残高検証(general, currencyCode)
    For Each ev In events
        i = i + 1
        If Not IsArray(ev) Then GoTo Invalid
        If LBound(ev) <> 0 Or UBound(ev) <> 7 Then GoTo Invalid
        day = MMF移管_数値(ev(0), "日付")
        seq = MMF移管_数値(ev(1), "同日順序")
        If day < 61# Or day > 2958465# Or day <> Fix(day) Then GoTo Invalid
        If seq <= 0# Or seq <> Fix(seq) Then GoTo Invalid
        If day < prevDay Or (day = prevDay And seq <= prevSeq) Then GoTo Invalid
        prevDay = day: prevSeq = seq
        kind = CStr(ev(2)): account = CStr(ev(3))
        q = MMF移管_数値(ev(4), "数量")
        fx = MMF移管_数値(ev(5), "外貨額")
        yen = MMF移管_数値(ev(6), "円貨額")
        If q <= 0# Or Len(Trim$(CStr(ev(7)))) = 0 Then GoTo Invalid
        If currencyCode = "JPY" And fx <> yen Then GoTo Invalid
        profitFX = Empty: profitJPY = Empty

        If kind = "TRANSFER" Then
            If account <> "特定口座" Then GoTo Invalid
            moved = MMF移管_試算本体(s, g, q, fx, yen)
            s = moved(0): g = moved(1)
        Else
            Select Case account
                Case "一般口座": state = g
                Case "特定口座": state = s
                Case Else: GoTo Invalid
            End Select
            Select Case kind
                Case "BUY"
                    If fx <= 0# Or yen <= 0# Then GoTo Invalid
                    state = Array(CDbl(state(0)) + q, CDbl(state(1)) + fx, CDbl(state(2)) + yen)
                Case "SELL"
                    If q > CDbl(state(0)) Then GoTo Invalid
                    If q = CDbl(state(0)) Then
                        removedFX = CDbl(state(1)): removedJPY = CDbl(state(2))
                        state = Array(0#, 0#, 0#)
                    Else
                        ' 丸め前の参考値。税務上の端数処理は確定しない。
                        removedFX = CDbl(state(1)) * (q / CDbl(state(0)))
                        removedJPY = CDbl(state(2)) * (q / CDbl(state(0)))
                        state = Array(CDbl(state(0)) - q, CDbl(state(1)) - removedFX, CDbl(state(2)) - removedJPY)
                    End If
                    profitFX = fx - removedFX
                    profitJPY = yen - removedJPY
                Case Else: GoTo Invalid
            End Select
            If account = "一般口座" Then g = state Else s = state
        End If
        s = MMF移管_試算残高検証(s, currencyCode)
        g = MMF移管_試算残高検証(g, currencyCode)
        generalUnit = Empty
        If CDbl(g(0)) > 0# Then generalUnit = CDbl(g(2)) / CDbl(g(0))
        ' 日付、同日順、種別、口座、両口座残高、売却損益参考値、一般単価。
        snapshots.Add Array(day, seq, kind, account, s, g, profitFX, profitJPY, generalUnit)
    Next ev
    Set MMF移管_時系列試算 = snapshots
    Exit Function
Invalid:
    Err.Raise vbObjectError + 985, , "時系列試算を中止しました。確認済みイベント・順序・残高を確認してください。イベント番号：" & i
End Function

Private Function MMF移管_試算残高検証(ByVal balance As Variant, ByVal currencyCode As String) As Variant
    Dim q As Double, fx As Double, yen As Double
    If Not IsArray(balance) Then GoTo Invalid
    If LBound(balance) <> 0 Or UBound(balance) <> 2 Then GoTo Invalid
    q = MMF移管_数値(balance(0), "残高数量")
    fx = MMF移管_数値(balance(1), "外貨簿価")
    yen = MMF移管_数値(balance(2), "円貨簿価")
    If q = 0# And (fx <> 0# Or yen <> 0#) Then GoTo Invalid
    If q > 0# And (fx <= 0# Or yen <= 0#) Then GoTo Invalid
    If currencyCode = "JPY" And fx <> yen Then GoTo Invalid
    MMF移管_試算残高検証 = Array(q, fx, yen)
    Exit Function
Invalid:
    Err.Raise vbObjectError + 986, , "時系列試算の口座残高が不整合です。"
End Function

' Windows Excel から Application.Run で呼べる合成データ試験。実データ不要。
Public Function MMF移管_時系列自己試験() As String
    Dim ev As New Collection, result As Collection, rec As Variant, s As Variant, g As Variant
    ev.Add Array(45000#, 1#, "BUY", "特定口座", 100#, 100#, 10000#, "synthetic")
    ev.Add Array(45001#, 1#, "TRANSFER", "特定口座", 40#, 40#, 4000#, "synthetic")
    ev.Add Array(45001#, 2#, "SELL", "一般口座", 10#, 12#, 1500#, "synthetic")
    ev.Add Array(45002#, 1#, "BUY", "一般口座", 10#, 12#, 1800#, "synthetic")
    Set result = MMF移管_時系列試算(Array(0#, 0#, 0#), Array(0#, 0#, 0#), ev, "USD")
    If result.Count <> 4 Then GoTo Failed
    rec = result(2)
    If Not IsEmpty(rec(6)) Or Not IsEmpty(rec(7)) Then GoTo Failed
    rec = result(3)
    If Abs(CDbl(rec(7)) - 500#) > 0.000001 Then GoTo Failed
    rec = result(4): s = rec(4): g = rec(5)
    If s(0) <> 60# Or s(2) <> 6000# Or g(0) <> 40# Then GoTo Failed
    If Abs(CDbl(g(2)) - 4800#) > 0.000001 Or Abs(CDbl(rec(8)) - 120#) > 0.000001 Then GoTo Failed
    ' 全量移管・全量売却では両口座の残高ゼロ、一般単価は空欄。
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "TRANSFER", "特定口座", 100#, 100#, 10000#, "synthetic")
    ev.Add Array(45000#, 2#, "SELL", "一般口座", 100#, 120#, 15000#, "synthetic")
    Set result = MMF移管_時系列試算(Array(100#, 100#, 10000#), Array(0#, 0#, 0#), ev, "USD")
    rec = result(1): s = rec(4)
    If s(0) <> 0# Or s(1) <> 0# Or s(2) <> 0# Then GoTo Failed
    If Not IsEmpty(rec(6)) Or Not IsEmpty(rec(7)) Then GoTo Failed
    rec = result(2): g = rec(5)
    If g(0) <> 0# Or g(1) <> 0# Or g(2) <> 0# Then GoTo Failed
    If Not IsEmpty(rec(8)) Or rec(7) <> 5000# Then GoTo Failed

    ' 特定口座だけの売買では一般口座の単価を変えない。
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "BUY", "特定口座", 100#, 100#, 10000#, "synthetic")
    Set result = MMF移管_時系列試算(Array(0#, 0#, 0#), Array(10#, 20#, 3000#), ev, "USD")
    rec = result(1)
    If rec(8) <> 300# Then GoTo Failed

    ' 異常系は期待するエラー番号まで照合する。
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "TRANSFER", "特定口座", 40#, 40#, 4000#, "synthetic")
    ev.Add Array(45000#, 1#, "SELL", "一般口座", 10#, 12#, 1500#, "synthetic")
    If Not MMF移管_試験拒否(ev, "USD", 985) Then GoTo Failed
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "TRANSFER", "一般口座", 40#, 40#, 4000#, "synthetic")
    If Not MMF移管_試験拒否(ev, "USD", 985) Then GoTo Failed
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "TRANSFER", "特定口座", 101#, 100#, 10000#, "synthetic")
    If Not MMF移管_試験拒否(ev, "USD", 982) Then GoTo Failed
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "TRANSFER", "特定口座", 40#, 40#, 4000#, "")
    If Not MMF移管_試験拒否(ev, "USD", 985) Then GoTo Failed
    Set ev = New Collection
    If Not MMF移管_試験拒否(ev, "123", 985) Then GoTo Failed
    MMF移管_時系列自己試験 = "PASS"
    Exit Function
Failed:
    Err.Raise vbObjectError + 987, , "時系列自己試験 FAIL"
End Function

Private Function MMF移管_試験拒否(ByVal ev As Collection, ByVal currencyCode As String, ByVal expectedError As Long) As Boolean
    Dim result As Collection
    On Error GoTo Rejected
    Set result = MMF移管_時系列試算(Array(100#, 100#, 10000#), Array(0#, 0#, 0#), ev, currencyCode)
    Exit Function
Rejected:
    MMF移管_試験拒否 = (Err.Number = vbObjectError + expectedError)
End Function
