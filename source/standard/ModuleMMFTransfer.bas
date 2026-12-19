Attribute VB_Name = "ModuleMMFTransfer"
Option Explicit

' 取得価額を引き継ぐ特定口座から一般口座への払出しを試算する。
' 通常売買に変換せず、原本・取引行・確定済みまとめ表へ一切書き込まない。
' 証券会社の払出し資料の取得費を使用。費用・NISA・他社・異名義等は対象外。
Private Const INDEX_NAME As String = "銘柄一覧"
Private Const PREVIEW_NAME As String = "移管試算"
Private Const PREVIEW_TITLE As String = "移管試算（未反映・申告資料不可）"
Private Const JOURNAL_NAME As String = "移管履歴候補"
Private Const INTEGRATED_GENERAL As String = "統合一般口座台帳"
Private Const INTEGRATED_SPECIFIC As String = "統合特定口座台帳"
Private Const INTEGRATED_ACCOUNT_TITLE As String = "統合口座台帳（申告資料不可）"
Private Const INTEGRATED_ACCOUNT_SCHEMA As String = "口座台帳 v1"
Private Const SCOPES_NAME As String = "移管対象管理"
Private Const SCOPES_TITLE As String = "保護済み移管対象 v1"
Private Const SOURCE_RECEIPT_HEADER As String = "原本受渡日（保護）"
Private Const SAVED_RECEIPT_HEADER As String = "追加原本受渡日"
Private Const INTEGRATED_ACCOUNT_NOTE As String = "統合済み履歴を表示。移管・追加は銘柄一覧から実行してください。"
Private Const JOURNAL_TITLE As String = "移管履歴候補 v1（通常台帳未反映・申告不可）"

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
    Call MMF移管_通常処理停止(gen)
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
             "NISA移管", "贈与", "相続", "元本払戻金", "特別分配金", _
             "元本払戻金（特別分配金）", "元本払戻金(特別分配金)"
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
    Call MMF移管_選択銘柄保管確認(code)
    If MMF移管_履歴候補あり(True) Then Err.Raise vbObjectError + 994, , "現在の移管対象を確認し、「移管対象を切替」を使用してください。"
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

Public Sub MMF移管_追加入力作成()
    Dim ix As Worksheet, spec As Worksheet, gen As Worksheet, out As Worksheet
    Dim code As String, label As String, ccy As String, baseline As Double, s As Variant, g As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, msg As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    Dim state As Variant
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    state = MMF移管_統合残高候補()
    Call MMF移管_選択行確認(CStr(state(0)))
    code = CStr(state(0)): label = CStr(state(1)): ccy = CStr(state(2))
    baseline = CDbl(state(4)): s = state(5): g = state(6)
    On Error Resume Next
    Set out = ThisWorkbook.Worksheets("移管後追加入力")
    On Error GoTo Failed
    If Not out Is Nothing Then
        Set out = Nothing
        Err.Raise vbObjectError + 994, , "既存入力表を上書きしません。"
    End If
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set out = ThisWorkbook.Worksheets.Add(After:=ix)
    out.Name = "移管後追加入力"
    With out
        .Range("A1").Value2 = "移管後追加入力（未反映・申告資料不可）"
        .Range("A2").Value2 = "銘柄コード": .Range("B2").Value2 = "'" & code
        .Range("A3").Value2 = "銘柄名": .Range("B3").Value2 = "'" & label
        .Range("A4").Value2 = "通貨": .Range("B4").Value2 = ccy
        .Range("A5").Value2 = "開始基準日": .Range("B5").Value2 = baseline
        .Range("B5").NumberFormat = "yyyy/mm/dd"
        .Range("A6:D6").Value = Array("開始残高", "数量", "外貨取得費", "円貨取得費")
        .Range("A7").Value2 = "特定口座": .Range("B7:D7").Value = s
        .Range("A8").Value2 = "一般口座": .Range("B8:D8").Value = g
        .Range("A9").Value2 = "日付・同日順に入力。同額取引は全行に証券会社の異なる約定IDを入力（推定・自作禁止）。"
        .Range("A10:I10").Value = Array("日付", "同日順序", "取引種別", "口座", "数量", "外貨額", "円貨額", "確認資料・明細番号", "確認")
        .Range("J10").Value2 = "約定ID（任意）"
        .Range("K10").Value2 = SOURCE_RECEIPT_HEADER
        .Range("K11:K510").NumberFormat = "yyyy/mm/dd"
        .Columns("K").ColumnWidth = 21
        .Cells.Locked = True
        .Range("A11:I510").Locked = False
        .Range("J11:J510").Locked = False
        .Range("J11:J510").Interior.Color = RGB(255, 244, 202)
        .Range("J11:J510").NumberFormat = "@"
        .Columns("J").ColumnWidth = 26
        .Range("A11:I510").Interior.Color = RGB(255, 244, 202)
        .Range("A11:A510").NumberFormat = "yyyy/mm/dd"
        .Range("H11:H510").NumberFormat = "@"
        .Range("C11:C510").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="買付,売付"
        .Range("D11:D510").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="一般口座,特定口座"
        .Range("I11:I510").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="確認済"
        .Columns("A:I").ColumnWidth = 19
        .Columns("H").ColumnWidth = 38
        .Range("A10:K10").Interior.Color = RGB(31, 70, 95)
        .Range("A10:K10").Font.Color = vbWhite
        .Protect Password:="1234"
        .Activate
    End With
    msg = "追加入力表を作成しました。確認済み売買を入力してください。"
    GoTo Finish
Failed:
    msg = "追加入力表の作成中止：" & Err.Description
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
Private Function MMF移管_入力イベント(ByVal inputWs As Worksheet, ByVal baseline As Double, _
        Optional ByVal requireTransfer As Boolean = True, Optional ByVal approvedRows As Long = -1) As Collection
    Dim ev As New Collection, r As Long, c As Long, last As Long, day As Double, seq As Double
    Dim kind As String, acct As String, evidence As String, q As Double, fx As Double, yen As Double
    Dim hasTransfer As Boolean, seen As Object, key As String
    Dim inputCols As Long, tradeId As String
    Set seen = CreateObject("Scripting.Dictionary")
    inputCols = 9
    If Not requireTransfer Then inputCols = 11
    last = 10
    For c = 1 To inputCols
        last = Application.Max(last, inputWs.Cells(inputWs.Rows.Count, c).End(xlUp).Row)
    Next c
    If last > 510 Then Err.Raise vbObjectError + 994, , "入力件数が不正です。"
    If approvedRows >= 0 Then
        If requireTransfer Or approvedRows > last - 10 Then Err.Raise vbObjectError + 994, , "保存済みの入力件数が不正です。"
        last = 10 + approvedRows
    ElseIf last < 11 And requireTransfer Then
        Err.Raise vbObjectError + 994, , "入力件数が不正です。"
    End If
    For r = 11 To last
        For c = 1 To inputCols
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
        If requireTransfer Then
            ev.Add Array(day, seq, kind, acct, q, fx, yen, evidence)
        Else
            tradeId = MMF移管_約定ID(inputWs.Cells(r, 10).Value2)
            ev.Add Array(day, seq, kind, acct, q, fx, yen, evidence, tradeId)
        End If
    Next r
    If requireTransfer And Not hasTransfer Then Err.Raise vbObjectError + 994, , "移管イベントがありません。通常売買は従来の取込を使用してください。"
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
    Call MMF移管_選択行確認(CStr(inputWs.Range("B2").Value2))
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


' 履歴候補がある間は旧方式で申告・更新を進めない。
Public Function MMF移管_履歴候補あり(Optional ByVal activeOnly As Boolean = False) As Boolean
    Dim ws As Worksheet, prefix As String
    For Each ws In ThisWorkbook.Worksheets
        prefix = MMF移管_保管接頭辞(ws)
        If activeOnly And prefix <> "" Then GoTo ContinueSheet
        If prefix <> "" Or ws.Name = SCOPES_NAME Then
            If Not activeOnly Then
                MMF移管_履歴候補あり = True
                Exit Function
            End If
        End If
        If ws.Name = JOURNAL_NAME Or ws.Name = "移管まとめ候補" Or ws.Name Like "移管繰越候補_*" Or ws.Name = "移管後追加入力" Or ws.Name = "移管追加まとめ候補" Or ws.Name = "移管統合保存試験" Or ws.Name = "統合口座別まとめ" _
           Or ws.Name = INTEGRATED_GENERAL Or ws.Name = INTEGRATED_SPECIFIC Then
            MMF移管_履歴候補あり = True
            Exit Function
        End If
        If VarType(ws.Range("A1").Value2) = vbString Then
            If CStr(ws.Range("A1").Value2) = JOURNAL_TITLE Or CStr(ws.Range("A1").Value2) = "移管まとめ候補（未反映・申告資料不可）" Or CStr(ws.Range("A1").Value2) = "移管後追加入力（未反映・申告資料不可）" Or CStr(ws.Range("A1").Value2) = "移管追加まとめ候補（未反映・申告資料不可）" Or CStr(ws.Range("A1").Value2) = "移管統合保存試験（未反映・申告資料不可）" Or CStr(ws.Range("A1").Value2) = "統合口座別まとめ（未反映・申告資料不可）" _
               Or CStr(ws.Range("A1").Value2) = INTEGRATED_ACCOUNT_TITLE Then
                MMF移管_履歴候補あり = True
                Exit Function
            End If
        End If
ContinueSheet:
    Next ws
End Function

Private Function MMF移管_作業タブ名(ByVal name As String) As Boolean
    Select Case name
        Case JOURNAL_NAME, "移管売買入力", "移管売買連続試算", "移管まとめ候補", "移管後追加入力", "移管追加まとめ候補", _
             "移管統合保存試験", "統合口座別まとめ", INTEGRATED_GENERAL, INTEGRATED_SPECIFIC
            MMF移管_作業タブ名 = True
        Case Else
            MMF移管_作業タブ名 = (name Like "移管繰越候補_####")
    End Select
End Function

Private Function MMF移管_移管作業標識(ByVal title As Variant) As Boolean
    If VarType(title) <> vbString Then Exit Function
    Select Case CStr(title)
        Case JOURNAL_TITLE, INTEGRATED_ACCOUNT_TITLE, "移管・売買時系列入力（未反映・申告資料不可）", _
             "移管・売買連続試算（未反映・申告資料不可）", "移管後追加入力（未反映・申告資料不可）", _
             "移管まとめ候補（未反映・申告資料不可）", "移管追加まとめ候補（未反映・申告資料不可）", _
             "移管後の翌年繰越候補（未反映・申告資料不可）", "移管統合保存試験（未反映・申告資料不可）", _
             "統合口座別まとめ（未反映・申告資料不可）"
            MMF移管_移管作業標識 = True
    End Select
End Function

Private Function MMF移管_保管接頭辞(ByVal ws As Worksheet) As String
    If ws.Name Like "M####_*" Then
        If Not MMF移管_作業タブ名(Mid$(ws.Name, 7)) Or Not ws.ProtectContents Or ws.Visible <> xlSheetVeryHidden Then _
            Err.Raise vbObjectError + 995, , "保管済みの移管シートの名前または保護状態が不正です。"
        MMF移管_保管接頭辞 = Left$(ws.Name, 6)
    End If
End Function

Private Function MMF移管_銘柄保管接頭辞(ByVal code As String) As String
    Dim spec As Worksheet, gen As Worksheet, label As String, ccy As String
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    If Not gen.Name Like "S####_一般口座" Or Left$(spec.Name, 5) <> Left$(gen.Name, 5) Then _
        Err.Raise vbObjectError + 995, , "移管対象の口座台帳を識別できません。"
    MMF移管_銘柄保管接頭辞 = "M" & Mid$(gen.Name, 2, 4) & "_"
End Function

Private Sub MMF移管_選択銘柄保管確認(ByVal code As String)
    Dim ws As Worksheet, catalog As Worksheet, names As Object, prefix As String
    Set names = MMF移管_保管台帳照合(ThisWorkbook, catalog)
    If names.Exists(code) Then
        prefix = MMF移管_銘柄保管接頭辞(code)
        If StrComp(CStr(names(code)), prefix, vbBinaryCompare) <> 0 Then _
            Err.Raise vbObjectError + 995, , "保管した移管履歴の銘柄コードが不正です。"
        Err.Raise vbObjectError + 995, , "この銘柄には保管済みの統合台帳があります。銘柄一覧の「移管対象を切替」を使用してください。"
    End If
End Sub

Private Function MMF移管_保管台帳照合(ByVal book As Workbook, ByRef catalog As Worksheet) As Object
    Dim codes As Object, prefixes As Object, roles As Object
    Dim ws As Worksheet, journal As Worksheet, history As Worksheet, summary As Worksheet, cell As Range
    Dim prefix As String, code As String, role As Variant, row As Long, last As Long
    Set codes = CreateObject("Scripting.Dictionary")
    Set prefixes = CreateObject("Scripting.Dictionary")
    Set catalog = Nothing
    For Each ws In book.Worksheets
        If ws.Name = SCOPES_NAME Then Set catalog = ws
        prefix = MMF移管_保管接頭辞(ws)
        If prefix <> "" Then
            If Not prefixes.Exists(prefix) Then prefixes.Add prefix, CreateObject("Scripting.Dictionary")
            Set roles = prefixes(prefix)
            roles.Add Mid$(ws.Name, 7), True
        End If
    Next ws
    If catalog Is Nothing Then
        If prefixes.Count <> 0 Then GoTo Invalid
        Set MMF移管_保管台帳照合 = codes
        Exit Function
    End If
    If Not catalog.ProtectContents Or catalog.Visible <> xlSheetVeryHidden Then GoTo Invalid
    If catalog.Range("A1").HasFormula Or Not catalog.Range("A1").Locked Or CStr(catalog.Range("A1").Value2) <> SCOPES_TITLE Then GoTo Invalid
    last = Application.Max(catalog.Cells(catalog.Rows.Count, "A").End(xlUp).Row, _
        catalog.Cells(catalog.Rows.Count, "B").End(xlUp).Row, catalog.Cells(catalog.Rows.Count, "C").End(xlUp).Row)
    If last > 202 Then GoTo Invalid
    For row = 3 To last
        code = CStr(catalog.Cells(row, 1).Value2): prefix = CStr(catalog.Cells(row, 2).Value2)
        If code = "" Or Not prefix Like "M####_" Or codes.Exists(code) Or Not prefixes.Exists(prefix) Then GoTo Invalid
        For Each cell In catalog.Cells(row, 1).Resize(1, 3)
            If Not cell.Locked Or cell.HasFormula Or VarType(cell.Value2) <> vbString Then GoTo Invalid
        Next cell
        Set roles = prefixes(prefix)
        For Each role In Split(CStr(catalog.Cells(row, 3).Value2), vbLf)
            If Not roles.Exists(role) Then GoTo Invalid
            roles.Remove role
        Next role
        If roles.Count <> 0 Then GoTo Invalid
        On Error GoTo Invalid
        Set journal = book.Worksheets(prefix & JOURNAL_NAME)
        Set history = book.Worksheets(prefix & "移管統合保存試験")
        Set summary = book.Worksheets(prefix & "統合口座別まとめ")
        On Error GoTo 0
        If journal.Range("B2").HasFormula Or Not journal.Range("B2").Locked Or CStr(journal.Range("B2").Value2) <> code Then GoTo Invalid
        If history.Range("B2").HasFormula Or Not history.Range("B2").Locked Or CStr(history.Range("B2").Value2) <> code Then GoTo Invalid
        If Not summary.ProtectContents Then GoTo Invalid
        If MMF移管_銘柄保管接頭辞(code) <> prefix Then GoTo Invalid
        codes.Add code, prefix
        prefixes.Remove prefix
    Next row
    If prefixes.Count <> 0 Then GoTo Invalid
    Set MMF移管_保管台帳照合 = codes
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "保管中の移管タブと移管対象管理が揃っていません。"
End Function

Private Function MMF移管_保管登録行(ByVal catalog As Worksheet, ByVal code As String, ByVal prefix As String) As Long
    Dim r As Long, last As Long, cell As Range, value As String
    If Not catalog.ProtectContents Or catalog.Visible <> xlSheetVeryHidden Then GoTo Invalid
    If catalog.Range("A1").HasFormula Or Not catalog.Range("A1").Locked Or CStr(catalog.Range("A1").Value2) <> SCOPES_TITLE Then GoTo Invalid
    last = Application.Max(catalog.Cells(catalog.Rows.Count, "A").End(xlUp).Row, _
        catalog.Cells(catalog.Rows.Count, "B").End(xlUp).Row, catalog.Cells(catalog.Rows.Count, "C").End(xlUp).Row)
    If last > 202 Then GoTo Invalid
    For r = 3 To last
        For Each cell In catalog.Cells(r, 1).Resize(1, 3)
            If Not cell.Locked Or cell.HasFormula Or VarType(cell.Value2) <> vbString Then GoTo Invalid
        Next cell
        value = CStr(catalog.Cells(r, 1).Value2)
        If StrComp(value, code, vbBinaryCompare) = 0 Or CStr(catalog.Cells(r, 2).Value2) = prefix Then
            If StrComp(value, code, vbBinaryCompare) <> 0 Or CStr(catalog.Cells(r, 2).Value2) <> prefix Or _
                MMF移管_保管登録行 <> 0 Then GoTo Invalid
            MMF移管_保管登録行 = r
        End If
    Next r
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "移管対象管理の識別情報が不正です。"
End Function

Private Sub MMF移管_選択行確認(ByVal activeCode As String)
    Dim ix As Worksheet, selected As Variant, row As Long
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    If Not (ActiveSheet Is ix) Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    row = ActiveCell.Row
    If row < 5 Or row > 204 Then Exit Sub
    selected = ix.Cells(row, 1).Value2
    If IsEmpty(selected) Then Exit Sub
    If ix.Cells(row, 1).HasFormula Or VarType(selected) <> vbString Then _
        Err.Raise vbObjectError + 995, , "選択した銘柄コードが不正です。"
    If StrComp(CStr(selected), activeCode, vbBinaryCompare) <> 0 Then _
        Err.Raise vbObjectError + 995, , "選択行は現在の移管対象と異なります。「移管対象を切替」を使用してください。"
End Sub

Public Sub MMF移管_対象切替()
    Dim ix As Worksheet, code As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    If Not (ActiveSheet Is ix) Or ActiveCell.Row < 5 Or ActiveCell.Row > 204 Then _
        Err.Raise vbObjectError + 995, , "銘柄一覧で切替先の行を選択してください。"
    If ix.Cells(ActiveCell.Row, 1).HasFormula Then Err.Raise vbObjectError + 995, , "選択した銘柄コードが不正です。"
    code = CStr(ix.Cells(ActiveCell.Row, 1).Value2)
    Call MMF移管_対象切替本体(code)
    MsgBox "選択した銘柄に切り替えました。銘柄名をクリックすると台帳を開けます。", vbInformation
    Exit Sub
Failed:
    MsgBox "移管対象の切替を中止しました。" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Sub MMF移管_対象切替本体(ByVal code As String)
    Dim book As Workbook, ws As Worksheet, catalog As Worksheet, history As Worksheet, summary As Worksheet
    Dim oldActive As New Collection, oldTarget As New Collection, saved As Collection, item As Variant, archived As Object
    Dim currentCode As String, currentPrefix As String, targetPrefix As String, prefix As String, roles As String
    Dim priorValues As Variant, data(1 To 200, 1 To 3) As Variant, targetRow As Long, r As Long, n As Long, last As Long
    Dim events As Boolean, alerts As Boolean, changed As Boolean, created As Boolean, errNo As Long, msg As String
    Dim rollbackFailed As Boolean, captured As Boolean, stage As String
    On Error GoTo Failed
    stage = "切替先の登録照合"
    Set book = ThisWorkbook
    If book.ProtectStructure Or book.Date1904 Then Err.Raise vbObjectError + 995, , "保護されたブックの移管対象は切り替えられません。"
    targetPrefix = MMF移管_銘柄保管接頭辞(code)
    stage = "保管中のシート照合"
    Set archived = MMF移管_保管台帳照合(book, catalog)
    If Not catalog Is Nothing Then
        targetRow = MMF移管_保管登録行(catalog, code, targetPrefix)
        priorValues = catalog.Range("A3:C202").Value2
        last = catalog.Cells(catalog.Rows.Count, "A").End(xlUp).Row
        For r = 3 To last
            If r <> targetRow Then
                n = n + 1
                data(n, 1) = "'" & CStr(priorValues(r - 2, 1))
                data(n, 2) = "'" & CStr(priorValues(r - 2, 2))
                data(n, 3) = "'" & CStr(priorValues(r - 2, 3))
            End If
        Next r
    End If
    stage = "現在の保存済み台帳の照合"
    If MMF移管_統合保存組照合(book, history, summary) Then
        Set saved = MMF移管_保存済統合候補()
        currentCode = CStr(history.Range("B2").Value2)
        If StrComp(currentCode, code, vbBinaryCompare) = 0 Then Exit Sub
        currentPrefix = MMF移管_銘柄保管接頭辞(currentCode)
        If Not catalog Is Nothing Then
            If MMF移管_保管登録行(catalog, currentCode, currentPrefix) <> 0 Then _
                Err.Raise vbObjectError + 995, , "同じ銘柄の保管済み移管履歴があります。"
        End If
        n = n + 1
        If n > 200 Then Err.Raise vbObjectError + 995, , "保管できる移管対象数の上限に達しました。"
        data(n, 1) = "'" & currentCode: data(n, 2) = "'" & currentPrefix
    ElseIf MMF移管_履歴候補あり(True) Then
        Err.Raise vbObjectError + 995, , "移管候補を統合複製に保存してから対象を切り替えてください。"
    End If
    stage = "切替前のシート一覧照合"
    For Each ws In book.Worksheets
        prefix = MMF移管_保管接頭辞(ws)
        If prefix <> "" Then
            If catalog Is Nothing Then Err.Raise vbObjectError + 995, , "移管対象管理がありません。"
            If prefix = currentPrefix Then Err.Raise vbObjectError + 995, , "切替前の移管タブ名が既に使われています。"
            If prefix = targetPrefix Then oldTarget.Add Array(ws, ws.Name, ws.Visible)
        ElseIf MMF移管_作業タブ名(ws.Name) Then
            If currentPrefix = "" Or Not ws.ProtectContents Then _
                Err.Raise vbObjectError + 995, , "未保存の移管入力を確定してから対象を切り替えてください。"
            oldActive.Add Array(ws, ws.Name, ws.Visible)
            If roles <> "" Then roles = roles & vbLf
            roles = roles & ws.Name
        ElseIf MMF移管_移管作業標識(ws.Range("A1").Value2) Then
            Err.Raise vbObjectError + 995, , "移管シートが改名されています。元のシート名を確認してください。"
        End If
    Next ws
    If currentPrefix <> "" Then data(n, 3) = "'" & roles
    If (oldTarget.Count > 0) <> (targetRow > 0) Then Err.Raise vbObjectError + 995, , "切替先の保管台帳と登録が一致しません。"
    If oldActive.Count = 0 And oldTarget.Count = 0 Then Exit Sub
    If oldTarget.Count > 0 Then
        Set history = book.Worksheets(targetPrefix & "移管統合保存試験")
        If history.Range("B2").HasFormula Or Not history.Range("B2").Locked Or CStr(history.Range("B2").Value2) <> code Then _
            Err.Raise vbObjectError + 995, , "切替先の銘柄と統合履歴が一致しません。"
    End If

    events = Application.EnableEvents: alerts = Application.DisplayAlerts: captured = True
    stage = "保管と展開"
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    book.Worksheets(INDEX_NAME).Activate
    changed = True
    For Each item In oldActive
        Set ws = item(0)
        ws.Visible = xlSheetVeryHidden
        ws.Name = currentPrefix & CStr(item(1))
    Next item
    For Each item In oldTarget
        Set ws = item(0)
        ws.Name = Mid$(CStr(item(1)), 7)
        ws.Visible = xlSheetVisible
    Next item
    stage = "移管対象管理の更新"
    If catalog Is Nothing Then
        Set catalog = book.Worksheets.Add
        created = True
        catalog.Name = SCOPES_NAME
        catalog.Range("A1").Value2 = SCOPES_TITLE
        catalog.Range("A2:C2").Value2 = Array("銘柄コード", "保管接頭辞", "保管したシート名")
        catalog.Range("A3:C202").NumberFormat = "@"
    Else
        catalog.Unprotect Password:="1234"
    End If
    catalog.Range("A3:C202").Value2 = data
    catalog.Protect Password:="1234"
    book.Worksheets(INDEX_NAME).Activate
    catalog.Visible = xlSheetVeryHidden
    stage = "切替後の台帳照合"
    Set archived = MMF移管_保管台帳照合(book, catalog)
    If oldTarget.Count > 0 Then Set saved = MMF移管_保存済統合候補()
    GoTo Finish

Failed:
    errNo = Err.Number: msg = Err.Description
    On Error Resume Next
    If changed Then
        Err.Clear
        For Each item In oldTarget
            Set ws = item(0)
            ws.Visible = item(2)
            ws.Name = item(1)
        Next item
        For Each item In oldActive
            Set ws = item(0)
            ws.Name = item(1)
            ws.Visible = item(2)
        Next item
        If created Then
            catalog.Delete
        ElseIf Not catalog Is Nothing Then
            catalog.Unprotect Password:="1234"
            catalog.Range("A3:C202").Value2 = priorValues
            catalog.Protect Password:="1234"
        End If
        If Err.Number <> 0 Then rollbackFailed = True
    End If
Finish:
    If captured Then
        Application.EnableEvents = events
        Application.DisplayAlerts = alerts
    End If
    On Error GoTo 0
    If rollbackFailed Then Err.Raise vbObjectError + 995, , "移管対象の復元が完了していません。ブックを保存せずに閉じてください。"
    If errNo <> 0 Then Err.Raise errNo, , stage & vbCrLf & msg
End Sub

Public Sub MMF移管_通常処理停止(Optional ByVal context As Worksheet = Nothing)
    Dim history As Worksheet, summary As Worksheet, checked As Collection, code As String
    If Not MMF移管_履歴候補あり() Then Exit Sub
    code = MMF銘柄_登録コード(context)
    If code <> "" Then
        Call MMF移管_選択銘柄保管確認(code)
        If Not MMF移管_履歴候補あり(True) Then Exit Sub
        If MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then
            Set checked = MMF移管_保存済統合候補(True)
            If StrComp(code, CStr(history.Range("B2").Value2), vbBinaryCompare) <> 0 Then Exit Sub
        End If
    End If
    Err.Raise vbObjectError + 995, , "移管履歴を含む銘柄です。統合口座台帳の集計・印刷・追加取込・繰越を使用してください。"
End Sub

' 元台帳の現在残高と保護済み開始証跡を照合し、全イベントを再計算する。
Private Function MMF移管_履歴再計算(ByVal src As Worksheet, ByVal title As String, ByRef ev As Collection, _
    ByRef s As Variant, ByRef g As Variant, ByRef baseline As Double, ByRef code As String, ByRef label As String, ByRef ccy As String) As Collection
    Dim spec As Worksheet, gen As Worksheet, r As Long, c As Long
    If Not (src.Parent Is ThisWorkbook) Or Not src.ProtectContents Then Err.Raise vbObjectError + 995, , "保護済み履歴・入力表が必要です。"
    If CStr(src.Range("A1").Value2) <> title Or src.Range("A1").HasFormula Or Not src.Range("A1").Locked Then Err.Raise vbObjectError + 995, , "履歴形式が不正です。"
    For r = 2 To 5
        If src.Cells(r, 2).HasFormula Or Not src.Cells(r, 2).Locked Then Err.Raise vbObjectError + 995, , "開始証跡の保護が不正です。"
    Next r
    code = CStr(src.Range("B2").Value2)
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    baseline = MMF移管_時系列基準(spec, gen, s, g)
    If CStr(src.Range("B3").Value2) <> label Or CStr(src.Range("B4").Value2) <> ccy Or MMF移管_数値(src.Range("B5").Value2, "基準日") <> baseline Then Err.Raise vbObjectError + 995, , "元台帳の開始情報が変化しました。"
    For c = 2 To 4
        For r = 7 To 8
            If src.Cells(r, c).HasFormula Or Not src.Cells(r, c).Locked Then Err.Raise vbObjectError + 995, , "開始残高の保護が不正です。"
        Next r
        If MMF移管_数値(src.Cells(7, c).Value2, "特定開始残高") <> CDbl(s(c - 2)) Or MMF移管_数値(src.Cells(8, c).Value2, "一般開始残高") <> CDbl(g(c - 2)) Then Err.Raise vbObjectError + 995, , "元台帳の開始残高が変化しました。"
    Next c
    Set ev = MMF移管_入力イベント(src, baseline)
    Set MMF移管_履歴再計算 = MMF移管_時系列試算(s, g, ev, ccy)
End Function

Private Function MMF移管_履歴結果列(ByVal rec As Variant) As Variant
    Dim a As Variant, b As Variant
    a = rec(4): b = rec(5)
    If CStr(rec(2)) = "TRANSFER" Then
        If Not IsEmpty(rec(6)) Or Not IsEmpty(rec(7)) Then Err.Raise vbObjectError + 995, , "移管損益が計上されています。"
    End If
    MMF移管_履歴結果列 = Array(a(0), a(1), a(2), b(0), b(1), b(2), rec(8), rec(6), rec(7), CDbl(a(0)) + CDbl(b(0)), CDbl(a(1)) + CDbl(b(1)), CDbl(a(2)) + CDbl(b(2)))
End Function

Private Sub MMF移管_履歴値照合(ByVal cell As Range, ByVal expected As Variant)
    Dim actual As Variant, delta As Double
    If cell.HasFormula Or Not cell.Locked Then GoTo Invalid
    actual = cell.Value2
    If IsError(actual) Then GoTo Invalid
    If IsEmpty(expected) Then
        If Not IsEmpty(actual) Then GoTo Invalid
    Else
        If IsEmpty(actual) Or VarType(actual) = vbBoolean Or VarType(actual) = vbString Then GoTo Invalid
        If Not IsNumeric(actual) Then GoTo Invalid
        delta = Abs(CDbl(actual) - CDbl(expected))
        ' 倍精度値の保存差のみ。税務丸めは決めない。
        If delta > Application.Max(0.00000001, Abs(CDbl(expected)) * 0.00000000000001) Then GoTo Invalid
    End If
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "履歴の保存値と再計算結果が不一致：" & cell.Address(False, False)
End Sub

Private Function MMF移管_履歴検証(ByVal journal As Worksheet, ByRef code As String, ByRef label As String, ByRef ccy As String, ByRef baseline As Double) As Collection
    Dim ev As Collection, result As Collection, s As Variant, g As Variant, rec As Variant, values As Variant
    Dim r As Long, c As Long, last As Long
    Set result = MMF移管_履歴再計算(journal, JOURNAL_TITLE, ev, s, g, baseline, code, label, ccy)
    last = 10
    For c = 1 To 21
        last = Application.Max(last, journal.Cells(journal.Rows.Count, c).End(xlUp).Row)
    Next c
    If last <> 10 + result.Count Then Err.Raise vbObjectError + 995, , "移管履歴件数が不正です。"
    For r = 11 To last
        For c = 1 To 9
            If journal.Cells(r, c).HasFormula Or Not journal.Cells(r, c).Locked Then Err.Raise vbObjectError + 995, , "履歴入力値の保護が不正です。"
        Next c
        rec = result(r - 10): values = MMF移管_履歴結果列(rec)
        For c = 0 To 11
            Call MMF移管_履歴値照合(journal.Cells(r, 10 + c), values(c))
        Next c
    Next r
    Set MMF移管_履歴検証 = result
End Function

' 正式統合前の読取専用境界。保護済み履歴を再検証し、最終両口座残高を返す。
' 戻り値: 銘柄コード、銘柄名、通貨、開始日、最終日、特定残高、一般残高、一般円単価。
' 通常処理停止は解除しない。台帳・履歴・保存状態は変更しない。
' Validated year-end snapshot for future carry-forward integration; no ledger writes.
' A pending append must never be silently omitted from year-end balances.
Private Function MMF移管_繰越履歴選択(ByVal book As Workbook) As Worksheet
    Dim ws As Worksheet, inputWs As Worksheet, marker As Variant, hasSummary As Boolean
    For Each ws In book.Worksheets
        If MMF移管_保管接頭辞(ws) <> "" Then GoTo ContinueSheet
        marker = ws.Range("A1").Value2
        If IsError(marker) Then Err.Raise vbObjectError + 995, , "繰越対象の識別標識が不正です。"
        If ws.Name = "移管後追加入力" Or CStr(marker) = "移管後追加入力（未反映・申告資料不可）" Then
            If Not inputWs Is Nothing Then Err.Raise vbObjectError + 995, , "追加入力表が複数あります。"
            If CStr(marker) <> "移管後追加入力（未反映・申告資料不可）" Or Not ws.ProtectContents Or ws.Range("A1").HasFormula Or Not ws.Range("A1").Locked Then Err.Raise vbObjectError + 995, , "追加入力表の識別・保護が不正です。"
            Set inputWs = ws
        End If
        If ws.Name = "移管追加まとめ候補" Or CStr(marker) = "移管追加まとめ候補（未反映・申告資料不可）" Then hasSummary = True
ContinueSheet:
    Next ws
    If hasSummary And inputWs Is Nothing Then Err.Raise vbObjectError + 995, , "追加まとめ候補の元入力がありません。"
    Set MMF移管_繰越履歴選択 = inputWs
End Function

Private Function MMF移管_繰越統合履歴() As Collection
    Dim inputWs As Worksheet
    Set inputWs = MMF移管_繰越履歴選択(ThisWorkbook)
    If inputWs Is Nothing Then
        Set MMF移管_繰越統合履歴 = MMF移管_統合履歴候補()
    Else
        Set MMF移管_繰越統合履歴 = MMF移管_追加入力候補(inputWs, allowEmpty:=True)
    End If
End Function

Public Function MMF移管_年末残高候補(ByVal targetYear As Long) As Variant
    Dim journal As Worksheet, history As Worksheet, summary As Worksheet, result As Collection
    If targetYear < 1901 Or targetYear > 9998 Then Err.Raise vbObjectError + 995, , "対象年が不正です。"
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    If MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then
        Set result = MMF移管_保存済統合候補()
    Else
        Set result = MMF移管_繰越統合履歴()
    End If
    MMF移管_年末残高候補 = MMF移管_繰越残高抽出(journal, result, CDbl(DateSerial(targetYear, 12, 31)))
End Function

Private Function MMF移管_繰越残高抽出(ByVal journal As Worksheet, ByVal result As Collection, ByVal cutoff As Double) As Variant
    Dim first As Variant
    If cutoff < CDbl(journal.Range("B5").Value2) And result.Count > 0 Then
        first = result(1)
        If CStr(first(2)) = "期首残高（初回取引前）" Then
            MMF移管_繰越残高抽出 = MMF移管_基準日残高抽出(result, CDbl(first(0)), cutoff, first(4), first(5))
            Exit Function
        End If
    End If
    MMF移管_繰越残高抽出 = MMF移管_基準日残高抽出(result, CDbl(journal.Range("B5").Value2), cutoff, _
        Array(journal.Range("B7").Value2, journal.Range("C7").Value2, journal.Range("D7").Value2), _
        Array(journal.Range("B8").Value2, journal.Range("C8").Value2, journal.Range("D8").Value2))
End Function

Private Function MMF移管_基準日残高抽出(ByVal result As Collection, ByVal baseline As Double, ByVal cutoff As Double, ByVal openingS As Variant, ByVal openingG As Variant) As Variant
    Dim rec As Variant, selectedS As Variant, selectedG As Variant, lastDay As Double
    If cutoff < baseline Or result.Count = 0 Then Err.Raise vbObjectError + 995, , "基準日残高を確認できません。"
    selectedS = openingS: selectedG = openingG: lastDay = baseline
    For Each rec In result
        If CDbl(rec(0)) <= cutoff Then
            selectedS = rec(4): selectedG = rec(5): lastDay = CDbl(rec(0))
        Else
            Exit For
        End If
    Next rec
    ' Do not claim completeness beyond the last documented event.
    rec = result(result.Count)
    MMF移管_基準日残高抽出 = Array(cutoff, lastDay, selectedS, selectedG, cutoff <= CDbl(rec(0)))
End Function

' Read-only unified history for downstream candidate consumers.
Public Function MMF移管_統合履歴候補() As Collection
    Dim journal As Worksheet, result As Collection, prior As Collection
    Dim spec As Worksheet, gen As Worksheet, code As String, label As String, ccy As String, baseline As Double
    Dim openingS As Variant, openingG As Variant
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    Set result = MMF移管_履歴検証(journal, code, label, ccy, baseline)
    If result.Count = 0 Then Err.Raise vbObjectError + 995, , "移管履歴が空です。"
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    openingS = Array(journal.Range("B7").Value2, journal.Range("C7").Value2, journal.Range("D7").Value2)
    openingG = Array(journal.Range("B8").Value2, journal.Range("C8").Value2, journal.Range("D8").Value2)
    Set prior = MMF移管_既存履歴投影(spec, gen, baseline)
    Set MMF移管_統合履歴候補 = MMF移管_履歴連結(prior, result, baseline, openingS, openingG)
End Function

' Preview only: append strictly later confirmed events without modifying the journal.
Public Function MMF移管_追加取引候補(ByVal events As Collection) As Collection
    Dim state As Variant
    state = MMF移管_統合残高候補()
    Set MMF移管_追加取引候補 = MMF移管_追加試算(state(5), state(6), CDbl(state(4)), events, CStr(state(2)))
End Function

' Combined preview; the protected journal remains unchanged.
' Read-only adapter for a confirmed input table; never writes to the ledger.
Public Sub MMF移管_追加原本取込()
    Call MMF移管_追加原本操作(False)
End Sub

Public Sub MMF移管_翌年原本取込()
    Call MMF移管_追加原本操作(True)
End Sub

Private Sub MMF移管_追加原本操作(ByVal nextYear As Boolean)
    Dim ws As Worksheet, state As Variant
    Dim chosen As Variant, r As Long, c As Long, imported As Long, firstRow As Long, baseline As Double
    Dim restored As Collection, finalSnapshot As Variant, inputYear As Variant, scopeYear As Long, openingQty As Double
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("移管後追加入力")
    If Not ws.ProtectContents Or CStr(ws.Range("A1").Value2) <> "移管後追加入力（未反映・申告資料不可）" Then Err.Raise vbObjectError + 994, , "追加入力表が不正です。"
    state = MMF移管_統合残高候補()
    Call MMF移管_選択行確認(CStr(state(0)))
    For r = 2 To 5
        If ws.Cells(r, 2).HasFormula Or Not ws.Cells(r, 2).Locked Then Err.Raise vbObjectError + 994, , "開始証跡が不正です。"
    Next r
    If CStr(ws.Range("B2").Value2) <> CStr(state(0)) Or CStr(ws.Range("B3").Value2) <> CStr(state(1)) Or CStr(ws.Range("B4").Value2) <> CStr(state(2)) Or CDbl(ws.Range("B5").Value2) <> CDbl(state(4)) Then Err.Raise vbObjectError + 994, , "開始情報が変化しました。"
    Call MMF移管_追加開始残高照合(ws, state)
    firstRow = 11: baseline = CDbl(state(4))
    If Application.CountA(ws.Range("A11:K510")) <> 0 Then
        ' Existing entries must match the verified copy before a second source can be added.
        Set restored = MMF移管_保存済統合候補()
        finalSnapshot = restored(restored.Count)
        baseline = CDbl(finalSnapshot(0))
        For c = 1 To 11
            firstRow = Application.Max(firstRow, ws.Cells(ws.Rows.Count, c).End(xlUp).Row + 1)
        Next c
        If firstRow > 510 Then Err.Raise vbObjectError + 994, , "追加入力表の残り行がありません。"
    End If
    If nextYear Then
        inputYear = Application.InputBox("検証済み繰越表の対象年（西暦）", "移管後の翌年原本取込", Type:=1)
        If VarType(inputYear) = vbBoolean Then Exit Sub
        If inputYear < 1902# Or inputYear > 9999# Or inputYear <> Fix(inputYear) Then _
            Err.Raise vbObjectError + 995, , "対象年が不正です。"
        scopeYear = CLng(inputYear)
        If restored Is Nothing Then Set restored = MMF移管_保存済統合候補(True)
        openingQty = MMF移管_繰越取込残高(ThisWorkbook.Worksheets(JOURNAL_NAME), restored, state, scopeYear)
    End If
    chosen = Application.GetOpenFilename("Excel台帳 (*.xlsx;*.xlsm),*.xlsx;*.xlsm")
    If VarType(chosen) = vbBoolean Then Exit Sub
    imported = MMF移管_追加原本経路(ws, CStr(chosen), CStr(state(0)), baseline, firstRow, scopeYear, openingQty)
    If imported = 0 Then
        MsgBox "原本の無取引期間と繰越数量が一致しました。追加する取引はありません。", vbInformation
    Else
        MsgBox CStr(imported) & "件を転記しました。口座と確認欄を原本に基づき入力してください。", vbInformation
    End If
    Exit Sub
Failed:
    MsgBox "原本取込中止：" & Err.Description, vbInformation
End Sub

Public Sub MMF移管_未保存追加取消()
    Dim inputWs As Worksheet, pending As Range
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Then Exit Sub
    Set inputWs = MMF移管_繰越履歴選択(ThisWorkbook)
    If inputWs Is Nothing Then Err.Raise vbObjectError + 994, , "追加入力表がありません。"
    Call MMF移管_選択行確認(CStr(inputWs.Range("B2").Value2))
    Set pending = MMF移管_未保存追加範囲(inputWs)
    If pending Is Nothing Then GoTo EmptyInput
    If Application.CountA(pending) = 0 Then GoTo EmptyInput
    If MsgBox("未保存の追加入力と、その統合試算を取り消しますか？保存済み台帳と確定済みの取引は保持します。", _
        vbYesNo + vbQuestion + vbDefaultButton2, "未保存の追加を取消") <> vbYes Then Exit Sub
    Call MMF移管_未保存追加消去(inputWs, pending)
    inputWs.Activate
    MsgBox "未保存の追加入力を取り消しました。追加原本を読み込み直せます。", vbInformation
    Exit Sub
EmptyInput:
    MsgBox "取り消す追加入力はありません。", vbInformation
    Exit Sub
Failed:
    MsgBox "追加の取消を中止しました。" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Function MMF移管_未保存追加範囲(ByVal inputWs As Worksheet) As Range
    Dim history As Worksheet, summary As Worksheet, checked As Collection, original As Collection
    Dim approvedRows As Long
    If MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then
        Set checked = MMF移管_保存済統合候補(True)
        Set original = MMF移管_統合履歴候補()
        approvedRows = checked.Count - original.Count
    Else
        Set checked = MMF移管_追加入力候補(inputWs, approvedRows:=0)
    End If
    If approvedRows < 0 Or approvedRows > 500 Then Err.Raise vbObjectError + 994, , "保存済みの追加入力件数が不正です。"
    If approvedRows = 500 Then Exit Function
    Set MMF移管_未保存追加範囲 = inputWs.Range("A" & (11 + approvedRows) & ":K510")
End Function

Private Sub MMF移管_未保存追加消去(ByVal inputWs As Worksheet, ByVal pending As Range)
    Dim draft As Worksheet, ws As Worksheet, data As Variant, formulas As Variant, r As Long, c As Long, sheetCount As Long
    Dim oldEvents As Boolean, oldAlerts As Boolean, started As Boolean, errNo As Long, msg As String
    For Each ws In ThisWorkbook.Worksheets
        If MMF移管_保管接頭辞(ws) <> "" Then GoTo ContinueSheet
        If ws.Name = "移管追加まとめ候補" Then
            Set draft = ws
        ElseIf VarType(ws.Range("A1").Value2) = vbString Then
            If CStr(ws.Range("A1").Value2) = "移管追加まとめ候補（未反映・申告資料不可）" Then _
                Err.Raise vbObjectError + 994, , "統合試算の名前が変更されています。"
        End If
ContinueSheet:
    Next ws
    If Not draft Is Nothing Then
        If draft.Range("A1").HasFormula Or Not draft.Range("A1").Locked Or Not draft.ProtectContents Or _
            CStr(draft.Range("A1").Value2) <> "移管追加まとめ候補（未反映・申告資料不可）" Then _
            Err.Raise vbObjectError + 994, , "取り消す統合試算を確認できません。"
    End If
    data = pending.Value2
    formulas = pending.Formula2
    For r = 1 To UBound(data, 1)
        For c = 1 To UBound(data, 2)
            If VarType(data(r, c)) = vbString Then
                If Not pending.Cells(r, c).HasFormula Then formulas(r, c) = "'" & CStr(data(r, c))
            End If
        Next c
    Next r
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    inputWs.Unprotect Password:="1234"
    started = True
    pending.ClearContents
    inputWs.Protect Password:="1234"
    If Not draft Is Nothing Then
        sheetCount = ThisWorkbook.Worksheets.Count
        draft.Delete
        If ThisWorkbook.Worksheets.Count <> sheetCount - 1 Then Err.Raise vbObjectError + 994, , "統合試算を取り消せません。"
    End If
    GoTo Finish
Failed:
    errNo = Err.Number: msg = Err.Description
    On Error Resume Next
    If started Then
        inputWs.Unprotect Password:="1234"
        pending.Formula2 = formulas
        inputWs.Protect Password:="1234"
    End If
Finish:
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If errNo <> 0 Then Err.Raise errNo, , msg
End Sub

Public Sub MMF移管_追加原本再照合()
    Dim saved As Collection, imported As Collection, state As Variant, chosen As Variant, checked As Long
    Dim receiptDates As Object
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set receiptDates = CreateObject("Scripting.Dictionary")
    Set saved = MMF移管_保存済統合候補(True, receiptDates)
    state = MMF移管_統合残高候補()
    Call MMF移管_選択行確認(CStr(state(0)))
    chosen = Application.GetOpenFilename("Excel台帳 (*.xlsx;*.xlsm),*.xlsx;*.xlsm")
    If VarType(chosen) = vbBoolean Then Exit Sub
    Set imported = MMF移管_再照合原本読込(CStr(chosen), CStr(state(0)), CDbl(state(4)))
    checked = MMF移管_追加原本履歴照合(saved, imported, CDbl(state(4)), receiptDates)
    MsgBox "追加原本 " & checked & "件の約定日・種別・数量・記載額・証跡が保存履歴と一致しました。", vbInformation
    Exit Sub
Failed:
    MsgBox "追加原本の再照合を中止しました。" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Function MMF移管_再照合原本読込(ByVal path As String, ByVal code As String, ByVal baseline As Double) As Collection
    Dim sourceView As ProtectedViewWindow, oldSecurity As Long, oldEvents As Boolean, errNo As Long, msg As String
    oldSecurity = Application.AutomationSecurity: oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.AutomationSecurity = 3
    Application.EnableEvents = False
    Set sourceView = MMF原本_保護ビューで開く(path)
    Set MMF移管_再照合原本読込 = MMF銘柄_移管追加原本候補(sourceView.Workbook, code, baseline)
    Call MMF原本_保護ビューを閉じる(sourceView)
    GoTo Finish
Failed:
    errNo = Err.Number: msg = Err.Description
Finish:
    On Error Resume Next
    If Not sourceView Is Nothing Then sourceView.Close
    Application.AutomationSecurity = oldSecurity
    Application.EnableEvents = oldEvents
    On Error GoTo 0
    If errNo <> 0 Then Err.Raise errNo, , msg
End Function

Private Function MMF移管_追加原本履歴照合(ByVal saved As Collection, ByVal imported As Collection, ByVal baseline As Double, _
        Optional ByVal receiptDates As Object = Nothing) As Long
    Dim remaining As Object, rec As Variant, item As Variant, proof As String, expected As String, row As Long, key As String
    Set remaining = CreateObject("Scripting.Dictionary")
    remaining.CompareMode = vbBinaryCompare
    For Each rec In saved
        If UBound(rec) = 13 And CDbl(rec(0)) > baseline Then
            If CStr(rec(2)) = "BUY" Or CStr(rec(2)) = "SELL" Then
                proof = CStr(CLng(rec(0))) & Chr$(30) & CStr(rec(12))
                If remaining.Exists(proof) Then GoTo Invalid
                remaining.Add proof, rec
            End If
        End If
    Next rec
    If imported.Count = 0 Then GoTo Invalid
    For Each item In imported
        row = CLng(item(1))
        proof = CStr(CLng(item(0))) & Chr$(30) & CStr(item(7))
        If Not remaining.Exists(proof) Then GoTo Invalid
        rec = remaining(proof)
        expected = IIf(CStr(rec(2)) = "BUY", "買付", "売付")
        If CStr(item(2)) <> expected Then GoTo Invalid
        If Not receiptDates Is Nothing Then
            key = MMF移管_追加受渡日キー(rec)
            If receiptDates.Exists(key) Then
                If UBound(item) < 9 Then GoTo Invalid
                If IsEmpty(item(9)) Then GoTo Invalid
                If CDbl(item(9)) <> CDbl(receiptDates(key)) Then GoTo Invalid
            End If
        End If
        Call MMF移管_統合数値照合(CDbl(item(4)), CDbl(rec(9)))
        Call MMF移管_統合数値照合(CDbl(item(5)), CDbl(rec(10)))
        If Not IsEmpty(item(6)) Then
            If Len(CStr(item(6))) > 0 Then
                If MMF移管_数値(item(6), "原本円貨額") <> CDbl(rec(11)) Then GoTo Invalid
            End If
        End If
        remaining.Remove proof
    Next item
    MMF移管_追加原本履歴照合 = imported.Count
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "保存済み追加履歴と原本の照合に失敗しました。原本行：" & row
End Function

' Shared non-interactive path used by the file picker and the synthetic workbook test.
Private Function MMF移管_追加原本経路(ByVal ws As Worksheet, ByVal path As String, ByVal code As String, ByVal baseline As Double, _
        Optional ByVal firstRow As Long = 11, Optional ByVal scopeYear As Long = 0, Optional ByVal openingQty As Double = 0#) As Long
    Dim source As Workbook, sourceView As ProtectedViewWindow, rows As Collection, item As Variant
    Dim oldSecurity As Long, oldEvents As Boolean, captured As Boolean, errNo As Long, msg As String
    On Error GoTo Failed
    If Not ws.ProtectContents Then Err.Raise vbObjectError + 994, , "保護済み入力表が必要です。"
    If firstRow < 11 Or firstRow > 510 Then Err.Raise vbObjectError + 994, , "追加入力表の残り行がありません。"
    If Application.CountA(ws.Range("A" & firstRow & ":K510")) <> 0 Then Err.Raise vbObjectError + 994, , "既存入力を上書きしません。"
    oldSecurity = Application.AutomationSecurity: oldEvents = Application.EnableEvents: captured = True
    Application.AutomationSecurity = 3
    Application.EnableEvents = False
    Set sourceView = MMF原本_保護ビューで開く(path)
    Set source = sourceView.Workbook
    Set rows = MMF銘柄_移管追加原本候補(source, code, baseline, firstRow > 11 Or scopeYear > 0)
    If scopeYear > 0 Then
        Call MMF銘柄_移管翌年原本照合(source, code, scopeYear, openingQty, rows)
        For Each item In rows
            If Year(CDate(CDbl(item(0)))) <> scopeYear Then _
                Err.Raise vbObjectError + 995, , "対象年以外の取引が混在しています。"
        Next item
    End If
    Set source = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    If rows.Count > 0 Or scopeYear = 0 Then Call MMF移管_追加転記(ws, rows, firstRow)
    MMF移管_追加原本経路 = rows.Count
    GoTo Finish
Failed:
    errNo = Err.Number: msg = Err.Description
Finish:
    On Error Resume Next
    If Not sourceView Is Nothing Then sourceView.Close
    If captured Then
        Application.AutomationSecurity = oldSecurity
        Application.EnableEvents = oldEvents
    End If
    On Error GoTo 0
    If errNo <> 0 Then Err.Raise errNo, , msg
End Function

Private Sub MMF移管_追加転記(ByVal ws As Worksheet, ByVal rows As Collection, Optional ByVal firstRow As Long = 11)
    Dim data() As Variant, item As Variant, r As Long, writing As Boolean, errNo As Long, msg As String
    Dim lastRow As Long, dated As Boolean, marked As Boolean, receiptRange As Range, oldFormat As Variant
    On Error GoTo Failed
    If Not ws.ProtectContents Then Err.Raise vbObjectError + 994, , "保護済み入力表が必要です。"
    If rows Is Nothing Then Err.Raise vbObjectError + 994, , "追加対象がありません。"
    If firstRow < 11 Or firstRow > 510 Or rows.Count = 0 Or rows.Count > 511 - firstRow Then _
        Err.Raise vbObjectError + 994, , "取込件数に対して追加入力表の残り行が不足しています。"
    lastRow = firstRow + rows.Count - 1
    ReDim data(1 To rows.Count, 1 To 11)
    For Each item In rows
        r = r + 1
        If Not IsArray(item) Then Err.Raise vbObjectError + 994, , "追加原本形式が不正です。"
        If LBound(item) <> 0 Or (UBound(item) <> 8 And UBound(item) <> 9) Then Err.Raise vbObjectError + 994, , "追加原本形式が不正です。"
        If CStr(item(2)) <> "買付" And CStr(item(2)) <> "売付" Then Err.Raise vbObjectError + 994, , "未対応取引です。"
        If Not IsEmpty(item(3)) Or Not IsEmpty(item(8)) Then Err.Raise vbObjectError + 994, , "口座・確認欄は未確定である必要があります。"
        data(r, 1) = MMF移管_数値(item(0), "日付")
        data(r, 2) = MMF移管_数値(item(1), "同日順序")
        data(r, 3) = CStr(item(2))
        data(r, 5) = MMF移管_数値(item(4), "数量")
        data(r, 6) = MMF移管_数値(item(5), "外貨額")
        If Not IsEmpty(item(6)) Then
            If Len(CStr(item(6))) > 0 Then data(r, 7) = MMF移管_数値(item(6), "円貨額")
        End If
        data(r, 8) = "'" & CStr(item(7))
        If UBound(item) = 9 Then
            If Not IsEmpty(item(9)) Then
                data(r, 11) = MMF移管_受渡日値(item(9), CDbl(data(r, 1)))
                dated = True
            End If
        End If
    Next item
    If Application.CountA(ws.Range("A" & firstRow & ":K510")) <> 0 Then Err.Raise vbObjectError + 994, , "入力先が変化しました。"
    If dated Then
        Set receiptRange = ws.Range("K" & firstRow & ":K" & lastRow)
        If IsNull(receiptRange.Locked) Or Not receiptRange.Locked Then Err.Raise vbObjectError + 994, , "受渡日の欄が保護されていません。"
        oldFormat = receiptRange.NumberFormat
        If IsNull(oldFormat) Then Err.Raise vbObjectError + 994, , "受渡日の表示形式が揃っていません。"
        With ws.Range("K10")
            If .HasFormula Or Not .Locked Or IsError(.Value2) Then Err.Raise vbObjectError + 994, , "受渡日の欄が不正です。"
            If Not IsEmpty(.Value2) Then
                If CStr(.Value2) <> SOURCE_RECEIPT_HEADER Then Err.Raise vbObjectError + 994, , "受渡日の欄が不正です。"
            End If
        End With
    End If
    ws.Unprotect Password:="1234"
    writing = True
    If dated And IsEmpty(ws.Range("K10").Value2) Then
        ws.Range("K10").Value2 = SOURCE_RECEIPT_HEADER
        marked = True
    End If
    ws.Range("A" & firstRow).Resize(rows.Count, 11).Value2 = data
    If dated Then receiptRange.NumberFormat = "yyyy/mm/dd"
    ws.Protect Password:="1234"
    If Application.CountA(ws.Range("D" & firstRow & ":D" & lastRow)) <> 0 Or Application.CountA(ws.Range("I" & firstRow & ":I" & lastRow)) <> 0 Then Err.Raise vbObjectError + 994, , "口座・確認欄は未確定である必要があります。"
    Exit Sub
Failed:
    errNo = Err.Number: msg = Err.Description
    On Error Resume Next
    If writing Then
        ws.Unprotect Password:="1234"
        ws.Range("A" & firstRow & ":K" & lastRow).ClearContents
        If marked Then ws.Range("K10").ClearContents
        If dated Then receiptRange.NumberFormat = oldFormat
        ws.Protect Password:="1234"
    End If
    On Error GoTo 0
    Err.Raise errNo, , msg
End Sub

Private Function MMF移管_受渡日値(ByVal raw As Variant, ByVal tradeDay As Double) As Double
    Dim receipt As Double
    If Not IsNumeric(raw) Or VarType(raw) = vbString Or VarType(raw) = vbBoolean Then GoTo Invalid
    receipt = CDbl(raw)
    If receipt < tradeDay Or receipt < 61# Or receipt > 2958465# Or receipt <> Fix(receipt) Then GoTo Invalid
    MMF移管_受渡日値 = receipt
    Exit Function
Invalid:
    Err.Raise vbObjectError + 994, , "原本の受渡日が不正です。"
End Function

Public Function MMF移管_追加受渡日キー(ByVal rec As Variant) As String
    MMF移管_追加受渡日キー = "追加|" & CLng(rec(0)) & "|" & CLng(rec(1))
End Function

' 原本取込欄と確定履歴の受渡日だけを比較する。証跡文は従来どおり保持する。
Private Sub MMF移管_統合受渡日照合(ByVal history As Worksheet, ByVal records As Collection, _
        Optional ByVal writeCopy As Boolean = False, Optional ByVal receiptDates As Object = Nothing)
    Dim src As Worksheet, rec As Variant, inputRow As Long, outputRow As Long, start As Double
    Dim receipt As Variant, label As Range, cell As Range, sourceCell As Range, dates() As Variant
    Dim hasReceipts As Boolean, baseCode As String
    If Not history.ProtectContents Then GoTo Invalid
    Set src = MMF移管_繰越履歴選択(history.Parent)
    Set label = history.Range("T5")
    If label.HasFormula Or Not label.Locked Or IsError(label.Value2) Then GoTo Invalid
    If Not IsEmpty(label.Value2) Then
        If CStr(label.Value2) <> SAVED_RECEIPT_HEADER Then GoTo Invalid
    End If
    If history.Cells(history.Rows.Count, 20).End(xlUp).Row > 5 + records.Count Then GoTo Invalid
    If Not src Is Nothing Then
        baseCode = CStr(history.Range("B2").Value2)
        If src.Range("B2").HasFormula Or Not src.Range("B2").Locked Or CStr(src.Range("B2").Value2) <> baseCode Then GoTo Invalid
        If src.Range("B5").HasFormula Or Not src.Range("B5").Locked Then GoTo Invalid
        start = MMF移管_数値(src.Range("B5").Value2, "追加開始日")
        If start < 61# Or start > 2958465# Or start <> Fix(start) Then GoTo Invalid
    End If
    If writeCopy Then ReDim dates(1 To records.Count, 1 To 1)
    inputRow = 10: outputRow = 5
    For Each rec In records
        outputRow = outputRow + 1
        receipt = Empty
        If start > 0# And CDbl(rec(0)) > start Then
            If CStr(rec(2)) <> "BUY" And CStr(rec(2)) <> "SELL" Then GoTo Invalid
            inputRow = inputRow + 1
            If inputRow > 510 Then GoTo Invalid
            Set sourceCell = src.Cells(inputRow, 11)
            If sourceCell.HasFormula Or IsError(sourceCell.Value2) Then GoTo Invalid
            If Not IsEmpty(sourceCell.Value2) Then
                If Not sourceCell.Locked Then GoTo Invalid
                With src.Range("K10")
                    If .HasFormula Or Not .Locked Or CStr(.Value2) <> SOURCE_RECEIPT_HEADER Then GoTo Invalid
                End With
                receipt = MMF移管_受渡日値(sourceCell.Value2, CDbl(rec(0)))
                hasReceipts = True
            End If
        End If
        If writeCopy Then
            dates(outputRow - 5, 1) = receipt
        Else
            Set cell = history.Cells(outputRow, 20)
            Call MMF移管_履歴値照合(cell, receipt)
            If Not IsEmpty(receipt) And Not receiptDates Is Nothing Then
                receiptDates.Add MMF移管_追加受渡日キー(rec), receipt
            End If
        End If
    Next rec
    If writeCopy Then
        If hasReceipts Then
            history.Unprotect Password:="1234"
            label.Value2 = SAVED_RECEIPT_HEADER
            With history.Range("T6").Resize(records.Count, 1)
                .NumberFormat = "yyyy/mm/dd"
                .Value2 = dates
            End With
            history.Columns("T").ColumnWidth = 21
            history.Protect Password:="1234"
        End If
    ElseIf hasReceipts <> (Not IsEmpty(label.Value2)) Then
        GoTo Invalid
    End If
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "追加原本の受渡日と保存履歴を照合できません。"
End Sub

Private Sub MMF移管_追加転記自己試験(ByVal ws As Worksheet)
    Dim rows As New Collection, errNo As Long
    ws.Cells.Clear
    ws.Range("A11:I510").Locked = False
    ws.Range("H11:H510").NumberFormat = "@"
    ws.Protect Password:="1234"
    rows.Add Array(45003#, 1#, "買付", Empty, 10#, 10#, "=1+1", "synthetic", Empty)
    On Error Resume Next
    Call MMF移管_追加転記(ws, rows)
    errNo = Err.Number
    On Error GoTo 0
    If errNo = 0 Or Application.CountA(ws.Range("A11:I510")) <> 0 Then Err.Raise vbObjectError + 987, , "追加転記数式拒否 FAIL"
    rows.Remove 1
    rows.Add Array(45003#, 1#, "買付", Empty, 10#, 10#, 1400#, "=synthetic", Empty)
    Call MMF移管_追加転記(ws, rows)
    If ws.Range("A11").Value2 <> 45003# Or ws.Range("G11").Value2 <> 1400# Or ws.Range("H11").HasFormula Or Not IsEmpty(ws.Range("D11").Value2) Or Not IsEmpty(ws.Range("I11").Value2) Then Err.Raise vbObjectError + 987, , "追加転記実セル FAIL"
    errNo = 0
    On Error Resume Next
    Call MMF移管_追加転記(ws, rows)
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 994 Or ws.Range("G11").Value2 <> 1400# Then Err.Raise vbObjectError + 987, , "追加転記上書き拒否 FAIL"
    rows.Remove 1
    rows.Add Array(45004#, 1#, "買付", Empty, 9#, 9#, 1200#, "synthetic later fill", Empty)
    Call MMF移管_追加転記(ws, rows, 12)
    If ws.Range("G11").Value2 <> 1400# Or ws.Range("G12").Value2 <> 1200# Then _
        Err.Raise vbObjectError + 987, , "追加転記済み行保全 FAIL"
    ws.Unprotect Password:="1234"
End Sub



Private Sub MMF移管_追加原本自己試験(ByVal ws As Worksheet)
    Dim fixture As Workbook, raw As Worksheet, balance As Worksheet, fs As Object, folder As String, path As String
    Dim saved As New Collection, imported As Collection, changed As New Collection, rec As Variant, dates As Object
    Dim labels As Variant, c As Long, oldEvents As Boolean, oldSecurity As Long, oldAlerts As Boolean
    Dim n As Long, errNo As Long, msg As String, ok As Boolean, created As Boolean
    oldEvents = Application.EnableEvents: oldSecurity = Application.AutomationSecurity: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.BuildPath(fs.GetSpecialFolder(2).Path, "mmf-append-" & fs.GetTempName)
    fs.CreateFolder folder
    created = True
    path = fs.BuildPath(folder, "synthetic.xlsx")
    Set fixture = Application.Workbooks.Add(xlWBATWorksheet)
    fixture.Date1904 = False
    Set raw = fixture.Worksheets(1)
    raw.Name = "SYNTH"
    raw.Range("A2").Value2 = "synthetic｜USD｜synthetic"
    labels = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    For c = 0 To UBound(labels)
        raw.Cells(5, c + 1).Value2 = labels(c)
    Next c
    raw.Range("A6").Value2 = 45002#: raw.Range("B6").Value2 = "買付": raw.Range("C6").Value2 = 5#: raw.Range("F6").Value2 = 5#
    raw.Range("A7").Value2 = 45003#: raw.Range("B7").Value2 = "再投資": raw.Range("C7").Value2 = 10#: raw.Range("F7").Value2 = 10#: raw.Range("G7").Value2 = 1400#
    raw.Range("H7").Value2 = 45005#
    raw.Range("K7").Value2 = "synthetic.pdf": raw.Range("L7").Value2 = 2#
    raw.Range("A8").Value2 = 45004#: raw.Range("B8").Value2 = "売付": raw.Range("E8").Value2 = 3#: raw.Range("F8").Value2 = 3#
    fixture.SaveAs Filename:=path, FileFormat:=xlOpenXMLWorkbook
    Set raw = Nothing
    fixture.Close SaveChanges:=False
    Set fixture = Nothing

    ws.Cells.Clear
    ws.Range("A11:I510").Locked = False
    ws.Range("H11:H510").NumberFormat = "@"
    ws.Protect Password:="1234"
    Application.AutomationSecurity = 3
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", 45002#)
    If n <> 2 Or ws.Range("A11").Value2 <> 45003# Or ws.Range("B11").Value2 <> 7# Or ws.Range("C11").Value2 <> "買付" Then Err.Raise vbObjectError + 987, , "追加原本抽出 FAIL"
    If ws.Range("E11").Value2 <> 10# Or ws.Range("G11").Value2 <> 1400# Or InStr(CStr(ws.Range("H11").Value2), "synthetic.pdf") = 0 Then Err.Raise vbObjectError + 987, , "追加原本証跡 FAIL"
    If ws.Range("K11").Value2 <> 45005# Or Not ws.Range("K11").Locked Then Err.Raise vbObjectError + 987, , "追加原本受渡日 FAIL"
    If Not IsEmpty(ws.Range("K12").Value2) Then Err.Raise vbObjectError + 987, , "空欄の受渡日を保持 FAIL"
    If ws.Range("A12").Value2 <> 45004# Or ws.Range("C12").Value2 <> "売付" Or ws.Range("E12").Value2 <> 3# Or Not IsEmpty(ws.Range("G12").Value2) Then Err.Raise vbObjectError + 987, , "追加原本売付 FAIL"
    If Application.CountA(ws.Range("D11:D510")) <> 0 Or Application.CountA(ws.Range("I11:I510")) <> 0 Or ws.Range("H11").HasFormula Then Err.Raise vbObjectError + 987, , "追加原本未確定 FAIL"
    If Application.AutomationSecurity <> 3 Or Application.EnableEvents Then Err.Raise vbObjectError + 987, , "追加原本設定復元 FAIL"

    Set imported = MMF移管_再照合原本読込(path, "SYNTH|USD", 45002#)
    saved.Add Array(45003#, 1#, "BUY", "特定口座", Empty, Empty, Empty, Empty, Empty, 10#, 10#, 1400#, "SYNTH!7 / synthetic.pdf p.2", "0007")
    saved.Add Array(45004#, 1#, "SELL", "特定口座", Empty, Empty, Empty, Empty, Empty, 3#, 3#, 510#, "SYNTH!8 /  p.", "0008")
    saved.Add Array(45005#, 1#, "BUY", "特定口座", Empty, Empty, Empty, Empty, Empty, 11#, 11#, 1500#, "SYNTH!7 / synthetic.pdf p.2", "0009")
    Set dates = CreateObject("Scripting.Dictionary")
    dates.Add MMF移管_追加受渡日キー(saved(1)), ws.Range("K11").Value2
    If MMF移管_追加原本履歴照合(saved, imported, 45002#, dates) <> 2 Then _
        Err.Raise vbObjectError + 987, , "追加原本再照合 FAIL"
    If Application.CountA(ws.Range("A11:J510")) <> 13 Or ws.Range("G11").Value2 <> 1400# Then _
        Err.Raise vbObjectError + 987, , "追加原本再照合の入力保全 FAIL"
    rec = imported(1): rec(6) = 1500#
    changed.Add rec
    changed.Add imported(2)
    On Error Resume Next
    n = MMF移管_追加原本履歴照合(saved, changed, 45002#)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "追加原本再照合の金額変更拒否 FAIL"
    Set changed = New Collection
    rec = imported(1): rec(9) = 45006#
    changed.Add rec
    changed.Add imported(2)
    On Error Resume Next
    n = MMF移管_追加原本履歴照合(saved, changed, 45002#, dates)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "追加原本再照合の受渡日変更拒否 FAIL"
    Set changed = New Collection
    changed.Add imported(1)
    changed.Add imported(1)
    On Error Resume Next
    n = MMF移管_追加原本履歴照合(saved, changed, 45002#)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "追加原本再照合の重複拒否 FAIL"

    ' A later row must not conceal a historical correction in a repeated import.
    ws.Range("A12:I510").ClearContents
    On Error Resume Next
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", 45003#, 12)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 967 Or Application.CountA(ws.Range("A12:J510")) <> 0 Or ws.Range("G11").Value2 <> 1400# Then _
        Err.Raise vbObjectError + 987, , "追加原本重複期間の拒否 FAIL"

    ' Reopen the same source to establish that the import did not modify it.
    Set fixture = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set raw = fixture.Worksheets(1)
    If raw.Range("G7").Value2 <> 1400# Or raw.Range("A8").Value2 <> 45004# Or Not IsEmpty(raw.Range("G8").Value2) Then Err.Raise vbObjectError + 987, , "追加原本保全 FAIL"
    raw.Range("G8").Formula = "=1+1"
    fixture.Save
    Set raw = Nothing
    fixture.Close SaveChanges:=False
    Set fixture = Nothing
    ws.Unprotect Password:="1234"
    ws.Range("A11:K510").ClearContents
    ws.Protect Password:="1234"
    On Error Resume Next
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", 45002#)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 967 Or Application.CountA(ws.Range("A11:I510")) <> 0 Then Err.Raise vbObjectError + 987, , "追加原本数式拒否 FAIL"
    If Application.AutomationSecurity <> 3 Or Application.EnableEvents Then Err.Raise vbObjectError + 987, , "追加原本失敗設定復元 FAIL"

    Set fixture = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set raw = fixture.Worksheets(1)
    raw.Range("A6").Value2 = CDbl(DateSerial(2024, 1, 10))
    raw.Range("A7").Value2 = CDbl(DateSerial(2024, 1, 11))
    raw.Range("A8").Value2 = CDbl(DateSerial(2024, 2, 10))
    raw.Range("H7").ClearContents
    raw.Range("G8").ClearContents
    Set balance = fixture.Worksheets.Add(After:=raw)
    balance.Name = "残高照合"
    balance.Range("A5:L5").Value2 = Array("基準日", "銘柄", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", _
        "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    balance.Range("A6:L6").Value2 = Array(CDbl(DateSerial(2024, 3, 31)), "SYNTH", "USD", 42#, 30#, 15#, 3#, 12#, 0#, "一致", "synthetic.pdf", 3#)
    Set raw = Nothing: Set balance = Nothing
    fixture.Save
    fixture.Close SaveChanges:=False
    Set fixture = Nothing
    On Error Resume Next
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", CDbl(DateSerial(2023, 12, 31)), 11, 2024, 31#)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 987 Or Application.CountA(ws.Range("A11:J510")) <> 0 Then _
        Err.Raise vbObjectError + 987, , "翌年原本期首不一致の拒否 FAIL"
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", CDbl(DateSerial(2023, 12, 31)), 11, 2024, 30#)
    If n <> 3 Or ws.Range("A11").Value2 <> CDbl(DateSerial(2024, 1, 10)) Then _
        Err.Raise vbObjectError + 987, , "繰越残高と一致する翌年原本取込 FAIL"
    ws.Range("A11:I510").ClearContents

    Set fixture = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set raw = fixture.Worksheets("SYNTH")
    Set balance = fixture.Worksheets("残高照合")
    raw.Range("A6:L8").ClearContents
    balance.Range("D6:I6").Value2 = Array(30#, 30#, 0#, 0#, 0#, 0#)
    balance.Range("A7:L7").Value2 = Array(CDbl(DateSerial(2024, 6, 30)), "SYNTH", "USD", 30#, 30#, 0#, 0#, 0#, 0#, "一致", "synthetic.pdf", 4#)
    balance.Range("I6:K6").Value2 = Array(1#, "不一致", Empty)
    fixture.Save
    Set raw = Nothing: Set balance = Nothing
    fixture.Close SaveChanges:=False
    Set fixture = Nothing
    On Error Resume Next
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", CDbl(DateSerial(2023, 12, 31)), 11, 2024, 30#)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 972 Or Application.CountA(ws.Range("A11:J510")) <> 0 Then _
        Err.Raise vbObjectError + 987, , "第1四半期の残高証跡不一致拒否 FAIL"
    Set fixture = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set balance = fixture.Worksheets("残高照合")
    balance.Range("I6:K6").Value2 = Array(0#, "一致", "synthetic.pdf")
    Set balance = Nothing
    fixture.Save
    fixture.Close SaveChanges:=False
    Set fixture = Nothing
    n = MMF移管_追加原本経路(ws, path, "SYNTH|USD", CDbl(DateSerial(2023, 12, 31)), 11, 2024, 30#)
    If n <> 0 Or Application.CountA(ws.Range("A11:J510")) <> 0 Then _
        Err.Raise vbObjectError + 987, , "無取引翌年の繰越・原本照合 FAIL"
    ws.Unprotect Password:="1234"
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set raw = Nothing
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    If created Then fs.DeleteFolder folder, True
    Application.AutomationSecurity = oldSecurity
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "追加原本経路自己試験 FAIL: " & msg
End Sub

Private Sub MMF移管_追加開始残高照合(ByVal ws As Worksheet, ByVal state As Variant)
    Dim r As Long, c As Long, balance As Variant
    For r = 7 To 8
        balance = state(r - 2)
        For c = 2 To 4
            If ws.Cells(r, c).HasFormula Or Not ws.Cells(r, c).Locked Then Err.Raise vbObjectError + 994, , "開始残高証跡が不正です。"
            If MMF移管_数値(ws.Cells(r, c).Value2, "追加開始残高") <> CDbl(balance(c - 2)) Then Err.Raise vbObjectError + 994, , "開始残高が変化しました。"
        Next c
    Next r
End Sub

' The smoke runner builds the macro-enabled fixture before entering VBA.
Public Function MMFTransferMacroEnabledImportTest(ByVal fixturePath As String, _
                                                   ByVal legacyMacroPath As String) As String
    Dim tempBook As Workbook, dest As Worksheet, n As Long
    Dim oldEvents As Boolean, oldSecurity As Long, errNo As Long, message As String
    Dim rejected As Long, viewCount As Long
    oldEvents = Application.EnableEvents: oldSecurity = Application.AutomationSecurity
    On Error GoTo Failed
    Application.EnableEvents = False
    Set tempBook = Application.Workbooks.Add(xlWBATWorksheet)
    Set dest = tempBook.Worksheets(1)
    dest.Range("A11:J510").Locked = False
    dest.Range("H11:H510").NumberFormat = "@"
    dest.Protect Password:="1234"
    Application.AutomationSecurity = 2
    Application.EnableEvents = True
    viewCount = Application.ProtectedViewWindows.Count
    n = MMF移管_追加原本経路(dest, fixturePath, "SYNTH|USD", 45002#)
    If n <> 2 Or dest.Range("A11").Value2 <> 45003# Or dest.Range("G11").Value2 <> 1400# Then _
        Err.Raise vbObjectError + 987, , "XLSM原本の抽出額 FAIL"
    If dest.Range("C11").Value2 <> "買付" Or dest.Range("C12").Value2 <> "売付" Then _
        Err.Raise vbObjectError + 987, , "XLSM原本の取引種別 FAIL"
    If Not IsEmpty(dest.Range("G12").Value2) Or Not IsEmpty(dest.Range("D11").Value2) Or Not IsEmpty(dest.Range("I11").Value2) Then _
        Err.Raise vbObjectError + 987, , "XLSM原本の確認欄 FAIL"
    If Application.AutomationSecurity <> 2 Or Not Application.EnableEvents Then _
        Err.Raise vbObjectError + 987, , "XLSM原本取込後のExcel設定復元 FAIL"
    If Application.ProtectedViewWindows.Count <> viewCount Then _
        Err.Raise vbObjectError + 987, , "XLSM原本の保護ビュー閉鎖 FAIL"
    On Error Resume Next
    n = MMF移管_追加原本経路(dest, legacyMacroPath, "SYNTH|USD", 45004#, 13)
    rejected = Err.Number
    Err.Clear
    On Error GoTo Failed
    If rejected <> MMF原本_旧マクロエラー Or Application.ProtectedViewWindows.Count <> viewCount _
       Or Application.CountA(dest.Range("A13:J510")) <> 0 Then
        Err.Raise vbObjectError + 987, , "Excel 4.0マクロシートの拒否・原本閉鎖 FAIL"
    End If
    If Application.AutomationSecurity <> 2 Or Not Application.EnableEvents Then _
        Err.Raise vbObjectError + 987, , "Excel 4.0マクロシート拒否後のExcel設定復元 FAIL"
    MMFTransferMacroEnabledImportTest = "PASS"
    GoTo Finish
Failed:
    errNo = Err.Number: message = Err.Description
Finish:
    On Error Resume Next
    Application.EnableEvents = False
    Set dest = Nothing
    If Not tempBook Is Nothing Then tempBook.Close SaveChanges:=False
    Application.AutomationSecurity = oldSecurity
    Application.EnableEvents = oldEvents
    On Error GoTo 0
    If errNo <> 0 Then Err.Raise errNo, , message
End Function

Public Function MMF移管_追加入力候補(ByVal inputWs As Worksheet, Optional ByVal approvedRows As Long = -1, _
                                        Optional ByVal allowEmpty As Boolean = False) As Collection
    Dim state As Variant, ev As Collection, r As Long
    If Not (inputWs.Parent Is ThisWorkbook) Or Not inputWs.ProtectContents Then Err.Raise vbObjectError + 994, , "保護済み追加入力表が必要です。"
    If CStr(inputWs.Range("A1").Value2) <> "移管後追加入力（未反映・申告資料不可）" Then Err.Raise vbObjectError + 994, , "追加入力形式が不正です。"
    state = MMF移管_統合残高候補()
    For r = 2 To 5
        If inputWs.Cells(r, 2).HasFormula Or Not inputWs.Cells(r, 2).Locked Then Err.Raise vbObjectError + 994, , "追加開始証跡が不正です。"
    Next r
    If CStr(inputWs.Range("B2").Value2) <> CStr(state(0)) Or CStr(inputWs.Range("B3").Value2) <> CStr(state(1)) Or CStr(inputWs.Range("B4").Value2) <> CStr(state(2)) Or MMF移管_数値(inputWs.Range("B5").Value2, "追加基準日") <> CDbl(state(4)) Then Err.Raise vbObjectError + 994, , "追加開始情報が変化しました。"
    Call MMF移管_追加開始残高照合(inputWs, state)
    Set ev = MMF移管_入力イベント(inputWs, CDbl(state(4)), False, approvedRows)
    If ev.Count = 0 Then
        If approvedRows < 0 And Not allowEmpty Then Err.Raise vbObjectError + 994, , "追加する取引がありません。"
        Set MMF移管_追加入力候補 = MMF移管_統合履歴候補()
        Exit Function
    End If
    Dim item As Variant
    For Each item In ev
        If CStr(item(2)) = "TRANSFER" Then Err.Raise vbObjectError + 994, , "追加入力は通常売買に限ります。"
    Next item
    Set MMF移管_追加入力候補 = MMF移管_追加統合候補(ev)
End Function

Public Function MMF移管_追加統合候補(ByVal events As Collection) As Collection
    Dim prior As Collection, later As Collection, state As Variant
    Set prior = MMF移管_統合履歴候補()
    state = MMF移管_統合残高候補()
    Call MMF移管_追加境界照合(prior, state)
    Set later = MMF移管_追加試算(state(5), state(6), CDbl(state(4)), events, CStr(state(2)))
    Set MMF移管_追加統合候補 = MMF移管_追加連結(prior, later)
End Function

' Both read-only projections must agree before starting the appended calculation.
Private Sub MMF移管_追加境界照合(ByVal prior As Collection, ByVal state As Variant)
    Dim rec As Variant, actual As Variant, expected As Variant, a As Long, i As Long
    If prior Is Nothing Then GoTo Invalid
    If prior.Count = 0 Then GoTo Invalid
    rec = prior(prior.Count)
    If Not IsArray(rec) Then GoTo Invalid
    If LBound(rec) <> 0 Or (UBound(rec) <> 8 And UBound(rec) <> 13) Then GoTo Invalid
    If CDbl(rec(0)) <> CDbl(state(4)) Then GoTo Invalid
    For a = 0 To 1
        actual = rec(4 + a): expected = state(5 + a)
        For i = 0 To 2
            If CDbl(actual(i)) <> CDbl(expected(i)) Then GoTo Invalid
        Next i
    Next a
    If IsEmpty(rec(8)) <> IsEmpty(state(7)) Then GoTo Invalid
    If Not IsEmpty(rec(8)) Then
        If CDbl(rec(8)) <> CDbl(state(7)) Then GoTo Invalid
    End If
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "既存履歴と追加開始残高が不一致です。再計算・確認が必要です。"
End Sub

Private Function MMF移管_追加連結(ByVal prior As Collection, ByVal later As Collection) As Collection
    Dim joined As New Collection, rec As Variant, lastDay As Double
    If prior.Count = 0 Or later.Count = 0 Then Err.Raise vbObjectError + 995, , "追加履歴が空です。"
    For Each rec In prior
        joined.Add rec
    Next rec
    rec = prior(prior.Count): lastDay = CDbl(rec(0))
    Dim lastSeq As Double
    For Each rec In later
        If CDbl(rec(0)) <= lastDay Then
            If CDbl(rec(0)) <> lastDay Or lastSeq = 0# Or CDbl(rec(1)) <= lastSeq Then Err.Raise vbObjectError + 995, , "追加履歴の日付・順序が重複しています。"
        End If
        lastDay = CDbl(rec(0)): lastSeq = CDbl(rec(1))
        joined.Add rec
    Next rec
    Set MMF移管_追加連結 = joined
End Function

Private Function MMF移管_約定ID(ByVal value As Variant) As String
    Dim id As String, i As Long, ch As String
    If IsError(value) Or IsNull(value) Then GoTo Invalid
    If IsEmpty(value) Then Exit Function
    If VarType(value) <> vbString Then GoTo Invalid
    id = UCase$(Trim$(CStr(value)))
    If Len(id) > 80 Then GoTo Invalid
    For i = 1 To Len(id)
        ch = Mid$(id, i, 1)
        If Not ch Like "[A-Z0-9_-]" Then GoTo Invalid
    Next i
    MMF移管_約定ID = id
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "約定IDは証券会社の番号を半角英数字・ハイフン・アンダースコアで入力してください。"
End Function

Private Function MMF移管_追加試算(ByVal specific As Variant, ByVal general As Variant, ByVal lastDay As Double, ByVal events As Collection, ByVal ccy As String) As Collection
    Dim ev As Variant, seen As Object, economicSeen As Object, key As String, economicKey As String, evidence As String
    Dim ids As Object, normalized As New Collection, tradeId As String, idKey As String
    Set ids = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    Set economicSeen = CreateObject("Scripting.Dictionary")
    If events Is Nothing Then Err.Raise vbObjectError + 995, , "追加取引がありません。"
    If events.Count = 0 Then Err.Raise vbObjectError + 995, , "追加取引がありません。"
    For Each ev In events
        If Not IsArray(ev) Then Err.Raise vbObjectError + 995, , "追加取引形式が不正です。"
        If LBound(ev) <> 0 Or (UBound(ev) <> 7 And UBound(ev) <> 8) Then Err.Raise vbObjectError + 995, , "追加取引形式が不正です。"
        If MMF移管_数値(ev(0), "追加取引日") <= lastDay Then Err.Raise vbObjectError + 995, , "既存履歴と重複する日付は追加できません。"
        If CStr(ev(2)) <> "BUY" And CStr(ev(2)) <> "SELL" Then Err.Raise vbObjectError + 995, , "追加入力は通常売買に限ります。"
        evidence = Trim$(CStr(ev(7)))
        If evidence = "" Then Err.Raise vbObjectError + 995, , "追加取引の証跡がありません。"
        economicKey = CStr(MMF移管_数値(ev(0), "追加取引日")) & Chr$(30) & CStr(ev(2)) & Chr$(30) & CStr(ev(3)) & Chr$(30) & CStr(MMF移管_数値(ev(4), "数量")) & Chr$(30) & CStr(MMF移管_数値(ev(5), "外貨額")) & Chr$(30) & CStr(MMF移管_数値(ev(6), "円貨額"))
        key = economicKey & Chr$(30) & evidence
        If seen.Exists(key) Then Err.Raise vbObjectError + 995, , "追加取引の重複候補があります。資料と明細番号を確認してください。"
        tradeId = ""
        If UBound(ev) = 8 Then tradeId = MMF移管_約定ID(ev(8))
        ' 同日・同口座で同じ約定IDは、金額や証跡が違っても拒否。
        If tradeId <> "" Then
            idKey = CStr(MMF移管_数値(ev(0), "追加取引日")) & Chr$(30) & CStr(ev(3)) & Chr$(30) & tradeId
            If ids.Exists(idKey) Then Err.Raise vbObjectError + 995, , "同じ約定IDが重複しています。"
            ids.Add idKey, True
        End If
        If economicSeen.Exists(economicKey) Then
            If tradeId = "" Or CStr(economicSeen(economicKey)) = "" Then Err.Raise vbObjectError + 995, , "追加取引の重複候補（別証跡・同一条件）があります。全行の約定IDを原本で確認してください。"
        Else
            economicSeen.Add economicKey, tradeId
        End If
        seen.Add key, True
        ' 確認済み取引の証跡・約定IDを計算結果にも保持する。
        normalized.Add Array(ev(0), ev(1), ev(2), ev(3), ev(4), ev(5), ev(6), evidence, tradeId)
    Next ev
    Set MMF移管_追加試算 = MMF移管_時系列試算(specific, general, normalized, ccy)
End Function

Public Function MMF移管_統合残高候補() As Variant
    Dim journal As Worksheet, result As Collection, rec As Variant
    Dim code As String, label As String, ccy As String, baseline As Double
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    Set result = MMF移管_履歴検証(journal, code, label, ccy, baseline)
    If result.Count = 0 Then Err.Raise vbObjectError + 995, , "移管履歴が空です。"
    rec = result(result.Count)
    MMF移管_統合残高候補 = Array(code, label, ccy, baseline, rec(0), rec(4), rec(5), rec(8))
End Function

' 独立した確認用シート。正式まとめ表は上書きしない。
' Read-only projection of validated pre-transfer ledger snapshots.
Public Function MMF移管_商品別取得費履歴(ByVal code As String, ByRef label As String, ByRef ccy As String, ByRef opening As Variant, _
        Optional ByVal account As String = "一般口座", Optional ByVal requireConfirmedYen As Boolean = False) As Collection
    Dim gen As Worksheet, spec As Worksheet, ledger As Worksheet, history As Worksheet, summary As Worksheet, journal As Worksheet
    Dim replay As Collection, rec As Variant, integrated As Boolean
    Call MMF移管_選択銘柄保管確認(code)
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    If account = "一般口座" Then Set ledger = gen Else Set ledger = spec
    If MMF銘柄_口座種別(ledger) <> account Then Err.Raise vbObjectError + 610, , "取得費計算の対象口座が不正です。"
    If CStr(ledger.Range("F3").Value2) <> ccy Then Err.Raise vbObjectError + 610, , "銘柄一覧と口座台帳の通貨が一致しません。"
    If ledger.Range("F3").HasFormula Or ledger.Range("B4").HasFormula Or ledger.Range("D4").HasFormula Or ledger.Range("F4").HasFormula Then _
        Err.Raise vbObjectError + 610, , "通貨と期首取得費には確認済みの値を使用してください。"
    opening = Array(ledger.Range("B4").Value2, ledger.Range("D4").Value2, ledger.Range("F4").Value2)
    If MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then
        Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
        Set replay = MMF移管_保存済統合候補(True)
        integrated = (StrComp(CStr(journal.Range("B2").Value2), code, vbBinaryCompare) = 0)
    Else
        Call MMF移管_通常処理停止(ledger)
    End If
    If Not integrated Then
        Call MMF銘柄_株式元台帳照合
        Set replay = MMF移管_既存履歴投影(spec, gen, 2958465#)
    End If
    For Each rec In replay
        If CStr(rec(3)) = account And _
           (CStr(rec(2)) = "既存買付" Or CStr(rec(2)) = "既存売付") Then
            Call MMF移管_取引円貨額照合(ledger, ccy, rec, requireConfirmedYen)
        End If
    Next rec
    Set MMF移管_商品別取得費履歴 = replay
End Function

' 旧計算列の式を書き換えられても、確認値から円貨額を再現できなければ採用しない。
Private Sub MMF移管_取引円貨額照合(ByVal ws As Worksheet, ByVal ccy As String, ByVal rec As Variant, _
                                    ByVal requireConfirmedYen As Boolean)
    Dim row As Long, raw As Variant, hasFormula As Variant
    Dim foreign As Double, yen As Double, rate As Variant
    row = CLng(rec(1))
    hasFormula = ws.Cells(row, 1).Resize(1, 10).HasFormula
    If IsNull(hasFormula) Then GoTo Invalid
    If CBool(hasFormula) Then GoTo Invalid
    raw = ws.Cells(row, 1).Resize(1, 10).Value2
    If IsEmpty(raw(1, 6)) And CStr(rec(2)) = "既存買付" Then
        foreign = MMF移管_数値(raw(1, 3), "買付数量") * MMF移管_数値(raw(1, 4), "買付単価")
    Else
        foreign = MMF移管_数値(raw(1, 6), "確認外貨額")
    End If
    If ccy = "JPY" Then
        yen = foreign
        If Not IsEmpty(raw(1, 7)) Then
            If MMF移管_数値(raw(1, 7), "確認円貨額") <> yen Then GoTo Invalid
        End If
    ElseIf Not IsEmpty(raw(1, 7)) Then
        yen = MMF移管_数値(raw(1, 7), "確認円貨額")
    Else
        If requireConfirmedYen Then _
            Err.Raise vbObjectError + 610, , "この商品の既存取引には資料で確認した円貨額が必要です。台帳行：" & row
        rate = raw(1, 9)
        If IsEmpty(rate) Then rate = MMF為替_取得(raw(1, 1), raw(1, 8), ccy)
        If IsError(rate) Then GoTo Invalid
        rate = MMF移管_数値(rate, "確認為替レート")
        If rate <= 0# Then GoTo Invalid
        yen = ws.Application.WorksheetFunction.Round(foreign * CDbl(rate), 0)
    End If
    Call MMF移管_統合数値照合(foreign, CDbl(rec(10)))
    If yen <> CDbl(rec(11)) Then GoTo Invalid
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 610, , "株式の計算欄が確認済み外貨額・円貨額・為替レートと一致しません。台帳行：" & row
End Sub

Private Function MMF移管_既存履歴投影(ByVal spec As Worksheet, ByVal gen As Worksheet, ByVal baseline As Double) As Collection
    Dim result As New Collection, ws As Worksheet, states(1 To 2) As Variant
    Dim pos(1 To 2) As Long, last(1 To 2) As Long, days(1 To 2) As Double
    Dim a As Long, c As Long, chosen As Long, r As Long, day As Double, checked As Variant, lastDay As Double
    For a = 1 To 2
        If a = 1 Then Set ws = spec Else Set ws = gen
        checked = MMF移管_最新残高(ws, lastDay)
        If lastDay > baseline Then Err.Raise vbObjectError + 995, , "開始基準日後の既存取引があります。"
        states(a) = Array(ws.Range("B4").Value2, ws.Range("D4").Value2, ws.Range("F4").Value2)
        pos(a) = 12: last(a) = 11
        For c = 1 To 10
            last(a) = Application.Max(last(a), ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
        Next c
    Next a
    Do
        For a = 1 To 2
            If a = 1 Then Set ws = spec Else Set ws = gen
            days(a) = 2958466#
            Do While pos(a) <= last(a)
                If Application.CountA(ws.Range("A" & pos(a) & ":J" & pos(a))) > 0 Then
                    days(a) = CDbl(ws.Cells(pos(a), "A").Value2)
                    Exit Do
                End If
                pos(a) = pos(a) + 1
            Loop
        Next a
        If days(1) = 2958466# And days(2) = 2958466# Then Exit Do
        chosen = 1
        If days(2) < days(1) Then chosen = 2
        If chosen = 1 Then Set ws = spec Else Set ws = gen
        r = pos(chosen): day = days(chosen)
        states(chosen) = Array(ws.Cells(r, "T").Value2, ws.Cells(r, "U").Value2, ws.Cells(r, "V").Value2)
        result.Add MMF移管_既存取引行(ws, r, day, MMF銘柄_口座種別(ws), states(1), states(2))
        pos(chosen) = r + 1
    Loop
    If result.Count > 0 Then
        Dim firstRec As Variant, initialS As Variant, initialG As Variant
        firstRec = result(1)
        initialS = Array(spec.Range("B4").Value2, spec.Range("D4").Value2, spec.Range("F4").Value2)
        initialG = Array(gen.Range("B4").Value2, gen.Range("D4").Value2, gen.Range("F4").Value2)
        ' Zero opening balances are evidence too. Avoid creating a prior-year zero period.
        day = CDbl(firstRec(0))
        If day > 61# And CDbl(initialS(0)) + CDbl(initialG(0)) > 0# Then day = day - 1#
        result.Add Array(day, 0#, "期首残高（初回取引前）", "", initialS, initialG), Before:=1
    End If
    Set MMF移管_既存履歴投影 = result
End Function

' Carry calculated legacy amounts without inventing source PDF evidence or FX profit.
Private Function MMF移管_既存取引行(ByVal ws As Worksheet, ByVal r As Long, ByVal day As Double, ByVal acct As String, ByVal sp As Variant, ByVal gn As Variant) As Variant
    Dim q As Double, fx As Double, yen As Double, basis As Double, profit As Variant, unit As Variant
    Dim kind As String, proof As String, raw As Variant, c As Long
    If CStr(ws.Range("M11").Value2) <> "買付価額・外貨" Or CStr(ws.Range("N11").Value2) <> "買付価額・円" Then GoTo Invalid
    If CStr(ws.Range("O11").Value2) <> "売付価額・外貨" Or CStr(ws.Range("P11").Value2) <> "売付価額・円" Then GoTo Invalid
    If CStr(ws.Range("R11").Value2) <> "売却取得費・円" Or CStr(ws.Range("S11").Value2) <> "売却損益・円" Then GoTo Invalid
    For c = 13 To 19
        If Not ws.Cells(r, c).HasFormula Then GoTo Invalid
        If IsError(ws.Cells(r, c).Value2) Then GoTo Invalid
    Next c
    raw = ws.Cells(r, "E").Value2
    If Len(CStr(raw)) > 0 Then q = MMF移管_数値(raw, "既存売付数量")
    If q > 0# Then
        kind = "既存売付"
        fx = MMF移管_数値(ws.Cells(r, "O").Value2, "既存売付外貨額")
        yen = MMF移管_数値(ws.Cells(r, "P").Value2, "既存売付円貨額")
        basis = MMF移管_数値(ws.Cells(r, "R").Value2, "既存売却取得費")
        raw = ws.Cells(r, "S").Value2
        If IsEmpty(raw) Or VarType(raw) = vbString Or VarType(raw) = vbBoolean Or Not IsNumeric(raw) Then GoTo Invalid
        profit = CDbl(raw)
        If Abs(CDbl(profit) - (yen - basis)) > Application.Max(0.00000001, Abs(yen) * 0.00000000000001) Then GoTo Invalid
    Else
        kind = "既存買付"
        q = MMF移管_数値(ws.Cells(r, "C").Value2, "既存買付数量")
        fx = MMF移管_数値(ws.Cells(r, "M").Value2, "既存買付外貨額")
        yen = MMF移管_数値(ws.Cells(r, "N").Value2, "既存買付円貨額")
        profit = Empty
    End If
    If q <= 0# Then GoTo Invalid
    If CDbl(gn(0)) > 0# Then unit = CDbl(gn(2)) / CDbl(gn(0))
    proof = "台帳参照:" & ws.Name & "!A" & CStr(r) & ":V" & CStr(r)
    raw = ws.Cells(r, "J").Value2
    If IsError(raw) Then GoTo Invalid
    If Len(CStr(raw)) > 0 Then proof = proof & " / 備考:" & CStr(raw)
    MMF移管_既存取引行 = Array(day, CDbl(r), kind, acct, sp, gn, Empty, profit, unit, q, fx, yen, proof, "")
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "既存取引の計算列・損益が不整合：" & ws.Name & "!" & CStr(r)
End Function

Private Function MMF移管_履歴連結(ByVal prior As Collection, ByVal later As Collection, ByVal baseline As Double, ByVal openingS As Variant, ByVal openingG As Variant) As Collection
    Dim joined As New Collection, rec As Variant, a As Variant, b As Variant, i As Long, prev As Double
    If later.Count = 0 Then Err.Raise vbObjectError + 995, , "移管履歴が空です。"
    For Each rec In prior
        If CDbl(rec(0)) < prev Or CDbl(rec(0)) > baseline Then Err.Raise vbObjectError + 995, , "既存履歴の日付が不正です。"
        prev = CDbl(rec(0))
        joined.Add rec
    Next rec
    If prior.Count > 0 Then
        rec = prior(prior.Count): a = rec(4): b = rec(5)
        For i = 0 To 2
            If CDbl(a(i)) <> CDbl(openingS(i)) Or CDbl(b(i)) <> CDbl(openingG(i)) Then Err.Raise vbObjectError + 995, , "移管開始境界残高が不一致です。"
        Next i
    End If
    joined.Add Array(baseline, 0#, "移管開始残高", "", openingS, openingG)
    prev = baseline
    For Each rec In later
        If CDbl(rec(0)) <= baseline Or CDbl(rec(0)) < prev Then Err.Raise vbObjectError + 995, , "移管後履歴の日付が不正です。"
        prev = CDbl(rec(0))
        joined.Add rec
    Next rec
    Set MMF移管_履歴連結 = joined
End Function

Private Sub MMF移管_まとめ行出力(ByVal out As Worksheet, ByVal baseline As Double, ByVal openingS As Variant, ByVal openingG As Variant, ByVal result As Collection)
    Dim r As Long, i As Long, rowData As Variant, rec As Variant
    With out
        r = 6
        rowData = MMF口座_移管残高行(baseline, openingS, openingG)
        rowData(3) = "開始残高"
        For i = 1 To 8
            .Cells(r, i).Value = rowData(i)
        Next i
        For Each rec In result
            r = r + 1
            rowData = MMF口座_移管残高行(CDbl(rec(0)), rec(4), rec(5))
            rowData(3) = CStr(rec(2)) & " / " & CStr(rec(3)) & " / 順序 " & CStr(rec(1))
            For i = 1 To 8
                .Cells(r, i).Value = rowData(i)
            Next i
        Next rec
        .Range("A6:B" & r).NumberFormat = "yyyy/mm/dd"
        .Range("D6:H" & r).NumberFormat = "#,##0.########"
    End With
End Sub

Private Function MMF移管_期間集約(ByVal joined As Collection, ByVal monthly As Boolean) As Collection
    Dim result As New Collection, rec As Variant, lastRec As Variant, period As Double, nextPeriod As Double
    For Each rec In joined
        If monthly Then
            nextPeriod = CDbl(DateSerial(Year(CDate(rec(0))), Month(CDate(rec(0))) + 1, 0))
        Else
            nextPeriod = CDbl(DateSerial(Year(CDate(rec(0))), 12, 31))
        End If
        If period <> 0# And nextPeriod <> period Then
            result.Add Array(period, 0#, "期間末残高", "", lastRec(4), lastRec(5))
            Do
                If monthly Then
                    period = CDbl(DateSerial(Year(CDate(period)), Month(CDate(period)) + 2, 0))
                Else
                    period = CDbl(DateSerial(Year(CDate(period)) + 1, 12, 31))
                End If
                If period >= nextPeriod Then Exit Do
                result.Add Array(period, 0#, "無取引期間末残高", "", lastRec(4), lastRec(5))
            Loop
        End If
        period = nextPeriod
        lastRec = rec
    Next rec
    If period <> 0# Then result.Add Array(lastRec(0), 0#, "最終取引日現在", "", lastRec(4), lastRec(5))
    Set MMF移管_期間集約 = result
End Function

Private Sub MMF移管_統合行出力(ByVal out As Worksheet, ByVal joined As Collection)
    Dim rec As Variant, rowData As Variant, r As Long, i As Long
    r = 5
    For Each rec In joined
        r = r + 1
        rowData = MMF口座_移管残高行(CDbl(rec(0)), rec(4), rec(5))
        rowData(3) = CStr(rec(2))
        If CDbl(rec(1)) > 0# Then rowData(3) = rowData(3) & " / " & CStr(rec(3)) & " / " & CStr(rec(1))
        For i = 1 To 8
            out.Cells(r, i).Value = rowData(i)
        Next i
    Next rec
    out.Range("A6:B" & r).NumberFormat = "yyyy/mm/dd"
    out.Range("D6:H" & r).NumberFormat = "#,##0.########"
End Sub

Private Sub MMF移管_期間出力(ByVal out As Worksheet, ByVal records As Collection, ByVal firstCol As Long)
    Dim rec As Variant, rowData As Variant, r As Long, i As Long
    r = 5
    For Each rec In records
        r = r + 1
        rowData = MMF口座_移管残高行(CDbl(rec(0)), rec(4), rec(5))
        rowData(3) = rec(2)
        For i = 1 To 8
            out.Cells(r, firstCol + i - 1).Value = rowData(i)
        Next i
    Next rec
    If r > 5 Then
        out.Range(out.Cells(6, firstCol), out.Cells(r, firstCol + 1)).NumberFormat = "yyyy/mm/dd"
        out.Range(out.Cells(6, firstCol + 3), out.Cells(r, firstCol + 7)).NumberFormat = "#,##0.########"
    End If
End Sub

Private Sub MMF移管_印刷ボタン(ByVal ws As Worksheet, ByVal caption As String, ByVal macroName As String, ByVal target As Range)
    Dim shp As Shape
    Set shp = ws.Shapes.AddFormControl(xlButtonControl, target.Left, target.Top, target.Width, target.Height)
    shp.TextFrame.Characters.Text = caption
    shp.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
End Sub

Private Function MMF移管_印刷範囲(ByVal ws As Worksheet, ByVal firstCol As Long) As Range
    Dim lastRow As Long
    Select Case firstCol
        Case 1, 10, 19
        Case Else: Err.Raise vbObjectError + 995, , "印刷区分が不正です。"
    End Select
    lastRow = ws.Cells(ws.Rows.Count, firstCol).End(xlUp).Row
    If lastRow < 6 Then Err.Raise vbObjectError + 995, , "印刷対象がありません。"
    Set MMF移管_印刷範囲 = ws.Range(ws.Cells(4, firstCol), ws.Cells(lastRow, firstCol + 7))
End Function

Private Sub MMF移管_候補印刷(ByVal firstCol As Long)
    Dim ws As Worksheet, area As Range, oldArea As String, oldTitles As String, captured As Boolean, msg As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("移管まとめ候補")
    If Not (ActiveSheet Is ws) Then Exit Sub
    If Not ws.ProtectContents Or CStr(ws.Range("A1").Value2) <> "移管まとめ候補（未反映・申告資料不可）" Then Exit Sub
    Set area = MMF移管_印刷範囲(ws, firstCol)
    oldArea = ws.PageSetup.PrintArea: oldTitles = ws.PageSetup.PrintTitleRows: captured = True
    ws.PageSetup.PrintArea = area.Address
    ws.PageSetup.PrintTitleRows = "$4:$5"
    ws.PrintPreview
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    If captured Then
        ws.PageSetup.PrintArea = oldArea
        ws.PageSetup.PrintTitleRows = oldTitles
    End If
    On Error GoTo 0
    If Len(msg) > 0 Then MsgBox msg, vbExclamation
End Sub

Public Sub MMF移管_明細印刷()
    Call MMF移管_候補印刷(1)
End Sub

Public Sub MMF移管_年次印刷()
    Call MMF移管_候補印刷(10)
End Sub

Public Sub MMF移管_月次印刷()
    Call MMF移管_候補印刷(19)
End Sub

Public Sub MMF移管_まとめ候補作成()
    Dim rowData As Variant, out As Worksheet, existing As Worksheet, journal As Worksheet
    Dim label As String, ccy As String
    Dim joined As Collection
    Dim i As Long, oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, success As Boolean, msg As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    Set joined = MMF移管_統合履歴候補()
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    Call MMF移管_選択行確認(CStr(journal.Range("B2").Value2))
    label = CStr(journal.Range("B3").Value2)
    ccy = CStr(journal.Range("B4").Value2)
    For Each existing In ThisWorkbook.Worksheets
        If existing.Name = "移管まとめ候補" Then Err.Raise vbObjectError + 995, , "既存候補を上書きしません。"
    Next existing
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set out = ThisWorkbook.Worksheets.Add
    out.Name = "移管まとめ候補"
    With out
        .Range("A1").Value2 = "移管まとめ候補（未反映・申告資料不可）"
        .Range("A2").Value2 = "'" & label
        .Range("A3").Value2 = ccy
        .Range("A5:H5").Value = Array("基準日", "終了日", "備考", "特定口座数量", "一般口座数量", "一般取得単価（円）", "合計数量", "合計取得費（円）")
        Call MMF移管_統合行出力(out, joined)
        .Range("J5:Q5").Value = .Range("A5:H5").Value
        .Range("S5:Z5").Value = .Range("A5:H5").Value
        .Range("A4").Value2 = "明細（未反映・申告資料不可）"
        .Range("J4").Value2 = "年次残高（未反映・申告資料不可）"
        .Range("S4").Value2 = "月次残高（未反映・申告資料不可）"
        Call MMF移管_期間出力(out, MMF移管_期間集約(joined, False), 10)
        Call MMF移管_期間出力(out, MMF移管_期間集約(joined, True), 19)
        .Columns("J:Z").ColumnWidth = 20
        .Range("J5:Q5,S5:Z5").Font.Bold = True
        .PageSetup.PrintArea = .Range("A1:H" & (joined.Count + 5)).Address
        .PageSetup.Orientation = xlPortrait
        .PageSetup.PaperSize = xlPaperA4
        .PageSetup.Zoom = False
        .PageSetup.FitToPagesWide = 1
        .PageSetup.FitToPagesTall = False
        .PageSetup.PrintTitleRows = "$1:$5"
        .Columns("A:H").ColumnWidth = 20
        .Columns("C").ColumnWidth = 30
        .Range("A5:H5").Font.Bold = True
        Call MMF移管_印刷ボタン(out, "明細印刷", "MMF移管_明細印刷", .Range("D2:E2"))
        Call MMF移管_印刷ボタン(out, "年次印刷", "MMF移管_年次印刷", .Range("F2:G2"))
        Call MMF移管_印刷ボタン(out, "月次印刷", "MMF移管_月次印刷", .Range("H2:I2"))
        .Cells.Locked = True
        .Protect Password:="1234"
    End With
    out.Activate
    success = True
    msg = "移管まとめ候補を作成しました。正式台帳は未反映です。"
    GoTo Finish
Failed:
    msg = "移管まとめ候補作成中止：" & Err.Description
Finish:
    On Error Resume Next
    If captured Then
        If Not success Then
            Application.DisplayAlerts = False
            If Not out Is Nothing Then out.Delete
        End If
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    On Error GoTo 0
    MsgBox msg, vbInformation
End Sub

Public Sub MMF移管_追加まとめ候補作成()
    Dim rowData As Variant, out As Worksheet, existing As Worksheet, journal As Worksheet
    Dim label As String, ccy As String
    Dim joined As Collection
    Dim i As Long, oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, success As Boolean, msg As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    Set joined = MMF移管_追加入力候補(ThisWorkbook.Worksheets("移管後追加入力"))
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    Call MMF移管_選択行確認(CStr(journal.Range("B2").Value2))
    label = CStr(journal.Range("B3").Value2)
    ccy = CStr(journal.Range("B4").Value2)
    For Each existing In ThisWorkbook.Worksheets
        If existing.Name = "移管追加まとめ候補" Then Err.Raise vbObjectError + 995, , "既存候補を上書きしません。"
    Next existing
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set out = ThisWorkbook.Worksheets.Add
    out.Name = "移管追加まとめ候補"
    With out
        .Range("A1").Value2 = "移管追加まとめ候補（未反映・申告資料不可）"
        .Range("A2").Value2 = "'" & label
        .Range("A3").Value2 = ccy
        .Range("A5:H5").Value = Array("基準日", "終了日", "備考", "特定口座数量", "一般口座数量", "一般取得単価（円）", "合計数量", "合計取得費（円）")
        Call MMF移管_統合行出力(out, joined)
        .Range("J5:Q5").Value = .Range("A5:H5").Value
        .Range("S5:Z5").Value = .Range("A5:H5").Value
        .Range("A4").Value2 = "明細（未反映・申告資料不可）"
        .Range("J4").Value2 = "年次残高（未反映・申告資料不可）"
        .Range("S4").Value2 = "月次残高（未反映・申告資料不可）"
        Call MMF移管_期間出力(out, MMF移管_期間集約(joined, False), 10)
        Call MMF移管_期間出力(out, MMF移管_期間集約(joined, True), 19)
        .Columns("J:Z").ColumnWidth = 20
        .Range("J5:Q5,S5:Z5").Font.Bold = True
        .PageSetup.PrintArea = .Range("A1:H" & (joined.Count + 5)).Address
        .PageSetup.Orientation = xlPortrait
        .PageSetup.PaperSize = xlPaperA4
        .PageSetup.Zoom = False
        .PageSetup.FitToPagesWide = 1
        .PageSetup.FitToPagesTall = False
        .PageSetup.PrintTitleRows = "$1:$5"
        .Columns("A:H").ColumnWidth = 20
        .Columns("C").ColumnWidth = 30
        .Range("A5:H5").Font.Bold = True
        .Cells.Locked = True
        .Protect Password:="1234"
    End With
    out.Activate
    success = True
    msg = "移管追加まとめ候補を作成しました。正式台帳は未反映です。"
    GoTo Finish
Failed:
    msg = "移管追加まとめ候補作成中止：" & Err.Description
Finish:
    On Error Resume Next
    If captured Then
        If Not success Then
            Application.DisplayAlerts = False
            If Not out Is Nothing Then out.Delete
        End If
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    On Error GoTo 0
    MsgBox msg, vbInformation
End Sub

Public Sub MMF移管_履歴候補作成()
    Dim src As Worksheet, journal As Worksheet
    Dim ev As Collection, result As Collection, checked As Collection
    Dim s As Variant, g As Variant, item As Variant, rec As Variant, values As Variant, data() As Variant
    Dim code As String, label As String, ccy As String, baseline As Double, r As Long, c As Long, msg As String
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, success As Boolean
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    If MMF移管_履歴候補あり(True) Then Err.Raise vbObjectError + 995, , "現在の移管履歴がすでにあります。"
    Set src = ThisWorkbook.Worksheets("移管売買入力")
    Call MMF移管_選択行確認(CStr(src.Range("B2").Value2))
    Call MMF移管_選択銘柄保管確認(CStr(src.Range("B2").Value2))
    If MsgBox("同一名義・同一金融機関の特定→一般の払出資料・引継取得費・費用なし・売買金額・順序を確認済みですか？通常台帳には未反映です。以後、通常集計・印刷・取込・繰越を停止します。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    Set result = MMF移管_履歴再計算(src, "移管・売買時系列入力（未反映・申告資料不可）", ev, s, g, baseline, code, label, ccy)
    ReDim data(1 To ev.Count, 1 To 21)
    For r = 1 To ev.Count
        For c = 1 To 9
            item = src.Cells(10 + r, c).Value2
            If VarType(item) = vbString Then
                If Len(CStr(item)) > 0 Then data(r, c) = "'" & CStr(item)
            Else
                data(r, c) = item
            End If
        Next c
        rec = result(r): values = MMF移管_履歴結果列(rec)
        For c = 0 To 11
            data(r, 10 + c) = values(c)
        Next c
    Next r
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set journal = ThisWorkbook.Worksheets.Add(After:=src)
    journal.Name = JOURNAL_NAME
    With journal
        .Range("A1").Value2 = JOURNAL_TITLE
        .Range("A2").Value2 = "銘柄コード": .Range("B2").Value2 = "'" & code
        .Range("A3").Value2 = "銘柄名": .Range("B3").Value2 = "'" & label
        .Range("A4").Value2 = "通貨": .Range("B4").Value2 = ccy
        .Range("A5").Value2 = "開始基準日": .Range("B5").Value2 = baseline
        .Range("B5").NumberFormat = "yyyy/mm/dd"
        .Range("A6:D6").Value = Array("開始残高", "数量", "外貨取得費", "円貨取得費")
        .Range("A7").Value2 = "特定口座": .Range("B7:D7").Value = s
        .Range("A8").Value2 = "一般口座": .Range("B8:D8").Value = g
        .Range("A9").Value2 = "履歴候補。旧台帳未反映。売買は丸め前参考値。申告資料として使用禁止。"
        .Range("A10:U10").Value = Array("日付", "同日順序", "取引種別", "口座", "数量", "外貨額", "円貨額", "確認資料・明細番号", "確認", "特定数量", "特定外貨簿価", "特定円貨簿価", "一般数量", "一般外貨簿価", "一般円貨簿価", "一般取得単価（円）", "外貨譲渡損益", "円貨譲渡損益", "合計数量", "合計外貨簿価", "合計円貨簿価")
        .Range("A11").Resize(ev.Count, 21).Value2 = data
        .Range("A11:A" & 10 + ev.Count).NumberFormat = "yyyy/mm/dd"
        .Range("J11:U" & 10 + ev.Count).NumberFormat = "#,##0.########"
        .Columns("A:U").ColumnWidth = 19
        .Columns("H").ColumnWidth = 38
        .Range("A1:U1").Interior.Color = RGB(159, 39, 33)
        .Range("A1:U1").Font.Color = vbWhite
        .Range("A10:U10").Interior.Color = RGB(31, 70, 95)
        .Range("A10:U10").Font.Color = vbWhite
        .Cells.Locked = True
        .Range("A10:U" & 10 + ev.Count).AutoFilter
        .Protect Password:="1234", AllowFiltering:=True
    End With
    Set checked = MMF移管_履歴検証(journal, code, label, ccy, baseline)
    If checked.Count <> ev.Count Then Err.Raise vbObjectError + 995, , "移管履歴再計算件数が不一致です。"
    journal.Activate
    success = True
    msg = "履歴候補を作成しました。ブックの通常保存で保持できます。正式台帳は未反映です。"
    GoTo Finish
Failed:
    msg = "移管履歴候補作成中止：" & Err.Description
Finish:
    On Error Resume Next
    If captured Then
        If Not success Then
            Application.DisplayAlerts = False
            If Not journal Is Nothing Then journal.Delete
        End If
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    On Error GoTo 0
    MsgBox msg, vbInformation
End Sub

Private Function MMF移管_繰越取込残高(ByVal journal As Worksheet, ByVal saved As Collection, _
                                    ByVal state As Variant, ByVal scopeYear As Long) As Double
    Dim carry As Worksheet, snapshot As Variant, balances As Variant, account As Variant
    Dim closing As Double, r As Long, c As Long, unit As Variant, last As Variant
    closing = CDbl(DateSerial(scopeYear - 1, 12, 31))
    If saved.Count = 0 Then GoTo Invalid
    last = saved(saved.Count)
    If CDbl(last(0)) > closing Then _
        Err.Raise vbObjectError + 995, , "保存済み取引の年以前です。同じ年の取引には追加原本取込を使ってください。"
    snapshot = MMF移管_繰越残高抽出(journal, saved, closing)
    On Error Resume Next
    Set carry = journal.Parent.Worksheets("移管繰越候補_" & scopeYear)
    On Error GoTo 0
    If carry Is Nothing Then GoTo Invalid
    If Not carry.ProtectContents Then GoTo Invalid
    If CStr(carry.Range("A1").Value2) <> "移管後の翌年繰越候補（未反映・申告資料不可）" Then GoTo Invalid
    Call MMF移管_履歴値照合(carry.Range("B3"), closing)
    balances = Array(snapshot(3), snapshot(2))
    For r = 6 To 7
        For c = 1 To 4
            If carry.Cells(r, c).HasFormula Or Not carry.Cells(r, c).Locked Then GoTo Invalid
        Next c
        If CStr(carry.Cells(r, 1).Value2) <> CStr(state(0)) Or _
           CStr(carry.Cells(r, 2).Value2) <> CStr(state(1)) Or _
           CStr(carry.Cells(r, 3).Value2) <> CStr(state(2)) Then GoTo Invalid
        If CStr(carry.Cells(r, 4).Value2) <> IIf(r = 6, "一般口座", "特定口座") Then GoTo Invalid
        account = balances(r - 6)
        For c = 0 To 2
            Call MMF移管_履歴値照合(carry.Cells(r, 5 + c), account(c))
        Next c
        unit = Empty
        If r = 6 And CDbl(account(0)) > 0# Then unit = CDbl(account(2)) / CDbl(account(0))
        Call MMF移管_履歴値照合(carry.Cells(r, 8), unit)
        Call MMF移管_履歴値照合(carry.Cells(r, 9), closing)
        Call MMF移管_履歴値照合(carry.Cells(r, 10), snapshot(1))
        MMF移管_繰越取込残高 = MMF移管_繰越取込残高 + CDbl(account(0))
    Next r
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "対象年の移管後繰越表を作成し、口座別の期首数量・取得費を確認してください。"
End Function

Public Sub MMF移管_繰越候補作成()
    Dim journal As Worksheet, out As Worksheet, history As Worksheet, summary As Worksheet, result As Collection
    Dim code As String, label As String, ccy As String, sheetName As String, msg As String
    Dim baseline As Double, closing As Double, inputYear As Variant, yearNo As Long
    Dim rec As Variant, a As Variant, b As Variant, oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, success As Boolean
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    Call MMF移管_選択行確認(CStr(journal.Range("B2").Value2))
    Set result = MMF移管_履歴検証(journal, code, label, ccy, baseline)
    If MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then
        Set result = MMF移管_保存済統合候補()
    Else
        Set result = MMF移管_繰越統合履歴()
    End If
    inputYear = Application.InputBox("繰越先の西暦（前年末までの移管・売買の候補）", Type:=1)
    If VarType(inputYear) = vbBoolean Then Exit Sub
    If CDbl(inputYear) < 1902# Or CDbl(inputYear) > 9999# Or CDbl(inputYear) <> Fix(CDbl(inputYear)) Then Err.Raise vbObjectError + 995, , "対象年が不正です。"
    yearNo = CLng(inputYear): closing = CDbl(DateSerial(yearNo - 1, 12, 31))
    rec = result(result.Count)
    If closing < baseline Or CDbl(rec(0)) > closing Then Err.Raise vbObjectError + 995, , "期末以後の取引を過年度末へ流用できません。"
    If MsgBox("対象銘柄の前年末までの全売買・移管が収録され、口座別数量・取得費を確認しましたか？繰越候補のみ作成します。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    sheetName = "移管繰越候補_" & yearNo
    On Error Resume Next
    Set out = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo Failed
    If Not out Is Nothing Then
        Set out = Nothing
        Err.Raise vbObjectError + 995, , "同年候補を上書きしません。"
    End If
    Dim snapshot As Variant, unit As Variant
    snapshot = MMF移管_繰越残高抽出(journal, result, closing)
    a = snapshot(2): b = snapshot(3)
    unit = Empty
    If CDbl(b(0)) > 0# Then unit = CDbl(b(2)) / CDbl(b(0))
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False
    Set out = ThisWorkbook.Worksheets.Add(After:=journal): out.Name = sheetName
    With out
        .Range("A1").Value2 = "移管後の翌年繰越候補（未反映・申告資料不可）"
        .Range("A2").Value2 = "対象銘柄のみ。全銘柄の正式繰越ではありません。移管・追加履歴から再計算。"
        .Range("A4").Value2 = "年末までの全履歴収録は利用者確認。自動証明ではありません。"
        .Range("A3").Value2 = "前年末基準日": .Range("B3").Value2 = closing
        .Range("B3").NumberFormat = "yyyy/mm/dd"
        .Range("A5:J5").Value = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "期首数量候補", "期首外貨簿価候補", "期首円貨簿価候補", "一般取得単価（円）", "基準日", "最終取引日")
        .Range("A6:J6").Value2 = Array("'" & code, "'" & label, ccy, "一般口座", b(0), b(1), b(2), unit, closing, snapshot(1))
        .Range("A7:J7").Value2 = Array("'" & code, "'" & label, ccy, "特定口座", a(0), a(1), a(2), Empty, closing, snapshot(1))
        .Range("I6:J7").NumberFormat = "yyyy/mm/dd"
        .Range("E6:H7").NumberFormat = "#,##0.########"
        .Columns("A:J").ColumnWidth = 22
        .Range("A5:J5").Interior.Color = RGB(31, 70, 95)
        .Range("A5:J5").Font.Color = vbWhite
        .Cells.Locked = True
        .Protect Password:="1234"
        .Activate
    End With
    success = True
    msg = "移管後の対象銘柄繰越候補を作成しました。正式期首には転記していません。"
    GoTo Finish
Failed:
    msg = "移管繰越候補作成中止：" & Err.Description
Finish:
    On Error Resume Next
    If captured Then
        If Not success Then
            Application.DisplayAlerts = False
            If Not out Is Nothing Then out.Delete
        End If
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    On Error GoTo 0
    MsgBox msg, vbInformation
End Sub

' 時系列試算エンジン。シートには書き込まない。正式な税務丸めは未実装。
' events の各項目: Array(日付, 同日順序, 種別, 口座, 数量, 外貨額, 円貨額, 確認根拠)
' BUY/SELL: 費用反映済み実額。TRANSFER: 特定→一般の資料確認済み引継簿価、費用なし。
' 呼出側は同日順序と移管の適用条件を資料で確認すること。推定や自動整列はしない。
' Integration staging only: no conversion to normal buy/sell ledger rows.
' 検証用複製の出力。通常台帳の正式反映とは区別する。
Public Sub MMF移管_統合複製試験()
    Dim dialog As Object, joined As Collection, folder As String, backupPath As String, resultPath As String
    Dim journal As Worksheet, identity As Variant
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Exit Sub
    If ThisWorkbook.FileFormat <> xlOpenXMLWorkbookMacroEnabled Then Err.Raise vbObjectError + 995, , "xlsmブックが必要です。"
    Set joined = MMF移管_繰越統合履歴()
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    Call MMF移管_選択行確認(CStr(journal.Range("B2").Value2))
    identity = Array(CStr(journal.Range("B2").Value2), CStr(journal.Range("B3").Value2), CStr(journal.Range("B4").Value2), CDbl(journal.Range("B5").Value2))
    Set dialog = Application.FileDialog(4)
    dialog.Title = "外部同期されていないローカル保存先を選択"
    If dialog.Show <> -1 Then Exit Sub
    folder = dialog.SelectedItems(1)
    If MsgBox("顧客データを含む複製です。クラウド同期されないローカルフォルダですか？正式台帳には反映しません。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    resultPath = MMF移管_統合複製経路(ThisWorkbook, folder, joined, identity, backupPath)
    MsgBox "検証済み複製（申告不可）：" & vbCrLf & resultPath & vbCrLf & "反映前バックアップ：" & vbCrLf & backupPath, vbInformation
    Exit Sub
Failed:
    MsgBox "統合複製中止：" & Err.Description & vbCrLf & "バックアップ（作成済みの場合）：" & backupPath, vbExclamation
End Sub

Private Function MMF移管_統合専用Excel() As Excel.Application
    Dim app As Excel.Application, owned As Boolean, msg As String
    On Error GoTo Failed
    Set app = CreateObject("Excel.Application")
    If app Is Application Then Err.Raise vbObjectError + 995, , "元Excelの再利用は禁止"
    If app.Hwnd = Application.Hwnd Or app.Workbooks.Count <> 0 Then Err.Raise vbObjectError + 995, , "専用Excelを確保できません"
    owned = True
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AskToUpdateLinks = False
    app.AutomationSecurity = 3
    Set MMF移管_統合専用Excel = app
    Exit Function
Failed:
    msg = Err.Description
    On Error Resume Next
    If owned Then app.Quit
    Set app = Nothing
    On Error GoTo 0
    Err.Raise vbObjectError + 995, , msg
End Function

Private Sub MMF移管_統合複製構成照合(ByVal original As Workbook, ByVal copied As Workbook, ByVal added As Long)
    Dim ws As Worksheet, checkWs As Worksheet
    If copied.FileFormat <> original.FileFormat Or copied.Date1904 <> original.Date1904 Then Err.Raise vbObjectError + 995, , "複製形式不一致"
    If copied.Worksheets.Count <> original.Worksheets.Count + added Then Err.Raise vbObjectError + 995, , "複製シート数不一致"
    For Each ws In original.Worksheets
        Set checkWs = copied.Worksheets(ws.Name)
        If checkWs.ProtectContents <> ws.ProtectContents Or checkWs.Visible <> ws.Visible Then Err.Raise vbObjectError + 995, , "複製シート属性不一致"
    Next ws
End Sub

' Independent balance identities for the integration boundary; no tax rounding policy change.
Private Sub MMF移管_統合数値照合(ByVal actual As Double, ByVal expected As Double)
    If Abs(actual - expected) > Application.Max(0.00000001, Abs(expected) * 0.00000000000001) Then Err.Raise vbObjectError + 995, , "統合履歴の残高・損益不一致"
End Sub

Private Sub MMF移管_統合口座照合(ByVal actual As Variant, ByVal expected As Variant)
    Dim i As Long
    For i = 0 To 2
        Call MMF移管_統合数値照合(CDbl(actual(i)), CDbl(expected(i)))
    Next i
End Sub

Private Sub MMF移管_統合連続照合(ByVal joined As Collection, ByVal ccy As String)
    Dim rec As Variant, vals As Variant, sp As Variant, gn As Variant, prevS As Variant, prevG As Variant
    Dim beforeAcct As Variant, afterAcct As Variant, day As Double, seq As Double, prevDay As Double, prevSeq As Double
    Dim kind As String, acct As String, q As Double, fx As Double, yen As Double, removedFX As Double, removedJPY As Double
    Dim hasPrior As Boolean, boundary As Boolean, hasTransfer As Boolean, i As Long
    If Not ccy Like "[A-Z][A-Z][A-Z]" Then GoTo Invalid
    If joined Is Nothing Then GoTo Invalid
    If joined.Count = 0 Then GoTo Invalid
    For Each rec In joined
        vals = MMF移管_統合保存行(rec)
        day = MMF移管_数値(rec(0), "統合日付"): seq = MMF移管_数値(rec(1), "統合順序")
        If day < 61# Or day > 2958465# Or day <> Fix(day) Or day < prevDay Or seq <> Fix(seq) Then GoTo Invalid
        kind = CStr(rec(2)): acct = CStr(rec(3))
        sp = MMF移管_試算残高検証(rec(4), ccy)
        gn = MMF移管_試算残高検証(rec(5), ccy)
        If kind = "移管開始残高" Then
            If boundary Or seq <> 0# Or UBound(rec) <> 5 Then GoTo Invalid
            If hasPrior Then
                Call MMF移管_統合口座照合(sp, prevS)
                Call MMF移管_統合口座照合(gn, prevG)
            End If
            boundary = True
        ElseIf kind = "期首残高（初回取引前）" Then
            If hasPrior Or boundary Or seq <> 0# Or UBound(rec) <> 5 Then GoTo Invalid
        Else
            If Not hasPrior Or UBound(rec) <> 13 Or seq <= 0# Then GoTo Invalid
            If acct <> "一般口座" And acct <> "特定口座" Then GoTo Invalid
            q = MMF移管_数値(rec(9), "統合数量")
            fx = MMF移管_数値(rec(10), "統合外貨額")
            yen = MMF移管_数値(rec(11), "統合円貨額")
            If q <= 0# Then GoTo Invalid
            If ccy = "JPY" And fx <> yen Then GoTo Invalid
            If boundary Then
                If day = prevDay And (prevSeq = 0# Or seq <= prevSeq) Then GoTo Invalid
                If kind <> "BUY" And kind <> "SELL" And kind <> "TRANSFER" Then GoTo Invalid
            Else
                If kind <> "既存買付" And kind <> "既存売付" Then GoTo Invalid
            End If
            If kind = "TRANSFER" Then
                If acct <> "特定口座" Or Not IsEmpty(rec(6)) Or Not IsEmpty(rec(7)) Then GoTo Invalid
                If fx <= 0# Or yen <= 0# Then GoTo Invalid
                Call MMF移管_統合口座照合(sp, Array(CDbl(prevS(0)) - q, CDbl(prevS(1)) - fx, CDbl(prevS(2)) - yen))
                Call MMF移管_統合口座照合(gn, Array(CDbl(prevG(0)) + q, CDbl(prevG(1)) + fx, CDbl(prevG(2)) + yen))
                hasTransfer = True
            ElseIf hasPrior Then
                If acct = "一般口座" Then
                    beforeAcct = prevG: afterAcct = gn
                    Call MMF移管_統合口座照合(sp, prevS)
                Else
                    beforeAcct = prevS: afterAcct = sp
                    Call MMF移管_統合口座照合(gn, prevG)
                End If
                If kind = "BUY" Or kind = "既存買付" Then
                    If Not IsEmpty(rec(6)) Or Not IsEmpty(rec(7)) Then GoTo Invalid
                    Call MMF移管_統合口座照合(afterAcct, Array(CDbl(beforeAcct(0)) + q, CDbl(beforeAcct(1)) + fx, CDbl(beforeAcct(2)) + yen))
                Else
                    If q > CDbl(beforeAcct(0)) Or IsEmpty(rec(7)) Then GoTo Invalid
                    Call MMF移管_統合数値照合(CDbl(afterAcct(0)), CDbl(beforeAcct(0)) - q)
                    removedFX = CDbl(beforeAcct(1)) - CDbl(afterAcct(1))
                    removedJPY = CDbl(beforeAcct(2)) - CDbl(afterAcct(2))
                    If removedFX < 0# Or removedJPY < 0# Then GoTo Invalid
                    Call MMF移管_統合数値照合(CDbl(rec(7)), yen - removedJPY)
                    If boundary Then
                        If IsEmpty(rec(6)) Then GoTo Invalid
                        Call MMF移管_統合数値照合(CDbl(rec(6)), fx - removedFX)
                        Call MMF移管_統合数値照合(removedFX, CDbl(beforeAcct(1)) * (q / CDbl(beforeAcct(0))))
                        Call MMF移管_統合数値照合(removedJPY, CDbl(beforeAcct(2)) * (q / CDbl(beforeAcct(0))))
                    End If
                End If
            End If
        End If
        prevS = sp: prevG = gn: prevDay = day: prevSeq = seq: hasPrior = True
    Next rec
    If Not boundary Or Not hasTransfer Then GoTo Invalid
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "統合履歴の順序・取引・境界が不整合"
End Sub

Private Sub MMF移管_統合識別検証(ByVal identity As Variant, ByVal joined As Collection)
    Dim rec As Variant, n As Long, day As Double
    If Not IsArray(identity) Then GoTo Invalid
    If LBound(identity) <> 0 Or UBound(identity) <> 3 Then GoTo Invalid
    If Len(Trim$(CStr(identity(0)))) = 0 Or Len(Trim$(CStr(identity(1)))) = 0 Then GoTo Invalid
    If Not CStr(identity(2)) Like "[A-Z][A-Z][A-Z]" Then GoTo Invalid
    day = MMF移管_数値(identity(3), "移管基準日")
    If day < 61# Or day > 2958465# Or day <> Fix(day) Then GoTo Invalid
    For Each rec In joined
        If CStr(rec(2)) = "移管開始残高" Then
            n = n + 1
            If CDbl(rec(0)) <> day Then GoTo Invalid
        End If
    Next rec
    If n <> 1 Then GoTo Invalid
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "統合銘柄・通貨・基準日不一致"
End Sub

Private Sub MMF移管_統合識別照合(ByVal ws As Worksheet, ByVal identity As Variant)
    Dim i As Long, labels As Variant
    labels = Array("銘柄コード", "銘柄名", "通貨")
    If Not ws.ProtectContents Then Err.Raise vbObjectError + 995, , "統合識別保護なし"
    For i = 0 To 2
        If ws.Cells(i + 2, 1).HasFormula Or Not ws.Cells(i + 2, 1).Locked Or CStr(ws.Cells(i + 2, 1).Value2) <> labels(i) Then Err.Raise vbObjectError + 995, , "統合識別見出し不正"
        If ws.Cells(i + 2, 2).HasFormula Or Not ws.Cells(i + 2, 2).Locked Or CStr(ws.Cells(i + 2, 2).Value2) <> CStr(identity(i)) Then Err.Raise vbObjectError + 995, , "統合識別改変"
    Next i
    If ws.Range("C4").HasFormula Or Not ws.Range("C4").Locked Or CStr(ws.Range("C4").Value2) <> "移管基準日" Then Err.Raise vbObjectError + 995, , "統合識別見出し不正"
    Call MMF移管_履歴値照合(ws.Range("D4"), identity(3))
End Sub

Private Sub MMF移管_統合識別出力(ByVal ws As Worksheet, ByVal identity As Variant)
    ws.Unprotect Password:="1234"
    ws.Range("A2").Value2 = "銘柄コード"
    ws.Range("A3").Value2 = "銘柄名"
    ws.Range("A4").Value2 = "通貨"
    ws.Range("B2:B4").NumberFormat = "@"
    ws.Range("B2").Value2 = "'" & CStr(identity(0))
    ws.Range("B3").Value2 = "'" & CStr(identity(1))
    ws.Range("B4").Value2 = "'" & CStr(identity(2))
    ws.Range("C4").Value2 = "移管基準日"
    ws.Range("D4").Value2 = identity(3)
    ws.Range("D4").NumberFormat = "yyyy/mm/dd"
    ws.Protect Password:="1234"
    Call MMF移管_統合識別照合(ws, identity)
End Sub

' Use the same eight-column balance layout as the existing account summary.
' The original normal summary remains untouched until tax and replay validation is complete.
Private Sub MMF移管_統合まとめ区画照合(ByVal ws As Worksheet, ByVal records As Collection, ByVal firstCol As Long, ByVal detail As Boolean)
    Dim rec As Variant, sp As Variant, gn As Variant, expected As Variant, unit As Variant
    Dim r As Long, c As Long, last As Long, notes As String, headers As Variant
    headers = Array("基準日", "終了日", "備考", "特定口座数量", "一般口座数量", "一般取得単価（円）", "合計数量", "合計取得費（円）")
    For c = 0 To 7
        If ws.Cells(5, firstCol + c).HasFormula Or Not ws.Cells(5, firstCol + c).Locked Then GoTo Invalid
        If CStr(ws.Cells(5, firstCol + c).Value2) <> headers(c) Then GoTo Invalid
        last = Application.Max(last, ws.Cells(ws.Rows.Count, firstCol + c).End(xlUp).Row)
    Next c
    If last <> records.Count + 5 Then GoTo Invalid
    r = 5
    For Each rec In records
        r = r + 1
        sp = rec(4): gn = rec(5)
        unit = Empty
        If CDbl(gn(0)) > 0# Then unit = CDbl(gn(2)) / CDbl(gn(0))
        notes = CStr(rec(2))
        If detail And CDbl(rec(1)) > 0# Then notes = notes & " / " & CStr(rec(3)) & " / " & CStr(rec(1))
        expected = Array(CDbl(rec(0)), Empty, notes, CDbl(sp(0)), CDbl(gn(0)), unit, CDbl(sp(0)) + CDbl(gn(0)), CDbl(sp(2)) + CDbl(gn(2)))
        For c = 0 To 7
            If c = 2 Then
                If ws.Cells(r, firstCol + c).HasFormula Or Not ws.Cells(r, firstCol + c).Locked Then GoTo Invalid
                If CStr(ws.Cells(r, firstCol + c).Value2) <> notes Then GoTo Invalid
            Else
                Call MMF移管_履歴値照合(ws.Cells(r, firstCol + c), expected(c))
            End If
        Next c
    Next rec
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "統合まとめの明細・期間残高が不一致"
End Sub

Private Sub MMF移管_統合まとめ照合(ByVal ws As Worksheet, ByVal joined As Collection, ByVal identity As Variant)
    If Not ws.ProtectContents Then Err.Raise vbObjectError + 995, , "統合まとめ保護なし"
    If ws.Range("A1").HasFormula Or Not ws.Range("A1").Locked Or CStr(ws.Range("A1").Value2) <> "統合口座別まとめ（未反映・申告資料不可）" Then Err.Raise vbObjectError + 995, , "統合まとめ形式不正"
    If ws.Range("A2").HasFormula Or Not ws.Range("A2").Locked Or CStr(ws.Range("A2").Value2) <> CStr(identity(1)) Then Err.Raise vbObjectError + 995, , "統合まとめ銘柄不一致"
    If ws.Range("A3").HasFormula Or Not ws.Range("A3").Locked Or CStr(ws.Range("A3").Value2) <> CStr(identity(2)) Then Err.Raise vbObjectError + 995, , "統合まとめ通貨不一致"
    Call MMF移管_統合まとめ区画照合(ws, joined, 1, True)
    Call MMF移管_統合まとめ区画照合(ws, MMF移管_期間集約(joined, False), 10, False)
    Call MMF移管_統合まとめ区画照合(ws, MMF移管_期間集約(joined, True), 19, False)
End Sub

Private Sub MMF移管_統合まとめ出力(ByVal target As Workbook, ByVal joined As Collection, ByVal identity As Variant)
    Dim ws As Worksheet, existing As Worksheet
    If target Is ThisWorkbook Then Err.Raise vbObjectError + 995, , "元台帳への統合まとめ書込みは禁止"
    If target.ReadOnly Or target.ProtectStructure Then Err.Raise vbObjectError + 995, , "統合まとめ複製先が書込不可"
    For Each existing In target.Worksheets
        If MMF移管_保管接頭辞(existing) = "" Then
            If existing.Name = "統合口座別まとめ" Then Err.Raise vbObjectError + 995, , "既存統合まとめを上書きしません"
            If VarType(existing.Range("A1").Value2) = vbString Then
                If CStr(existing.Range("A1").Value2) = "統合口座別まとめ（未反映・申告資料不可）" Then Err.Raise vbObjectError + 995, , "既存統合まとめを上書きしません"
            End If
        End If
    Next existing
    Set ws = target.Worksheets.Add
    ws.Name = "統合口座別まとめ"
    Call MMF移管_統合まとめ描画(ws, joined, identity)
End Sub

Private Sub MMF移管_統合まとめ描画(ByVal ws As Worksheet, ByVal joined As Collection, ByVal identity As Variant)
    With ws
        .Range("A1").Value2 = "統合口座別まとめ（未反映・申告資料不可）"
        .Range("A2:A3").NumberFormat = "@"
        .Range("A2").Value2 = "'" & CStr(identity(1))
        .Range("A3").Value2 = "'" & CStr(identity(2))
        .Range("A4").Value2 = "統合取引明細・残高（丸め未確定）"
        .Range("J4").Value2 = "年次残高（申告不可）"
        .Range("S4").Value2 = "月次残高（申告不可）"
        .Range("A5:H5").Value = Array("基準日", "終了日", "備考", "特定口座数量", "一般口座数量", "一般取得単価（円）", "合計数量", "合計取得費（円）")
        .Range("J5:Q5").Value = .Range("A5:H5").Value
        .Range("S5:Z5").Value = .Range("A5:H5").Value
        Call MMF移管_統合行出力(ws, joined)
        Call MMF移管_期間出力(ws, MMF移管_期間集約(joined, False), 10)
        Call MMF移管_期間出力(ws, MMF移管_期間集約(joined, True), 19)
        .Columns("A:Z").ColumnWidth = 20
        .Columns("C").ColumnWidth = 30
        .Range("A5:H5,J5:Q5,S5:Z5").Font.Bold = True
        .PageSetup.PrintArea = .Range("A1:H" & (joined.Count + 5)).Address
        .PageSetup.Orientation = xlPortrait
        .PageSetup.PaperSize = xlPaperA4
        .PageSetup.Zoom = False
        .PageSetup.FitToPagesWide = 1
        .PageSetup.FitToPagesTall = False
        .PageSetup.PrintTitleRows = "$1:$5"
        .Cells.Locked = True
        .Protect Password:="1234"
    End With
    Call MMF移管_統合まとめ照合(ws, joined, identity)
End Sub

Private Function MMF移管_統合口座見出し() As Variant
    MMF移管_統合口座見出し = Array("日付", "同日順", "種別", "口座", "数量増減", "残高数量", _
        "外貨取得費残高", "円貨取得費残高", "口座内取得単価（円）", "外貨譲渡損益", "円貨譲渡損益", _
        "取引外貨額", "取引円貨額", "証跡・台帳参照", "約定ID", "収録範囲")
End Function

Private Function MMF移管_統合口座行(ByVal joined As Collection, ByVal account As String) As Variant
    Dim records As New Collection, rec As Variant, stored As Variant, held As Variant
    Dim item As Variant, output() As Variant, unitValue As Variant, movement As Variant
    Dim r As Long, c As Long, accountIndex As Long
    If account = "一般口座" Then accountIndex = 5 Else accountIndex = 4
    For Each rec In joined
        If UBound(rec) = 5 Or CStr(rec(2)) = "TRANSFER" Or CStr(rec(3)) = account Then
            stored = MMF移管_統合保存行(rec)
            held = rec(accountIndex)
            unitValue = Empty: movement = Empty
            If CDbl(held(0)) > 0# Then unitValue = CDbl(held(2)) / CDbl(held(0))
            If UBound(rec) = 13 Then
                movement = rec(9)
                Select Case CStr(rec(2))
                    Case "SELL", "既存売付"
                        movement = -CDbl(movement)
                    Case "TRANSFER"
                        If accountIndex = 4 Then movement = -CDbl(movement)
                End Select
            End If
            records.Add Array(rec(0), rec(1), CStr(rec(2)), account, movement, held(0), held(1), held(2), _
                unitValue, stored(11), stored(12), stored(15), stored(16), stored(17), stored(18), stored(13))
        End If
    Next rec
    ReDim output(1 To records.Count, 1 To 16)
    For r = 1 To records.Count
        item = records(r)
        For c = 1 To 16
            output(r, c) = item(c - 1)
        Next c
    Next r
    MMF移管_統合口座行 = output
End Function

Private Function MMF移管_統合口座組取得(ByVal book As Workbook, ByVal history As Worksheet, _
                                        ByRef generalView As Worksheet, ByRef specificView As Worksheet) As Boolean
    Dim ws As Worksheet, title As Variant, schema As Variant
    Set generalView = Nothing: Set specificView = Nothing
    For Each ws In book.Worksheets
        If MMF移管_保管接頭辞(ws) <> "" Then GoTo ContinueSheet
        title = ws.Range("A1").Value2
        If VarType(title) <> vbString Then title = ""
        Select Case ws.Name
            Case INTEGRATED_GENERAL: Set generalView = ws
            Case INTEGRATED_SPECIFIC: Set specificView = ws
            Case Else
                If title = INTEGRATED_ACCOUNT_TITLE Then GoTo Invalid
        End Select
ContinueSheet:
    Next ws
    With history.Range("F2")
        If .HasFormula Or Not .Locked Then GoTo Invalid
        schema = .Value2
    End With
    If IsEmpty(schema) Then
        If Not generalView Is Nothing Or Not specificView Is Nothing Then GoTo Invalid
        Exit Function
    End If
    If VarType(schema) <> vbString Then GoTo Invalid
    If CStr(schema) <> INTEGRATED_ACCOUNT_SCHEMA Then GoTo Invalid
    If generalView Is Nothing Or specificView Is Nothing Then GoTo Invalid
    If Not generalView.ProtectContents Or Not specificView.ProtectContents Then GoTo Invalid
    MMF移管_統合口座組取得 = True
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "統合口座台帳と保存履歴の組が不正です。"
End Function

Private Sub MMF移管_統合口座照合表(ByVal ws As Worksheet, ByVal rows As Variant, ByVal identity As Variant, ByVal account As String)
    Dim data As Variant, headers As Variant, cells As Range, r As Long, c As Long, last As Long
    Dim v As Variant, expected As Variant, used As Range, usedLastRow As Long, usedLastColumn As Long
    If Not ws.ProtectContents Then GoTo Invalid
    last = UBound(rows, 1) + 5
    Set cells = ws.Range("A1:P" & last)
    v = cells.HasFormula
    If IsNull(v) Then GoTo Invalid
    If CBool(v) Then GoTo Invalid
    v = cells.Locked
    If IsNull(v) Then GoTo Invalid
    If Not CBool(v) Then GoTo Invalid
    If CStr(ws.Range("A1").Value2) <> INTEGRATED_ACCOUNT_TITLE Or CStr(ws.Range("A2").Value2) <> account _
       Or CStr(ws.Range("B2").Value2) <> CStr(identity(0)) Or CStr(ws.Range("C2").Value2) <> CStr(identity(2)) Then GoTo Invalid
    If CStr(ws.Range("A3").Value2) <> INTEGRATED_ACCOUNT_NOTE Then GoTo Invalid
    If ws.Application.WorksheetFunction.CountA(ws.Range("B1:P1,D2:P2,B3:P3,A4:P4")) <> 0 Then GoTo Invalid
    Set used = ws.UsedRange
    usedLastRow = used.Row + used.Rows.Count - 1
    usedLastColumn = used.Column + used.Columns.Count - 1
    If usedLastRow > last Then
        If ws.Application.WorksheetFunction.CountA(ws.Range(ws.Cells(last + 1, 1), ws.Cells(usedLastRow, 16))) <> 0 Then GoTo Invalid
    End If
    If usedLastColumn > 16 Then
        If ws.Application.WorksheetFunction.CountA(ws.Range(ws.Cells(1, 17), ws.Cells(usedLastRow, usedLastColumn))) <> 0 Then GoTo Invalid
    End If
    headers = MMF移管_統合口座見出し()
    data = ws.Range("A5:P" & last).Value2
    For c = 1 To 16
        If CStr(data(1, c)) <> CStr(headers(c - 1)) Then GoTo Invalid
        For r = 1 To UBound(rows, 1)
            v = data(r + 1, c): expected = rows(r, c)
            If IsError(v) Then GoTo Invalid
            If IsEmpty(expected) Then
                If Not IsEmpty(v) Then GoTo Invalid
            ElseIf VarType(expected) = vbString Then
                If Len(expected) = 0 Then
                    If Not IsEmpty(v) Then GoTo Invalid
                Else
                    If VarType(v) <> vbString Then GoTo Invalid
                    If StrComp(CStr(expected), CStr(v), vbBinaryCompare) <> 0 Then GoTo Invalid
                End If
            Else
                If VarType(v) <> vbDouble Then GoTo Invalid
                Call MMF移管_統合数値照合(CDbl(v), CDbl(expected))
            End If
        Next r
    Next c
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 995, , "統合口座台帳の明細・数式・保護が履歴と一致しません。"
End Sub

Private Sub MMF移管_統合口座描画(ByVal ws As Worksheet, ByVal rows As Variant, ByVal identity As Variant, ByVal account As String)
    Dim data As Variant, r As Long, c As Long, last As Long
    data = rows
    last = UBound(data, 1) + 5
    For r = 1 To UBound(data, 1)
        For c = 1 To 16
            If VarType(data(r, c)) = vbString Then
                If Len(data(r, c)) > 0 Then
                    data(r, c) = "'" & CStr(data(r, c))
                Else
                    data(r, c) = Empty
                End If
            End If
        Next c
    Next r
    With ws
        If .ProtectContents Then .Unprotect Password:="1234"
        .Range("A1").Value2 = INTEGRATED_ACCOUNT_TITLE
        .Range("A2:C2").Value2 = Array(account, "'" & CStr(identity(0)), "'" & CStr(identity(2)))
        .Range("A3").Value2 = INTEGRATED_ACCOUNT_NOTE
        .Range("A5:P5").Value2 = MMF移管_統合口座見出し()
        .Range("A6:P" & last).Value2 = data
        .Range("A6:A" & last).NumberFormat = "yyyy/mm/dd"
        .Range("E6:M" & last).NumberFormat = "#,##0.########"
        .Columns("A:P").ColumnWidth = 17
        .Columns("N").ColumnWidth = 40
        .Range("A5:P5").Font.Bold = True
        .Range("A5:P5").Interior.Color = RGB(221, 232, 244)
        .Cells.Locked = True
        .Protect Password:="1234"
    End With
    Call MMF移管_統合口座照合表(ws, rows, identity, account)
End Sub

Private Function MMF移管_統合口座保存(ByVal target As Workbook, ByVal history As Worksheet, _
                                        ByVal joined As Collection, ByVal identity As Variant) As Long
    Dim generalView As Worksheet, specificView As Worksheet
    If target Is ThisWorkbook Or target.ReadOnly Or target.ProtectStructure Then _
        Err.Raise vbObjectError + 995, , "口座台帳の書込先は検証用複製に限ります。"
    If Not MMF移管_統合口座組取得(target, history, generalView, specificView) Then
        Set generalView = target.Worksheets.Add(After:=target.Worksheets(target.Worksheets.Count))
        generalView.Name = INTEGRATED_GENERAL
        Set specificView = target.Worksheets.Add(After:=target.Worksheets(target.Worksheets.Count))
        specificView.Name = INTEGRATED_SPECIFIC
        history.Unprotect Password:="1234"
        history.Range("F2").Value2 = INTEGRATED_ACCOUNT_SCHEMA
        history.Protect Password:="1234"
        MMF移管_統合口座保存 = 2
    End If
    Call MMF移管_統合口座描画(generalView, MMF移管_統合口座行(joined, "一般口座"), identity, "一般口座")
    Call MMF移管_統合口座描画(specificView, MMF移管_統合口座行(joined, "特定口座"), identity, "特定口座")
End Function

Private Sub MMF移管_統合口座再照合(ByVal history As Worksheet, ByVal joined As Collection, ByVal identity As Variant)
    Dim generalView As Worksheet, specificView As Worksheet
    If Not MMF移管_統合口座組取得(history.Parent, history, generalView, specificView) Then Exit Sub
    Call MMF移管_統合口座照合表(generalView, MMF移管_統合口座行(joined, "一般口座"), identity, "一般口座")
    Call MMF移管_統合口座照合表(specificView, MMF移管_統合口座行(joined, "特定口座"), identity, "特定口座")
End Sub

' Deserialize the persisted snapshots, never accepting a formula as a stored value.
Private Function MMF移管_統合保存読込(ByVal ws As Worksheet, ByVal identity As Variant) As Collection
    Dim joined As New Collection, a As Variant, sp As Variant, gn As Variant, unit As Variant, rec As Variant
    Dim r As Long, c As Long, last As Long, headers As Variant, kind As String
    If ws.Parent.Date1904 Or Not ws.ProtectContents Then GoTo Invalid
    Call MMF移管_統合識別照合(ws, identity)
    headers = Array("日付", "同日順", "種別", "口座", "特定数量", "特定外貨簿価", "特定円貨簿価", "一般数量", "一般外貨簿価", "一般円貨簿価", "一般円単価", "外貨損益", "円貨損益", "収録範囲", "取引数量", "取引外貨額", "取引円貨額", "証跡・台帳参照", "約定ID")
    For c = 1 To 19
        If ws.Cells(5, c).HasFormula Or Not ws.Cells(5, c).Locked Then GoTo Invalid
        If CStr(ws.Cells(5, c).Value2) <> headers(c - 1) Then GoTo Invalid
        last = Application.Max(last, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
    Next c
    If last < 6 Or last > 12005 Then GoTo Invalid
    For r = 6 To last
        a = ws.Range(ws.Cells(r, 1), ws.Cells(r, 19)).Value2
        For c = 1 To 19
            If ws.Cells(r, c).HasFormula Or Not ws.Cells(r, c).Locked Or IsError(a(1, c)) Then GoTo Invalid
            If c = 3 Or c = 4 Or c = 14 Or c = 18 Or c = 19 Then
                If Not IsEmpty(a(1, c)) And VarType(a(1, c)) <> vbString Then GoTo Invalid
            Else
                If Not IsEmpty(a(1, c)) Then
                    If VarType(a(1, c)) = vbString Or VarType(a(1, c)) = vbBoolean Or Not IsNumeric(a(1, c)) Then GoTo Invalid
                End If
                If c <= 10 And IsEmpty(a(1, c)) Then GoTo Invalid
            End If
        Next c
        kind = CStr(a(1, 3))
        sp = Array(a(1, 5), a(1, 6), a(1, 7))
        gn = Array(a(1, 8), a(1, 9), a(1, 10))
        unit = Empty
        If CDbl(gn(0)) > 0# Then unit = CDbl(gn(2)) / CDbl(gn(0))
        If kind = "移管開始残高" Or kind = "期首残高（初回取引前）" Then
            rec = Array(a(1, 1), a(1, 2), kind, CStr(a(1, 4)), sp, gn)
        Else
            rec = Array(a(1, 1), a(1, 2), kind, CStr(a(1, 4)), sp, gn, a(1, 12), a(1, 13), unit, a(1, 15), a(1, 16), a(1, 17), CStr(a(1, 18)), CStr(a(1, 19)))
        End If
        joined.Add rec
    Next r
    Call MMF移管_統合保存照合(ws, joined)
    Call MMF移管_統合識別検証(identity, joined)
    Call MMF移管_統合連続照合(joined, CStr(identity(2)))
    Set MMF移管_統合保存読込 = joined
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "統合保存表の再読込形式・件数不正"
End Function

' Never trust the staged table alone: compare against the preserved original ledger and confirmed inputs.
Public Function MMF移管_保存済統合候補(Optional ByVal savedOnly As Boolean = False, _
        Optional ByVal receiptDates As Object = Nothing, Optional ByVal selectedCode As String = "") As Collection
    Dim expected As Collection, restored As Collection, journal As Worksheet
    Dim ws As Worksheet, summary As Worksheet, identity As Variant, catalog As Worksheet, archived As Object
    Set archived = MMF移管_保管台帳照合(ThisWorkbook, catalog)
    If Not MMF移管_統合保存組照合(ThisWorkbook, ws, summary) Then _
        Err.Raise vbObjectError + 995, , "保存済み統合履歴がありません。"
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    If archived.Exists(CStr(journal.Range("B2").Value2)) Then _
        Err.Raise vbObjectError + 995, , "同じ銘柄の現行台帳と保管済み台帳が重複しています。"
    identity = Array(CStr(journal.Range("B2").Value2), CStr(journal.Range("B3").Value2), CStr(journal.Range("B4").Value2), CDbl(journal.Range("B5").Value2))
    Set restored = MMF移管_統合保存読込(ws, identity)
    If savedOnly Then
        Set expected = MMF移管_保存範囲再計算(restored.Count)
    Else
        Set expected = MMF移管_繰越統合履歴()
    End If
    Call MMF移管_統合保存照合(ws, expected)
    Call MMF移管_統合まとめ照合(summary, expected, identity)
    Call MMF移管_統合口座再照合(ws, expected, identity)
    If selectedCode = "" Or StrComp(selectedCode, CStr(identity(0)), vbBinaryCompare) = 0 Then
        Call MMF移管_統合受渡日照合(ws, expected, receiptDates:=receiptDates)
    Else
        Call MMF移管_統合受渡日照合(ws, expected)
    End If
    Set MMF移管_保存済統合候補 = restored
End Function

Private Function MMF移管_保存範囲再計算(ByVal savedCount As Long) As Collection
    Dim prior As Collection, inputWs As Worksheet, approvedRows As Long
    Set prior = MMF移管_統合履歴候補()
    Set inputWs = MMF移管_繰越履歴選択(ThisWorkbook)
    approvedRows = savedCount - prior.Count
    If approvedRows < 0 Then Err.Raise vbObjectError + 995, , "保存履歴に元台帳の行が不足しています。"
    If inputWs Is Nothing Then
        If approvedRows <> 0 Then Err.Raise vbObjectError + 995, , "保存済みの追加履歴に対応する入力表がありません。"
        Set MMF移管_保存範囲再計算 = prior
    Else
        Set MMF移管_保存範囲再計算 = MMF移管_追加入力候補(inputWs, approvedRows)
    End If
End Function

' Require both unique, protected sheets. A renamed copy cannot fall back to the legacy view.
Private Function MMF移管_統合保存組照合(ByVal book As Workbook, ByRef history As Worksheet, ByRef summary As Worksheet) As Boolean
    Dim ws As Worksheet, title As Variant
    Set history = Nothing
    Set summary = Nothing
    For Each ws In book.Worksheets
        If MMF移管_保管接頭辞(ws) <> "" Then GoTo ContinueSheet
        title = ws.Range("A1").Value2
        If VarType(title) <> vbString Then title = ""
        If ws.Name = "移管統合保存試験" Or title = "移管統合保存試験（未反映・申告資料不可）" Then
            If Not history Is Nothing Or ws.Name <> "移管統合保存試験" Then GoTo Invalid
            Set history = ws
        ElseIf ws.Name = "統合口座別まとめ" Or title = "統合口座別まとめ（未反映・申告資料不可）" Then
            If Not summary Is Nothing Or ws.Name <> "統合口座別まとめ" Then GoTo Invalid
            Set summary = ws
        End If
ContinueSheet:
    Next ws
    If history Is Nothing And summary Is Nothing Then Exit Function
    If history Is Nothing Or summary Is Nothing Then GoTo Invalid
    If Not history.ProtectContents Or Not summary.ProtectContents Then GoTo Invalid
    MMF移管_統合保存組照合 = True
    Exit Function
Invalid:
    Err.Raise vbObjectError + 995, , "統合履歴とまとめ表が一意に揃っていません。"
End Function

Public Function MMF移管_統合まとめ表示先(ByVal code As String, _
        Optional ByRef generalView As Worksheet = Nothing, Optional ByRef specificView As Worksheet = Nothing) As Worksheet
    Dim history As Worksheet, summary As Worksheet, journal As Worksheet, checked As Collection
    Dim journalCode As String
    Call MMF移管_選択銘柄保管確認(code)
    If Not MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then Exit Function
    Set journal = ThisWorkbook.Worksheets(JOURNAL_NAME)
    If Not journal.ProtectContents Then Err.Raise vbObjectError + 995, , "保存済み移管履歴の保護がありません。"
    With journal.Range("B2")
        If .HasFormula Or Not .Locked Or VarType(.Value2) <> vbString Then _
            Err.Raise vbObjectError + 995, , "保存済み移管履歴の銘柄コードが不正です。"
        journalCode = CStr(.Value2)
    End With
    With history.Range("B2")
        If .HasFormula Or Not .Locked Or VarType(.Value2) <> vbString Then _
            Err.Raise vbObjectError + 995, , "統合保存表の銘柄コードが不正です。"
        If StrComp(CStr(.Value2), journalCode, vbBinaryCompare) <> 0 Then _
            Err.Raise vbObjectError + 995, , "統合保存表と移管履歴の銘柄コードが一致しません。"
    End With
    If StrComp(journalCode, code, vbBinaryCompare) <> 0 Then Exit Function
    Set checked = MMF移管_保存済統合候補(True)
    Call MMF移管_統合口座組取得(ThisWorkbook, history, generalView, specificView)
    Set MMF移管_統合まとめ表示先 = summary
End Function

Public Function MMF移管_標準まとめ取得(ByVal context As Worksheet) As Worksheet
    Dim code As String, reconciled As Collection
    If context Is Nothing Then Exit Function
    If Not (context.Parent Is ThisWorkbook) Then Exit Function
    If MMF移管_統合表示タブ(context) Then
        Set reconciled = MMF移管_保存済統合候補(True)
        Set MMF移管_標準まとめ取得 = ThisWorkbook.Worksheets("統合口座別まとめ")
    Else
        code = MMF銘柄_登録コード(context)
        If code <> "" Then Set MMF移管_標準まとめ取得 = MMF移管_統合まとめ表示先(code)
    End If
End Function

Public Function MMF移管_統合表示タブ(ByVal ws As Worksheet) As Boolean
    Dim title As Variant
    If MMF移管_保管接頭辞(ws) <> "" Then Exit Function
    Select Case ws.Name
        Case INTEGRATED_GENERAL, INTEGRATED_SPECIFIC, "統合口座別まとめ"
            MMF移管_統合表示タブ = True
        Case Else
            title = ws.Range("A1").Value2
            If VarType(title) = vbString Then
                MMF移管_統合表示タブ = (title = INTEGRATED_ACCOUNT_TITLE Or title = "統合口座別まとめ（未反映・申告資料不可）")
            End If
    End Select
End Function

' A tab click also has to go through the replay and source comparison.
Public Sub MMF移管_統合まとめ表示時照合(ByVal ws As Worksheet)
    Dim title As Variant, checked As Collection, message As String
    Dim isSummary As Boolean, isAccount As Boolean
    If MMF移管_保管接頭辞(ws) <> "" Then Exit Sub
    title = ws.Range("A1").Value2
    If VarType(title) <> vbString Then title = ""
    isSummary = (ws.Name = "統合口座別まとめ" Or title = "統合口座別まとめ（未反映・申告資料不可）")
    isAccount = (ws.Name = INTEGRATED_GENERAL Or ws.Name = INTEGRATED_SPECIFIC Or title = INTEGRATED_ACCOUNT_TITLE)
    If Not (isSummary Or isAccount) Then Exit Sub
    On Error GoTo Failed
    Set checked = MMF移管_保存済統合候補(True)
    If isSummary And Not ThisWorkbook.ReadOnly Then Call MMF移管_統合印刷ボタン更新(ws)
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    ThisWorkbook.Worksheets(INDEX_NAME).Activate
    If Not (ActiveSheet Is ws) Then ws.Visible = xlSheetHidden
    On Error GoTo 0
    MsgBox "統合まとめの表示を中止しました：" & message, vbExclamation
End Sub

Private Sub MMF移管_統合印刷ボタン更新(ByVal ws As Worksheet)
    Dim btn As Shape, area As Range, id As Variant, areaRef As Variant, caption As Variant, action As Variant
    Dim i As Long, qualified As String, wasUnlocked As Boolean, errNo As Long, message As String
    id = Array("MMF_CombinedDetailPreview", "MMF_CombinedYearPreview", "MMF_CombinedMonthPreview", "MMF_CombinedDetailPrint")
    areaRef = Array("D2:E2", "F2:G2", "D3:E3", "F3:G3")
    caption = Array("明細プレビュー", "年次プレビュー", "月次プレビュー", "明細を印刷")
    action = Array("MMF移管_統合明細プレビュー", "MMF移管_統合年次プレビュー", "MMF移管_統合月次プレビュー", "MMF移管_統合明細印刷")

    On Error GoTo Failed
    For i = 0 To UBound(id)
        qualified = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & CStr(action(i))
        Set btn = Nothing
        On Error Resume Next
        Set btn = ws.Shapes(CStr(id(i)))
        On Error GoTo Failed
        If btn Is Nothing Then
            If Not wasUnlocked Then
                ws.Unprotect Password:="1234"
                wasUnlocked = True
            End If
            Set area = ws.Range(CStr(areaRef(i)))
            Set btn = ws.Shapes.AddFormControl(xlButtonControl, area.Left, area.Top, area.Width, area.Height)
            btn.Name = CStr(id(i))
            btn.TextFrame.Characters.Text = CStr(caption(i))
        End If
        If btn.OnAction <> qualified Then
            If Not wasUnlocked Then
                ws.Unprotect Password:="1234"
                wasUnlocked = True
            End If
            btn.OnAction = qualified
        End If
    Next i
    GoTo Finish
Failed:
    errNo = Err.Number: message = Err.Description
Finish:
    If wasUnlocked Then ws.Protect Password:="1234"
    If errNo <> 0 Then Err.Raise errNo, , message
End Sub

Private Sub MMF移管_統合印刷実行(ByVal firstCol As Long, ByVal preview As Boolean)
    Dim ws As Worksheet, printedBook As Workbook, checked As Collection, message As String
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("統合口座別まとめ")
    If Not (ActiveSheet Is ws) Or ActiveWindow.SelectedSheets.Count <> 1 Then _
        Err.Raise vbObjectError + 995, , "統合口座別まとめだけを選択してください。"
    Set checked = MMF移管_保存済統合候補(True)
    If Not preview Then
        If MsgBox("統合明細（申告資料不可）を既定のプリンターへ送信しますか？", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    End If
    Set printedBook = MMF移管_統合印刷用ブック(ws, firstCol)
    If preview Then
        printedBook.Worksheets(1).PrintPreview EnableChanges:=False
    Else
        printedBook.Worksheets(1).PrintOut
    End If
    GoTo Finish
Failed:
    message = Err.Description
Finish:
    On Error Resume Next
    If Not printedBook Is Nothing Then printedBook.Close SaveChanges:=False
    On Error GoTo 0
    If Len(message) > 0 Then MsgBox "統合まとめの印刷を中止しました：" & message, vbExclamation
End Sub

' Excel preview can offer workbook-wide printing. Only the selected table exists in this temporary book.
Private Function MMF移管_統合印刷用ブック(ByVal source As Worksheet, ByVal firstCol As Long) As Workbook
    Dim printedBook As Workbook, printed As Worksheet, target As Range, dest As Range
    Dim col As Long, errNo As Long, message As String, widths As Variant
    Dim widthAtTen As Double, pointsPerCharacter As Double, columnPadding As Double
    On Error GoTo Failed
    Set target = MMF移管_印刷範囲(source, firstCol)
    Set printedBook = Application.Workbooks.Add(xlWBATWorksheet)
    printedBook.Date1904 = False
    Set printed = printedBook.Worksheets(1)
    printed.Name = "統合まとめ（検証用）"
    Set dest = printed.Range("A1").Resize(target.Rows.Count, target.Columns.Count)
    Select Case firstCol
        Case 1: printed.Range("A1").Value2 = "取引明細・残高（丸め前）"
        Case 10: printed.Range("A1").Value2 = "年次残高"
        Case 19: printed.Range("A1").Value2 = "月次残高"
    End Select
    ' The headers and body are reconciled. The source's section caption row is not copied.
    printed.Range("A2").Resize(target.Rows.Count - 1, target.Columns.Count).Value2 = _
        target.Offset(1, 0).Resize(target.Rows.Count - 1, target.Columns.Count).Value2
    ' Excel expresses ColumnWidth in the Normal style's characters. Measure it in
    ' points so the print layout stays within A4 even when the Normal font differs.
    widths = Array(69#, 69#, 94#, 49#, 49#, 74#, 49#, 78#)
    printed.Columns(1).ColumnWidth = 10#
    widthAtTen = printed.Columns(1).Width
    printed.Columns(1).ColumnWidth = 20#
    pointsPerCharacter = (printed.Columns(1).Width - widthAtTen) / 10#
    columnPadding = widthAtTen - 10# * pointsPerCharacter
    For col = 1 To target.Columns.Count
        printed.Columns(col).ColumnWidth = (CDbl(widths(col - 1)) - columnPadding) / pointsPerCharacter
    Next col
    With dest
        .Font.Size = 11
        .VerticalAlignment = xlCenter
    End With
    printed.Range("A1:H2").Font.Bold = True
    printed.Rows(1).RowHeight = 20
    With printed.Range("A2:H2")
        .Interior.Color = RGB(228, 235, 243)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .RowHeight = 32
    End With
    With printed.Range("A3:B" & target.Rows.Count)
        .NumberFormat = "yyyy/mm/dd"
        .HorizontalAlignment = xlCenter
        .ShrinkToFit = True
    End With
    printed.Range("C3:C" & target.Rows.Count).WrapText = True
    With printed.Range("D3:H" & target.Rows.Count)
        .NumberFormat = "#,##0.########"
        .ShrinkToFit = True
    End With
    With printed.Range("F2")
        .Interior.Color = RGB(31, 70, 95)
        .Font.Color = vbWhite
    End With
    With printed.Range("F3:F" & target.Rows.Count)
        .Font.Bold = True
        .Interior.Color = RGB(236, 243, 248)
    End With
    printed.Rows("3:" & target.Rows.Count).AutoFit
    With printed.PageSetup
        .Orientation = xlPortrait
        .PaperSize = xlPaperA4
        .LeftMargin = Application.CentimetersToPoints(1.1)
        .RightMargin = .LeftMargin
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintArea = dest.Address
        .PrintTitleRows = "$1:$2"
        .CenterHeader = "検証用・申告資料不可" & vbLf & Replace(Left$(CStr(source.Range("A2").Value2), 100), "&", "&&") & " " & CStr(source.Range("A3").Value2)
    End With
    Set MMF移管_統合印刷用ブック = printedBook
    Exit Function
Failed:
    errNo = Err.Number: message = Err.Description
    On Error Resume Next
    If Not printedBook Is Nothing Then printedBook.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise errNo, , message
End Function

Public Sub MMF移管_統合明細プレビュー()
    Call MMF移管_統合印刷実行(1, True)
End Sub

Public Sub MMF移管_統合年次プレビュー()
    Call MMF移管_統合印刷実行(10, True)
End Sub

Public Sub MMF移管_統合月次プレビュー()
    Call MMF移管_統合印刷実行(19, True)
End Sub

Public Sub MMF移管_統合明細印刷()
    Call MMF移管_統合印刷実行(1, False)
End Sub

Public Sub MMF移管_統合再検証()
    Dim restored As Collection, history As Worksheet, summary As Worksheet
    Dim generalView As Worksheet, specificView As Worksheet
    On Error GoTo Failed
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set restored = MMF移管_保存済統合候補(True)
    If Not MMF移管_統合保存組照合(ThisWorkbook, history, summary) Then _
        Err.Raise vbObjectError + 995, , "統合履歴とまとめが見つかりません。"
    Call MMF移管_選択行確認(CStr(history.Range("B2").Value2))
    If MMF移管_統合口座組取得(ThisWorkbook, history, generalView, specificView) Then
        generalView.Visible = xlSheetVisible
        specificView.Visible = xlSheetVisible
    End If
    summary.Visible = xlSheetVisible
    summary.Activate
    MsgBox "元台帳・統合履歴と表示内容の再照合が完了しました。統合履歴：" & restored.Count & "行（検証用・申告資料不可）", vbInformation
    Exit Sub
Failed:
    MsgBox "統合再検証中止：" & Err.Description, vbExclamation
End Sub

Private Function MMF移管_統合複製経路(ByVal original As Workbook, ByVal folder As String, ByVal joined As Collection, ByVal identity As Variant, ByRef backupPath As String) As String
    Dim fs As Object, drive As Object, ownFolder As Object, workPath As String, finalPath As String, ext As String
    Dim app As Excel.Application, copied As Workbook, checkWs As Worksheet, msg As String, owned As Boolean
    Dim restored As Collection, previousHistory As Worksheet, previousSummary As Worksheet, appendAt As Long
    Dim addedSheets As Long, catalog As Worksheet, archived As Object
    On Error GoTo Failed
    backupPath = ""
    If original.ReadOnly Or original.ProtectStructure Or original.Date1904 Then Err.Raise vbObjectError + 995, , "元ブックの状態が不正です"
    If joined Is Nothing Then Err.Raise vbObjectError + 995, , "統合履歴なし"
    If joined.Count = 0 Then Err.Raise vbObjectError + 995, , "統合履歴なし"
    Set archived = MMF移管_保管台帳照合(original, catalog)
    If archived.Exists(CStr(identity(0))) Then Err.Raise vbObjectError + 995, , "保管中の銘柄は切替後に保存してください。"
    Call MMF移管_統合識別検証(identity, joined)
    Call MMF移管_統合連続照合(joined, CStr(identity(2)))
    Select Case original.FileFormat
        Case xlOpenXMLWorkbookMacroEnabled: ext = ".xlsm"
        Case xlOpenXMLWorkbook: ext = ".xlsx"
        Case Else: Err.Raise vbObjectError + 995, , "複製対象の形式が不正です"
    End Select
    If MMF移管_統合保存組照合(original, previousHistory, previousSummary) Then
        appendAt = MMF移管_統合追記開始(previousHistory, previousSummary, joined, identity)
        Set restored = MMF移管_統合保存読込(previousHistory, identity)
        Call MMF移管_統合受渡日照合(previousHistory, restored)
        Call MMF移管_統合口座再照合(previousHistory, restored, identity)
        Set restored = Nothing
    End If
    Set previousHistory = Nothing: Set previousSummary = Nothing
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not folder Like "[A-Za-z]:\*" Then Err.Raise vbObjectError + 995, , "固定ローカルドライブを選択してください"
    If Not fs.FolderExists(folder) Then Err.Raise vbObjectError + 995, , "保存先がありません"
    Set drive = fs.GetDrive(fs.GetDriveName(folder))
    If drive.DriveType <> 2 Then Err.Raise vbObjectError + 995, , "ネットワーク・リムーバブルは対象外です"
    If InStr(1, folder, "OneDrive", vbTextCompare) > 0 Or InStr(1, folder, "Dropbox", vbTextCompare) > 0 Or InStr(1, folder, "Google Drive", vbTextCompare) > 0 Then Err.Raise vbObjectError + 995, , "同期フォルダを使用しないでください"
    Set ownFolder = fs.CreateFolder(fs.BuildPath(folder, "MMF_移管統合_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & fs.GetTempName))
    backupPath = fs.BuildPath(ownFolder.Path, "反映前バックアップ" & ext)
    workPath = fs.BuildPath(ownFolder.Path, "作業中_申告不可" & ext)
    finalPath = fs.BuildPath(ownFolder.Path, "移管統合検証済_申告不可" & ext)
    original.SaveCopyAs backupPath
    If Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 995, , "バックアップ未作成"
    If fs.GetFile(backupPath).Size <= 0 Then Err.Raise vbObjectError + 995, , "バックアップが空です"
    fs.CopyFile backupPath, workPath, False
    Set app = MMF移管_統合専用Excel(): owned = True
    Set copied = app.Workbooks.Open(Filename:=workPath, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    If copied.ReadOnly Or StrComp(copied.FullName, workPath, vbTextCompare) <> 0 Or Not (copied.Application Is app) Then Err.Raise vbObjectError + 995, , "複製書込み先不正"
    Call MMF移管_統合複製構成照合(original, copied, 0)
    app.Calculation = xlCalculationManual
    app.CalculateBeforeSave = False
    If appendAt = 0 Then
        Call MMF移管_統合保存出力(copied, joined)
        Set checkWs = copied.Worksheets("移管統合保存試験")
        Call MMF移管_統合識別出力(checkWs, identity)
        Set checkWs = Nothing
        Call MMF移管_統合まとめ出力(copied, joined, identity)
        addedSheets = 2
    Else
        If Not MMF移管_統合保存組照合(copied, previousHistory, previousSummary) Then _
            Err.Raise vbObjectError + 995, , "複製の追記先がありません。"
        If MMF移管_統合追記開始(previousHistory, previousSummary, joined, identity) <> appendAt Then _
            Err.Raise vbObjectError + 995, , "複製の追記位置が一致しません。"
        previousHistory.Unprotect Password:="1234"
        Call MMF移管_統合保存範囲出力(previousHistory, joined, appendAt)
        previousHistory.Protect Password:="1234"
        Call MMF移管_統合保存照合(previousHistory, joined)
        previousSummary.Unprotect Password:="1234"
        Call MMF移管_統合まとめ描画(previousSummary, joined, identity)
        Set previousHistory = Nothing: Set previousSummary = Nothing
    End If
    Set checkWs = copied.Worksheets("移管統合保存試験")
    addedSheets = addedSheets + MMF移管_統合口座保存(copied, checkWs, joined, identity)
    Call MMF移管_統合受渡日照合(checkWs, joined, writeCopy:=True)
    Set checkWs = Nothing
    copied.Save
    Call MMF銘柄_保存済み書込Excel終了(copied, app)
    owned = False
    Set app = MMF移管_統合専用Excel(): owned = True
    Set copied = app.Workbooks.Open(Filename:=workPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    If Not copied.ReadOnly Or StrComp(copied.FullName, workPath, vbTextCompare) <> 0 Or Not (copied.Application Is app) Then Err.Raise vbObjectError + 995, , "複製再読込先不正"
    Call MMF移管_統合複製構成照合(original, copied, addedSheets)
    Set archived = MMF移管_保管台帳照合(copied, catalog)
    Set catalog = Nothing
    Set checkWs = copied.Worksheets("移管統合保存試験")
    Call MMF移管_統合保存照合(checkWs, joined)
    Call MMF移管_統合識別照合(checkWs, identity)
    Set restored = MMF移管_統合保存読込(checkWs, identity)
    Call MMF移管_統合受渡日照合(checkWs, restored)
    Call MMF移管_統合口座再照合(checkWs, restored, identity)
    Set checkWs = copied.Worksheets("統合口座別まとめ")
    Call MMF移管_統合まとめ照合(checkWs, joined, identity)
    Call MMF移管_統合まとめ照合(checkWs, restored, identity)
    Set checkWs = Nothing
    copied.Close SaveChanges:=False
    Set copied = Nothing
    app.Quit: owned = False
    Set app = Nothing
    If fs.FileExists(finalPath) Then Err.Raise vbObjectError + 995, , "既存ファイルを上書きしません"
    fs.MoveFile workPath, finalPath
    MMF移管_統合複製経路 = finalPath
    Exit Function
Failed:
    msg = Err.Description
    On Error Resume Next
    Set checkWs = Nothing
    Set previousHistory = Nothing: Set previousSummary = Nothing
    If owned Then
        If Not copied Is Nothing Then
            If Not (copied Is original) And (copied.Application Is app) Then copied.Close SaveChanges:=False
        End If
        app.Quit
    End If
    Set copied = Nothing: Set app = Nothing
    ' バックアップと失敗した作業中ファイルは申告不可名のまま保全する。
    On Error GoTo 0
    Err.Raise vbObjectError + 995, , "統合複製出力失敗：" & msg
End Function

Private Function MMF移管_統合追記開始(ByVal history As Worksheet, ByVal summary As Worksheet, ByVal joined As Collection, ByVal identity As Variant) As Long
    Dim stored As Collection, prefix As New Collection, lastSaved As Variant, firstAdded As Variant, i As Long
    Set stored = MMF移管_統合保存読込(history, identity)
    Call MMF移管_統合まとめ照合(summary, stored, identity)
    If joined.Count <= stored.Count Then Err.Raise vbObjectError + 995, , "新規取引なし。検証済み複製の再出力は禁止です。"
    For i = 1 To stored.Count
        prefix.Add joined(i)
    Next i
    Call MMF移管_統合保存照合(history, prefix)
    lastSaved = stored(stored.Count)
    firstAdded = joined(stored.Count + 1)
    If CDbl(firstAdded(0)) <= CDbl(lastSaved(0)) Then _
        Err.Raise vbObjectError + 995, , "確認済み最終日以前の取引は追記できません。"
    MMF移管_統合追記開始 = stored.Count + 1
End Function

Private Function MMF移管_統合保存行(ByVal rec As Variant) As Variant
    Dim sp As Variant, gn As Variant, unit As Variant, fxProfit As Variant, yenProfit As Variant, coverage As String
    Dim q As Variant, fx As Variant, yen As Variant, proof As String, tradeId As String
    If Not IsArray(rec) Then Err.Raise vbObjectError + 995, , "統合保存形式不正"
    If LBound(rec) <> 0 Or (UBound(rec) <> 5 And UBound(rec) <> 13) Then Err.Raise vbObjectError + 995, , "統合保存形式不正"
    sp = rec(4): gn = rec(5)
    unit = Empty
    If CDbl(gn(0)) > 0# Then unit = CDbl(gn(2)) / CDbl(gn(0))
    coverage = "既存残高投影・損益未収録"
    If UBound(rec) = 13 Then
        fxProfit = rec(6): yenProfit = rec(7)
        If IsEmpty(unit) <> IsEmpty(rec(8)) Then Err.Raise vbObjectError + 995, , "統合保存単価不一致"
        If Not IsEmpty(unit) Then
            If CDbl(unit) <> CDbl(rec(8)) Then Err.Raise vbObjectError + 995, , "統合保存単価不一致"
        End If
        q = rec(9): fx = rec(10): yen = rec(11): proof = CStr(rec(12)): tradeId = MMF移管_約定ID(rec(13))
        If Len(Trim$(proof)) = 0 Then Err.Raise vbObjectError + 995, , "統合保存証跡なし"
        coverage = "移管後試算・丸め前"
        If CStr(rec(2)) = "既存買付" Or CStr(rec(2)) = "既存売付" Then coverage = "既存台帳計算値・原本未照合"
    End If
    MMF移管_統合保存行 = Array(rec(0), rec(1), CStr(rec(2)), CStr(rec(3)), sp(0), sp(1), sp(2), gn(0), gn(1), gn(2), unit, fxProfit, yenProfit, coverage, q, fx, yen, proof, tradeId)
End Function

Private Sub MMF移管_統合保存照合(ByVal ws As Worksheet, ByVal joined As Collection)
    Dim rec As Variant, vals As Variant, r As Long, c As Long, last As Long
    If Not ws.ProtectContents Then Err.Raise vbObjectError + 995, , "統合保存表の保護なし"
    If ws.Range("A1").HasFormula Or Not ws.Range("A1").Locked Then Err.Raise vbObjectError + 995, , "統合保存表の見出し不正"
    If CStr(ws.Range("A1").Value2) <> "移管統合保存試験（未反映・申告資料不可）" Then Err.Raise vbObjectError + 995, , "統合保存表の形式不正"
    For c = 1 To 19
        last = Application.Max(last, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
    Next c
    If last <> joined.Count + 5 Then Err.Raise vbObjectError + 995, , "統合保存件数不一致"
    r = 5
    For Each rec In joined
        r = r + 1: vals = MMF移管_統合保存行(rec)
        For c = 0 To 18
            If c = 2 Or c = 3 Or c = 13 Or c = 17 Or c = 18 Then
                If ws.Cells(r, c + 1).HasFormula Or Not ws.Cells(r, c + 1).Locked Then Err.Raise vbObjectError + 995, , "統合保存文字列不正"
                If CStr(ws.Cells(r, c + 1).Value2) <> CStr(vals(c)) Then Err.Raise vbObjectError + 995, , "統合保存文字列不一致"
            Else
                Call MMF移管_履歴値照合(ws.Cells(r, c + 1), vals(c))
            End If
        Next c
    Next rec
End Sub

Private Sub MMF移管_統合保存出力(ByVal target As Workbook, ByVal joined As Collection, Optional ByVal injectStage As Long = 0)
    Dim ws As Worksheet, existing As Worksheet
    Dim oldAlerts As Boolean, oldEvents As Boolean, errNo As Long, msg As String
    Dim sheetCount As Long, rollbackFailed As Boolean, previousSheet As Object
    If target Is ThisWorkbook Then Err.Raise vbObjectError + 995, , "元台帳への統合保存は禁止"
    If target.ReadOnly Or target.ProtectStructure Or target.Date1904 Then Err.Raise vbObjectError + 995, , "複製先が書込不可"
    If joined Is Nothing Then Err.Raise vbObjectError + 995, , "統合保存対象なし"
    If joined.Count = 0 Then Err.Raise vbObjectError + 995, , "統合保存対象なし"
    For Each existing In target.Worksheets
        If MMF移管_保管接頭辞(existing) <> "" Then GoTo ContinueSheet
        If existing.Name = "移管統合保存試験" Then Err.Raise vbObjectError + 995, , "既存統合保存表を上書きしません"
        If VarType(existing.Range("A1").Value2) = vbString Then
            If CStr(existing.Range("A1").Value2) = "移管統合保存試験（未反映・申告資料不可）" Then Err.Raise vbObjectError + 995, , "既存統合保存表を上書きしません"
        End If
ContinueSheet:
    Next existing
    oldAlerts = Application.DisplayAlerts: oldEvents = Application.EnableEvents
    sheetCount = target.Worksheets.Count
    Set previousSheet = target.ActiveSheet
    On Error GoTo Failed
    Application.EnableEvents = False
    Set ws = target.Worksheets.Add
    Call MMF移管_統合保存中断(injectStage, 1)
    ws.Name = "移管統合保存試験"
    ws.Range("A1").Value2 = "移管統合保存試験（未反映・申告資料不可）"
    ws.Range("A5:S5").Value = Array("日付", "同日順", "種別", "口座", "特定数量", "特定外貨簿価", "特定円貨簿価", "一般数量", "一般外貨簿価", "一般円貨簿価", "一般円単価", "外貨損益", "円貨損益", "収録範囲", "取引数量", "取引外貨額", "取引円貨額", "証跡・台帳参照", "約定ID")
    Call MMF移管_統合保存範囲出力(ws, joined, 1)
    Call MMF移管_統合保存中断(injectStage, 2)
    ws.Cells.Locked = True
    ws.Protect Password:="1234"
    Call MMF移管_統合保存照合(ws, joined)
    Call MMF移管_統合保存中断(injectStage, 3)
    Application.EnableEvents = oldEvents
    Exit Sub
Failed:
    errNo = Err.Number: msg = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = False
    Err.Clear
    If Not ws Is Nothing Then ws.Delete
    If Err.Number <> 0 Then rollbackFailed = True
    Err.Clear
    If target.Worksheets.Count <> sheetCount Then rollbackFailed = True
    previousSheet.Activate
    Application.DisplayAlerts = oldAlerts
    Application.EnableEvents = oldEvents
    On Error GoTo 0
    If rollbackFailed Then Err.Raise vbObjectError + 996, , "統合保存の復元失敗。複製を保存せず閉じてください。"
    Err.Raise errNo, , msg
End Sub

Private Sub MMF移管_統合保存範囲出力(ByVal ws As Worksheet, ByVal joined As Collection, ByVal first As Long)
    Dim vals As Variant, data() As Variant, i As Long, r As Long, c As Long, firstRow As Long, lastRow As Long
    firstRow = first + 5: lastRow = joined.Count + 5
    ReDim data(1 To joined.Count - first + 1, 1 To 19)
    For i = first To joined.Count
        vals = MMF移管_統合保存行(joined(i))
        r = i - first + 1
        For c = 0 To 18
            If c = 17 Or c = 18 Then
                If Len(CStr(vals(c))) > 0 Then data(r, c + 1) = "'" & CStr(vals(c))
            Else
                data(r, c + 1) = vals(c)
            End If
        Next c
    Next i
    ws.Range("C" & firstRow & ":D" & lastRow).NumberFormat = "@"
    ws.Range("N" & firstRow & ":N" & lastRow).NumberFormat = "@"
    ws.Range("R" & firstRow & ":S" & lastRow).NumberFormat = "@"
    ws.Range("A" & firstRow).Resize(UBound(data, 1), 19).Value2 = data
    ws.Range("A" & firstRow & ":A" & lastRow).NumberFormat = "yyyy/mm/dd"
End Sub

Private Sub MMF移管_統合保存中断(ByVal injectStage As Long, ByVal currentStage As Long)
    If injectStage = currentStage Then Err.Raise vbObjectError + 997, , "統合保存合成中断 " & CStr(currentStage)
End Sub

Private Sub MMF移管_統合保存自己試験()
    Dim fs As Object, folder As String, originalPath As String, copyPath As String
    Dim original As Workbook, copyBook As Workbook, ws As Worksheet, joined As New Collection
    Dim created As Boolean, ok As Boolean, oldAlerts As Boolean, oldEvents As Boolean, errNo As Long, msg As String
    Dim stage As Long, preservedName As String, ev As New Collection, later As Collection, rec As Variant
    oldAlerts = Application.DisplayAlerts: oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.DisplayAlerts = False: Application.EnableEvents = False
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.BuildPath(fs.GetSpecialFolder(2).Path, "mmf-stage-" & fs.GetTempName)
    fs.CreateFolder folder
    created = True
    originalPath = fs.BuildPath(folder, "original.xlsx"): copyPath = fs.BuildPath(folder, "copy.xlsx")
    Set original = Application.Workbooks.Add(xlWBATWorksheet)
    original.Date1904 = False
    original.Worksheets(1).Range("A1").Value2 = "synthetic original"
    original.Worksheets(1).Range("B1").Formula = "=1+2"
    preservedName = original.Worksheets(1).Name
    original.SaveAs Filename:=originalPath, FileFormat:=xlOpenXMLWorkbook
    original.SaveCopyAs copyPath
    original.Close SaveChanges:=False
    Set original = Nothing
    joined.Add Array(45002#, 1#, "既存取引", "一般口座", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    ev.Add Array(45003#, 1#, "SELL", "一般口座", 40#, 48#, 6000#, "=synthetic.pdf p.2", "0001")
    Set later = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    rec = later(1)
    joined.Add rec
    Set copyBook = Application.Workbooks.Open(Filename:=copyPath, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    For stage = 1 To 3
        errNo = 0
        On Error Resume Next
        Call MMF移管_統合保存出力(copyBook, joined, stage)
        errNo = Err.Number
        On Error GoTo Failed
        If errNo <> vbObjectError + 997 Or copyBook.Worksheets.Count <> 1 Then Err.Raise vbObjectError + 987, , "統合複製中断復元 FAIL " & CStr(stage)
        If copyBook.Worksheets(1).Name <> preservedName Or copyBook.Worksheets(1).Range("A1").Value2 <> "synthetic original" Then Err.Raise vbObjectError + 987, , "統合複製既存値保全 FAIL"
        If copyBook.Worksheets(1).Range("B1").Formula <> "=1+2" Or Application.EnableEvents Or Application.DisplayAlerts Then Err.Raise vbObjectError + 987, , "統合複製数式設定保全 FAIL"
    Next stage
    Call MMF移管_統合保存出力(copyBook, joined)
    Set ws = copyBook.Worksheets("移管統合保存試験")
    ws.Name = "synthetic renamed"
    errNo = 0
    On Error Resume Next
    Call MMF移管_統合保存出力(copyBook, joined)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Or copyBook.Worksheets.Count <> 2 Then Err.Raise vbObjectError + 987, , "統合複製改名二重保存拒否 FAIL"
    ws.Name = "移管統合保存試験"
    Set ws = Nothing
    If copyBook.Worksheets.Count <> 2 Then Err.Raise vbObjectError + 987, , "統合複製出力 FAIL"
    copyBook.Save
    copyBook.Close SaveChanges:=False
    Set copyBook = Nothing
    Set copyBook = Application.Workbooks.Open(Filename:=copyPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Set ws = copyBook.Worksheets("移管統合保存試験")
    Call MMF移管_統合保存照合(ws, joined)
    If ws.Range("K6").Value2 <> 120# Or Not IsEmpty(ws.Range("K7").Value2) Or ws.Range("M7").Value2 <> 1200# Or Not IsEmpty(ws.Range("M6").Value2) Then Err.Raise vbObjectError + 987, , "統合複製再読込 FAIL"
    If ws.Range("O7").Value2 <> 40# Or ws.Range("P7").Value2 <> 48# Or ws.Range("Q7").Value2 <> 6000# Then Err.Raise vbObjectError + 987, , "統合保存取引実額 FAIL"
    If ws.Range("R7").HasFormula Or CStr(ws.Range("R7").Value2) <> "=synthetic.pdf p.2" Or CStr(ws.Range("S7").Value2) <> "0001" Then Err.Raise vbObjectError + 987, , "統合保存証跡ID FAIL"
    If Application.CountA(ws.Range("O6:S6")) <> 0 Then Err.Raise vbObjectError + 987, , "統合保存既存未収録 FAIL"
    ws.Unprotect Password:="1234"
    ws.Range("S7").Value2 = "0002"
    ws.Protect Password:="1234"
    errNo = 0
    On Error Resume Next
    Call MMF移管_統合保存照合(ws, joined)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合保存ID改変拒否 FAIL"
    ws.Unprotect Password:="1234"
    ws.Range("S7").Value2 = "0001"
    ws.Range("J7").Value2 = 1#
    ws.Protect Password:="1234"
    On Error Resume Next
    Call MMF移管_統合保存照合(ws, joined)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合保存改変拒否 FAIL"
    Set ws = Nothing
    copyBook.Close SaveChanges:=False
    Set copyBook = Nothing
    Set original = Application.Workbooks.Open(Filename:=originalPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    If original.Worksheets.Count <> 1 Or original.Worksheets(1).Range("A1").Value2 <> "synthetic original" Then Err.Raise vbObjectError + 987, , "統合複製原本保全 FAIL"
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set ws = Nothing
    If Not copyBook Is Nothing Then copyBook.Close SaveChanges:=False
    If Not original Is Nothing Then original.Close SaveChanges:=False
    If created Then fs.DeleteFolder folder, True
    Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "統合保存自己試験 FAIL: " & msg
End Sub

Private Sub MMF移管_繰越選択自己試験()
    Dim tmp As Workbook, ws As Worksheet, selected As Worksheet, other As Worksheet
    Dim oldAlerts As Boolean, oldEvents As Boolean, ok As Boolean, errNo As Long, msg As String
    Dim ev As New Collection, later As Collection, snap As Variant, g As Variant, s As Variant
    Dim carry As Worksheet, closing As Double, checked As Double, prior As New Collection
    oldAlerts = Application.DisplayAlerts: oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.DisplayAlerts = False: Application.EnableEvents = False
    Set tmp = Application.Workbooks.Add(xlWBATWorksheet)
    Set selected = MMF移管_繰越履歴選択(tmp)
    If Not selected Is Nothing Then Err.Raise vbObjectError + 987, , "繰越追加なし FAIL"
    Set ws = tmp.Worksheets(1)
    ws.Name = "renamed input"
    ws.Range("A1").Value2 = "移管後追加入力（未反映・申告資料不可）"
    ws.Protect Password:="1234"
    Set selected = MMF移管_繰越履歴選択(tmp)
    If Not selected Is ws Then Err.Raise vbObjectError + 987, , "繰越改名入力検出 FAIL"
    Set other = tmp.Worksheets.Add
    other.Name = "移管後追加入力"
    other.Range("A1").Value2 = "移管後追加入力（未反映・申告資料不可）"
    other.Protect Password:="1234"
    On Error Resume Next
    Set selected = MMF移管_繰越履歴選択(tmp)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "繰越複数入力拒否 FAIL"
    other.Delete
    Set other = Nothing
    ws.Unprotect Password:="1234"
    ws.Range("A1").ClearContents
    ws.Name = "移管追加まとめ候補"
    errNo = 0
    On Error Resume Next
    Set selected = MMF移管_繰越履歴選択(tmp)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "繰越元入力欠落拒否 FAIL"

    ev.Add Array(CDbl(DateSerial(2023, 12, 28)), 1#, "BUY", "一般口座", 10#, 10#, 1400#, "a")
    ev.Add Array(CDbl(DateSerial(2023, 12, 29)), 1#, "SELL", "一般口座", 25#, 30#, 4000#, "b")
    ev.Add Array(CDbl(DateSerial(2024, 1, 5)), 1#, "BUY", "特定口座", 5#, 5#, 700#, "c")
    Set later = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), CDbl(DateSerial(2023, 12, 27)), ev, "USD")
    snap = MMF移管_基準日残高抽出(later, CDbl(DateSerial(2023, 12, 27)), CDbl(DateSerial(2023, 12, 31)), Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    g = snap(3): s = snap(2)
    If g(0) <> 25# Or g(2) <> 3100# Or s(0) <> 60# Or s(2) <> 6000# Or Not CBool(snap(4)) Then Err.Raise vbObjectError + 987, , "繰越追加年末残高 FAIL"
    snap = MMF移管_基準日残高抽出(later, CDbl(DateSerial(2023, 12, 27)), CDbl(DateSerial(2024, 12, 31)), Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    s = snap(2)
    If s(0) <> 65# Or s(2) <> 6700# Or CBool(snap(4)) Then Err.Raise vbObjectError + 987, , "繰越追加翌年残高 FAIL"

    ws.Range("B5").Value2 = CDbl(DateSerial(2023, 12, 27))
    ws.Range("B7:D7").Value2 = Array(60#, 60#, 6000#)
    ws.Range("B8:D8").Value2 = Array(40#, 40#, 4800#)
    Set carry = tmp.Worksheets.Add(After:=ws)
    carry.Name = "移管繰越候補_2024"
    closing = CDbl(DateSerial(2023, 12, 31))
    carry.Range("A1").Value2 = "移管後の翌年繰越候補（未反映・申告資料不可）"
    carry.Range("B3").Value2 = closing
    carry.Range("A6:J6").Value2 = Array("SYNTH|USD", "Synthetic", "USD", "一般口座", 25#, 25#, 3100#, 124#, closing, closing - 2#)
    carry.Range("A7:J7").Value2 = Array("SYNTH|USD", "Synthetic", "USD", "特定口座", 60#, 60#, 6000#, Empty, closing, closing - 2#)
    carry.Protect Password:="1234"
    prior.Add later(1): prior.Add later(2)
    checked = MMF移管_繰越取込残高(ws, prior, Array("SYNTH|USD", "Synthetic", "USD"), 2024)
    If checked <> 85# Then Err.Raise vbObjectError + 987, , "取込対象の両口座繰越照合 FAIL"
    carry.Unprotect Password:="1234"
    carry.Range("G6").Value2 = 3200#
    carry.Protect Password:="1234"
    On Error Resume Next
    checked = MMF移管_繰越取込残高(ws, prior, Array("SYNTH|USD", "Synthetic", "USD"), 2024)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "取込対象の繰越取得費改変拒否 FAIL"
    carry.Unprotect Password:="1234"
    carry.Range("G6").Value2 = 3100#
    carry.Protect Password:="1234"
    On Error Resume Next
    checked = MMF移管_繰越取込残高(ws, later, Array("SYNTH|USD", "Synthetic", "USD"), 2024)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "保存済み年への繰越原本拒否 FAIL"
    Set carry = Nothing
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set selected = Nothing: Set other = Nothing: Set ws = Nothing
    If Not tmp Is Nothing Then tmp.Close SaveChanges:=False
    Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "繰越選択自己試験 FAIL: " & msg
End Sub

Private Sub MMF移管_既存投影自己試験()
    Dim tmp As Workbook, ws As Worksheet, rec As Variant, vals As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, ok As Boolean, errNo As Long, msg As String
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Set tmp = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = tmp.Worksheets(1)
    ws.Range("M11:P11").Value = Array("買付価額・外貨", "買付価額・円", "売付価額・外貨", "売付価額・円")
    ws.Range("R11:S11").Value = Array("売却取得費・円", "売却損益・円")
    ws.Range("C12").Value2 = 40#
    ws.Range("M12:S12").Formula = Array("=40", "=4800", "=0", "=0", "=0", "=0", "=0")
    ws.Range("E13").Value2 = 10#
    ws.Range("M13:S13").Formula = Array("=0", "=0", "=10", "=1000", "=10", "=1200", "=-200")
    ws.Range("J13").Value2 = "synthetic note"
    ws.Calculate
    rec = MMF移管_既存取引行(ws, 12, 45001#, "一般口座", Array(0#, 0#, 0#), Array(40#, 40#, 4800#))
    vals = MMF移管_統合保存行(rec)
    If vals(14) <> 40# Or vals(15) <> 40# Or vals(16) <> 4800# Or Not IsEmpty(vals(12)) Then Err.Raise vbObjectError + 987, , "既存買付保存 FAIL"
    rec = MMF移管_既存取引行(ws, 13, 45002#, "一般口座", Array(0#, 0#, 0#), Array(30#, 30#, 3600#))
    vals = MMF移管_統合保存行(rec)
    If vals(12) <> -200# Or Not IsEmpty(vals(11)) Or vals(16) <> 1000# Or vals(10) <> 120# Then Err.Raise vbObjectError + 987, , "既存売却損失保存 FAIL"
    If InStr(CStr(vals(17)), "台帳参照:") <> 1 Or InStr(CStr(vals(17)), "synthetic note") = 0 Or CStr(vals(13)) <> "既存台帳計算値・原本未照合" Then Err.Raise vbObjectError + 987, , "既存証跡区分 FAIL"
    ws.Range("S13").Formula = "=-201"
    ws.Calculate
    On Error Resume Next
    rec = MMF移管_既存取引行(ws, 13, 45002#, "一般口座", Array(0#, 0#, 0#), Array(30#, 30#, 3600#))
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "既存損益不一致拒否 FAIL"
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set ws = Nothing
    If Not tmp Is Nothing Then tmp.Close SaveChanges:=False
    Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "既存投影自己試験 FAIL: " & msg
End Sub

Private Sub MMF移管_統合連続自己試験()
    Dim joined As New Collection, ev As New Collection, later As Collection, rec As Variant, bad As Collection
    Dim openingS As Variant, openingG As Variant, changed As Variant, errNo As Long
    openingS = Array(60#, 60#, 6000#): openingG = Array(40#, 40#, 4800#)
    joined.Add Array(45001#, 0#, "期首残高（初回取引前）", "", openingS, Array(0#, 0#, 0#))
    joined.Add Array(45002#, 12#, "既存買付", "一般口座", openingS, openingG, Empty, Empty, 120#, 40#, 40#, 4800#, "synthetic legacy", "")
    joined.Add Array(45002#, 0#, "移管開始残高", "", openingS, openingG)
    ev.Add Array(45003#, 1#, "TRANSFER", "特定口座", 20#, 20#, 2000#, "synthetic transfer")
    ev.Add Array(45004#, 1#, "SELL", "一般口座", 30#, 30#, 3000#, "synthetic sell")
    Set later = MMF移管_時系列試算(openingS, openingG, ev, "USD")
    For Each rec In later
        joined.Add rec
    Next rec
    Call MMF移管_統合連続照合(joined, "USD")
    Set bad = New Collection
    For Each rec In joined
        changed = rec
        If CStr(rec(2)) = "SELL" Then changed(7) = CDbl(rec(7)) + 1#
        bad.Add changed
    Next rec
    If Not MMF移管_統合連続拒否試験(bad) Then Err.Raise vbObjectError + 987, , "統合連続損益拒否 FAIL"
    Set bad = New Collection
    For Each rec In joined
        changed = rec
        If CStr(rec(2)) = "TRANSFER" Then changed(4) = Array(40#, 40#, 4001#)
        bad.Add changed
    Next rec
    If Not MMF移管_統合連続拒否試験(bad) Then Err.Raise vbObjectError + 987, , "統合連続移管拒否 FAIL"
    Set bad = New Collection
    For Each rec In joined
        changed = rec
        If CStr(rec(2)) = "SELL" Then changed(4) = Array(40#, 40#, 4001#)
        bad.Add changed
    Next rec
    If Not MMF移管_統合連続拒否試験(bad) Then Err.Raise vbObjectError + 987, , "統合連続別口座拒否 FAIL"
    Set bad = New Collection
    For Each rec In joined
        If CStr(rec(2)) <> "期首残高（初回取引前）" Then bad.Add rec
    Next rec
    If Not MMF移管_統合連続拒否試験(bad) Then Err.Raise vbObjectError + 987, , "統合連続期首欠落拒否 FAIL"
    On Error Resume Next
    Call MMF移管_統合連続照合(joined, "JPY")
    errNo = Err.Number
    On Error GoTo 0
    If errNo = 0 Then Err.Raise vbObjectError + 987, , "統合連続円建不整合拒否 FAIL"
End Sub

Private Function MMF移管_統合連続拒否試験(ByVal joined As Collection) As Boolean
    On Error GoTo Rejected
    Call MMF移管_統合連続照合(joined, "USD")
    Exit Function
Rejected:
    MMF移管_統合連続拒否試験 = (Err.Number = vbObjectError + 995)
End Function

Private Sub MMF移管_統合まとめ自己試験()
    Dim tmp As Workbook, ws As Worksheet, joined As New Collection, ev As New Collection, later As Collection, rec As Variant, identity As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, ok As Boolean, errNo As Long, msg As String
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Set tmp = Application.Workbooks.Add(xlWBATWorksheet)
    identity = Array("SYNTH", "合成", "USD", CDbl(DateSerial(2023, 12, 29)))
    joined.Add Array(identity(3), 0#, "移管開始残高", "", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    ev.Add Array(CDbl(DateSerial(2023, 12, 30)), 1#, "TRANSFER", "特定口座", 20#, 20#, 2000#, "synthetic transfer")
    ev.Add Array(CDbl(DateSerial(2024, 2, 1)), 1#, "SELL", "一般口座", 60#, 60#, 7200#, "synthetic sell")
    Set later = MMF移管_時系列試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), ev, "USD")
    For Each rec In later
        joined.Add rec
    Next rec
    Call MMF移管_統合まとめ出力(tmp, joined, identity)
    Set ws = tmp.Worksheets("統合口座別まとめ")
    If ws.Range("D7").Value2 <> 40# Or ws.Range("E7").Value2 <> 60# Or ws.Range("H7").Value2 <> 10800# Then Err.Raise vbObjectError + 987, , "統合まとめ移管残高 FAIL"
    Call MMF移管_統合数値照合(CDbl(ws.Range("F7").Value2), 6800# / 60#)
    If Len(CStr(ws.Range("F8").Value2)) <> 0 Or ws.Range("H8").Value2 <> 4000# Then Err.Raise vbObjectError + 987, , "統合まとめ全売却 FAIL"
    If ws.Range("J6").Value2 <> CDbl(DateSerial(2023, 12, 31)) Or ws.Range("Q6").Value2 <> 10800# Then Err.Raise vbObjectError + 987, , "統合まとめ年末 FAIL"
    If ws.Range("S7").Value2 <> CDbl(DateSerial(2024, 1, 31)) Or ws.Range("Z7").Value2 <> 10800# Then Err.Raise vbObjectError + 987, , "統合まとめ無取引月 FAIL"
    ws.Unprotect Password:="1234"
    ws.Range("F7").Value2 = 108#
    ws.Protect Password:="1234"
    On Error Resume Next
    Call MMF移管_統合まとめ照合(ws, joined, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo = 0 Then Err.Raise vbObjectError + 987, , "統合まとめ混合単価拒否 FAIL"
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set ws = Nothing
    If Not tmp Is Nothing Then tmp.Close SaveChanges:=False
    Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "統合まとめ自己試験 FAIL: " & msg
End Sub

Private Sub MMF移管_統合保存読込自己試験()
    Dim tmp As Workbook, ws As Worksheet, joined As New Collection, ev As New Collection, later As Collection, restored As Collection
    Dim rec As Variant, identity As Variant, snap As Variant, gn As Variant, msg As String, ok As Boolean, errNo As Long
    Dim oldEvents As Boolean, oldAlerts As Boolean
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Set tmp = Application.Workbooks.Add(xlWBATWorksheet)
    tmp.Date1904 = False
    identity = Array("0001", "synthetic", "USD", CDbl(DateSerial(2023, 12, 29)))
    joined.Add Array(identity(3), 0#, "移管開始残高", "", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    ev.Add Array(CDbl(DateSerial(2023, 12, 30)), 1#, "TRANSFER", "特定口座", 20#, 20#, 2000#, "synthetic transfer")
    ev.Add Array(CDbl(DateSerial(2024, 2, 1)), 1#, "SELL", "一般口座", 60#, 60#, 7200#, "synthetic sell", "0001")
    Set later = MMF移管_時系列試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), ev, "USD")
    For Each rec In later
        joined.Add rec
    Next rec
    Call MMF移管_統合保存出力(tmp, joined)
    Set ws = tmp.Worksheets("移管統合保存試験")
    Call MMF移管_統合識別出力(ws, identity)
    Set restored = MMF移管_統合保存読込(ws, identity)
    snap = MMF移管_基準日残高抽出(restored, CDbl(identity(3)), CDbl(DateSerial(2023, 12, 31)), Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    gn = snap(3)
    If gn(0) <> 60# Or gn(2) <> 6800# Then Err.Raise vbObjectError + 987, , "保存再読込年末 FAIL"
    Call MMF移管_移管前年度残高自己試験(tmp, restored, CDbl(identity(3)))
    rec = restored(restored.Count)
    If CStr(rec(13)) <> "0001" Or Not IsEmpty(rec(8)) Or CDbl(rec(7)) <> 400# Then Err.Raise vbObjectError + 987, , "保存再読込約定 FAIL"
    ws.Unprotect Password:="1234"
    ws.Range("S8").Value2 = "0002"
    ws.Protect Password:="1234"
    ' A plausible ID change is not detectable from arithmetic alone.
    Set restored = MMF移管_統合保存読込(ws, identity)
    On Error Resume Next
    Call MMF移管_統合保存照合(ws, joined)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "保存再読込元証跡拒否 FAIL"
    ws.Unprotect Password:="1234"
    ws.Range("S8").Value2 = "0001"
    ws.Range("M8").Formula = "=400"
    ws.Protect Password:="1234"
    errNo = 0
    On Error Resume Next
    Set restored = MMF移管_統合保存読込(ws, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "保存再読込数式拒否 FAIL"
    Call MMF移管_統合保存組自己試験(tmp, joined, identity)
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set ws = Nothing
    If Not tmp Is Nothing Then tmp.Close SaveChanges:=False
    Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "統合保存読込自己試験 FAIL: " & msg
End Sub

Private Sub MMF移管_移管前年度残高自己試験(ByVal book As Workbook, ByVal later As Collection, ByVal baseline As Double)
    Dim history As New Collection, rec As Variant, snapshot As Variant, general As Variant, journal As Worksheet
    ' A temporary sheet plays the role of the journal for the historical cutoff.
    Set journal = book.Worksheets.Add
    journal.Range("B5").Value2 = baseline
    history.Add Array(CDbl(DateSerial(2022, 12, 30)), 0#, "期首残高（初回取引前）", "", Array(60#, 60#, 6000#), Array(0#, 0#, 0#))
    history.Add Array(CDbl(DateSerial(2022, 12, 30)), 12#, "既存買付", "一般口座", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    For Each rec In later
        history.Add rec
    Next rec
    snapshot = MMF移管_繰越残高抽出(journal, history, CDbl(DateSerial(2022, 12, 31)))
    general = snapshot(3)
    If general(0) <> 40# Or general(2) <> 4800# Then Err.Raise vbObjectError + 987, , "移管前年度末の保存残高 FAIL"
End Sub

Private Sub MMF移管_統合保存組自己試験(ByVal book As Workbook, ByVal joined As Collection, ByVal identity As Variant)
    Dim history As Worksheet, summary As Worksheet, rendered As Worksheet, errNo As Long
    Dim printed As Range
    On Error Resume Next
    Call MMF移管_統合保存組照合(book, history, summary)
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合まとめ欠落拒否 FAIL"
    Call MMF移管_統合まとめ出力(book, joined, identity)
    Set rendered = book.Worksheets("統合口座別まとめ")
    If Not MMF移管_統合保存組照合(book, history, summary) Then Err.Raise vbObjectError + 987, , "統合保存組取得 FAIL"
    If Not (rendered Is summary) Then Err.Raise vbObjectError + 987, , "統合まとめ参照先 FAIL"
    Call MMF移管_統合印刷ボタン更新(rendered)
    Call MMF移管_統合印刷ボタン更新(rendered)
    If rendered.Shapes.Count <> 4 Or Not rendered.ProtectContents Then Err.Raise vbObjectError + 987, , "統合印刷ボタン保護 FAIL"
    If InStr(rendered.Shapes("MMF_CombinedMonthPreview").OnAction, "MMF移管_統合月次プレビュー") = 0 Then _
        Err.Raise vbObjectError + 987, , "統合月次印刷ボタン FAIL"
    Set printed = MMF移管_印刷範囲(rendered, 19)
    If printed.Row <> 4 Or printed.Column <> 19 Or printed.Columns.Count <> 8 Then _
        Err.Raise vbObjectError + 987, , "統合月次印刷範囲 FAIL"
    Call MMF移管_統合印刷用ブック自己試験(rendered)
    rendered.Name = "統合口座別まとめ変更"
    On Error Resume Next
    Call MMF移管_統合保存組照合(book, history, summary)
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合まとめ改名拒否 FAIL"
End Sub

Private Sub MMF移管_統合印刷用ブック自己試験(ByVal source As Worksheet)
    Dim printedBook As Workbook, printed As Worksheet, success As Boolean
    Dim modes As Variant, titles As Variant, i As Long
    On Error GoTo Finish
    source.Unprotect Password:="1234"
    source.Range("T4").Value2 = "synthetic unverified caption"
    source.Protect Password:="1234"
    modes = Array(1, 10, 19)
    titles = Array("取引明細・残高（丸め前）", "年次残高", "月次残高")
    For i = 0 To UBound(modes)
        Set printedBook = MMF移管_統合印刷用ブック(source, CLng(modes(i)))
        Set printed = printedBook.Worksheets(1)
        If printedBook.Worksheets.Count <> 1 Then GoTo Finish
        If printed.Range("A1").Value2 <> titles(i) Or Not IsEmpty(printed.Range("B1").Value2) Then GoTo Finish
        If printed.Range("A2").Value2 <> source.Cells(5, modes(i)).Value2 Then GoTo Finish
        If printed.Range("A4").Value2 <> source.Cells(7, modes(i)).Value2 Then GoTo Finish
        If InStr(printed.Range("A4").Text, "#") > 0 Then GoTo Finish
        If printed.Range("C4").Value2 <> source.Cells(7, modes(i) + 2).Value2 Then GoTo Finish
        If printed.Range("F4").Value2 <> source.Cells(7, modes(i) + 5).Value2 Then GoTo Finish
        If printed.Range("A:H").Width < 520# Or printed.Range("A:H").Width > 540# Then GoTo Finish
        If printed.Range("A4").Font.Size <> 11 Or Not printed.Range("F4").Font.Bold Then GoTo Finish
        If Not printed.Range("C4").WrapText Or Not printed.Range("H4").ShrinkToFit Then GoTo Finish
        If printed.PageSetup.PrintTitleRows <> "$1:$2" Then GoTo Finish
        If printed.PageSetup.PaperSize <> xlPaperA4 Or printed.PageSetup.Orientation <> xlPortrait Then GoTo Finish
        If InStr(printed.PageSetup.CenterHeader, "申告資料不可") = 0 Then GoTo Finish
        If Application.CountA(printed.Range("J1:Z20")) <> 0 Or printed.Shapes.Count <> 0 Then GoTo Finish
        Set printed = Nothing
        printedBook.Close SaveChanges:=False
        Set printedBook = Nothing
    Next i
    success = True
Finish:
    On Error Resume Next
    Set printed = Nothing
    If Not printedBook Is Nothing Then printedBook.Close SaveChanges:=False
    On Error GoTo 0
    If Not success Then Err.Raise vbObjectError + 987, , "統合印刷専用ブック FAIL"
End Sub

Private Sub MMF移管_統合複製経路自己試験()
    Dim fs As Object, folder As String, path As String, backupPath As String, resultPath As String, nextPath As String, msg As String
    Dim original As Workbook, savedCopy As Workbook, savedHistory As Worksheet, savedSummary As Worksheet
    Dim generalView As Worksheet, specificView As Worksheet, nextCopy As Workbook
    Dim joined As New Collection, ok As Boolean, created As Boolean, oldEvents As Boolean, oldAlerts As Boolean
    Dim ev As New Collection, later As Collection, rec As Variant, extended As Collection, altered As New Collection
    Dim identity As Variant, errNo As Long, pos As Long, i As Long
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.BuildPath(fs.GetSpecialFolder(2).Path, "mmf-export-" & fs.GetTempName)
    fs.CreateFolder folder: created = True
    path = fs.BuildPath(folder, "original.xlsx")
    Set original = Application.Workbooks.Add(xlWBATWorksheet)
    original.Date1904 = False
    original.Worksheets(1).Range("A1").Value2 = "synthetic export"
    original.SaveAs Filename:=path, FileFormat:=xlOpenXMLWorkbook
    joined.Add Array(45002#, 0#, "移管開始残高", "", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    ev.Add Array(45003#, 1#, "TRANSFER", "特定口座", 20#, 20#, 2000#, "synthetic transfer")
    ev.Add Array(45004#, 1#, "SELL", "一般口座", 30#, 30#, 3000#, "synthetic sell")
    Set later = MMF移管_時系列試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), ev, "USD")
    For Each rec In later
        joined.Add rec
    Next rec
    identity = Array("0001", "=synthetic name", "USD", 45002#)
    resultPath = MMF移管_統合複製経路(original, folder, joined, identity, backupPath)
    If Not fs.FileExists(resultPath) Or Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 987, , "統合複製経路ファイル FAIL"
    If original.Worksheets.Count <> 1 Or original.Worksheets(1).Range("A1").Value2 <> "synthetic export" Then Err.Raise vbObjectError + 987, , "統合複製経路原本 FAIL"
    Set savedCopy = Application.Workbooks.Open(Filename:=resultPath, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    If Not MMF移管_統合保存組照合(savedCopy, savedHistory, savedSummary) Then Err.Raise vbObjectError + 987, , "統合追記試験の既存保存 FAIL"
    If Not MMF移管_統合口座組取得(savedCopy, savedHistory, generalView, specificView) Then _
        Err.Raise vbObjectError + 987, , "統合口座台帳の保存 FAIL"
    If generalView.Range("E7").Value2 <> 20# Or generalView.Range("F8").Value2 <> 30# _
       Or generalView.Range("H8").Value2 <> 3400# Or generalView.Range("K8").Value2 <> -400# _
       Or Not IsEmpty(generalView.Range("K7").Value2) Then _
        Err.Raise vbObjectError + 987, , "統合一般口座の移管・売却 FAIL"
    If specificView.Range("E7").Value2 <> -20# Or specificView.Range("F7").Value2 <> 40# _
       Or Not IsEmpty(specificView.Range("F8").Value2) Or Not IsEmpty(specificView.Range("K7").Value2) Then _
        Err.Raise vbObjectError + 987, , "統合特定口座の移管・分離 FAIL"
    generalView.Unprotect Password:="1234"
    generalView.Range("K8").Value2 = 999#
    generalView.Protect Password:="1234"
    On Error Resume Next
    Call MMF移管_統合口座再照合(savedHistory, joined, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合口座台帳の損益改変拒否 FAIL"
    generalView.Unprotect Password:="1234"
    generalView.Range("K8").Value2 = -400#
    generalView.Range("Q6").Value2 = 999#
    generalView.Protect Password:="1234"
    On Error Resume Next
    Call MMF移管_統合口座再照合(savedHistory, joined, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合口座台帳の領域外改変拒否 FAIL"
    generalView.Unprotect Password:="1234"
    generalView.Range("Q6").ClearContents
    generalView.Range("A3").Value2 = "synthetic alteration"
    generalView.Protect Password:="1234"
    On Error Resume Next
    Call MMF移管_統合口座再照合(savedHistory, joined, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合口座台帳の注意書き改変拒否 FAIL"
    generalView.Unprotect Password:="1234"
    generalView.Range("A3").Value2 = INTEGRATED_ACCOUNT_NOTE
    generalView.Protect Password:="1234"
    Set generalView = Nothing: Set specificView = Nothing
    On Error Resume Next
    pos = MMF移管_統合追記開始(savedHistory, savedSummary, joined, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合追記重複拒否 FAIL"
    rec = joined(joined.Count)
    Set ev = New Collection
    ev.Add Array(45005#, 1#, "BUY", "特定口座", 10#, 10#, 1500#, "synthetic follow-up", "0009")
    Set later = MMF移管_時系列試算(rec(4), rec(5), ev, "USD")
    Set extended = MMF移管_追加連結(joined, later)
    For i = 1 To extended.Count
        rec = extended(i)
        If i = 2 Then rec(12) = "altered proof"
        altered.Add rec
    Next i
    On Error Resume Next
    pos = MMF移管_統合追記開始(savedHistory, savedSummary, altered, identity)
    errNo = Err.Number
    On Error GoTo Failed
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "統合追記以前の証跡改変拒否 FAIL"
    Set savedHistory = Nothing: Set savedSummary = Nothing
    nextPath = MMF移管_統合複製経路(savedCopy, folder, extended, identity, backupPath)
    If Not fs.FileExists(nextPath) Or Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 987, , "統合追記複製 FAIL"
    Set savedHistory = savedCopy.Worksheets("移管統合保存試験")
    Call MMF移管_統合保存照合(savedHistory, joined)
    Set savedHistory = Nothing
    ' 出力名が同じブックは、Excel の同一インスタンスに同時には開かない。
    savedCopy.Close SaveChanges:=False
    Set savedCopy = Nothing
    Set nextCopy = Application.Workbooks.Open(Filename:=nextPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Set specificView = nextCopy.Worksheets(INTEGRATED_SPECIFIC)
    If specificView.Range("F8").Value2 <> 50# Or specificView.Range("H8").Value2 <> 5500# _
       Or CStr(specificView.Range("O8").Value2) <> "0009" Then _
        Err.Raise vbObjectError + 987, , "統合口座台帳の追加反映 FAIL"
    Set specificView = Nothing
    nextCopy.Close SaveChanges:=False
    Set nextCopy = Nothing
    ok = True
    GoTo Finish
Failed:
    msg = Err.Description
Finish:
    On Error Resume Next
    Set savedHistory = Nothing: Set savedSummary = Nothing
    Set generalView = Nothing: Set specificView = Nothing
    If Not nextCopy Is Nothing Then nextCopy.Close SaveChanges:=False
    If Not savedCopy Is Nothing Then savedCopy.Close SaveChanges:=False
    Set savedCopy = Nothing
    If Not original Is Nothing Then original.Close SaveChanges:=False
    Set original = Nothing
    If created Then fs.DeleteFolder folder, True
    Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "統合複製経路自己試験 FAIL: " & msg
End Sub

Public Function MMF移管_時系列試算(ByVal specific As Variant, ByVal general As Variant, _
                                 ByVal events As Collection, ByVal currencyCode As String) As Collection
    Dim snapshots As New Collection, ev As Variant, s As Variant, g As Variant, state As Variant, moved As Variant
    Dim day As Double, seq As Double, prevDay As Double, prevSeq As Double
    Dim q As Double, fx As Double, yen As Double, removedFX As Double, removedJPY As Double
    Dim profitFX As Variant, profitJPY As Variant, generalUnit As Variant
    Dim kind As String, account As String, i As Long, tradeId As String

    If events Is Nothing Then GoTo Invalid
    If Not currencyCode Like "[A-Z][A-Z][A-Z]" Or currencyCode <> UCase$(currencyCode) Then GoTo Invalid
    s = MMF移管_試算残高検証(specific, currencyCode)
    g = MMF移管_試算残高検証(general, currencyCode)
    For Each ev In events
        i = i + 1
        If Not IsArray(ev) Then GoTo Invalid
        If LBound(ev) <> 0 Or (UBound(ev) <> 7 And UBound(ev) <> 8) Then GoTo Invalid
        tradeId = ""
        If UBound(ev) = 8 Then tradeId = MMF移管_約定ID(ev(8))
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
        snapshots.Add Array(day, seq, kind, account, s, g, profitFX, profitJPY, generalUnit, q, fx, yen, Trim$(CStr(ev(7))), tradeId)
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
    Dim ev As New Collection, result As Collection, rec As Variant, s As Variant, g As Variant, summaryRow As Variant
    Dim phase As String
    phase = "arithmetic"
    On Error GoTo Unexpected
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
    summaryRow = MMF口座_移管残高行(CDbl(rec(0)), s, g)
    If summaryRow(4) <> 60# Or summaryRow(5) <> 40# Or summaryRow(6) <> 120# Or summaryRow(7) <> 100# Or summaryRow(8) <> 10800# Then GoTo Failed
    phase = "summary"
    Call MMF移管_まとめ出力自己試験(result)
    phase = "history"
    Call MMF移管_履歴連結自己試験(result)
    phase = "append"
    Call MMF移管_追加自己試験
    phase = "boundary"
    Call MMF移管_追加境界自己試験
    phase = "save"
    Call MMF移管_統合保存自己試験
    phase = "carry"
    Call MMF移管_繰越選択自己試験
    phase = "projection"
    Call MMF移管_既存投影自己試験
    phase = "chain"
    Call MMF移管_統合連続自己試験
    phase = "integratedsummary"
    Call MMF移管_統合まとめ自己試験
    phase = "readback"
    Call MMF移管_統合保存読込自己試験
    phase = "copyroute"
    Call MMF移管_統合複製経路自己試験
    phase = "liquidation"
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
    summaryRow = MMF口座_移管残高行(CDbl(rec(0)), s, g)
    If summaryRow(6) <> "" Or summaryRow(7) <> 0# Or summaryRow(8) <> 0# Then GoTo Failed

    phase = "accountseparation"
    ' 特定口座だけの売買では一般口座の単価を変えない。
    Set ev = New Collection
    ev.Add Array(45000#, 1#, "BUY", "特定口座", 100#, 100#, 10000#, "synthetic")
    Set result = MMF移管_時系列試算(Array(0#, 0#, 0#), Array(10#, 20#, 3000#), ev, "USD")
    rec = result(1)
    If rec(8) <> 300# Then GoTo Failed

    phase = "reject"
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
    MMF移管_時系列自己試験 = "FAIL|" & phase & "|0"
    Exit Function
Unexpected:
    MMF移管_時系列自己試験 = "FAIL|" & phase & "|" & CStr(Err.Number)
End Function

Private Function MMF移管_試験拒否(ByVal ev As Collection, ByVal currencyCode As String, ByVal expectedError As Long) As Boolean
    Dim result As Collection
    On Error GoTo Rejected
    Set result = MMF移管_時系列試算(Array(100#, 100#, 10000#), Array(0#, 0#, 0#), ev, currencyCode)
    Exit Function
Rejected:
    MMF移管_試験拒否 = (Err.Number = vbObjectError + expectedError)
End Function

Private Sub MMF移管_まとめ出力自己試験(ByVal result As Collection)
    Dim tmp As Workbook, ws As Worksheet, oldAlerts As Boolean, oldEvents As Boolean, ok As Boolean
    Dim ev As New Collection, zeroResult As Collection
    oldAlerts = Application.DisplayAlerts: oldEvents = Application.EnableEvents
    On Error GoTo Finish
    Application.EnableEvents = False
    Set tmp = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = tmp.Worksheets(1)
    Call MMF移管_まとめ行出力(ws, 44999#, Array(0#, 0#, 0#), Array(0#, 0#, 0#), result)
    If ws.Range("A6").Value2 <> 44999# Or ws.Range("C6").Value2 <> "開始残高" Then GoTo Finish
    If Len(CStr(ws.Range("F6").Value2)) <> 0 Or Len(CStr(ws.Range("F7").Value2)) <> 0 Then GoTo Finish
    If ws.Range("F8").Value2 <> 100# Or ws.Range("F9").Value2 <> 100# Or ws.Range("F10").Value2 <> 120# Then GoTo Finish
    If ws.Range("D10").Value2 <> 60# Or ws.Range("E10").Value2 <> 40# Or ws.Range("G10").Value2 <> 100# Or ws.Range("H10").Value2 <> 10800# Then GoTo Finish
    If ws.Range("A8").Value2 <> ws.Range("A9").Value2 Or ws.Range("C8").Value2 = ws.Range("C9").Value2 Then GoTo Finish
    ws.Cells.Clear
    ev.Add Array(45000#, 1#, "TRANSFER", "特定口座", 100#, 100#, 10000#, "synthetic")
    ev.Add Array(45000#, 2#, "SELL", "一般口座", 100#, 120#, 15000#, "synthetic")
    Set zeroResult = MMF移管_時系列試算(Array(100#, 100#, 10000#), Array(0#, 0#, 0#), ev, "USD")
    Call MMF移管_まとめ行出力(ws, 44999#, Array(100#, 100#, 10000#), Array(0#, 0#, 0#), zeroResult)
    If ws.Range("F7").Value2 <> 100# Or ws.Range("D7").Value2 <> 0# Then GoTo Finish
    If Len(CStr(ws.Range("F8").Value2)) <> 0 Then GoTo Finish
    If ws.Range("D8").Value2 <> 0# Or ws.Range("E8").Value2 <> 0# Or ws.Range("G8").Value2 <> 0# Or ws.Range("H8").Value2 <> 0# Then GoTo Finish
    ' 年月境界の実セル照合。最終期間は未確定のため最終取引日を表示。
    ws.Cells.Clear
    Set ev = New Collection
    ev.Add Array(CDbl(DateSerial(2023, 12, 29)), 1#, "TRANSFER", "特定口座", 40#, 40#, 4000#, "synthetic")
    ev.Add Array(CDbl(DateSerial(2024, 1, 4)), 1#, "SELL", "一般口座", 10#, 12#, 1500#, "synthetic")
    ev.Add Array(CDbl(DateSerial(2024, 2, 1)), 1#, "SELL", "一般口座", 30#, 36#, 4500#, "synthetic")
    Set zeroResult = MMF移管_時系列試算(Array(100#, 100#, 10000#), Array(0#, 0#, 0#), ev, "USD")
    Call MMF移管_期間出力(ws, MMF移管_期間集約(zeroResult, False), 10)
    Call MMF移管_期間出力(ws, MMF移管_期間集約(zeroResult, True), 19)
    If ws.Range("J6").Value2 <> CDbl(DateSerial(2023, 12, 31)) Or ws.Range("L6").Value2 <> "期間末残高" Then GoTo Finish
    If ws.Range("M6").Value2 <> 60# Or ws.Range("N6").Value2 <> 40# Or ws.Range("O6").Value2 <> 100# Or ws.Range("P6").Value2 <> 100# Or ws.Range("Q6").Value2 <> 10000# Then GoTo Finish
    If ws.Range("J7").Value2 <> CDbl(DateSerial(2024, 2, 1)) Or ws.Range("L7").Value2 <> "最終取引日現在" Then GoTo Finish
    If ws.Range("M7").Value2 <> 60# Or ws.Range("N7").Value2 <> 0# Or Len(CStr(ws.Range("O7").Value2)) <> 0 Or ws.Range("P7").Value2 <> 60# Or ws.Range("Q7").Value2 <> 6000# Then GoTo Finish
    If ws.Range("S6").Value2 <> CDbl(DateSerial(2023, 12, 31)) Or ws.Range("X6").Value2 <> 100# Or ws.Range("Z6").Value2 <> 10000# Then GoTo Finish
    If ws.Range("S7").Value2 <> CDbl(DateSerial(2024, 1, 31)) Or ws.Range("V7").Value2 <> 60# Or ws.Range("W7").Value2 <> 30# Or ws.Range("X7").Value2 <> 100# Or ws.Range("Y7").Value2 <> 90# Or ws.Range("Z7").Value2 <> 9000# Then GoTo Finish
    If ws.Range("S8").Value2 <> CDbl(DateSerial(2024, 2, 1)) Or ws.Range("U8").Value2 <> "最終取引日現在" Or Len(CStr(ws.Range("X8").Value2)) <> 0 Or ws.Range("Z8").Value2 <> 6000# Then GoTo Finish
    If Len(CStr(ws.Range("J8").Value2)) <> 0 Or Len(CStr(ws.Range("S9").Value2)) <> 0 Then GoTo Finish
    ws.Cells.Clear
    Set ev = New Collection
    ev.Add Array(CDbl(DateSerial(2022, 12, 29)), 1#, "TRANSFER", "特定口座", 40#, 40#, 4000#, "synthetic")
    ev.Add Array(CDbl(DateSerial(2024, 2, 1)), 1#, "SELL", "一般口座", 40#, 48#, 6000#, "synthetic")
    Set zeroResult = MMF移管_時系列試算(Array(100#, 100#, 10000#), Array(0#, 0#, 0#), ev, "USD")
    Call MMF移管_期間出力(ws, MMF移管_期間集約(zeroResult, False), 10)
    Call MMF移管_期間出力(ws, MMF移管_期間集約(zeroResult, True), 19)
    If ws.Range("J7").Value2 <> CDbl(DateSerial(2023, 12, 31)) Or ws.Range("L7").Value2 <> "無取引期間末残高" Or ws.Range("O7").Value2 <> 100# Or ws.Range("Q7").Value2 <> 10000# Then GoTo Finish
    If ws.Range("S19").Value2 <> CDbl(DateSerial(2024, 1, 31)) Or ws.Range("X19").Value2 <> 100# Or ws.Range("Z19").Value2 <> 10000# Then GoTo Finish
    If ws.Range("S20").Value2 <> CDbl(DateSerial(2024, 2, 1)) Or Len(CStr(ws.Range("X20").Value2)) <> 0 Then GoTo Finish
    If MMF移管_印刷範囲(ws, 10).Address <> "$J$4:$Q$8" Then GoTo Finish
    If MMF移管_印刷範囲(ws, 19).Address <> "$S$4:$Z$20" Then GoTo Finish
    Call MMF移管_追加転記自己試験(ws)
    Call MMF移管_追加原本自己試験(ws)
    Call MMF移管_追加ID入力自己試験(ws)
    ok = True
Finish:
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not tmp Is Nothing Then tmp.Close SaveChanges:=False
    Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 987, , "移管まとめセル出力 FAIL"
End Sub

Private Sub MMF移管_履歴連結自己試験(ByVal later As Collection)
    Dim prior As New Collection, joined As Collection, rec As Variant, zero As Variant, errNo As Long
    zero = Array(0#, 0#, 0#)
    prior.Add Array(44998#, 12#, "既存取引", "特定口座", zero, zero)
    Set joined = MMF移管_履歴連結(prior, later, 44999#, zero, zero)
    If joined.Count <> later.Count + 2 Then GoTo Failed
    rec = joined(2)
    If rec(0) <> 44999# Or rec(2) <> "移管開始残高" Then GoTo Failed
    rec = joined(joined.Count)
    If rec(8) <> 120# Then GoTo Failed
    Dim snapshot As Variant, balance As Variant
    snapshot = MMF移管_基準日残高抽出(later, 44999#, 44999#, zero, zero)
    balance = snapshot(3)
    If CDbl(balance(0)) <> 0# Or Not CBool(snapshot(4)) Then GoTo Failed
    snapshot = MMF移管_基準日残高抽出(later, 44999#, 45003#, zero, zero)
    balance = snapshot(3)
    If CDbl(balance(2)) <> 4800# Or CBool(snapshot(4)) Then GoTo Failed
    Dim annual As Collection, monthly As Collection
    Set annual = MMF移管_期間集約(joined, False)
    Set monthly = MMF移管_期間集約(joined, True)
    If annual.Count = 0 Or monthly.Count = 0 Then GoTo Failed
    rec = annual(annual.Count)
    If CDbl(rec(0)) <> 45002# Then GoTo Failed
    zero = rec(5)
    If CDbl(zero(2)) <> 4800# Then GoTo Failed
    zero = Array(0#, 0#, 0#)
    On Error Resume Next
    Set joined = MMF移管_履歴連結(prior, later, 44999#, Array(1#, 1#, 100#), zero)
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 995 Then GoTo Failed
    Exit Sub
Failed:
    Err.Raise vbObjectError + 987, , "移管履歴連結 FAIL"
End Sub

Private Sub MMF移管_追加自己試験()
    Dim ev As New Collection, result As Collection, rec As Variant, g As Variant, errNo As Long
    ev.Add Array(45003#, 1#, "BUY", "一般口座", 10#, 10#, 1400#, "synthetic")
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    rec = result(1): g = rec(5)
    If g(0) <> 50# Or g(2) <> 6200# Or rec(8) <> 124# Then Err.Raise vbObjectError + 987, , "追加試算 FAIL"
    Dim prior As New Collection, joined As Collection
    prior.Add Array(45002#, 1#, "BUY", "一般口座", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#))
    Set joined = MMF移管_追加連結(prior, result)
    If joined.Count <> 2 Or prior.Count <> 1 Then Err.Raise vbObjectError + 987, , "追加連結 FAIL"
    rec = joined(2)
    If rec(8) <> 124# Then Err.Raise vbObjectError + 987, , "追加連結単価 FAIL"

    On Error Resume Next
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45003#, ev, "USD")
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "追加重複拒否 FAIL"
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 10#, 10#, 1400#, "synthetic")
    errNo = 0
    On Error Resume Next
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "追加同一証跡拒否 FAIL"
    ev.Remove 2
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 10#, 10#, 1400#, "renamed.pdf p.2")
    errNo = 0
    On Error Resume Next
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 995 Then Err.Raise vbObjectError + 987, , "追加別証跡同額拒否 FAIL"
    ev.Remove 2
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 11#, 11#, 1540#, "synthetic-2")
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    rec = result(2): g = rec(5)
    If result.Count <> 2 Or g(0) <> 61# Or g(2) <> 7740# Then Err.Raise vbObjectError + 987, , "追加異条件取引 FAIL"
    ev.Remove 2
    ev.Add Array(45003#, 2#, "BUY", "特定口座", 10#, 10#, 1400#, "synthetic-3")
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    rec = result(2): g = rec(5)
    Dim other As Variant
    other = rec(4)
    If result.Count <> 2 Or g(0) <> 50# Or g(2) <> 6200# Or other(0) <> 70# Or other(2) <> 7400# Then Err.Raise vbObjectError + 987, , "追加別口座取引 FAIL"
    Set ev = New Collection
    ev.Add Array(45003#, 1#, "BUY", "一般口座", 10#, 10#, 1400#, "synthetic-A", "ID-001")
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 10#, 10#, 1400#, "synthetic-B", "ID-002")
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    rec = result(2): g = rec(5)
    If result.Count <> 2 Or g(0) <> 60# Or g(2) <> 7600# Then Err.Raise vbObjectError + 987, , "追加約定ID別取引 FAIL"
    ev.Remove 2
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 11#, 11#, 1540#, "synthetic-C", "id-001")
    If Not MMF移管_追加ID拒否試験(ev) Then Err.Raise vbObjectError + 987, , "追加同一ID拒否 FAIL"
    ev.Remove 2
    ev.Add Array("045003", 2#, "BUY", "一般口座", 11#, 11#, 1540#, "synthetic-C2", "ID-001")
    If Not MMF移管_追加ID拒否試験(ev) Then Err.Raise vbObjectError + 987, , "追加日付表記違いID拒否 FAIL"
    ev.Remove 2
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 10#, 10#, 1400#, "synthetic-D")
    If Not MMF移管_追加ID拒否試験(ev) Then Err.Raise vbObjectError + 987, , "追加片側ID拒否 FAIL"
    ev.Remove 2
    ev.Add Array(45003#, 2#, "BUY", "一般口座", 10#, 10#, 1400#, "synthetic-E", "ID 002")
    If Not MMF移管_追加ID拒否試験(ev) Then Err.Raise vbObjectError + 987, , "追加不正ID拒否 FAIL"
End Sub

Private Function MMF移管_追加ID拒否試験(ByVal ev As Collection) As Boolean
    Dim result As Collection
    On Error GoTo Rejected
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    Exit Function
Rejected:
    MMF移管_追加ID拒否試験 = (Err.Number = vbObjectError + 995)
End Function

Private Sub MMF移管_追加境界自己試験()
    Dim prior As New Collection, ev As New Collection, later As Collection, joined As Collection
    Dim state As Variant, rec As Variant, g As Variant, sp As Variant, errNo As Long
    prior.Add Array(45002#, 1#, "BUY", "一般口座", Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), Empty, Empty, 120#)
    state = Array("synthetic", "synthetic", "USD", 45000#, 45002#, Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 120#)
    Call MMF移管_追加境界照合(prior, state)
    ev.Add Array(45003#, 1#, "BUY", "一般口座", 10#, 10#, 1400#, "a")
    ev.Add Array(45003#, 2#, "SELL", "一般口座", 25#, 30#, 4000#, "b")
    ev.Add Array(45004#, 1#, "BUY", "特定口座", 5#, 5#, 700#, "c")
    ev.Add Array(45004#, 2#, "SELL", "一般口座", 25#, 30#, 4000#, "d")
    Set later = MMF移管_追加試算(state(5), state(6), CDbl(state(4)), ev, "USD")
    Set joined = MMF移管_追加連結(prior, later)
    If prior.Count <> 1 Or joined.Count <> 5 Then Err.Raise vbObjectError + 987, , "追加境界件数 FAIL"
    rec = joined(3): g = rec(5)
    If g(0) <> 25# Or g(1) <> 25# Or g(2) <> 3100# Or rec(6) <> 5# Or rec(7) <> 900# Or rec(8) <> 124# Then Err.Raise vbObjectError + 987, , "追加境界部分売却 FAIL"
    rec = joined(5): g = rec(5): sp = rec(4)
    If g(0) <> 0# Or g(1) <> 0# Or g(2) <> 0# Or Not IsEmpty(rec(8)) Or rec(7) <> 900# Then Err.Raise vbObjectError + 987, , "追加境界全売却 FAIL"
    If sp(0) <> 65# Or sp(1) <> 65# Or sp(2) <> 6700# Then Err.Raise vbObjectError + 987, , "追加境界特定残高 FAIL"
    state(5) = Array(60#, 60#, 6001#)
    If Not MMF移管_追加境界拒否試験(prior, state) Then Err.Raise vbObjectError + 987, , "追加境界特定改変拒否 FAIL"
    state(5) = Array(60#, 60#, 6000#)
    state(6) = Array(40#, 41#, 4800#)
    If Not MMF移管_追加境界拒否試験(prior, state) Then Err.Raise vbObjectError + 987, , "追加境界一般改変拒否 FAIL"
    state(6) = Array(40#, 40#, 4800#)
    state(7) = 121#
    If Not MMF移管_追加境界拒否試験(prior, state) Then Err.Raise vbObjectError + 987, , "追加境界単価改変拒否 FAIL"
    state(7) = 120#: state(4) = 45003#
    If Not MMF移管_追加境界拒否試験(prior, state) Then Err.Raise vbObjectError + 987, , "追加境界日付改変拒否 FAIL"
    Set ev = New Collection
    ev.Add Array(45003#, 1#, "TRANSFER", "特定口座", 10#, 10#, 1000#, "e")
    If Not MMF移管_追加ID拒否試験(ev) Then Err.Raise vbObjectError + 987, , "追加移管拒否 FAIL"
End Sub

Private Function MMF移管_追加境界拒否試験(ByVal prior As Collection, ByVal state As Variant) As Boolean
    On Error GoTo Rejected
    Call MMF移管_追加境界照合(prior, state)
    Exit Function
Rejected:
    MMF移管_追加境界拒否試験 = (Err.Number = vbObjectError + 995)
End Function

Private Sub MMF移管_追加ID入力自己試験(ByVal ws As Worksheet)
    Dim ev As Collection, item As Variant, result As Collection, errNo As Long
    ws.Cells.Clear
    Set ev = MMF移管_入力イベント(ws, 45002#, False)
    If ev.Count <> 0 Then Err.Raise vbObjectError + 987, , "空の追加入力表だけの保存範囲 FAIL"
    ws.Range("J11:J12").NumberFormat = "@"
    ws.Range("A11:I11").Value2 = Array(45003#, 1#, "買付", "一般口座", 10#, 10#, 1400#, "synthetic-A", "確認済")
    ws.Range("A12:I12").Value2 = Array(45003#, 2#, "買付", "一般口座", 10#, 10#, 1400#, "synthetic-B", "確認済")
    ws.Range("J11").Value2 = "0001"
    ws.Range("J12").Value2 = "0002"
    Set ev = MMF移管_入力イベント(ws, 45002#, False)
    item = ev(1)
    If UBound(item) <> 8 Or CStr(item(8)) <> "0001" Then Err.Raise vbObjectError + 987, , "追加ID実セル FAIL"
    Set result = MMF移管_追加試算(Array(60#, 60#, 6000#), Array(40#, 40#, 4800#), 45002#, ev, "USD")
    If result.Count <> 2 Then Err.Raise vbObjectError + 987, , "追加ID実セル計算 FAIL"

    ws.Range("A13").Value2 = 45004#
    ws.Range("B13").Value2 = 1#
    Set ev = MMF移管_入力イベント(ws, 45002#, False, 2)
    If ev.Count <> 2 Then Err.Raise vbObjectError + 987, , "未確認追加を含む保存範囲 FAIL"
    On Error Resume Next
    Set ev = MMF移管_入力イベント(ws, 45002#, False)
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 994 Then Err.Raise vbObjectError + 987, , "未確認追加の確定拒否 FAIL"
    ws.Range("I12").ClearContents
    On Error Resume Next
    Set ev = MMF移管_入力イベント(ws, 45002#, False, 2)
    errNo = Err.Number
    On Error GoTo 0
    If errNo <> vbObjectError + 994 Then Err.Raise vbObjectError + 987, , "保存範囲内の確認削除拒否 FAIL"
End Sub

' Real build/readback from the ordinary synthetic import; no customer path is accepted.
Public Function MMFTransferIntegratedWorkflowBuild() As String
    Dim identity As Variant, joined As Collection, backupPath As String, fs As Object
    On Error GoTo Failed
    If ThisWorkbook.Name <> "mmf-integrated-workflow.xlsm" Or ThisWorkbook.ReadOnly Then Exit Function
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.GetFileName(fs.GetParentFolderName(ThisWorkbook.Path)) Like "mmf-excel-*" Then Exit Function
    Call MMF移管_合成統合準備("SyntheticUSD|USD", identity)
    Set joined = MMF移管_繰越統合履歴()
    MMFTransferIntegratedWorkflowBuild = MMF移管_統合複製経路(ThisWorkbook, ThisWorkbook.Path, joined, identity, backupPath)
    Exit Function
Failed:
    MMFTransferIntegratedWorkflowBuild = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Private Sub MMF移管_合成統合準備(ByVal code As String, ByRef identity As Variant, Optional ByVal saleJPY As Double = 10000#)
    Dim spec As Worksheet, gen As Worksheet, journal As Worksheet, inputWs As Worksheet
    Dim state As Variant, s As Variant, g As Variant, baseline As Double, label As String, ccy As String
    Dim ev As New Collection, result As Collection
    Call MMF移管_登録口座取得(code, spec, gen, label, ccy)
    baseline = MMF移管_時系列基準(spec, gen, s, g)
    If s(0) <> 50# Or s(2) <> 18000# Or g(0) <> 160# Or g(2) <> 48000# Then _
        Err.Raise vbObjectError + 987, , "合成統合の期首が不正です。"
    identity = Array(code, label, ccy, baseline)

    Set journal = ThisWorkbook.Worksheets.Add
    journal.Name = JOURNAL_NAME
    journal.Range("A1").Value2 = JOURNAL_TITLE
    journal.Range("B2:B5").Value2 = Application.Transpose(identity)
    journal.Range("B7:D7").Value2 = s
    journal.Range("B8:D8").Value2 = g
    journal.Range("A11:I11").Value2 = Array(baseline + 1#, 1#, "移管", "特定口座", 20#, 60#, 7200#, "synthetic transfer", "確認済")
    ev.Add Array(baseline + 1#, 1#, "TRANSFER", "特定口座", 20#, 60#, 7200#, "synthetic transfer")
    Set result = MMF移管_時系列試算(s, g, ev, "USD")
    journal.Range("J11:U11").Value2 = MMF移管_履歴結果列(result(1))
    journal.Protect Password:="1234"

    state = MMF移管_統合残高候補()
    Set inputWs = ThisWorkbook.Worksheets.Add
    inputWs.Name = "移管後追加入力"
    inputWs.Range("A1").Value2 = "移管後追加入力（未反映・申告資料不可）"
    inputWs.Range("B2:B5").Value2 = Application.Transpose(Array(state(0), state(1), state(2), state(4)))
    inputWs.Range("B7:D7").Value2 = state(5)
    inputWs.Range("B8:D8").Value2 = state(6)
    inputWs.Range("A11:I12").Locked = False
    inputWs.Range("J11").NumberFormat = "@"
    inputWs.Range("A11:H11").Value2 = Array(baseline + 2#, 1#, "売付", "一般口座", 30#, 110#, saleJPY, "synthetic sale")
    inputWs.Range("I11").Value2 = "確認済"
    inputWs.Range("K10").Value2 = SOURCE_RECEIPT_HEADER
    inputWs.Range("K11").Value2 = baseline + 4#
    inputWs.Range("J11").Value2 = "'0001"
    inputWs.Protect Password:="1234"
End Sub

Public Function MMFTransferMultiScopeBuild() As String
    Dim fs As Object, ix As Worksheet, opening As Worksheet, review As Worksheet, copy As Worksheet
    Dim tabName As Variant, last As Long, r As Long, identity As Variant, joined As Collection, path As String, stage As String
    Const secondCode As String = "SyntheticSecond|USD"
    On Error GoTo Failed
    stage = "synthetic guard"
    If ThisWorkbook.Name <> "mmf-multi-scope.xlsm" Or ThisWorkbook.ReadOnly Then GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.GetFileName(ThisWorkbook.Path) <> "transfer-workflow" Then GoTo Failed
    If Not fs.GetFileName(fs.GetParentFolderName(ThisWorkbook.Path)) Like "mmf-excel-*" Then GoTo Failed
    stage = "copy registered sheets"
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    Set opening = ThisWorkbook.Worksheets("期首残高確認")
    Set review = ThisWorkbook.Worksheets("取込確認")
    For Each tabName In Array("一般口座", "特定口座", "口座別まとめ")
        ' The visible index fixes the insertion point even when the copied tab is hidden.
        ThisWorkbook.Worksheets("S0001_" & CStr(tabName)).Copy Before:=ix
        Set copy = ix.Previous
        copy.Name = "S0002_" & CStr(tabName)
        If CStr(tabName) <> "口座別まとめ" Then
            copy.Unprotect Password:="1234"
            copy.Range("B3").Value2 = "Synthetic Second"
            copy.Protect Password:="1234"
            copy.Calculate
        End If
    Next tabName
    ix.Range("A6:F6").Value2 = Array(secondCode, "Synthetic Second", "USD", "S0002_一般口座", "S0002_特定口座", "S0002_口座別まとめ")
    ix.Hyperlinks.Add Anchor:=ix.Range("B6"), Address:="", SubAddress:="'銘柄一覧'!B6"
    opening.Unprotect Password:="1234"
    opening.Range("A7:J8").Value2 = opening.Range("A5:J6").Value2
    For r = 7 To 8
        opening.Cells(r, 1).Value2 = secondCode
        opening.Cells(r, 2).Value2 = "Synthetic Second"
    Next r
    opening.Protect Password:="1234"
    review.Unprotect Password:="1234"
    last = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    review.Range("A" & last + 1).Resize(last - 4, 23).Value2 = review.Range("A5:W" & last).Value2
    For r = last + 1 To last + last - 4
        review.Cells(r, 1).Value2 = secondCode
        review.Cells(r, 2).Value2 = "Synthetic Second"
    Next r
    review.Protect Password:="1234"
    stage = "verify second registration before switching"
    If MMF移管_銘柄保管接頭辞(secondCode) <> "M0002_" Then GoTo Failed
    stage = "verify first proof after second register"
    Set joined = MMF移管_保存済統合候補()
    stage = "archive first registered symbol"
    Call MMF移管_対象切替本体(secondCode)
    stage = "verify first archive"
    If ThisWorkbook.Worksheets("M0001_移管統合保存試験").Visible <> xlSheetVeryHidden Then GoTo Failed
    stage = "prepare second history"
    Call MMF移管_合成統合準備(secondCode, identity, 11100#)
    Set joined = MMF移管_繰越統合履歴()
    stage = "save multi-scope copy"
    MMFTransferMultiScopeBuild = MMF移管_統合複製経路(ThisWorkbook, ThisWorkbook.Path, joined, identity, path)
    Exit Function
Failed:
    MMFTransferMultiScopeBuild = "FAIL|" & stage & "|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Function MMFTransferMultiScopeReadback() As String
    Dim fs As Object, parent As String, saved As Collection, summary As Worksheet, before As Variant, back As Variant
    Dim rejected As Long, ix As Worksheet, archive As Worksheet, inputWs As Worksheet, receipt As Range, oldReceipt As Double
    On Error GoTo Failed
    If Not ThisWorkbook.ReadOnly Or ThisWorkbook.Name <> "移管統合検証済_申告不可.xlsm" Then Exit Function
    Set fs = CreateObject("Scripting.FileSystemObject")
    parent = fs.GetParentFolderName(ThisWorkbook.Path)
    If fs.GetFileName(parent) <> "transfer-workflow" Then Exit Function
    If Not fs.GetFileName(fs.GetParentFolderName(parent)) Like "mmf-excel-*" Then Exit Function
    Set saved = MMF移管_保存済統合候補()
    before = saved(saved.Count)
    If before(7) <> 1900# Or before(11) <> 11100# Then Exit Function
    Set summary = MMF移管_統合まとめ表示先("SyntheticSecond|USD")
    If summary Is Nothing Then Exit Function
    Set ix = ThisWorkbook.Worksheets(INDEX_NAME)
    Call MMF銘柄_リンク処理(ix, ix.Range("B6").Hyperlinks(1))
    If Not (ActiveSheet Is summary) Then Exit Function
    If ThisWorkbook.Worksheets("M0001_統合口座別まとめ").Visible <> xlSheetVeryHidden Then Exit Function
    If ThisWorkbook.Worksheets("M0001_" & INTEGRATED_GENERAL).Visible <> xlSheetVeryHidden Then Exit Function
    ix.Activate
    ix.Range("B5").Select
    On Error Resume Next
    Call MMF移管_選択行確認("SyntheticSecond|USD")
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 995 Then Exit Function
    Set inputWs = ThisWorkbook.Worksheets("移管後追加入力")
    inputWs.Name = "合成改名入力"
    On Error Resume Next
    Call MMF移管_対象切替本体("SyntheticUSD|USD")
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 995 Or inputWs.Name <> "合成改名入力" Then Exit Function
    If ThisWorkbook.Worksheets("M0001_統合口座別まとめ").Visible <> xlSheetVeryHidden Then Exit Function
    inputWs.Name = "移管後追加入力"
    On Error Resume Next
    Set summary = MMF移管_統合まとめ表示先("SyntheticUSD|USD")
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 995 Then Exit Function
    Set archive = ThisWorkbook.Worksheets("M0001_移管統合保存試験")
    Set receipt = archive.Cells(archive.Rows.Count, "T").End(xlUp)
    oldReceipt = CDbl(receipt.Value2)
    archive.Unprotect Password:="1234"
    receipt.Value2 = oldReceipt + 1#
    archive.Protect Password:="1234"
    On Error Resume Next
    Call MMF移管_対象切替本体("SyntheticUSD|USD")
    rejected = Err.Number
    On Error GoTo Failed
    If rejected <> vbObjectError + 995 Or archive.Visible <> xlSheetVeryHidden Then Exit Function
    If CStr(ThisWorkbook.Worksheets("移管統合保存試験").Range("B2").Value2) <> "SyntheticSecond|USD" Then Exit Function
    archive.Unprotect Password:="1234"
    receipt.Value2 = oldReceipt
    archive.Protect Password:="1234"
    Call MMF移管_対象切替本体("SyntheticUSD|USD")
    Set summary = MMF移管_統合まとめ表示先("SyntheticUSD|USD")
    If summary Is Nothing Then Exit Function
    If ThisWorkbook.Worksheets("M0002_移管統合保存試験").Visible <> xlSheetVeryHidden Then Exit Function
    Set saved = MMF移管_保存済統合候補()
    back = saved(saved.Count)
    If back(7) <> 800# Or back(11) <> 10000# Or back(13) <> "0001" Then Exit Function
    Call MMF移管_対象切替本体("SyntheticSecond|USD")
    Set summary = MMF移管_統合まとめ表示先("SyntheticSecond|USD")
    If summary Is Nothing Then Exit Function
    If ThisWorkbook.Worksheets("M0001_移管統合保存試験").Visible <> xlSheetVeryHidden Then Exit Function
    Set saved = MMF移管_保存済統合候補()
    back = saved(saved.Count)
    If back(7) <> before(7) Or back(11) <> before(11) Then Exit Function
    MMFTransferMultiScopeReadback = "PASS"
    Exit Function
Failed:
    MMFTransferMultiScopeReadback = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function

Public Function MMFTransferIntegratedWorkflowReadback() As String
    Dim source As Worksheet, report As Worksheet, inputWs As Worksheet, records As Collection, rec As Variant, pending As Range
    Dim held As Variant, finalDay As Double, rejected As Long, fs As Object, parent As String, receiptDates As Object
    On Error GoTo Failed
    If Not ThisWorkbook.ReadOnly Then Exit Function
    If ThisWorkbook.Name <> "移管統合検証済_申告不可.xlsm" Then Exit Function
    Set fs = CreateObject("Scripting.FileSystemObject")
    parent = fs.GetParentFolderName(ThisWorkbook.Path)
    If fs.GetFileName(parent) <> "transfer-workflow" Then Exit Function
    If Not fs.GetFileName(fs.GetParentFolderName(parent)) Like "mmf-excel-*" Then Exit Function
    Set inputWs = ThisWorkbook.Worksheets("移管後追加入力")
    Set source = ThisWorkbook.Worksheets("S0001_一般口座")
    If MMF銘柄_登録コード(source) <> "SyntheticUSD|USD" Then Exit Function
    Set receiptDates = CreateObject("Scripting.Dictionary")
    Set records = MMF移管_保存済統合候補(receiptDates:=receiptDates)
    rec = records(records.Count)
    held = rec(5): finalDay = CDbl(rec(0))
    If receiptDates.Count <> 1 Or receiptDates(MMF移管_追加受渡日キー(rec)) <> finalDay + 2# Then Exit Function
    inputWs.Unprotect Password:="1234"
    inputWs.Range("K11").ClearContents
    inputWs.Protect Password:="1234"
    On Error Resume Next
    Set records = MMF移管_保存済統合候補()
    rejected = Err.Number
    On Error GoTo Failed
    inputWs.Unprotect Password:="1234"
    inputWs.Range("K11").Value2 = finalDay + 2#
    inputWs.Protect Password:="1234"
    If rejected <> vbObjectError + 995 Then Exit Function
    If held(0) <> 150# Or held(2) <> 46000# Or rec(7) <> 800# Or CStr(rec(13)) <> "0001" Then Exit Function
    inputWs.Range("A12").Value2 = finalDay + 1#
    inputWs.Range("B12").Value2 = 1#
    Set report = MMF移管_標準まとめ取得(source)
    If report Is Nothing Then Exit Function
    source.Visible = xlSheetVisible
    source.Activate
    Call MMF口座_まとめ表更新
    If Not (ActiveSheet Is report) Or source.Range("T14").Value2 <> 160# Or source.Range("S14").Value2 <> 12000# Then Exit Function

    On Error Resume Next
    Set records = MMF移管_保存済統合候補()
    rejected = Err.Number
    On Error GoTo Failed
    If rejected = 0 Then Exit Function
    inputWs.Range("G11").Value2 = 10100#
    On Error Resume Next
    Set report = MMF移管_標準まとめ取得(source)
    rejected = Err.Number
    On Error GoTo Failed
    inputWs.Range("G11").Value2 = 10000#
    If rejected <> vbObjectError + 995 Then Exit Function
    inputWs.Unprotect Password:="1234"
    inputWs.Range("K12").Value2 = finalDay + 3#
    inputWs.Protect Password:="1234"
    Set pending = MMF移管_未保存追加範囲(inputWs)
    If pending.Row <> 12 Then Exit Function
    Call MMF移管_未保存追加消去(inputWs, pending)
    If Not inputWs.ProtectContents Or Application.CountA(inputWs.Range("A12:K510")) <> 0 Then Exit Function
    If inputWs.Range("K11").Value2 <> finalDay + 2# Or inputWs.Range("G11").Value2 <> 10000# Then Exit Function
    Set records = MMF移管_保存済統合候補()
    If records.Count = 0 Then Exit Function
    MMFTransferIntegratedWorkflowReadback = "PASS"
    Exit Function
Failed:
    MMFTransferIntegratedWorkflowReadback = "FAIL|" & CStr(Err.Number) & "|" & Err.Description
End Function
