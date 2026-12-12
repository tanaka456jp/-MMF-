Attribute VB_Name = "ModuleMMFSecurities"
Option Explicit

Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef processId As Long) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal desiredAccess As Long, ByVal inheritHandle As Long, ByVal processId As Long) As LongPtr
Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal handle As LongPtr, ByVal timeout As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal handle As LongPtr) As Long

Private Const PROCESS_SYNCHRONIZE As Long = &H100000
Private Const WAIT_PROCESS_EXIT As Long = 0
Private Const RPC_CALL_FAILED As Long = &H800706BE
Private Const RPC_OBJECT_DISCONNECTED As Long = &H80010108

' 銘柄別原本台帳を直接読み取り、口座・期首簿価・為替の未確認を計算前に解消する。
' 既存MMFの台帳・数式・印刷を再利用し、銘柄ごとの独立シートを生成する。
Private Const INDEX_NAME As String = "銘柄一覧"
Private Const INDEX_TITLE As String = "有価証券取得費・銘柄一覧"
Private Const START_NAME As String = "操作メニュー"
Private Const START_TITLE As String = "有価証券取得費計算"
Private Const EXCHANGE_SHEET As String = "取得費連携"
Private Const REVIEW_SHEET As String = "取込確認"
Private Const OPENING_SHEET As String = "期首残高確認"
Private Const REVIEW_TITLE As String = "有価証券取込確認（計算前）"
Private Const OPENING_TITLE As String = "有価証券期首残高・履歴確認"
Private Const NATIVE_IMPORT_MARKER As String = "原本確認取込 v1"
Private Const FIRST_INDEX As Long = 5
Private Const MAX_SECURITIES As Long = 200
Private Const MAX_TRADES As Long = 5000
' Match ModuleMMFCalc.MAX_EXCEL_INTEGER: Excel retains 15 significant decimal digits.
Private Const MAX_TRIAL_EXCEL_INTEGER As Double = 999999999999999#
Private Const FORMULA_INPUT_MESSAGE As String = "取込元または確認入力に数式があります。値を確認してください。"
Private mBusy As Boolean
' テスト専用の状態。通常の操作では空欄・Falseのまま。
Private mSmokeMode As Boolean
Private mSmokeDiagnostic As Boolean
Private mSmokeStage As String
Private mSmokeOriginalError As Long
Private mNextYearPreview As Boolean
Private mCurrentYearPreview As Boolean
Private mSmokeChain As Boolean
Private mSmokeSource As String
Private mNewExportFolder As String
Private mNewExportPath As String
Private mScopedTrialStage As String
Private mScopedAppendStage As String

Private Function MMF銘柄_シート(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set MMF銘柄_シート = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
End Function

Private Function MMF銘柄_一覧取得() As Worksheet
    Dim ws As Worksheet
    Set ws = MMF銘柄_シート(INDEX_NAME)
    If ws Is Nothing Then Exit Function
    If IsError(ws.Range("A1").Value2) Then Exit Function
    If CStr(ws.Range("A1").Value2) = INDEX_TITLE Then Set MMF銘柄_一覧取得 = ws
End Function

' 一覧の登録名で照合し、同名の利用者シートを誤って処理しない。
Private Function MMF銘柄_登録行(ByVal ws As Worksheet) As Long
    Dim ix As Worksheet, r As Long, c As Long
    If ws Is Nothing Then Exit Function
    If Not (ws.Parent Is ThisWorkbook) Then Exit Function
    If Not ws.Name Like "S####_*" Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Function
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        For c = 4 To 6
            If CStr(ix.Cells(r, c).Value2) = ws.Name Then
                MMF銘柄_登録行 = r
                Exit Function
            End If
        Next c
    Next r
End Function

Public Function MMF銘柄_登録コード(ByVal ws As Worksheet) As String
    Dim r As Long, ix As Worksheet, code As Variant
    r = MMF銘柄_登録行(ws)
    If r = 0 Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    If ix.Cells(r, 1).HasFormula Then Exit Function
    code = ix.Cells(r, 1).Value2
    If VarType(code) = vbString Then MMF銘柄_登録コード = Trim$(CStr(code))
End Function

Public Function MMF銘柄_口座種別(ByVal ws As Worksheet) As String
    Dim r As Long, ix As Worksheet
    r = MMF銘柄_登録行(ws)
    If r = 0 Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    If ws.Name = CStr(ix.Cells(r, 4).Value2) Then MMF銘柄_口座種別 = "一般口座"
    If ws.Name = CStr(ix.Cells(r, 5).Value2) Then MMF銘柄_口座種別 = "特定口座"
End Function

Public Function MMF銘柄_まとめ対象(ByVal ws As Worksheet) As Boolean
    Dim r As Long, ix As Worksheet
    r = MMF銘柄_登録行(ws)
    If r = 0 Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    MMF銘柄_まとめ対象 = (ws.Name = CStr(ix.Cells(r, 6).Value2))
End Function

Public Function MMF銘柄_関連名(ByVal baseName As String, Optional ByVal context As Worksheet = Nothing) As String
    Dim r As Long, ix As Worksheet
    MMF銘柄_関連名 = baseName
    If context Is Nothing Then
        If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Function
        If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
        Set context = ActiveSheet
    End If
    r = MMF銘柄_登録行(context)
    If r = 0 Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    Select Case baseName
        Case "一般口座": MMF銘柄_関連名 = CStr(ix.Cells(r, 4).Value2)
        Case "特定口座": MMF銘柄_関連名 = CStr(ix.Cells(r, 5).Value2)
        Case "口座別まとめ": MMF銘柄_関連名 = CStr(ix.Cells(r, 6).Value2)
    End Select
End Function

Public Sub MMF銘柄_為替変更()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If MMF銘柄_まとめ対象(ws) Then Call MMF口座_まとめ未更新("為替データ変更", ws)
    Next ws
End Sub

Public Sub MMF銘柄_起動時設定()
    Dim ix As Worksheet, btn As Shape
    On Error GoTo Failed
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then
        If Not MMF銘柄_シート(INDEX_NAME) Is Nothing Then
            Err.Raise vbObjectError + 961, , "既存の銘柄一覧は変更しません。"
        End If
        Set ix = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ix.Name = INDEX_NAME
        ix.Range("A1").Value = INDEX_TITLE
        ix.Range("A3").Value = "銘柄名をクリックすると、一般口座・特定口座・全体まとめを表示します。"
        ix.Range("A4:F4").Value = Array("銘柄コード", "銘柄名（クリック）", "通貨", "一般シート", "特定シート", "まとめシート")
        ix.Range("A4:F4").Interior.Color = RGB(31, 70, 95)
        ix.Range("A4:F4").Font.Color = vbWhite
        ix.Columns("A").ColumnWidth = 18
        ix.Columns("B").ColumnWidth = 60
        ix.Columns("C").ColumnWidth = 12
        ix.Columns("D:F").Hidden = True
        ix.Rows(2).RowHeight = 30
    End If
    ix.Range("A3").Value2 = "銘柄の行を選択"
    If ix.Rows(3).RowHeight < 29 Then ix.Rows(3).RowHeight = 29
    Call MMF銘柄_確認ボタン(ix, "MMF_GeneralEquityTax", ix.Range("B3"), "商品別の取得費", "MMF銘柄_商品別取得費")
    On Error Resume Next
    Set btn = ix.Shapes("MMF_SecuritiesImport")
    On Error GoTo Failed
    If btn Is Nothing Then Set btn = ix.Shapes.AddShape(msoShapeRoundedRectangle, ix.Range("A2").Left, ix.Range("A2").Top, ix.Range("A2:B2").Width, 27)
    btn.Name = "MMF_SecuritiesImport"
    btn.TextFrame.Characters.Text = "有価証券取引台帳を取込"
    btn.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!MMF銘柄_一括取込"
    Call MMF銘柄_確認ボタン(ix, "MMF_Review", ix.Range("C2"), "取込確認", "MMF銘柄_確認表示")
    Call MMF銘柄_一括ボタン更新
    Call MMF銘柄_繰越ボタン更新
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferPreview", ix.Range("G2:H2"), "移管試算（銘柄行選択）", "MMF移管_試算表示")
    Call MMF銘柄_確認ボタン(ix, "MMF_CarryPreview", ix.Range("I2:K2"), "翌年繰越候補", "MMF銘柄_繰越候補")
    Call MMF銘柄_確認ボタン(ix, "MMF_DeltaPreview", ix.Range("L2:N2"), "差分取込候補", "MMF銘柄_差分候補")
    Call MMF銘柄_確認ボタン(ix, "MMF_NextYearPreview", ix.Range("O2:Q2"), "翌年分のみ取込候補", "MMF銘柄_翌年差分候補")
    Call MMF銘柄_確認ボタン(ix, "MMF_CurrentYearPreview", ix.Range("R2:T2"), "同一年の更新原本", "MMF銘柄_年内差分候補")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferTimelineInput", ix.Range("U2:W2"), "移管・売買入力表", "MMF移管_時系列入力作成")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferTimelineTrial", ix.Range("X2:Z2"), "移管後の連続試算", "MMF移管_時系列入力試算")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferJournal", ix.Range("AA2:AC2"), "移管履歴候補を保存", "MMF移管_履歴候補作成")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferCarry", ix.Range("AD2:AF2"), "移管後の繰越候補", "MMF移管_繰越候補作成")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferSummary", ix.Range("AG2:AI2"), "移管まとめ候補", "MMF移管_まとめ候補作成")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferAppendInput", ix.Range("AJ2:AL2"), "移管後追加入力", "MMF移管_追加入力作成")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferAppendTrial", ix.Range("AM2:AO2"), "追加取引の統合試算", "MMF移管_追加まとめ候補作成")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferAppendImport", ix.Range("AP2:AR2"), "追加原本取込", "MMF移管_追加原本取込")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferExportCopy", ix.Range("AS2:AU2"), "統合複製（申告不可）", "MMF移管_統合複製試験")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferRevalidate", ix.Range("AV2:AX2"), "統合複製の再検証", "MMF移管_統合再検証")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferSourceRecheck", ix.Range("AY2:BA2"), "追加原本の再照合", "MMF移管_追加原本再照合")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferDiscardAppend", ix.Range("G3:I3"), "未保存の追加を取消", "MMF移管_未保存追加取消")
    Call MMF銘柄_確認ボタン(ix, "MMF_TransferSelectScope", ix.Range("J3:L3"), "移管対象を切替", "MMF移管_対象切替")
    Call MMF銘柄_確認ボタン(ix, "MMF_IndexAdvanced", ix.Range("C3"), "詳細", "MMF銘柄_詳細切替")
    Call MMF銘柄_詳細表示(False)
    ix.Activate
    Exit Sub
Failed:
    MsgBox "銘柄一覧の準備ができませんでした：" & Err.Description, vbExclamation
End Sub

Public Sub MMF銘柄_詳細切替()
    Dim ix As Worksheet
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    Call MMF銘柄_詳細表示(ix.Shapes("MMF_TransferPreview").Visible = msoFalse)
End Sub

Private Sub MMF銘柄_詳細表示(ByVal showAdvanced As Boolean)
    Dim ix As Worksheet, sh As Shape, n As String
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    For Each sh In ix.Shapes
        n = sh.Name
        If n Like "MMF_Transfer*" Or n = "MMF_CarryPreview" Or n = "MMF_DeltaPreview" Or _
           n = "MMF_NextYearPreview" Or n = "MMF_CurrentYearPreview" Then
            If showAdvanced Then sh.Visible = msoTrue Else sh.Visible = msoFalse
        End If
    Next sh
    If showAdvanced Then
        ix.Shapes("MMF_IndexAdvanced").TextFrame.Characters.Text = "詳細を閉じる"
    Else
        ix.Shapes("MMF_IndexAdvanced").TextFrame.Characters.Text = "詳細"
    End If
End Sub

Public Sub MMF銘柄_商品別取得費()
    Dim ix As Worksheet, report As Workbook, ws As Worksheet, accountSheet As Worksheet
    Dim history As Collection, detail As Collection, periods As Collection, noTradeDate As Double
    Dim code As String, label As String, ccy As String, opening As Variant, rec As Variant, data() As Variant
    Dim row As Long, c As Long, last As Long, message As String, selectionCode As Variant
    Dim profile As String, account As String, question As String, requireConfirmedYen As Boolean
    Dim receiptDates As Object, yearMode As VbMsgBoxResult, receiptMode As Boolean, reportWidth As Long
    Dim fundQuote As Long, fundDecimals As Long, fundInput As Variant, moneyFormat As String, receiptRequired As Boolean
    Dim fundCondition As String
    On Error GoTo Failed
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then GoTo ChooseSecurity
    If Not (ActiveWorkbook Is ThisWorkbook) Or Not (ActiveSheet Is ix) Then GoTo ChooseSecurity
    If TypeName(Selection) <> "Range" Then GoTo ChooseSecurity
    row = ActiveCell.Row
    If Selection.Areas.Count <> 1 Or Selection.Rows.Count <> 1 Then GoTo ChooseSecurity
    If row < FIRST_INDEX Or row >= FIRST_INDEX + MAX_SECURITIES Then GoTo ChooseSecurity
    Call MMF銘柄_値入力を確認(ix.Cells(row, 1).Resize(1, 6))
    code = MMF銘柄_文字(ix.Cells(row, 1).Value2)
    If code = "" Then GoTo ChooseSecurity
    label = MMF銘柄_文字(ix.Cells(row, 2).Value2)
    selectionCode = Application.InputBox("商品と口座を選んでください。" & vbCrLf & _
        "1  国内・外国株式（一般口座）" & vbCrLf & _
        "2  円建て投資信託・1万口基準（一般口座）" & vbCrLf & _
        "3  外貨建MMF・SBI証券（特定口座）" & vbCrLf & _
        "4  上場株式・野村證券（特定口座）" & vbCrLf & _
        "5  外貨建MMF・野村證券（特定口座、端数条件を指定）", "商品別の取得費", 1, Type:=1)
    If VarType(selectionCode) = vbBoolean Then Exit Sub
    account = "一般口座": fundDecimals = -1
    moneyFormat = "#,##0.####"
    Select Case CDbl(selectionCode)
        Case 1#
            profile = "株式"
            question = "数量が1株単位の国内・外国株式"
        Case 2#
            profile = "投資信託・1万口"
            question = "1万口当たり円未満切上げで、元本払戻金のない円建て投資信託"
        Case 3#
            profile = "外貨建MMF・SBI特定口座"
            account = "特定口座"
            requireConfirmedYen = True
            question = "1口単位で入力され、取得・譲渡の円貨額をすべて確認したSBI証券の外貨建MMF"
        Case 4#
            profile = "上場株式・野村特定口座"
            account = "特定口座": receiptRequired = True
            requireConfirmedYen = True
            question = "1株単位で円貨額を確認済みの野村證券の上場株式。同日は買付を先行して計算します。"
        Case 5#
            profile = "外貨建MMF・野村特定口座"
            account = "特定口座": receiptRequired = True
            requireConfirmedYen = True
            fundInput = Application.InputBox("取得単価の基準口数を資料で確認し、1・100・10000のいずれかを入力してください。", _
                "外貨建MMFの基準口数", Type:=1)
            If VarType(fundInput) = vbBoolean Then Exit Sub
            If CDbl(fundInput) <> 1# And CDbl(fundInput) <> 100# And CDbl(fundInput) <> 10000# Then _
                Err.Raise vbObjectError + 610, , "基準口数には1・100・10000のいずれかを入力してください。"
            fundQuote = CLng(fundInput)
            fundInput = Application.InputBox("円貨取得単価の切上げ桁数を資料で確認してください。整数円は0、小数は1～4を入力します。", _
                "外貨建MMFの端数条件", Type:=1)
            If VarType(fundInput) = vbBoolean Then Exit Sub
            If CDbl(fundInput) < 0# Or CDbl(fundInput) > 4# Or CDbl(fundInput) <> Fix(CDbl(fundInput)) Then _
                Err.Raise vbObjectError + 610, , "切上げの桁数は0～4を入力してください。"
            fundDecimals = CLng(fundInput)
            moneyFormat = "#,##0.########"
            If fundDecimals = 0 Then fundCondition = "1円単位" Else fundCondition = "小数第" & fundDecimals & "位まで"
            fundCondition = fundQuote & "口当たりの円貨取得単価を" & fundCondition & "切り上げ。"
            question = "野村證券の公募公社債投信の特定口座。同日は売却を先行して計算します。" & vbCrLf & fundCondition
        Case Else
            MsgBox "商品区分には1～5の番号を入力してください。", vbInformation
            Exit Sub
    End Select
    If receiptRequired Then question = question & vbCrLf & "原本受渡日を照合し、受渡日で年次集計します。"
    If MsgBox(label & vbCrLf & question & vbCrLf & _
        "費用・為替反映後の円貨額、税務計算の繰越取得費、同日取引の台帳順を資料で確認してから実行してください。", _
        vbYesNo + vbQuestion + vbDefaultButton2, "商品別の取得費") <> vbYes Then Exit Sub
    Set history = MMF移管_商品別取得費履歴(code, label, ccy, opening, account, requireConfirmedYen)
    If (profile = "投資信託・1万口" And ccy <> "JPY") Or (Left$(profile, Len("外貨建MMF")) = "外貨建MMF" And ccy = "JPY") Then _
        Err.Raise vbObjectError + 610, , "台帳の通貨が選択した商品区分と一致しません。"
    receiptMode = receiptRequired
    If Not receiptRequired Then
        yearMode = MsgBox("年次確認の基準を選んでください。" & vbCrLf & _
            "はい：原本で確認済みの受渡日　いいえ：台帳日付", vbYesNoCancel + vbQuestion + vbDefaultButton2, "年次確認の基準")
        If yearMode = vbCancel Then Exit Sub
        receiptMode = (yearMode = vbYes)
    End If
    If receiptMode Then Set receiptDates = MMF銘柄_受渡日証跡(code, account)
    Set detail = MMF商品別取得費明細(history, opening, profile, account, receiptDates, fundQuote, fundDecimals)
    If detail.Count = 0 Then
        Set accountSheet = MMF銘柄_シート(CStr(ix.Cells(row, IIf(account = "一般口座", 4, 5)).Value2))
        noTradeDate = MMF銘柄_無取引基準日(accountSheet)
    End If
    Set periods = MMF商品別年次確認(detail, noTradeDate, opening, receiptMode)

    reportWidth = IIf(receiptMode, 11, 10)
    ReDim data(1 To detail.Count + 1, 1 To reportWidth)
    data(1, 2) = "期首残高"
    data(1, 8) = opening(0): data(1, 9) = opening(2)
    row = 1
    For Each rec In detail
        row = row + 1
        For c = 1 To 9
            data(row, c) = rec(c - 1)
        Next c
        data(row, 10) = "'" & CStr(rec(9))
        If receiptMode Then data(row, 11) = rec(10)
    Next rec
    last = UBound(data, 1) + 5
    Set report = Workbooks.Add(xlWBATWorksheet)
    Set ws = report.Worksheets(1)
    With ws
        .Name = "商品別の取得費"
        .Range("A1").Value2 = "商品別の取得費（検証用・申告資料不可）"
        .Range("A2").Value2 = "'" & label
        .Range("B2").Value2 = "'" & code
        .Range("C2").Value2 = ccy
        .Range("D2").Value2 = account
        .Range("E2").Value2 = profile
        .Range("A3").Resize(1, reportWidth).Merge
        Select Case profile
            Case "上場株式・野村特定口座": question = "同日は買付先行で計算。"
            Case "外貨建MMF・野村特定口座"
                question = "同日は売却先行で計算。" & fundCondition
            Case Else: question = "取引は台帳順で計算。"
        End Select
        If receiptMode Then
            .Range("A3").Value2 = question & "年次確認は原本で確認した受渡日と移管日を使用します。"
        Else
            .Range("A3").Value2 = question & "年次確認は台帳日付を使用します。申告年分の適用基準は原本で確認してください。"
        End If
        .Range("A3").WrapText = True
        .Rows(3).RowHeight = 31
        .Range("A5:J5").Value2 = Array("台帳日付", "種別", "取引数量", "取引円貨額", "取得単価", _
            "譲渡取得費", "譲渡損益", "残高数量", "円貨取得費残高", "証跡・台帳参照")
        .Range("A6").Resize(UBound(data, 1), reportWidth).Value2 = data
        If receiptMode Then
            .Range("K5").Value2 = "受渡日・移管日"
            .Columns("K").ColumnWidth = 15
            .Range("K6:K" & last).NumberFormat = "yyyy/mm/dd"
        End If
        .Range("A6:A" & last).NumberFormat = "yyyy/mm/dd"
        .Range("C6:I" & last).NumberFormat = moneyFormat
        .Range("A5").Resize(1, reportWidth).Interior.Color = RGB(31, 70, 95)
        .Range("A5").Resize(1, reportWidth).Font.Color = vbWhite
        .Range("A5").Resize(1, reportWidth).Font.Bold = True
        .Columns("A:I").ColumnWidth = 15
        .Columns("J").ColumnWidth = 32
        .Protect Password:="1234"
    End With
    Call MMF銘柄_商品別年次出力(report, periods, receiptMode, moneyFormat, fundCondition, profile)
    ws.Activate
    On Error GoTo PrintSetupFailed
    Call MMF銘柄_取得費印刷設定(ws, ws.Range("A1").Resize(last, reportWidth).Address)
    If periods.Count > 0 Then
        Call MMF銘柄_取得費印刷設定(report.Worksheets(2), "$A$1:$" & IIf(account = "一般口座", "G", "F") & "$" & 5 + periods.Count)
    End If
    Exit Sub
PrintSetupFailed:
    MsgBox "取得費を表示しました。A4印刷設定は適用できなかったため、印刷前にページ設定を確認してください。", vbInformation
    Exit Sub
ChooseSecurity:
    MsgBox "銘柄一覧で対象銘柄の行内のセルを選んでください。", vbInformation
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If Not report Is Nothing Then report.Close SaveChanges:=False
    On Error GoTo 0
    MsgBox "商品別取得費の計算を中止しました。" & vbCrLf & message, vbExclamation
End Sub

Private Sub MMF銘柄_取得費印刷設定(ByVal ws As Worksheet, ByVal area As String)
    With ws.PageSetup
        .CenterHeader = "検証用・申告資料不可" & Chr$(10) & _
            Replace(Left$(CStr(ws.Range("A2").Value2), 80) & " / " & CStr(ws.Range("D2").Value2) & " / " & CStr(ws.Range("C2").Value2), "&", "&&")
        .PrintArea = area
        .PrintTitleRows = IIf(Len(CStr(ws.Range("A4").Value2)) > 0, "$4:$5", "$5:$5")
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
End Sub

' Derive the ending unit from the replayed general-account cost, never the sale unit or a combined balance.
Private Function MMF銘柄_年次一般単価(ByVal qty As Double, ByVal cost As Double, ByVal profile As String, _
        Optional ByVal fundQuote As Long = 0, Optional ByVal fundDecimals As Long = -1) As Variant
    Dim quote As Long, numerator As Variant, unit As Variant, multiplier As Long
    multiplier = 1
    Select Case profile
        Case "株式": quote = 1
        Case "投資信託・1万口": quote = 10000
        Case "外貨建MMF・一般口座"
            If fundQuote <> 1 And fundQuote <> 100 And fundQuote <> 10000 Then Err.Raise vbObjectError + 610, , "基準口数を確認してください。"
            If fundDecimals < 0 Or fundDecimals > 4 Then Err.Raise vbObjectError + 610, , "取得単価の端数条件を確認してください。"
            quote = fundQuote: multiplier = CLng(10 ^ fundDecimals)
        Case Else: Err.Raise vbObjectError + 610, , "一般口座の商品区分を確認してください。"
    End Select
    If qty = 0# And cost = 0# Then Exit Function
    If qty <= 0# Or cost <= 0# Or qty <> Fix(qty) Then _
        Err.Raise vbObjectError + 610, , "年次取得費の残高数量・円貨額を確認してください。"
    numerator = CDec(cost) * CDec(quote) * CDec(multiplier)
    unit = Fix(numerator / CDec(qty))
    If unit * CDec(qty) < numerator Then unit = unit + CDec(1)
    If unit > CDec(999999999999999#) Then Err.Raise vbObjectError + 610, , "年次取得単価が数値上限を超えています。"
    MMF銘柄_年次一般単価 = CDbl(unit / CDec(multiplier))
End Function

Private Sub MMF銘柄_商品別年次出力(ByVal report As Workbook, ByVal periods As Collection, _
        ByVal receiptMode As Boolean, ByVal moneyFormat As String, ByVal fundCondition As String, Optional ByVal profile As String = "")
    Dim ws As Worksheet, r As Long, c As Long, period As Variant, data() As Variant
    Dim generalUnit As Boolean, reportWidth As Long
    generalUnit = (profile = "株式" Or profile = "投資信託・1万口") And CStr(report.Worksheets(1).Range("D2").Value2) = "一般口座"
    reportWidth = IIf(generalUnit, 7, 6)
    If periods.Count = 0 Then Exit Sub
    ReDim data(1 To periods.Count, 1 To reportWidth)
    For Each period In periods
        r = r + 1
        For c = 1 To 6
            data(r, c) = period(c - 1)
        Next c
        If generalUnit Then data(r, 7) = MMF銘柄_年次一般単価(CDbl(period(2)), CDbl(period(3)), profile)
    Next period
    Set ws = report.Worksheets.Add(After:=report.Worksheets(1))
    With ws
        .Name = IIf(receiptMode, "受渡日基準の年次確認", "台帳日付別の年次確認")
        .Range("A1").Value2 = "年次残高・取得費繰越の確認（検証用・申告資料不可）"
        report.Worksheets(1).Range("A2:E2").Copy Destination:=.Range("A2")
        .Range("A3").Value2 = IIf(receiptMode, "原本の受渡日・移管日に基づく表示です。", "台帳の日付に基づく表示です。") & _
            "年末までの収録範囲を資料で確認してください。"
        If Len(fundCondition) > 0 Then
            .Range("A4:F4").Merge
            .Range("A4").Value2 = "同日は売却先行で計算。" & fundCondition
        End If
        .Range("A5:F5").Value2 = Array("基準日", "収録範囲", "残高数量", "円貨取得費残高", "期間の譲渡損益", _
            IIf(receiptMode, "直近受渡日・移管日", "直近取引日"))
        If generalUnit Then
            .Range("G5").Value2 = IIf(profile = "株式", "一般取得単価（円／株）", "一般取得単価（円／1万口）")
            .Range("A4:G4").Merge
            .Range("A4").Value2 = "一般口座のみの年次残高から円未満切上げ。譲渡時単価ではありません。"
            .Range("A4").WrapText = True
            .Rows(4).RowHeight = 30
            .Range("G6:G" & 5 + periods.Count).NumberFormat = "#,##0"
            .Columns("G").ColumnWidth = 25
            .Range("G5").WrapText = True
        End If
        .Range("A6").Resize(periods.Count, reportWidth).Value2 = data
        .Range("A6:A" & 5 + periods.Count).NumberFormat = "yyyy/mm/dd"
        .Range("F6:F" & 5 + periods.Count).NumberFormat = "yyyy/mm/dd"
        .Range("C6:E" & 5 + periods.Count).NumberFormat = moneyFormat
        .Range("A5").Resize(1, reportWidth).Interior.Color = RGB(31, 70, 95)
        .Range("A5").Resize(1, reportWidth).Font.Color = vbWhite
        .Columns("A:F").ColumnWidth = 20
        .Columns("B").ColumnWidth = 23
        .Protect Password:="1234"
    End With
End Sub

Public Function MMFNomuraFundPrintLayoutSelfTest() As String
    Dim report As Workbook, ws As Worksheet, periods As New Collection
    Dim area As String, condition As String
    On Error GoTo Finish
    Set report = Workbooks.Add(xlWBATWorksheet)
    report.Worksheets(1).Range("A2:E2").Value2 = Array("synthetic", "synthetic", "USD", "特定口座", "外貨建MMF・野村特定口座")
    periods.Add Array(45002#, "最終受渡日・移管日現在", 200#, 331#, 49.98, 45002#)
    condition = "100口当たりの円貨取得単価を小数第2位まで切り上げ。"
    Call MMF銘柄_商品別年次出力(report, periods, True, "#,##0.########", condition)
    Set ws = report.Worksheets(2)
    area = "$A$1:$F$6"
    Call MMF銘柄_取得費印刷設定(ws, area)
    If ws.Name <> "受渡日基準の年次確認" Or Not ws.ProtectContents Then GoTo Finish
    If InStr(1, CStr(ws.Range("A4").Value2), condition, vbBinaryCompare) = 0 Then GoTo Finish
    If ws.Range("E6").Value2 <> 49.98 Or ws.Range("F6").Value2 <> 45002# Then GoTo Finish
    With ws.PageSetup
        If .PrintArea <> area Or .Orientation <> xlPortrait Or .PaperSize <> xlPaperA4 Then GoTo Finish
        If .PrintTitleRows <> "$4:$5" Or .FitToPagesWide <> 1 Then GoTo Finish
    End With
    If Not IsEmpty(ws.Range("G6").Value2) Then GoTo Finish
    report.Close SaveChanges:=False: Set report = Nothing
    Set periods = New Collection
    Set report = Workbooks.Add(xlWBATWorksheet)
    report.Worksheets(1).Range("A2:E2").Value2 = Array("synthetic", "synthetic", "JPY", "一般口座", "株式")
    periods.Add Array(45002#, "年末残高", 3#, 1000#, 0#, 45002#)
    periods.Add Array(45003#, "最終取引日現在", 0#, 0#, 0#, 45003#)
    Call MMF銘柄_商品別年次出力(report, periods, False, "#,##0", "", "株式")
    Set ws = report.Worksheets(2)
    area = "$A$1:$G$7"
    Call MMF銘柄_取得費印刷設定(ws, area)
    If ws.Range("G6").Value2 <> 334# Or Not IsEmpty(ws.Range("G7").Value2) Then GoTo Finish
    If ws.PageSetup.PrintArea <> area Or ws.PageSetup.PrintTitleRows <> "$4:$5" Then GoTo Finish
    If MMF銘柄_年次一般単価(10003#, 10000#, "投資信託・1万口") <> 9998# Then GoTo Finish
    Dim tax As Variant
    tax = MMF銘柄_税務一覧最終値(periods, "株式")
    If tax(0) <> 45003# Or tax(1) <> 0# Or tax(2) <> 0# Or Not IsEmpty(tax(3)) Then GoTo Finish
    Set periods = New Collection
    periods.Add Array(45002#, "最終受渡日・移管日現在", 10003#, 10000#, 0#, 45002#)
    tax = MMF銘柄_税務一覧最終値(periods, "投資信託・1万口")
    If tax(0) <> 45002# Or tax(1) <> 10003# Or tax(2) <> 10000# Or tax(3) <> 9998# Then GoTo Finish
    Set periods = New Collection
    periods.Add Array(45002#, "最終受渡日・移管日現在", 200#, 266.68, 16.66, 45002#)
    tax = MMF銘柄_税務一覧最終値(periods, "外貨建MMF・一般口座", 100, 2)
    If tax(3) <> 133.34 Then GoTo Finish
    Dim cfg As Object, loaded As Object, cfgWs As Worksheet, cfgKey As String
    Set cfg = CreateObject("Scripting.Dictionary")
    cfgKey = MMF銘柄_税務設定キー("001|USD", "synthetic", "USD")
    cfg.Add cfgKey, Array("001|USD", "synthetic", "USD", "外貨建MMF・一般口座", 100&, 2&)
    Call MMF銘柄_税務設定保存(report, cfgWs, cfg)
    Set cfgWs = report.Worksheets("一般口座商品設定")
    Set loaded = MMF銘柄_税務設定読込(cfgWs)
    If loaded.Count <> 1 Or Not loaded.Exists(cfgKey) Then GoTo Finish
    If loaded.Exists(MMF銘柄_税務設定キー("001|USD", "other", "USD")) Then GoTo Finish
    tax = loaded(cfgKey)
    If tax(4) <> 100 Or tax(5) <> 2 Then GoTo Finish
    cfg.RemoveAll
    Call MMF銘柄_税務設定保存(report, cfgWs, cfg)
    Set loaded = MMF銘柄_税務設定読込(cfgWs)
    If loaded.Count <> 0 Then GoTo Finish
    MMFNomuraFundPrintLayoutSelfTest = "PASS"
Finish:
    On Error Resume Next
    If Not report Is Nothing Then report.Close SaveChanges:=False
End Function


' The scope table is a navigation index, not a tax report. Keep independent
' trial results separate from the registered taxable-account ledger.
Private Function MMF銘柄_範囲参照先(ByVal status As String) As String
    Select Case status
        Case "取込対象": MMF銘柄_範囲参照先 = INDEX_NAME
        Case "NISA参考取込": MMF銘柄_範囲参照先 = "NISA取引（参考）"
        Case "分割併合試算": MMF銘柄_範囲参照先 = "株式分割併合（試算）"
        Case "売買分割混在試算": MMF銘柄_範囲参照先 = "売買分割混在（試算）"
        Case "債券募集償還試算": MMF銘柄_範囲参照先 = "債券募集償還（試算）"
    End Select
End Function

Private Function MMF銘柄_範囲コード(ByVal rawCode As String, ByVal ccy As String) As String
    rawCode = MMF銘柄_選択キー(rawCode)
    If InStr(rawCode, "|") = 0 Then rawCode = rawCode & "|" & ccy
    MMF銘柄_範囲コード = rawCode
End Function

Private Function MMF銘柄_範囲行検索(ByVal ws As Worksheet, ByVal code As String) As Long
    Dim r As Long, last As Long
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        If MMF銘柄_選択キー(MMF銘柄_文字(ws.Cells(r, 1).Value2)) = code Then
            MMF銘柄_範囲行検索 = r
            Exit Function
        End If
    Next r
End Function

' Read-only snapshot of the existing accounting summary, never a tax determination.
Private Function MMF銘柄_一覧参考残高(ByVal ws As Worksheet) As Variant
    Dim r As Long, qty As Double, unit As Variant, v As Variant
    MMF銘柄_一覧参考残高 = Array(Empty, Empty, Empty, "未更新／確認必要")
    On Error GoTo Invalid
    If ws Is Nothing Then Exit Function
    If ws.Range("K8").HasFormula Or CStr(ws.Range("K8").Value2) <> "更新済み" Then Exit Function
    If ws.Range("F5").Value2 <> "一般口座" & vbLf & "取得単価（円）" Then Exit Function
    r = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If r < 6 Then Exit Function
    Call MMF銘柄_値入力を確認(ws.Cells(r, 1).Resize(1, 8))
    If Not IsEmpty(ws.Cells(r, 2).Value2) Then Exit Function
    v = ws.Cells(r, 1).Value2
    If Not IsNumeric(v) Then Exit Function
    If CDbl(v) < 61# Or CDbl(v) > 2958465# Or CDbl(v) <> Fix(CDbl(v)) Then Exit Function
    If Not IsNumeric(ws.Cells(r, 5).Value2) Then Exit Function
    qty = CDbl(ws.Cells(r, 5).Value2)
    If qty < 0# Then Exit Function
    unit = ws.Cells(r, 6).Value2
    If qty = 0# Then
        If Len(CStr(unit)) <> 0 Then Exit Function
        unit = Empty
    Else
        If Not IsNumeric(unit) Then Exit Function
        If CDbl(unit) < 0# Then Exit Function
        unit = CDbl(unit)
    End If
    MMF銘柄_一覧参考残高 = Array(CDbl(v), qty, unit, "台帳参考・税務未確定")
Invalid:
End Function

Private Function MMF銘柄_税務一覧最終値(ByVal periods As Collection, ByVal profile As String, _
        Optional ByVal fundQuote As Long = 0, Optional ByVal fundDecimals As Long = -1) As Variant
    Dim rec As Variant, unit As Variant
    If periods.Count = 0 Then Err.Raise vbObjectError + 610, , "一般口座の基準日を確認できません。"
    rec = periods(periods.Count)
    unit = MMF銘柄_年次一般単価(CDbl(rec(2)), CDbl(rec(3)), profile, fundQuote, fundDecimals)
    MMF銘柄_税務一覧最終値 = Array(rec(0), rec(2), rec(3), unit, rec(1))
End Function

Private Function MMF銘柄_税務一覧再計算(ByVal code As String, ByVal label As String, ByVal ccy As String, _
        ByVal generalWs As Worksheet, ByVal profile As String, Optional ByVal fundQuote As Long = 0, _
        Optional ByVal fundDecimals As Long = -1) As Variant
    Dim history As Collection, detail As Collection, periods As Collection, dates As Object
    Dim opening As Variant, noTradeDate As Double, expectedLabel As String, expectedCcy As String
    On Error GoTo Failed
    expectedLabel = label: expectedCcy = ccy
    If generalWs Is Nothing Then Err.Raise vbObjectError + 610, , "一般口座台帳がありません。"
    If profile = "投資信託・1万口" And ccy <> "JPY" Then Err.Raise vbObjectError + 610, , "円建て投資信託のみ対応します。"
    If profile = "外貨建MMF・一般口座" And ccy = "JPY" Then Err.Raise vbObjectError + 610, , "外貨建MMFの通貨を確認してください。"
    Set history = MMF移管_商品別取得費履歴(code, label, ccy, opening, "一般口座", False)
    If expectedLabel <> label Or expectedCcy <> ccy Then Err.Raise vbObjectError + 610, , "銘柄名・通貨が不一致です。"
    Set dates = MMF銘柄_受渡日証跡(code, "一般口座")
    Set detail = MMF商品別取得費明細(history, opening, profile, "一般口座", dates, fundQuote, fundDecimals)
    If detail.Count = 0 Then noTradeDate = MMF銘柄_無取引基準日(generalWs)
    Set periods = MMF商品別年次確認(detail, noTradeDate, opening, True)
    MMF銘柄_税務一覧再計算 = MMF銘柄_税務一覧最終値(periods, profile, fundQuote, fundDecimals)
    Exit Function
Failed:
    MMF銘柄_税務一覧再計算 = Array(Empty, Empty, Empty, Empty, "再計算不可：" & Err.Description)
End Function

Public Sub MMF銘柄_全銘柄税務単価一覧()
    Call MMF銘柄_取得単価一覧本体(True)
End Sub

Public Sub MMF銘柄_全銘柄取得単価一覧()
    Call MMF銘柄_取得単価一覧本体(False)
End Sub

Private Function MMF銘柄_税務設定キー(ByVal code As String, ByVal label As String, ByVal ccy As String) As String
    If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then _
        Err.Raise vbObjectError + 610, , "税務設定の銘柄識別情報が不正です。"
    MMF銘柄_税務設定キー = MMF銘柄_差分署名(Array(code, label, ccy))
End Function

Private Function MMF銘柄_税務設定有効(ByVal ccy As String, ByVal profile As String, ByVal quote As Variant, ByVal decimals As Variant) As Boolean
    If Not IsNumeric(quote) Or Not IsNumeric(decimals) Then Exit Function
    If VarType(quote) = vbString Or VarType(decimals) = vbString Then Exit Function
    Select Case profile
        Case "株式", "投資信託・1万口"
            If profile = "投資信託・1万口" And ccy <> "JPY" Then Exit Function
            MMF銘柄_税務設定有効 = (CDbl(quote) = 0# And CDbl(decimals) = -1#)
        Case "外貨建MMF・一般口座"
            If ccy = "JPY" Then Exit Function
            If CDbl(quote) <> 1# And CDbl(quote) <> 100# And CDbl(quote) <> 10000# Then Exit Function
            MMF銘柄_税務設定有効 = (CDbl(decimals) >= 0# And CDbl(decimals) <= 4# And CDbl(decimals) = Fix(CDbl(decimals)))
    End Select
End Function

Private Function MMF銘柄_税務設定読込(ByVal ws As Worksheet) As Object
    Dim settings As Object, last As Long, r As Long, c As Long, rec As Variant, key As String, headers As Variant
    Set settings = CreateObject("Scripting.Dictionary")
    settings.CompareMode = vbBinaryCompare
    If Not ws Is Nothing Then
        If Not ws.ProtectContents Then GoTo Invalid
        Call MMF銘柄_値入力を確認(ws.UsedRange)
        If CStr(ws.Range("A1").Value2) <> "一般口座商品設定 v1（検証用）" Then GoTo Invalid
        headers = Array("銘柄コード", "銘柄名", "通貨", "商品区分", "基準口数", "切上げ桁数")
        For c = 1 To 6
            If CStr(ws.Cells(4, c).Value2) <> headers(c - 1) Then GoTo Invalid
        Next c
        last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        For c = 2 To 6
            If ws.Cells(ws.Rows.Count, c).End(xlUp).Row > last Then GoTo Invalid
        Next c
        If last > 10004 Then GoTo Invalid
        For r = 5 To last
            rec = Array(MMF銘柄_文字(ws.Cells(r, 1).Value2), MMF銘柄_文字(ws.Cells(r, 2).Value2), _
                MMF銘柄_文字(ws.Cells(r, 3).Value2), MMF銘柄_文字(ws.Cells(r, 4).Value2), ws.Cells(r, 5).Value2, ws.Cells(r, 6).Value2)
            key = MMF銘柄_税務設定キー(CStr(rec(0)), CStr(rec(1)), CStr(rec(2)))
            If settings.Exists(key) Then GoTo Invalid
            If Not MMF銘柄_税務設定有効(CStr(rec(2)), CStr(rec(3)), rec(4), rec(5)) Then GoTo Invalid
            settings.Add key, rec
        Next r
    End If
    Set MMF銘柄_税務設定読込 = settings
    Exit Function
Invalid:
    Err.Raise vbObjectError + 610, , "保存済み商品設定が不正です。上書きせず処理を中止します。"
End Function

Private Sub MMF銘柄_税務設定保存(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal settings As Object)
    Dim old As Object, key As Variant, rec As Variant, data() As Variant, r As Long, n As Long, oldCount As Long
    Dim created As Boolean, oldAlerts As Boolean, message As String, backup As Variant
    If wb.ReadOnly Or wb.ProtectStructure Then Err.Raise vbObjectError + 610, , "商品設定を保存できないブックです。"
    Set old = MMF銘柄_税務設定読込(ws)
    oldCount = old.Count
    n = CLng(Application.Max(1, oldCount, settings.Count))
    If n > 10000 Then Err.Raise vbObjectError + 610, , "商品設定の件数が上限を超えています。"
    ReDim data(1 To n, 1 To 6)
    For Each key In settings.Keys
        rec = settings(key): r = r + 1
        If Not MMF銘柄_税務設定有効(CStr(rec(2)), CStr(rec(3)), rec(4), rec(5)) Then Err.Raise vbObjectError + 610, , "商品設定の値が不正です。"
        data(r, 1) = "'" & CStr(rec(0)): data(r, 2) = "'" & CStr(rec(1))
        data(r, 3) = "'" & CStr(rec(2)): data(r, 4) = "'" & CStr(rec(3))
        data(r, 5) = rec(4): data(r, 6) = rec(5)
    Next key
    oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        created = True
        ws.Name = "一般口座商品設定"
        ws.Range("A1").Value2 = "一般口座商品設定 v1（検証用）"
        ws.Range("A2").Value2 = "計算条件のみ保存。取得費・原本・申告可否は毎回再確認。"
        ws.Range("A4:F4").Value = Array("銘柄コード", "銘柄名", "通貨", "商品区分", "基準口数", "切上げ桁数")
        ws.Range("A4:F4").Interior.Color = RGB(31, 70, 95): ws.Range("A4:F4").Font.Color = vbWhite
        ws.Columns("A").ColumnWidth = 24: ws.Columns("B").ColumnWidth = 45
        ws.Columns("C:F").ColumnWidth = 22
    Else
        backup = ws.Range("A5").Resize(n, 6).Value2
        ws.Unprotect Password:="1234"
    End If
    ws.Range("A5").Resize(n, 6).Value2 = data
    ws.Protect Password:="1234"
    Set old = MMF銘柄_税務設定読込(ws)
    If old.Count <> settings.Count Then Err.Raise vbObjectError + 610, , "保存件数が一致しません。"
    For Each key In settings.Keys
        If Not old.Exists(key) Then Err.Raise vbObjectError + 610, , "保存銘柄が一致しません。"
        rec = old(key)
        If MMF銘柄_差分署名(rec) <> MMF銘柄_差分署名(settings(key)) Then Err.Raise vbObjectError + 610, , "保存条件が一致しません。"
    Next key
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If created Then
        Application.DisplayAlerts = False
        ws.Delete
    ElseIf Not ws Is Nothing Then
        ws.Unprotect Password:="1234"
        If IsArray(backup) Then ws.Range("A5").Resize(n, 6).Value2 = backup
        ws.Protect Password:="1234"
    End If
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    Err.Raise vbObjectError + 610, , "商品設定保存を中止：" & message
End Sub

Private Sub MMF銘柄_取得単価一覧本体(ByVal taxMode As Boolean)
    Dim scopeWs As Worksheet, ix As Worksheet, src As Worksheet, report As Workbook, ws As Worksheet, summaryWs As Worksheet
    Dim last As Long, r As Long, hit As Long, code As String, status As String, label As String, ccy As String
    Dim hasScope As Boolean, data() As Variant, v As Variant, message As String
    Dim reportWidth As Long, choice As Variant, profile As String, generalWs As Worksheet, tax As Variant
    Dim fundQuote As Long, fundDecimals As Long, fundInput As Variant
    Dim settings As Object, settingWs As Worksheet, settingKey As String, saved As Variant
    Dim reuse As Boolean, reuseChoice As VbMsgBoxResult, changed As Boolean
    If mBusy Then Exit Sub
    reportWidth = IIf(taxMode, 14, 8)
    If taxMode Then
        If MsgBox("銘柄ごとに資料で確認した商品区分を指定します。期首取得費・費用・為替・同日順を確認済みの銘柄のみ指定してください。" & vbCrLf & _
            "受渡日証跡の照合が必要です。債券・分割混在は対象外。外貨建MMFは整数口数・指定条件による検証用です。", _
            vbYesNo + vbDefaultButton2 + vbQuestion, "一般口座税務単価の一括検証") <> vbYes Then Exit Sub
    End If
    On Error GoTo Failed
    If taxMode Then
        Set settingWs = MMF銘柄_シート("一般口座商品設定")
        Set settings = MMF銘柄_税務設定読込(settingWs)
        If settings.Count > 0 Then
            reuseChoice = MsgBox("保存済みの商品設定を再利用しますか？" & vbCrLf & _
                "はい：一致する銘柄のみ再利用　いいえ：今回の対象銘柄を設定し直す", vbYesNoCancel + vbDefaultButton1 + vbQuestion)
            If reuseChoice = vbCancel Then Exit Sub
            reuse = (reuseChoice = vbYes)
        End If
    End If
    Set ix = MMF銘柄_一覧取得()
    Set scopeWs = MMF銘柄_シート("原本取込範囲")
    hasScope = Not scopeWs Is Nothing
    If hasScope Then
        If CStr(scopeWs.Range("A1").Value2) <> "全銘柄原本の取込範囲（残高照合済み・取得費未確定）" Then _
            Err.Raise vbObjectError + 967, , "原本取込範囲の形式が異なります。"
        Set src = scopeWs
    Else
        Set src = ix
    End If
    If src Is Nothing Then GoTo NoRows
    last = src.Cells(src.Rows.Count, "A").End(xlUp).Row
    If last < 5 Then GoTo NoRows
    If last - 4 > 10000 Then Err.Raise vbObjectError + 967, , "一覧の行数が上限を超えています。"
    ReDim data(1 To last - 4, 1 To reportWidth)
    For r = 5 To last
        Set summaryWs = Nothing
        If hasScope Then
            Call MMF銘柄_値入力を確認(src.Cells(r, 1).Resize(1, 9))
            ccy = MMF銘柄_文字(src.Cells(r, 5).Value2)
            status = MMF銘柄_文字(src.Cells(r, 8).Value2)
        Else
            Call MMF銘柄_値入力を確認(src.Cells(r, 1).Resize(1, 6))
            ccy = MMF銘柄_文字(src.Cells(r, 3).Value2)
            status = "取込対象"
        End If
        code = MMF銘柄_範囲コード(MMF銘柄_文字(src.Cells(r, 1).Value2), ccy)
        label = MMF銘柄_文字(src.Cells(r, 2).Value2)
        data(r - 4, 1) = "'" & code: data(r - 4, 2) = "'" & label: data(r - 4, 3) = "'" & ccy
        data(r - 4, 4) = "'" & status
        data(r - 4, 8) = "個別資料確認／申告用未確定"
        If taxMode Then data(r - 4, 14) = "対象外／未計算"
        If status = "取込対象" Then
            hit = 0
            If Not ix Is Nothing Then hit = MMF銘柄_範囲行検索(ix, code)
            If hit > 0 Then
                Call MMF銘柄_値入力を確認(ix.Cells(hit, 1).Resize(1, 6))
                Set summaryWs = MMF銘柄_シート(CStr(ix.Cells(hit, 6).Value2))
                If Not summaryWs Is Nothing Then
                    If Not MMF銘柄_まとめ対象(summaryWs) Then Set summaryWs = Nothing
                End If
                v = MMF銘柄_一覧参考残高(summaryWs)
                data(r - 4, 5) = v(0): data(r - 4, 6) = v(1): data(r - 4, 7) = v(2)
                data(r - 4, 8) = v(3)
                If taxMode Then
                    settingKey = MMF銘柄_税務設定キー(code, label, ccy)
                    profile = "": fundQuote = 0: fundDecimals = -1
                    If reuse And settings.Exists(settingKey) Then
                        saved = settings(settingKey)
                        profile = CStr(saved(3)): fundQuote = CLng(saved(4)): fundDecimals = CLng(saved(5))
                    Else
                    choice = Application.InputBox(label & "（" & code & "）" & vbCrLf & _
                        "1：1株単位の国内・外国株式　2：円建て投資信託（1万口・元本払戻なし）" & vbCrLf & _
                        "3：外貨建MMF（整数口数・基準口数と端数条件を確認）" & vbCrLf & _
                        "0：未確認・その他商品（計算しない）　取消：一覧作成を中止", "一般口座の商品区分", 0, Type:=1)
                    If VarType(choice) = vbBoolean Then Exit Sub
                    profile = "": fundQuote = 0: fundDecimals = -1
                    Select Case CDbl(choice)
                        Case 1#: profile = "株式"
                        Case 2#: profile = "投資信託・1万口"
                        Case 3#
                            fundInput = Application.InputBox("確認済み基準口数（1・100・10000）を入力してください。", "外貨建MMF・一般口座", Type:=1)
                            If VarType(fundInput) = vbBoolean Then Exit Sub
                            If CDbl(fundInput) <> 1# And CDbl(fundInput) <> 100# And CDbl(fundInput) <> 10000# Then
                                data(r - 4, 14) = "基準口数不正"
                            Else
                                fundQuote = CLng(fundInput)
                                fundInput = Application.InputBox("確認済み円貨取得単価の切上げ桁数（整数円は0、小数1～4）を入力してください。", "外貨建MMF・端数条件", Type:=1)
                                If VarType(fundInput) = vbBoolean Then Exit Sub
                                If CDbl(fundInput) < 0# Or CDbl(fundInput) > 4# Or CDbl(fundInput) <> Fix(CDbl(fundInput)) Then
                                    data(r - 4, 14) = "端数条件不正"
                                Else
                                    fundDecimals = CLng(fundInput)
                                    profile = "外貨建MMF・一般口座"
                                End If
                            End If
                        Case 0#: data(r - 4, 14) = "商品区分未確認"
                        Case Else: data(r - 4, 14) = "商品区分入力不正"
                    End Select
                    If settings.Exists(settingKey) Then settings.Remove settingKey: changed = True
                    If profile <> "" Then
                        If MMF銘柄_税務設定有効(ccy, profile, fundQuote, fundDecimals) Then
                            settings.Add settingKey, Array(code, label, ccy, profile, fundQuote, fundDecimals)
                            changed = True
                        Else
                            profile = ""
                            data(r - 4, 14) = "商品区分と通貨・端数条件が不一致"
                        End If
                    End If
                    End If
                    If profile <> "" Then
                        Set generalWs = MMF銘柄_シート(CStr(ix.Cells(hit, 4).Value2))
                        tax = MMF銘柄_税務一覧再計算(MMF銘柄_文字(ix.Cells(hit, 1).Value2), label, ccy, generalWs, profile, fundQuote, fundDecimals)
                        data(r - 4, 9) = profile
                        If profile = "外貨建MMF・一般口座" Then data(r - 4, 9) = profile & "／" & fundQuote & "口・小数" & fundDecimals & "桁切上げ"
                        data(r - 4, 10) = tax(0): data(r - 4, 11) = tax(1)
                        data(r - 4, 12) = tax(2): data(r - 4, 13) = tax(3)
                        data(r - 4, 14) = "'" & CStr(tax(4))
                    End If
                End If
            Else
                data(r - 4, 8) = "期首確認／計算未実行"
            End If
        ElseIf status = "NISA参考取込" Then
            data(r - 4, 8) = "NISA：課税口座集計外"
        ElseIf MMF銘柄_範囲参照先(status) <> "" Then
            data(r - 4, 8) = "独立試算：申告用に未連携"
        ElseIf hasScope Then
            data(r - 4, 8) = "'" & MMF銘柄_文字(src.Cells(r, 9).Value2)
        End If
    Next r
    Set report = Workbooks.Add(xlWBATWorksheet)
    Set ws = report.Worksheets(1)
    With ws
        .Name = "一般口座取得単価一覧"
        .Range("A1:H1").Merge
        .Range("A1").Value2 = "全銘柄・一般口座取得単価一覧（台帳参考・申告資料不可）"
        .Range("A2:H2").Merge
        .Range("A2").Value2 = "既存まとめ表の最終残高行を表示。表示日が原本収録末日や実際の年末残高を保証するものではありません。"
        .Range("A3:H3").Merge
        .Range("A3").Value2 = "商品別税務単価とは別の未丸め台帳単価です。未更新・独立試算・NISAは数値を表示しません。"
        .Range("A2:H3").WrapText = True
        .Rows("2:3").RowHeight = 29
        .Range("A4:H4").Value = Array("銘柄コード", "銘柄名", "通貨", "取込状態", "台帳表示日", "一般残高数量", "一般台帳単価（円・未丸め）", "確認状態")
        If taxMode Then
            .Range("A1:H1").UnMerge: .Range("A1:N1").Merge
            .Range("A1").Value2 = "全銘柄・一般口座税務取得単価（検証用・申告資料不可）"
            .Range("I4:N4").Value = Array("確認商品区分", "税務試算基準日", "一般残高数量", "一般円貨取得費", "一般取得単価（円／指定単位）", "税務試算状態")
            .Range("I4:N4").Interior.Color = RGB(31, 70, 95)
            .Range("I4:N4").Font.Color = vbWhite: .Range("I4:N4").WrapText = True
            .Columns("I:M").ColumnWidth = 18: .Columns("N").ColumnWidth = 40
            .Range("J5:J" & last).NumberFormat = "yyyy/mm/dd"
            .Range("K5:M" & last).NumberFormat = "#,##0.####"
            .Range("I2:N2").Merge: .Range("I2").Value2 = "右欄は受渡日証跡に基づき一般口座履歴を再計算した検証値。"
            .Range("I3:N3").Merge: .Range("I3").Value2 = "対象期間の末日とは限りません。商品区分欄の基準単位・端数条件を参照。"
            .Range("I2:N3").WrapText = True
        End If
        .Range("A5").Resize(last - 4, reportWidth).Value2 = data
        .Range("A4:H4").Interior.Color = RGB(31, 70, 95)
        .Range("A4:H4").Font.Color = vbWhite
        .Range("A4:H4").WrapText = True
        .Rows(4).RowHeight = 32
        .Columns("A").ColumnWidth = 18: .Columns("B").ColumnWidth = 32
        .Columns("C").ColumnWidth = 9: .Columns("D:G").ColumnWidth = 17
        .Columns("H").ColumnWidth = 36
        .Range("E5:E" & last).NumberFormat = "yyyy/mm/dd"
        .Range("F5:G" & last).NumberFormat = "#,##0.#########"
        .Range("A4").Resize(last - 3, reportWidth).AutoFilter
        .Protect Password:="1234", AllowFiltering:=True
    End With
    With ws.PageSetup
        .PrintArea = "$A$1:$" & IIf(taxMode, "N", "H") & "$" & last
        .PrintTitleRows = "$1:$4"
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHeader = "台帳参考・申告資料不可"
    End With
    If taxMode And changed Then
        If MsgBox("今回の銘柄別商品設定を元のVBAブックに保存しますか？" & vbCrLf & _
            "はいの場合は、次回も使えるように元ブックを通常の保存操作で保存してください。", vbYesNo + vbDefaultButton2 + vbQuestion) = vbYes Then
            On Error GoTo SaveFailed
            Call MMF銘柄_税務設定保存(ThisWorkbook, settingWs, settings)
            ws.Activate
        End If
    End If
    Exit Sub
SaveFailed:
    MsgBox "一覧は作成済みですが、商品設定は保存できませんでした：" & Err.Description, vbExclamation
    Exit Sub
NoRows:
    MsgBox "先に取引台帳を取り込んでください。", vbInformation
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If Not report Is Nothing Then report.Close SaveChanges:=False
    MsgBox "一覧の作成を中止しました：" & message, vbExclamation
End Sub

Public Sub MMF銘柄_全銘柄管理表示()
    Dim ws As Worksheet
    Set ws = MMF銘柄_シート("原本取込範囲")
    If ws Is Nothing Then
        Call MMF銘柄_一覧表示
        Exit Sub
    End If
    If CStr(ws.Range("A1").Value2) <> "全銘柄原本の取込範囲（残高照合済み・取得費未確定）" Then
        MsgBox "原本取込範囲の形式が異なります。", vbExclamation
        Exit Sub
    End If
    ws.Visible = xlSheetVisible
    ws.Activate
End Sub

Public Sub MMF銘柄_管理行を開く()
    Dim scopeWs As Worksheet, target As Worksheet, ix As Worksheet, opening As Worksheet
    Dim code As String, targetName As String, r As Long, hit As Long, status As String
    On Error GoTo Failed
    If mBusy Then Exit Sub
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    Set scopeWs = MMF銘柄_シート("原本取込範囲")
    If scopeWs Is Nothing Then Exit Sub
    If Not (ActiveSheet Is scopeWs) Then Exit Sub
    If CStr(scopeWs.Range("A1").Value2) <> "全銘柄原本の取込範囲（残高照合済み・取得費未確定）" Then GoTo Invalid
    If TypeName(Selection) <> "Range" Then GoTo Invalid
    If Selection.Areas.Count <> 1 Or Selection.Rows.Count <> 1 Then GoTo Invalid
    r = Selection.Row
    If r < 5 Or r > scopeWs.Cells(scopeWs.Rows.Count, "A").End(xlUp).Row Then GoTo Invalid
    If scopeWs.Rows(r).Hidden Then GoTo Invalid
    Call MMF銘柄_値入力を確認(scopeWs.Range("A" & r & ":I" & r))
    status = MMF銘柄_文字(scopeWs.Cells(r, 8).Value2)
    targetName = MMF銘柄_範囲参照先(status)
    If targetName = "" Then
        MsgBox "選択銘柄は対象外または未対応です。" & vbCrLf & MMF銘柄_文字(scopeWs.Cells(r, 9).Value2), vbInformation
        Exit Sub
    End If
    code = MMF銘柄_範囲コード(MMF銘柄_文字(scopeWs.Cells(r, 1).Value2), MMF銘柄_文字(scopeWs.Cells(r, 5).Value2))
    If targetName = INDEX_NAME Then
        Set ix = MMF銘柄_一覧取得()
        If Not ix Is Nothing Then
            hit = MMF銘柄_範囲行検索(ix, code)
            If hit > 0 Then
                If ix.Cells(hit, 2).Hyperlinks.Count <> 1 Then GoTo Invalid
                Call MMF銘柄_リンク処理(ix, ix.Cells(hit, 2).Hyperlinks(1))
                Exit Sub
            End If
        End If
        Set opening = MMF銘柄_シート(OPENING_SHEET)
        If opening Is Nothing Then GoTo Invalid
        Set target = opening
    Else
        Set target = MMF銘柄_シート(targetName)
    End If
    If target Is Nothing Then GoTo Invalid
    hit = MMF銘柄_範囲行検索(target, code)
    If hit = 0 Then GoTo Invalid
    target.Visible = xlSheetVisible
    target.Activate
    Application.Goto target.Cells(hit, 1), True
    Exit Sub
Invalid:
    MsgBox "対象の1行を選択してください。銘柄の参照先が存在しない場合は取込状態を確認してください。", vbExclamation
    Exit Sub
Failed:
    MsgBox "銘柄の表示を中止しました：" & Err.Description, vbExclamation
End Sub

Private Sub MMF銘柄_管理画面設定(ByVal ws As Worksheet)
    Dim last As Long, r As Long, status As String, dest As String
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    ws.Range("J4").Value2 = "詳細参照先"
    For r = 5 To last
        status = MMF銘柄_文字(ws.Cells(r, 8).Value2)
        dest = MMF銘柄_範囲参照先(status)
        If dest = INDEX_NAME Then
            ws.Cells(r, 10).Value2 = "期首確認 → 口座別台帳"
        ElseIf dest <> "" Then
            ws.Cells(r, 10).Value2 = dest
        Else
            ws.Cells(r, 10).Value2 = "対象外／未対応"
        End If
    Next r
    ws.Range("J4").Interior.Color = RGB(31, 70, 95): ws.Range("J4").Font.Color = vbWhite
    ws.Columns("J").ColumnWidth = 28
    ws.Range("J1:L1").Merge
    ws.Range("J1").Value2 = "対象行を選んで詳細を開く"
    ws.Rows(2).RowHeight = 32
    Call MMF銘柄_確認ボタン(ws, "MMF_ScopeOpen", ws.Range("J2:L2"), "選択銘柄の詳細", "MMF銘柄_管理行を開く")
    Call MMF銘柄_確認ボタン(ws, "MMF_ScopeMenu", ws.Range("J3:L3"), "操作メニュー", "MMF銘柄_操作メニュー表示")
    ws.Rows(3).RowHeight = 32
End Sub

Public Sub MMF銘柄_一覧表示()
    Dim ix As Worksheet
    Set ix = MMF銘柄_一覧取得()
    If Not ix Is Nothing Then ix.Activate
End Sub

Public Sub MMF銘柄_操作メニュー表示()
    Dim menu As Worksheet, title As Variant
    If ThisWorkbook.ProtectStructure Or ThisWorkbook.ReadOnly Then Exit Sub
    On Error GoTo Failed
    Set menu = MMF銘柄_シート(START_NAME)
    If menu Is Nothing Then
        Set menu = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        menu.Name = START_NAME
        With menu
            .Columns("A").ColumnWidth = 3
            .Columns("B:E").ColumnWidth = 8
            .Columns("F").ColumnWidth = 3
            .Columns("G:J").ColumnWidth = 8
            .Rows("4:7").RowHeight = 34
            .Range("B1").Value2 = START_TITLE
            .Range("B1").Font.Size = 18
            .Range("B1").Font.Bold = True
            .Range("B2").Value2 = "初回は「取引台帳を取込」。既存銘柄の明細・まとめ・移管は「銘柄一覧」を開きます。"
            .Range("B2:J2").Merge
            .Range("B2:J2").WrapText = True
            .Rows(2).RowHeight = 32
        End With
    Else
        title = menu.Range("B1").Value2
        If IsError(title) Then GoTo Failed
        If CStr(title) <> START_TITLE Or menu.Range("B1").HasFormula Then GoTo Failed
    End If
    Call MMF銘柄_確認ボタン(menu, "MMF_StartImport", menu.Range("B4:E4"), "取引台帳を取込", "MMF銘柄_一括取込")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartIndex", menu.Range("G4:J4"), "銘柄一覧", "MMF銘柄_一覧表示")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartReview", menu.Range("B5:E5"), "取込確認", "MMF銘柄_確認表示")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartOpening", menu.Range("G5:J5"), "期首残高確認", "MMF銘柄_期首表示")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartCheck", menu.Range("B6:E6"), "全銘柄を計算", "MMF銘柄_開始残高から計算")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartCarry", menu.Range("G6:J6"), "翌年繰越候補", "MMF銘柄_繰越候補")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartCurrent", menu.Range("B7:E7"), "同一年の更新原本", "MMF銘柄_年内差分候補")
    If MMF銘柄_シート("移管統合保存試験") Is Nothing Then
        Call MMF銘柄_確認ボタン(menu, "MMF_StartNext", menu.Range("G7:J7"), "翌年分のみ取込候補", "MMF銘柄_翌年差分候補")
    Else
        menu.Rows("8:10").RowHeight = 34
        Call MMF銘柄_確認ボタン(menu, "MMF_StartTransferValidate", menu.Range("B8:E8"), "統合口座台帳を開く", "MMF移管_統合再検証")
        Call MMF銘柄_確認ボタン(menu, "MMF_StartTransferCarry", menu.Range("G8:J8"), "移管後の翌年繰越", "MMF移管_繰越候補作成")
        Call MMF銘柄_確認ボタン(menu, "MMF_StartTransferSource", menu.Range("B9:E9"), "移管後の追加原本取込", "MMF移管_追加原本取込")
        Call MMF銘柄_確認ボタン(menu, "MMF_StartNext", menu.Range("G7:J7"), "移管後の翌年原本取込", "MMF移管_翌年原本取込")
        Call MMF銘柄_確認ボタン(menu, "MMF_StartTransferRecheck", menu.Range("G9:J9"), "追加原本の再照合", "MMF移管_追加原本再照合")
        Call MMF銘柄_確認ボタン(menu, "MMF_StartTransferInput", menu.Range("B10:E10"), "移管後の追加入力", "MMF移管_追加入力作成")
    End If
    menu.Rows(12).RowHeight = 34
    Call MMF銘柄_確認ボタン(menu, "MMF_StartAnnualAdd", menu.Range("B12:E12"), "取引の追加取込", "MMF銘柄_追加取込案内")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartAllSecurities", menu.Range("G12:J12"), "全銘柄の取込状況", "MMF銘柄_全銘柄管理表示")
    menu.Rows(13).RowHeight = 34
    Call MMF銘柄_確認ボタン(menu, "MMF_StartGeneralUnits", menu.Range("B13:J13"), "全銘柄の一般口座取得単価一覧（参考）", "MMF銘柄_全銘柄取得単価一覧")
    menu.Rows(14).RowHeight = 34
    Call MMF銘柄_確認ボタン(menu, "MMF_StartTaxUnits", menu.Range("B14:J14"), "一般口座税務取得単価の一括検証", "MMF銘柄_全銘柄税務単価一覧")
    menu.Rows(15).RowHeight = 34
    Call MMF銘柄_確認ボタン(menu, "MMF_StartScopedCompare", menu.Range("B15:J15"), "限定取込・更新原本の比較（未反映）", "MMF銘柄_限定追加比較")
    menu.Rows(16).RowHeight = 34
    Call MMF銘柄_確認ボタン(menu, "MMF_StartScopedTrial", menu.Range("B16:J16"), "限定取込・追加取得費試算（未反映）", "MMF銘柄_限定追加試算表示")
    menu.Rows(17).RowHeight = 34
    Call MMF銘柄_確認ボタン(menu, "MMF_StartScopedCopy", menu.Range("B17:J17"), "限定取込・追加反映複製試験（申告不可）", "MMF銘柄_限定追加複製試験")
    Call MMF銘柄_確認ボタン(menu, "MMF_StartAdvanced", menu.Range("G6:J6"), "詳細機能", "MMF銘柄_詳細メニュー")
    Call MMF銘柄_開始詳細表示(menu, False)
    menu.Visible = xlSheetVisible
    menu.Activate
    Exit Sub
Failed:
    Call MMF銘柄_一覧表示
    MsgBox "操作メニューを開けませんでした。「銘柄一覧」のボタンを使用してください。", vbExclamation
End Sub

Public Sub MMF銘柄_詳細メニュー()
    Dim ws As Worksheet
    Set ws = MMF銘柄_シート(START_NAME)
    If ws Is Nothing Then Exit Sub
    Call MMF銘柄_開始詳細表示(ws, ws.Shapes("MMF_StartCurrent").Visible = msoFalse)
End Sub

Private Sub MMF銘柄_開始詳細表示(ByVal ws As Worksheet, ByVal expanded As Boolean)
    Dim sh As Shape
    For Each sh In ws.Shapes
        Select Case sh.Name
            Case "MMF_StartReview", "MMF_StartCurrent", "MMF_StartNext", "MMF_StartTransferValidate", _
                 "MMF_StartTransferCarry", "MMF_StartTransferSource", "MMF_StartTransferRecheck", "MMF_StartTransferInput"
                If expanded Then sh.Visible = msoTrue Else sh.Visible = msoFalse
        End Select
    Next sh
    ' Keep the carry button in the advanced row, away from the toggle.
    With ws.Shapes("MMF_StartCarry")
        .Left = ws.Range("B11:E11").Left
        .Top = ws.Range("B11:E11").Top
        If expanded Then .Visible = msoTrue Else .Visible = msoFalse
    End With
    ws.Rows(11).RowHeight = 34
    If expanded Then
        ws.Shapes("MMF_StartAdvanced").TextFrame.Characters.Text = "詳細を閉じる"
    Else
        ws.Shapes("MMF_StartAdvanced").TextFrame.Characters.Text = "詳細機能"
    End If
End Sub

Public Sub MMF銘柄_リンク処理(ByVal Sh As Object, ByVal Target As Hyperlink)
    Dim ix As Worksheet, r As Long, c As Long, ws As Worksheet, chosen As Worksheet, printView As Worksheet, integrated As Worksheet
    Dim generalView As Worksheet, specificView As Worksheet
    On Error GoTo Failed
    If mBusy Then Exit Sub
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    If Not (Sh Is ix) Then Exit Sub
    If Target.Range.Column <> 2 Then Exit Sub
    r = Target.Range.Row
    If r < FIRST_INDEX Or r > ix.Cells(ix.Rows.Count, "A").End(xlUp).Row Then Exit Sub
    Set integrated = MMF移管_統合まとめ表示先(MMF銘柄_文字(ix.Cells(r, 1).Value2), generalView, specificView)
    ' 3枚が存在することを先に確認し、別銘柄を混在させない。
    For c = 4 To 6
        Set ws = MMF銘柄_シート(CStr(ix.Cells(r, c).Value2))
        If ws Is Nothing Then Err.Raise vbObjectError + 962, , "銘柄の構成シートが不足しています。"
    Next c
    ix.Activate
    For Each ws In ThisWorkbook.Worksheets
        If MMF銘柄_登録行(ws) > 0 Or MMF移管_統合表示タブ(ws) Then ws.Visible = xlSheetHidden
    Next ws
    For c = 4 To 6
        Set ws = MMF銘柄_シート(CStr(ix.Cells(r, c).Value2))
        If integrated Is Nothing Or (c < 6 And generalView Is Nothing) Then ws.Visible = xlSheetVisible
        If c = 5 Then Set chosen = ws
    Next c
    Set printView = MMF銘柄_シート("A4縦印刷")
    If Not printView Is Nothing Then printView.Visible = xlSheetHidden
    If Not generalView Is Nothing Then
        generalView.Visible = xlSheetVisible
        specificView.Visible = xlSheetVisible
    End If
    If Not integrated Is Nothing Then
        integrated.Visible = xlSheetVisible
        Set chosen = integrated
    End If
    chosen.Activate
    Call MMF印刷_ボタン設置
    Call MMF操作_ボタン設置
    Exit Sub
Failed:
    MsgBox "銘柄の表示を中止しました：" & Err.Description, vbExclamation
End Sub

Private Sub MMF銘柄_値入力を確認(ByVal source As Range)
    Dim hasFormula As Variant
    hasFormula = source.HasFormula
    ' HasFormulaは、値と数式が混在する範囲に対してNullを返す。
    If Not IsNull(hasFormula) Then
        If Not CBool(hasFormula) Then Exit Sub
    End If
    Err.Raise vbObjectError + 963, , FORMULA_INPUT_MESSAGE & " " & _
              source.Worksheet.Name & "!" & source.Address(False, False)
End Sub

Private Function MMF銘柄_文字(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Then Err.Raise vbObjectError + 963, , "連携表にExcelエラーがあります。"
    MMF銘柄_文字 = Trim$(CStr(v))
End Function

Private Function MMF銘柄_数値(ByVal v As Variant) As Double
    If MMF銘柄_文字(v) = "" Then Exit Function
    If Not IsNumeric(v) Then Err.Raise vbObjectError + 964, , "数値欄に文字があります。"
    MMF銘柄_数値 = CDbl(v)
    If MMF銘柄_数値 < 0 Then Err.Raise vbObjectError + 964, , "負の入力値は未対応です。"
End Function

' Excel can insert a copy before hidden tail sheets. Identify the single
' new worksheet by its absence from the pre-copy roster, not by index/ActiveSheet.
Private Function MMF銘柄_複製新規特定(ByVal sourceWs As Worksheet) As Worksheet
    Dim before As Object, sh As Worksheet, anchor As Worksheet, found As Worksheet, prior As Worksheet
    Dim n As Long, added As Long, savedError As Long, savedVisibility As XlSheetVisibility
    Dim oldEvents As Boolean, captured As Boolean, restoreFailed As Boolean
    Dim copyStarted As Boolean, oldAlerts As Boolean, stage As String
    If sourceWs Is Nothing Then Err.Raise vbObjectError + 977, , "複製元がありません。"
    If Not (sourceWs.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 977, , "複製元のブックが不正です。"
    Set before = CreateObject("Scripting.Dictionary")
    before.CompareMode = vbTextCompare
    For Each sh In ThisWorkbook.Worksheets
        before.Add sh.Name, sh
        If sh.Visible = xlSheetVisible Then Set anchor = sh
    Next sh
    n = before.Count
    If anchor Is Nothing Then Err.Raise vbObjectError + 977, , "複製先の表示シートがありません。"
    stage = "copy"
    savedVisibility = sourceWs.Visible: oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    captured = True
    On Error GoTo Failed
    Application.EnableEvents = False
    ' Copy a visible source before a visible anchor. Excel may otherwise
    ' silently change the insertion point or fail to copy a hidden source.
    If savedVisibility <> xlSheetVisible Then sourceWs.Visible = xlSheetVisible
    copyStarted = True
    sourceWs.Copy Before:=anchor
    stage = "count"
    If ThisWorkbook.Worksheets.Count <> n + 1 Then Err.Raise vbObjectError + 977, , "複製後のシート数が不正です。"
    stage = "identity"
    For Each sh In ThisWorkbook.Worksheets
        If before.Exists(sh.Name) Then
            Set prior = before(sh.Name)
            If Not (prior Is sh) Then Err.Raise vbObjectError + 977, , "既存シートの識別が変化しました。"
        Else
            added = added + 1
            Set found = sh
        End If
    Next sh
    If added <> 1 Or found Is Nothing Then Err.Raise vbObjectError + 977, , "複製された新規シートを特定できません。"
    If found Is sourceWs Then Err.Raise vbObjectError + 977, , "複製元への書込は禁止です。"
    stage = "restore"
    If sourceWs.Visible <> savedVisibility Then sourceWs.Visible = savedVisibility
    If sourceWs.Visible <> savedVisibility Then Err.Raise vbObjectError + 977, , "複製元の表示状態を復元できません。"
    Application.EnableEvents = oldEvents
    Set MMF銘柄_複製新規特定 = found
    Exit Function
Failed:
    savedError = Err.Number
    On Error Resume Next
    If copyStarted Then
        Application.DisplayAlerts = False
        ' Remove only sheets that did not exist before this operation.
        For n = ThisWorkbook.Worksheets.Count To 1 Step -1
            Set sh = ThisWorkbook.Worksheets(n)
            If Not before.Exists(sh.Name) Then
                sh.Visible = xlSheetVisible
                sh.Delete
            End If
        Next n
    End If
    If captured Then
        sourceWs.Visible = savedVisibility
        If sourceWs.Visible <> savedVisibility Then restoreFailed = True
        Application.DisplayAlerts = oldAlerts
        Application.EnableEvents = oldEvents
    End If
    If ThisWorkbook.Worksheets.Count <> before.Count Then restoreFailed = True
    On Error GoTo 0
    mScopedAppendStage = "copy" & stage
    If restoreFailed Then Err.Raise vbObjectError + 977, , "複製失敗後の復元が不完全です。"
    Err.Raise savedError, , "シート複製に失敗しました。"
End Function

Private Sub MMF銘柄_作成台帳(ByVal template As Worksheet, ByVal sheetName As String, _
                              ByVal label As String, ByVal ccy As String, _
                              ByVal rows As Collection, ByVal created As Collection, ByVal opening As Variant)
    Dim ws As Worksheet, r As Long, c As Long, data() As Variant, item As Variant
    Dim lastRow As Long, col As Long, start As Variant
    Set ws = MMF銘柄_複製新規特定(template)
    created.Add ws
    ws.Name = sheetName
    If ws.ProtectContents Then ws.Unprotect Password:="1234"
    lastRow = 511
    For col = 1 To 10
        lastRow = Application.Max(lastRow, ws.Cells(ws.Rows.Count, col).End(xlUp).Row)
    Next col
    ws.Range("A12:J" & lastRow).ClearContents
    ws.Range("B3").Value2 = "'" & label
    ws.Range("F3").Value2 = ccy
    ws.Range("B4").Value2 = opening(0)
    ws.Range("D4").Value2 = opening(1)
    ws.Range("F4").Value2 = opening(2)
    ws.Range("B12:B" & Application.Max(511, 11 + rows.Count)).Validation.Delete
    ws.Range("B12:B" & Application.Max(511, 11 + rows.Count)).NumberFormat = "@"
    If rows.Count = 0 Then Exit Sub
    ReDim data(1 To rows.Count, 1 To 10)
    For r = 1 To rows.Count
        item = rows(r)
        For c = 1 To 10
            data(r, c) = item(c - 1)
        Next c
    Next r
    ' 元の数量・為替・移動平均の数式を同一行形式で再使用する。
    If rows.Count > 500 Then
        For c = 11 To 25
            ws.Range(ws.Cells(13, c), ws.Cells(11 + rows.Count, c)).FormulaR1C1 = ws.Cells(13, c).FormulaR1C1
        Next c
    End If
    ws.Range("A12").Resize(rows.Count, 10).Value2 = data
    ws.Calculate
    For r = 12 To 11 + rows.Count
        If Application.CountA(ws.Cells(r, 1).Resize(1, 10)) > 0 And MMF銘柄_文字(ws.Cells(r, "K").Value2) <> "OK" Then
            Err.Raise vbObjectError + 965, , sheetName & "!" & r & "：" & MMF銘柄_文字(ws.Cells(r, "K").Value2)
        End If
    Next r
End Sub

Public Sub MMF銘柄_一括取込()
    Call MMF銘柄_取込実行(False)
End Sub

Public Sub MMF銘柄_確認済計算()
    Call MMF銘柄_取込実行(True)
End Sub

' The normal workflow asks for one explicit confirmation, not one per row.
Public Sub MMF銘柄_開始残高から計算()
    Dim review As Worksheet, opening As Worksheet, ix As Worksheet
    Dim r As Long, c As Long, last As Long, acct As String, v As Variant
    On Error GoTo Failed
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then
        MsgBox "計算済みです。銘柄一覧から明細を開いてください。", vbInformation
        Exit Sub
    End If
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    If review Is Nothing Or opening Is Nothing Then
        MsgBox "先に取引台帳を取り込んでください。", vbInformation
        Exit Sub
    End If
    last = opening.Cells(opening.Rows.Count, "A").End(xlUp).Row
    Call MMF銘柄_値入力を確認(opening.Range("A4:K" & last))
    Call MMF銘柄_値入力を確認(review.Range("A4:W" & review.Cells(review.Rows.Count, "A").End(xlUp).Row))
    For r = 5 To last
        For c = 5 To 7
            v = opening.Cells(r, c).Value2
            If opening.Cells(r, c).HasFormula Or IsError(v) Then GoTo InvalidOpening
            If MMF銘柄_文字(v) = "" Or Not IsNumeric(v) Then GoTo InvalidOpening
            If CDbl(v) < 0# Then GoTo InvalidOpening
        Next c
    Next r
    last = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        acct = MMF銘柄_文字(review.Cells(r, 4).Value2)
        If acct <> "一般口座" And acct <> "特定口座" Then
            review.Activate
            Application.Goto review.Cells(r, 4), True
            MsgBox "口座が不明な明細だけ確認してください。必要なら口座一括設定を使用できます。", vbExclamation
            Exit Sub
        End If
    Next r
    If MsgBox("開始残高・口座区分・費用反映後の原本金額を確認し、未記録の移管等がないことを確認しましたか？" & vbCrLf & "はい：全銘柄の取得費を計算します。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    Call MMF為替_必要年取得(review)
    If last >= 5 Then review.Range("P5:P" & last).Value2 = "確認済"
    opening.Range("H5:H" & opening.Cells(opening.Rows.Count, "A").End(xlUp).Row).Value2 = "確認済"
    Call MMF銘柄_確認済計算
    Exit Sub
InvalidOpening:
    opening.Activate
    Application.Goto opening.Cells(r, c), True
    MsgBox "開始残高の数量・外貨取得費・円貨取得費を入力してください。残高がない場合は0を入力します。", vbExclamation
    Exit Sub
Failed:
    MsgBox "計算前の確認を中止しました：" & Err.Description, vbExclamation
End Sub

Private Sub MMF銘柄_原本口座変更検査(ByVal review As Worksheet, ByVal lastRow As Long)
    Dim opening As Worksheet, confirmed As Object, r As Long, code As String, evidence As String
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    If opening Is Nothing Then Exit Sub
    If MMF銘柄_文字(opening.Range("K4").Value2) <> "原本の口座別開始数量（参考）" Then Exit Sub
    Set confirmed = CreateObject("Scripting.Dictionary")
    Call MMF銘柄_値入力を確認(opening.Range("K4:K" & opening.Cells(opening.Rows.Count, "A").End(xlUp).Row))
    For r = 5 To opening.Cells(opening.Rows.Count, "A").End(xlUp).Row
        If MMF銘柄_文字(opening.Cells(r, 11).Value2) <> "" Then confirmed(MMF銘柄_文字(opening.Cells(r, 1).Value2)) = True
    Next r
    Call MMF銘柄_値入力を確認(review.Range("U4:U" & lastRow))
    For r = 5 To lastRow
        code = MMF銘柄_文字(review.Cells(r, 1).Value2)
        If confirmed.Exists(code) Then
            evidence = MMF銘柄_文字(review.Cells(r, 21).Value2)
            If evidence <> MMF銘柄_文字(review.Cells(r, 4).Value2) & "（参考）" Then
                Err.Raise vbObjectError + 968, , "原本と口座区分が不一致：取込確認 " & r & " 行"
            End If
        End If
    Next r
End Sub

Private Sub MMF銘柄_取込実行(ByVal reviewed As Boolean)
    Dim ix As Worksheet, source As Workbook, src As Worksheet, template As Worksheet
    Dim sourceView As ProtectedViewWindow
    Dim file As Variant, headers As Variant, a As Variant, item As Variant, keys As Variant
    Dim groups As Object, names As Object, currencies As Object, lastDates As Object, openings As Object
    Dim opening As Variant, headerRow As Long, staged As Boolean
    Dim openingWs As Worksheet, openingRow As Long, openingLast As Long
    Dim created As New Collection, rows As Collection, ws As Worksheet, gen As Worksheet, spec As Worksheet
    Dim r As Long, c As Long, lastRow As Long, n As Long, ixRow As Long, tradeCount As Long, writtenLast As Long
    Dim code As String, label As String, ccy As String, acct As String, kind As String, key As String
    Dim prefix As String, errorText As String, fxType As String, buy As Double, sell As Double, dt As Double
    Dim fxAmount As Double, yenAmount As Double, rate As Double, unitPrice As Double
    Dim oldEvents As Boolean, oldScreen As Boolean, oldAlerts As Boolean, oldSecurity As Long
    Dim oldVisibility As XlSheetVisibility, captured As Boolean, templateCaptured As Boolean, success As Boolean

    If mBusy Then Exit Sub
    On Error GoTo Failed
    Call MMF移管_通常処理停止
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 966, , "銘柄一覧がありません。"
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then
        Err.Raise vbObjectError + 966, , "取込済みです。既存計算を上書きしません。再取込は空の別ブックで行ってください。"
    End If
    If ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Err.Raise vbObjectError + 966, , "構成保護または1904日付システムは未対応です。"
    If Not reviewed Then
        If Not MMF銘柄_シート(REVIEW_SHEET) Is Nothing Or Not MMF銘柄_シート(OPENING_SHEET) Is Nothing Then
            Err.Raise vbObjectError + 966, , "取込確認が既にあります。確認済計算を使用してください。上書きしません。"
        End If
        If mSmokeMode Then
            If mSmokeSource = "" Then Err.Raise vbObjectError + 986, , "合成原本の指定がありません。"
            file = mSmokeSource
        Else
            file = Application.GetOpenFilename("Excel ブック (*.xlsm;*.xlsx),*.xlsm;*.xlsx", , "有価証券取引台帳を選択")
        End If
        If VarType(file) = vbBoolean Then Exit Sub
    End If
    mBusy = True
    oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts: oldSecurity = Application.AutomationSecurity
    captured = True
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Application.AutomationSecurity = 3
    headerRow = 1
    If reviewed Then
        Set src = MMF銘柄_シート(REVIEW_SHEET)
        If src Is Nothing Then Err.Raise vbObjectError + 966, , "取込確認シートがありません。"
        If CStr(src.Range("A1").Value2) <> REVIEW_TITLE Then Err.Raise vbObjectError + 966, , "取込確認の形式が異なります。"
        headerRow = 4
    Else
        If mSmokeDiagnostic Then mSmokeStage = "native_open"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Set sourceView = MMF原本_保護ビューで開く(CStr(file))
        Set source = sourceView.Workbook
        If source.Date1904 Then Err.Raise vbObjectError + 966, , "1904日付システムの元台帳は未対応です。"
        On Error Resume Next
        Set src = source.Worksheets(EXCHANGE_SHEET)
        On Error GoTo Failed
        If src Is Nothing Then
            If mSmokeDiagnostic Then mSmokeStage = "native_parse"
            If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
            Call MMF銘柄_原本取込(source, sourceView)
            staged = True
            GoTo CleanExit
        End If
    End If
    headers = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "約定日", "取引区分", "買付数量", "買付単価", _
                    "売付数量", "外貨約定額", "円貨約定額", "為替区分", "指定レート", "備考", "期首ゼロ確認", "金額確認")
    For c = 1 To 16
        If MMF銘柄_文字(src.Cells(headerRow, c).Value2) <> headers(c - 1) Then
            Err.Raise vbObjectError + 966, , "取得費連携の見出しが異なります：" & headers(c - 1)
        End If
    Next c
    lastRow = headerRow
    For c = 1 To 16
        lastRow = Application.Max(lastRow, src.Cells(src.Rows.Count, c).End(xlUp).Row)
    Next c
    If lastRow - headerRow > 100000 Or (lastRow = headerRow And Not reviewed) Then Err.Raise vbObjectError + 966, , "明細が空または上限超過です。"
    Call MMF銘柄_値入力を確認(src.Range("A" & headerRow & ":P" & lastRow))
    If reviewed Then Call MMF銘柄_原本口座変更検査(src, lastRow)
    If lastRow > headerRow Then a = src.Range("A" & headerRow + 1 & ":P" & lastRow).Value2
    Set groups = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    Set currencies = CreateObject("Scripting.Dictionary")
    Set lastDates = CreateObject("Scripting.Dictionary")
    ' 全件の構造・分類を検証するまで対象ブックのデータを書き換えない。
    If lastRow > headerRow Then
    For r = 1 To UBound(a, 1)
        code = MMF銘柄_文字(a(r, 1)): label = MMF銘柄_文字(a(r, 2))
        ccy = UCase$(MMF銘柄_文字(a(r, 3))): acct = MMF銘柄_文字(a(r, 4))
        If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 966, , "銘柄コード・名称・通貨が必要です。"
        If acct <> "一般口座" And acct <> "特定口座" Then Err.Raise vbObjectError + 966, , "未対応または不明な口座：" & acct
        If MMF銘柄_文字(a(r, 16)) <> "確認済" Then
            Err.Raise vbObjectError + 966, , "費用反映後金額の確認が必要です。"
        End If
        If Not reviewed Then
            If MMF銘柄_文字(a(r, 15)) <> "確認済" Then Err.Raise vbObjectError + 966, , "期首残高ゼロの確認が必要です。"
        End If
        If Not IsNumeric(a(r, 5)) Then Err.Raise vbObjectError + 966, , "約定日はExcel日付が必要です。"
        dt = CDbl(a(r, 5))
        If dt < 61# Or dt > 2958465# Or dt <> Fix(dt) Then Err.Raise vbObjectError + 966, , "約定日が不正です。"
        kind = MMF銘柄_文字(a(r, 6))
        buy = MMF銘柄_数値(a(r, 7)): unitPrice = MMF銘柄_数値(a(r, 8))
        sell = MMF銘柄_数値(a(r, 9)): fxAmount = MMF銘柄_数値(a(r, 10))
        yenAmount = MMF銘柄_数値(a(r, 11)): rate = MMF銘柄_数値(a(r, 13))
        Select Case kind
            Case "買", "買付", "再投資", "累投"
                If buy <= 0 Or sell <> 0 Then Err.Raise vbObjectError + 966, , "買付数量と売付数量が不整合です。"
            Case "売", "売付", "売却"
                If sell <= 0 Or buy <> 0 Or unitPrice <> 0 Then Err.Raise vbObjectError + 966, , "売付数量または単価が不整合です。"
            Case Else
                Err.Raise vbObjectError + 966, , "移管・分割等を通常売買として扱いません：" & kind
        End Select
        If fxAmount <= 0 Then Err.Raise vbObjectError + 966, , "費用反映後の外貨約定額が必要です。"
        fxType = MMF銘柄_文字(a(r, 12))
        Select Case fxType
            Case "", "TTS", "TTB", "TTM"
            Case Else: Err.Raise vbObjectError + 966, , "為替区分はTTS・TTB・TTMまたは空欄に限ります。"
        End Select
        If ccy = "JPY" Then
            If yenAmount <> fxAmount Then Err.Raise vbObjectError + 966, , "円建て取引の円貨額と外貨欄が一致しません。"
            If rate <> 0 And rate <> 1# Then Err.Raise vbObjectError + 966, , "円建て取引の指定レートは1です。"
            rate = 1#
        ElseIf yenAmount = 0 And rate = 0 Then
            Select Case fxType
                Case "TTS", "TTB", "TTM"
                Case Else: Err.Raise vbObjectError + 966, , "円貨額、指定レートまたは為替区分が必要です。"
            End Select
        End If
        If Not names.Exists(code) Then
            If names.Count >= MAX_SECURITIES Then Err.Raise vbObjectError + 966, , "銘柄数上限を超えています。"
            names.Add code, label: currencies.Add code, ccy
        ElseIf names(code) <> label Or currencies(code) <> ccy Then
            Err.Raise vbObjectError + 966, , "同一銘柄コードの名称または通貨が不一致です。"
        End If
        key = code & Chr$(30) & acct
        If Not groups.Exists(key) Then
            Set rows = New Collection
            groups.Add key, rows
            lastDates.Add key, 0#
        Else
            Set rows = groups(key)
        End If
        If dt < CDbl(lastDates(key)) Then Err.Raise vbObjectError + 966, , "同一銘柄・口座は約定日順に並べてください。"
        lastDates(key) = dt
        If rows.Count >= MAX_TRADES Then Err.Raise vbObjectError + 966, , "1口座の取引行上限を超えています。"
        item = Array(dt, kind, Empty, Empty, Empty, fxAmount, Empty, fxType, Empty, MMF銘柄_文字(a(r, 14)))
        If buy > 0 Then item(2) = buy
        If unitPrice > 0 Then item(3) = unitPrice
        If sell > 0 Then item(4) = sell
        If yenAmount > 0 Then item(6) = yenAmount
        If rate > 0 Then item(8) = rate
        ' 備考を数式として解釈させない。
        If Len(CStr(item(9))) > 0 Then item(9) = "'" & CStr(item(9))
        rows.Add item
        tradeCount = tradeCount + 1
    Next r
    End If
    If Not sourceView Is Nothing Then Set src = Nothing
    Set source = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    If reviewed Then
        ' 原本で無取引を照合済みの銘柄も、架空売買を作らず登録する。
        Set openingWs = MMF銘柄_シート(OPENING_SHEET)
        If openingWs Is Nothing Then Err.Raise vbObjectError + 966, , "期首残高確認がありません。"
        If CStr(openingWs.Range("A1").Value2) <> OPENING_TITLE Then Err.Raise vbObjectError + 966, , "期首残高確認の形式が異なります。"
        openingLast = openingWs.Cells(openingWs.Rows.Count, "A").End(xlUp).Row
        If openingLast < 6 Or openingLast > 4 + 2 * MAX_SECURITIES Then Err.Raise vbObjectError + 966, , "期首銘柄数が不正です。"
        For openingRow = 5 To openingLast
            code = MMF銘柄_文字(openingWs.Cells(openingRow, 1).Value2)
            label = MMF銘柄_文字(openingWs.Cells(openingRow, 2).Value2)
            ccy = MMF銘柄_文字(openingWs.Cells(openingRow, 3).Value2)
            If Not names.Exists(code) Then
                If MMF銘柄_無取引日(openingWs.Cells(openingRow, 10).Value2) = 0# Then Err.Raise vbObjectError + 966, , "無取引の原本残高基準日がありません。"
                If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Or names.Count >= MAX_SECURITIES Then Err.Raise vbObjectError + 966, , "無取引銘柄の情報が不正です。"
                names.Add code, label: currencies.Add code, ccy
            End If
        Next openingRow
    End If
    If mSmokeDiagnostic Then mSmokeStage = "opening_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If reviewed Then Set openings = MMF銘柄_期首読込(names, currencies)
    If mSmokeDiagnostic Then mSmokeStage = "template_check"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set template = MMF銘柄_シート("MMF取引台帳")
    If template Is Nothing Then Err.Raise vbObjectError + 966, , "計算式ひな形がありません。"
    If InStr(1, CStr(template.Range("K12").Formula), "売買数量が重複") = 0 Or _
       InStr(1, CStr(template.Range("Y12").Formula), "MMF為替_取得") = 0 Then
        Err.Raise vbObjectError + 966, , "VBAUpdater反映後にブックを開き直してください。"
    End If
    oldVisibility = template.Visible: templateCaptured = True
    template.Visible = xlSheetVisible
    keys = names.Keys
    For n = 0 To names.Count - 1
        code = CStr(keys(n)): ixRow = FIRST_INDEX + n
        prefix = "S" & Format$(n + 1, "0000") & "_"
        For c = 1 To 3
            Select Case c
                Case 1: key = prefix & "一般口座"
                Case 2: key = prefix & "特定口座"
                Case 3: key = prefix & "口座別まとめ"
            End Select
            If Not MMF銘柄_シート(key) Is Nothing Then Err.Raise vbObjectError + 966, , "既存シート名と衝突しました。"
        Next c
        writtenLast = ixRow
        ix.Range("A" & ixRow & ":F" & ixRow).NumberFormat = "@"
        ix.Cells(ixRow, 1).Value2 = "'" & code
        ix.Cells(ixRow, 2).Value2 = "'" & CStr(names(code))
        ix.Cells(ixRow, 3).Value2 = CStr(currencies(code))
        ix.Cells(ixRow, 4).Value2 = prefix & "一般口座"
        ix.Cells(ixRow, 5).Value2 = prefix & "特定口座"
        ix.Cells(ixRow, 6).Value2 = prefix & "口座別まとめ"
        For c = 4 To 5
            acct = IIf(c = 4, "一般口座", "特定口座")
            key = code & Chr$(30) & acct
            If groups.Exists(key) Then
                Set rows = groups(key)
            Else
                Set rows = New Collection
            End If
            opening = Array(0#, 0#, 0#)
            If reviewed Then opening = openings(key)
            If mSmokeDiagnostic Then mSmokeStage = "ledger_create"
            If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
            Call MMF銘柄_作成台帳(template, prefix & acct, CStr(names(code)), CStr(currencies(code)), rows, created, opening)
        Next c
        Set gen = MMF銘柄_シート(prefix & "一般口座")
        Set spec = MMF銘柄_シート(prefix & "特定口座")
        Set ws = ThisWorkbook.Worksheets.Add(After:=spec)
        created.Add ws
        ws.Name = prefix & "口座別まとめ"
        If mSmokeDiagnostic Then mSmokeStage = "summary_create"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        If Not MMF口座_まとめ更新(False, gen) Then Err.Raise vbObjectError + 966, , "まとめ表の作成に失敗：" & code
        ix.Hyperlinks.Add Anchor:=ix.Cells(ixRow, 2), Address:="", SubAddress:="'" & INDEX_NAME & "'!A1"
        ix.Activate
        gen.Visible = xlSheetHidden
        spec.Visible = xlSheetHidden
        ws.Visible = xlSheetHidden
    Next n
    If reviewed Then ix.Range("D3").Value2 = NATIVE_IMPORT_MARKER
    success = True
CleanExit:
    On Error Resume Next
    If Not sourceView Is Nothing Then sourceView.Close
    If captured Then
        Application.DisplayAlerts = False
        ix.Activate
        If Not success Then
            For Each ws In created
                ws.Delete
            Next ws
            If writtenLast >= FIRST_INDEX Then
                ix.Range("A5:F" & writtenLast).Hyperlinks.Delete
                ix.Range("A5:F" & writtenLast).ClearContents
            End If
        End If
        If templateCaptured Then template.Visible = oldVisibility
        Application.DisplayAlerts = oldAlerts
        Application.AutomationSecurity = oldSecurity
        Application.ScreenUpdating = oldScreen
        Application.EnableEvents = oldEvents
    End If
    mBusy = False
    On Error GoTo 0
    If mSmokeMode Then
        If errorText <> "" Then Err.Raise vbObjectError + 986, , errorText
        If Not staged And Not success Then Err.Raise vbObjectError + 986, , "合成取込が完了しませんでした。"
        If mSmokeDiagnostic Then mSmokeStage = "confirmed_cleanup"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        If success And reviewed Then Call MMF銘柄_確認待ち表示解除
        Exit Sub
    End If
    If staged Then
        If MMF銘柄_シート(OPENING_SHEET) Is Nothing Then
            If Not MMF銘柄_シート("債券募集償還（試算）") Is Nothing Then
                MMF銘柄_シート("原本取込範囲").Activate
                MsgBox "債券の独立試算表を作成しました。通常の課税口座台帳には連携していません。", vbInformation
                Exit Sub
            End If
            If Not MMF銘柄_シート("売買分割混在（試算）") Is Nothing Then
                MMF銘柄_シート("原本取込範囲").Activate
                MsgBox "売買分割混在の独立試算表を作成しました。通常の課税口座台帳には連携していません。", vbInformation
                Exit Sub
            End If
            If Not MMF銘柄_シート("株式分割併合（試算）") Is Nothing Then
                MMF銘柄_シート("原本取込範囲").Activate
                MsgBox "分割併合の独立試算表を作成しました。通常の課税口座台帳には連携していません。", vbInformation
                Exit Sub
            End If
            If Not MMF銘柄_シート("NISA取引（参考）") Is Nothing Then
                MMF銘柄_シート("NISA取引（参考）").Activate
                MsgBox "NISA参考表を作成しました。課税口座の取得費計算は行いません。", vbInformation
                Exit Sub
            End If
        End If
        Call MMF銘柄_期首表示
        MsgBox "取引台帳を読み取りました。銘柄・口座ごとの開始残高を入力し、「全銘柄を計算」を押してください。口座が不明な取引は計算前に確認できます。", vbInformation
    ElseIf success Then
        If reviewed Then Call MMF銘柄_確認待ち表示解除
        MsgBox CStr(names.Count) & "銘柄・" & tradeCount & "件を取り込みました。銘柄名をクリックしてください。", vbInformation
    ElseIf errorText <> "" Then
        MsgBox "一括取込を中止しました。元台帳は変更しません。" & vbCrLf & errorText, vbExclamation
    End If
    Exit Sub
Failed:
    If mSmokeDiagnostic Then mSmokeOriginalError = Err.Number
    errorText = Err.Description
    If r > 0 Then errorText = "連携表の行 " & r + headerRow & "：" & errorText
    Resume CleanExit
End Sub

' 原本からの取込確認。入力確認はソフト内で行い、取込元ファイルの加工を不要にする。
Private Sub MMF銘柄_確認ボタン(ByVal ws As Worksheet, ByVal shapeName As String, _
                             ByVal place As Range, ByVal caption As String, ByVal macroName As String)
    Dim btn As Shape
    On Error Resume Next
    Set btn = ws.Shapes(shapeName)
    On Error GoTo 0
    If btn Is Nothing Then Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, place.Left, place.Top, place.Width, 27)
    btn.Name = shapeName
    btn.Left = place.Left
    btn.Top = place.Top
    btn.Width = place.Width
    btn.Height = 27
    btn.TextFrame.Characters.Text = caption
    btn.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
End Sub

Public Sub MMF銘柄_確認表示()
    Dim ws As Worksheet
    Set ws = MMF銘柄_シート(REVIEW_SHEET)
    If ws Is Nothing Then
        MsgBox "先に有価証券取引台帳を取り込んでください。", vbInformation
    Else
        ws.Activate
    End If
End Sub

Public Sub MMF銘柄_期首表示()
    Dim ws As Worksheet
    Set ws = MMF銘柄_シート(OPENING_SHEET)
    If Not ws Is Nothing Then ws.Activate
End Sub

Private Function MMF銘柄_原本見出し(ByVal ws As Worksheet, ByVal labels As Variant) As Boolean
    Dim c As Long
    For c = LBound(labels) To UBound(labels)
        If MMF銘柄_文字(ws.Cells(5, c + 1).Value2) <> CStr(labels(c)) Then Exit Function
    Next c
    MMF銘柄_原本見出し = True
End Function

' 期首数量は残高照合の最初の原本数量－当期増減。
' 口座別配分・取得費は原本から推測せず、全四半期の合計数量だけ照合する。
' Account-scoped balance reports contain derived H:J formulas. Never trust cached values.
Private Function MMF銘柄_口座別残高形式(ByVal balance As Worksheet) As Boolean
    MMF銘柄_口座別残高形式 = (MMF銘柄_文字(balance.Cells(5, 2).Value2) = "銘柄／口座")
End Function

Private Sub MMF銘柄_口座別残高検証(ByVal balance As Worksheet)
    Dim r As Long, c As Long, last As Long, labels As Variant, expectedFormula As String
    Dim delta As Double, difference As Double, label As String
    labels = Array("基準日", "銘柄／口座", "通貨", "期末数量（原本）", "前期末数量", _
                   "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    If Not MMF銘柄_原本見出し(balance, labels) Then Err.Raise vbObjectError + 967, , "口座別残高照合の列構成が異なります。"
    last = balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
    Call MMF銘柄_値入力を確認(balance.Range("A5:G" & last))
    Call MMF銘柄_値入力を確認(balance.Range("K5:L" & last))
    Call MMF銘柄_値入力を確認(balance.Range("H5:J5"))
    For r = 6 To last
        label = MMF銘柄_文字(balance.Cells(r, 2).Value2)
        If Not (label Like "*／全体" Or label Like "*／一般口座" Or label Like "*／特定口座") Then Err.Raise vbObjectError + 967, , "残高照合の口座区分が不明です。"
        For c = 4 To 7
            If MMF銘柄_文字(balance.Cells(r, c).Value2) = "" Or Not IsNumeric(balance.Cells(r, c).Value2) Then Err.Raise vbObjectError + 967, , "残高照合の数量欄が不正です。"
            If MMF銘柄_数値(balance.Cells(r, c).Value2) < 0# Then Err.Raise vbObjectError + 967, , "残高照合の数量が負です。"
        Next c
        delta = CDbl(balance.Cells(r, 6).Value2) - CDbl(balance.Cells(r, 7).Value2)
        difference = CDbl(balance.Cells(r, 4).Value2) - CDbl(balance.Cells(r, 5).Value2) - delta
        If Abs(difference) > 0.000001 Then Err.Raise vbObjectError + 967, , "口座別残高の数量増減が一致しません。"
        For c = 8 To 10
            Select Case c
                Case 8: expectedFormula = "=F" & r & "-G" & r
                Case 9: expectedFormula = "=D" & r & "-E" & r & "-H" & r
                Case 10: expectedFormula = "=IF(I" & r & "=0,""一致"",""要確認"")"
            End Select
            If balance.Cells(r, c).HasFormula Then
                If StrComp(CStr(balance.Cells(r, c).Formula), expectedFormula, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 967, , "残高照合に未対応の数式があります。"
            Else
                If c = 10 Then
                    If MMF銘柄_文字(balance.Cells(r, c).Value2) <> "一致" Then Err.Raise vbObjectError + 967, , "残高照合の判定が不一致です。"
                Else
                    If Not IsNumeric(balance.Cells(r, c).Value2) Then Err.Raise vbObjectError + 967, , "残高照合の集計欄が不正です。"
                    If Abs(CDbl(balance.Cells(r, c).Value2) - IIf(c = 8, delta, difference)) > 0.000001 Then Err.Raise vbObjectError + 967, , "残高照合の集計欄が不一致です。"
                End If
            End If
        Next c
    Next r
End Sub

Private Function MMF銘柄_原本残高名(ByVal balance As Worksheet, ByVal sheetName As String) As String
    If MMF銘柄_口座別残高形式(balance) Then
        MMF銘柄_原本残高名 = sheetName & "／全体"
    Else
        MMF銘柄_原本残高名 = sheetName
    End If
End Function

' For the new account-scoped layout verify every quarter against actual detail rows.
Private Function MMF銘柄_口座別期首(ByVal balance As Worksheet, ByVal sheetName As String, _
                                 ByVal ccy As String, ByVal a As Variant, ByVal acct As String, _
                                 Optional ByRef endQty As Double = 0#, Optional ByRef endDay As Double = 0#) As Double
    Dim r As Long, i As Long, last As Long, priorDay As Double, dayNo As Double
    Dim expected As Double, firstQty As Double, grossBuy As Double, grossSell As Double, hits As Long
    last = balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
    For r = 6 To last
        If MMF銘柄_文字(balance.Cells(r, 2).Value2) = sheetName & "／" & acct And _
           MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then
            dayNo = MMF銘柄_数値(balance.Cells(r, 1).Value2)
            If dayNo <= priorDay Or dayNo < 61# Or dayNo > 2958465# Or dayNo <> Fix(dayNo) Then GoTo Invalid
            If hits = 0 Then
                firstQty = MMF銘柄_数値(balance.Cells(r, 5).Value2)
                expected = firstQty
            End If
            If Abs(expected - MMF銘柄_数値(balance.Cells(r, 5).Value2)) > 0.000001 Then GoTo Invalid
            grossBuy = 0#: grossSell = 0#
            If IsArray(a) Then
                For i = 1 To UBound(a, 1)
                    If MMF銘柄_原本口座候補(MMF銘柄_文字(a(i, 10))) = "" Then GoTo Invalid
                    If CDbl(a(i, 1)) > priorDay And CDbl(a(i, 1)) <= dayNo Then
                        If acct = "全体" Or MMF銘柄_原本口座候補(MMF銘柄_文字(a(i, 10))) = acct Then
                            grossBuy = grossBuy + MMF銘柄_数値(a(i, 3))
                            grossSell = grossSell + MMF銘柄_数値(a(i, 5))
                        End If
                    End If
                Next i
            End If
            If Abs(grossBuy - MMF銘柄_数値(balance.Cells(r, 6).Value2)) > 0.000001 Then GoTo Invalid
            If Abs(grossSell - MMF銘柄_数値(balance.Cells(r, 7).Value2)) > 0.000001 Then GoTo Invalid
            expected = expected + grossBuy - grossSell
            If Abs(expected - MMF銘柄_数値(balance.Cells(r, 4).Value2)) > 0.000001 Then GoTo Invalid
            hits = hits + 1
            priorDay = dayNo
        End If
    Next r
    If hits = 0 Then GoTo Invalid
    If IsArray(a) Then
        If CDbl(a(UBound(a, 1), 1)) > priorDay Then GoTo Invalid
    End If
    endQty = expected: endDay = priorDay
    MMF銘柄_口座別期首 = firstQty
    Exit Function
Invalid:
    Err.Raise vbObjectError + 967, , "口座別残高と明細が不一致：" & sheetName & "／" & acct
End Function

Private Function MMF銘柄_原本口座候補(ByVal note As String) As String
    ' Native ledger convention confirmed by the user: no 特定 means general.
    ' The explicit general-account notation contains 特定対象記載なし, so test it first.
    If note Like "一般口座*" Or InStr(1, note, "特定対象記載なし", vbTextCompare) > 0 Then
        MMF銘柄_原本口座候補 = "一般口座"
    ElseIf InStr(1, note, "特定", vbTextCompare) > 0 Then
        MMF銘柄_原本口座候補 = "特定口座"
    Else
        MMF銘柄_原本口座候補 = "一般口座"
    End If
End Function

Private Function MMF銘柄_原本期首(ByVal balance As Worksheet, ByVal sheetName As String, _
                                ByVal ccy As String, ByVal a As Variant) As Double
    Dim r As Long, i As Long, last As Long, baseQty As Double, expected As Double
    Dim day As Double, prevDay As Double, hits As Long, delta As Double
    Dim grossBuy As Double, grossSell As Double, reportedQty As Double, sourceDelta As Double
    Dim accountLayout As Boolean, balanceName As String
    accountLayout = MMF銘柄_口座別残高形式(balance)
    balanceName = MMF銘柄_原本残高名(balance, sheetName)
    last = balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
    i = 1
    For r = 6 To last
        If MMF銘柄_文字(balance.Cells(r, 2).Value2) = balanceName And _
           MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then
            day = MMF銘柄_数値(balance.Cells(r, 1).Value2)
            If day <= prevDay Or day < 61# Or day > 2958465# Or day <> Fix(day) Then Err.Raise vbObjectError + 967, , "残高照合の日付が不正：" & sheetName
            If MMF銘柄_文字(balance.Cells(r, 4).Value2) = "" Or MMF銘柄_文字(balance.Cells(r, 6).Value2) = "" Or _
               MMF銘柄_文字(balance.Cells(r, 7).Value2) = "" Then _
                Err.Raise vbObjectError + 967, , "原本の期末数量・買付・売付欄が不足：" & sheetName
            If accountLayout Then
                sourceDelta = MMF銘柄_数値(balance.Cells(r, 6).Value2) - MMF銘柄_数値(balance.Cells(r, 7).Value2)
            Else
                If MMF銘柄_文字(balance.Cells(r, 8).Value2) = "" Or Not IsNumeric(balance.Cells(r, 8).Value2) Then Err.Raise vbObjectError + 967, , "原本増減が数値ではありません。"
                sourceDelta = CDbl(balance.Cells(r, 8).Value2)
            End If
            reportedQty = MMF銘柄_数値(balance.Cells(r, 4).Value2)
            If hits = 0 Then
                If accountLayout Then
                    baseQty = MMF銘柄_数値(balance.Cells(r, 4).Value2) - sourceDelta
                Else
                    baseQty = MMF銘柄_数値(balance.Cells(r, 4).Value2) - CDbl(balance.Cells(r, 8).Value2)
                End If
                If baseQty < 0 Then Err.Raise vbObjectError + 967, , "期首数量が負です。"
                expected = baseQty
            Else
                If MMF銘柄_文字(balance.Cells(r, 5).Value2) = "" Then Err.Raise vbObjectError + 967, , "前期末数量が不足：" & sheetName
                If Abs(expected - MMF銘柄_数値(balance.Cells(r, 5).Value2)) > 0.000001 Then Err.Raise vbObjectError + 967, , "前期末数量が不一致：" & sheetName
            End If
            grossBuy = 0#: grossSell = 0#
            Do While i <= UBound(a, 1)
                If CDbl(a(i, 1)) > day Then Exit Do
                grossBuy = grossBuy + MMF銘柄_数値(a(i, 3))
                grossSell = grossSell + MMF銘柄_数値(a(i, 5))
                i = i + 1
            Loop
            delta = grossBuy - grossSell
            If Abs(grossBuy - MMF銘柄_数値(balance.Cells(r, 6).Value2)) > 0.000001 Or _
               Abs(grossSell - MMF銘柄_数値(balance.Cells(r, 7).Value2)) > 0.000001 Or _
               Abs(delta - sourceDelta) > 0.000001 Then _
                Err.Raise vbObjectError + 967, , "原本の買付・売付・増減数量が不一致：" & sheetName & "／残高照合" & r & "行"
            expected = expected + delta
            If Abs(expected - MMF銘柄_数値(balance.Cells(r, 4).Value2)) > 0.000001 Then
                Err.Raise vbObjectError + 967, , "原本期末数量と明細増減が不一致：" & sheetName & "／残高照合" & r & "行"
            End If
            hits = hits + 1
            prevDay = day
        End If
    Next r
    If hits = 0 Or i <= UBound(a, 1) Then Err.Raise vbObjectError + 967, , "全取引を覆う残高照合がありません：" & sheetName
    MMF銘柄_原本期首 = baseQty
End Function

' Extract only later native-source rows; account and yen confirmation remain mandatory.
Public Function MMF銘柄_移管追加原本候補(ByVal source As Workbook, ByVal code As String, ByVal baseline As Double, Optional ByVal rejectOverlap As Boolean = False) As Collection
    Dim raw As Worksheet, result As New Collection, headers As Variant, meta As Variant
    Dim r As Long, c As Long, last As Long, day As Double, prior As Double, kind As String, q As Double
    Dim receipt As Variant
    If source Is ThisWorkbook Then Err.Raise vbObjectError + 967, , "外部原本を指定してください。"
    If source.Date1904 Or Not source.ReadOnly Then Err.Raise vbObjectError + 967, , "読取専用の1900年方式原本が必要です。"
    headers = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    For Each raw In source.Worksheets
        If MMF銘柄_原本見出し(raw, headers) Then
            meta = Split(MMF銘柄_文字(raw.Range("A2").Value2), "｜")
            If UBound(meta) >= 2 Then
                If raw.Name & "|" & UCase$(Trim$(CStr(meta(1)))) = code Then
                    last = 5
                    For c = 1 To 12
                        last = Application.Max(last, raw.Cells(raw.Rows.Count, c).End(xlUp).Row)
                    Next c
                    If last - 5 > 2 * MAX_TRADES Then Err.Raise vbObjectError + 967, , "原本明細が上限超過です。"
                    For r = 6 To last
                        For c = 1 To 12
                            If raw.Cells(r, c).HasFormula Or IsError(raw.Cells(r, c).Value2) Then Err.Raise vbObjectError + 967, , "原本に数式またはエラーがあります。"
                        Next c
                        day = MMF銘柄_数値(raw.Cells(r, 1).Value2)
                        If day < 61# Or day > 2958465# Or day <> Fix(day) Or day < prior Then Err.Raise vbObjectError + 967, , "原本日付が不正です。"
                        prior = day
                        If rejectOverlap And day <= baseline Then _
                            Err.Raise vbObjectError + 967, , raw.Name & "!" & CStr(r) & "：確認済み最終日以前の取引があります。最終日後の明細だけを含む原本を指定してください。"
                        If day > baseline Then
                            kind = MMF銘柄_文字(raw.Cells(r, 2).Value2)
                            Select Case kind
                                Case "買", "買付", "再投資", "累投"
                                    kind = "買付": q = MMF銘柄_数値(raw.Cells(r, 3).Value2)
                                    If MMF銘柄_数値(raw.Cells(r, 5).Value2) <> 0 Then Err.Raise vbObjectError + 967, , "数量不整合"
                                Case "売", "売付", "売却"
                                    kind = "売付": q = MMF銘柄_数値(raw.Cells(r, 5).Value2)
                                    If MMF銘柄_数値(raw.Cells(r, 3).Value2) <> 0 Then Err.Raise vbObjectError + 967, , "数量不整合"
                                Case Else: Err.Raise vbObjectError + 967, , raw.Name & "!" & CStr(r) & "：未対応取引区分「" & kind & "」"
                            End Select
                            If q <= 0 Or MMF銘柄_数値(raw.Cells(r, 6).Value2) <= 0 Then Err.Raise vbObjectError + 967, , "数量・外貨額不正"
                            receipt = Empty
                            If Not IsEmpty(raw.Cells(r, 8).Value2) Then
                                receipt = MMF銘柄_差分日(raw.Cells(r, 8).Value2)
                                If CDbl(receipt) < day Then Err.Raise vbObjectError + 967, , raw.Name & "!" & r & "：受渡日が約定日より前です。"
                            End If
                            result.Add Array(day, r, kind, Empty, q, raw.Cells(r, 6).Value2, raw.Cells(r, 7).Value2, _
                                raw.Name & "!" & CStr(r) & " / " & MMF銘柄_文字(raw.Cells(r, 11).Value2) & " p." & MMF銘柄_文字(raw.Cells(r, 12).Value2), Empty, receipt)
                            If result.Count > 500 Then Err.Raise vbObjectError + 967, , "追加入力上限超過"
                        End If
                    Next r
                    Set MMF銘柄_移管追加原本候補 = result
                    Exit Function
                End If
            End If
        End If
    Next raw
    Err.Raise vbObjectError + 967, , "対象銘柄の原本がありません。"
End Function


' All-security ledger v2: balance evidence is settlement-date based, not trade-date based.
Private Function MMF銘柄_全銘柄残高形式(ByVal ws As Worksheet) As Boolean
    MMF銘柄_全銘柄残高形式 = MMF銘柄_原本見出し(ws, Array("基準日", "銘柄コード", "銘柄名", "前期残高", "増減数量", "原本期末残高", "差異", "判定", "前期出典", "当期出典"))
End Function

Private Function MMF銘柄_全銘柄期間日(ByVal value As Variant, ByVal prefix As String) As Double
    Dim t As String, parts As Variant, d As Date, i As Long
    t = MMF銘柄_文字(value)
    If Left$(t, Len(prefix) + 1) <> prefix & "（" Or Right$(t, 1) <> "）" Then GoTo Invalid
    parts = Split(Mid$(t, Len(prefix) + 2, Len(t) - Len(prefix) - 2), "/")
    If UBound(parts) <> 2 Then GoTo Invalid
    For i = 0 To 2
        If Not IsNumeric(parts(i)) Then GoTo Invalid
    Next i
    d = DateSerial(CLng(parts(0)), CLng(parts(1)), CLng(parts(2)))
    If Year(d) <> CLng(parts(0)) Or Month(d) <> CLng(parts(1)) Or Day(d) <> CLng(parts(2)) Then GoTo Invalid
    MMF銘柄_全銘柄期間日 = MMF銘柄_差分日(CDbl(d))
    Exit Function
Invalid:
    Err.Raise vbObjectError + 967, , "全銘柄台帳の期間見出しが不正です。"
End Function

Private Function MMF銘柄_全銘柄必須数(ByVal v As Variant) As Double
    If MMF銘柄_文字(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 967, , "全銘柄台帳の数量欄が不正です。"
    MMF銘柄_全銘柄必須数 = MMF銘柄_数値(v)
End Function

Private Function MMF銘柄_全銘柄最終行(ByVal ws As Worksheet, ByVal columns As Long) As Long
    Dim c As Long, last As Long
    last = 5
    For c = 1 To columns
        last = Application.Max(last, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
    Next c
    If last > 100005 Then Err.Raise vbObjectError + 967, , "全銘柄台帳の行数が上限超過です。"
    MMF銘柄_全銘柄最終行 = last
End Function

Private Function MMF銘柄_全銘柄行鍵(ByVal code As String, ByRef a As Variant, ByVal r As Long) As String
    Dim c As Long, fields(0 To 12) As Variant
    fields(0) = code
    For c = 1 To 12
        fields(c) = a(r, c)
    Next c
    MMF銘柄_全銘柄行鍵 = MMF銘柄_差分署名(fields)
End Function

Private Function MMF銘柄_全銘柄数量(ByVal balances As Object, ByVal code As String, ByVal d As Double) As Double
    Dim key As String
    key = code & Chr$(30) & CStr(d)
    If balances.Exists(key) Then MMF銘柄_全銘柄数量 = CDbl(balances(key))
End Function


' Corporate action candidates are not ordinary acquisitions or disposals.
Private Function MMF銘柄_分割行候補(ByVal acct As String, ByVal ccy As String, ByVal kind As String, _
                                    ByVal note As String, ByVal buy As Double, ByVal sell As Double, _
                                    ByVal amount As Double, ByVal yen As Double, ByVal tradeDate As Variant, ByVal unitPrice As Variant) As Boolean
    If acct <> "一般口座" And acct <> "特定口座" Then Exit Function
    If ccy <> "JPY" Or amount <> 0# Or yen <> 0# Then Exit Function
    If MMF銘柄_文字(tradeDate) <> "" Or MMF銘柄_文字(unitPrice) <> "" Then Exit Function
    If InStr(note, "数量異動（売買ではない）") = 0 Or InStr(note, "約定日記載なし") = 0 Then Exit Function
    If InStr(note, "株式分割追加発行") > 0 Then
        If kind <> "お預り" Or buy <= 0# Or sell <> 0# Then Exit Function
    ElseIf InStr(note, "株式併合・株式分割") > 0 Then
        Select Case kind
            Case "お預り": If buy <= 0# Or sell <> 0# Then Exit Function
            Case "お引出し": If sell <= 0# Or buy <> 0# Then Exit Function
            Case Else: Exit Function
        End Select
    Else
        Exit Function
    End If
    If buy <> Fix(buy) Or sell <> Fix(sell) Then Exit Function
    MMF銘柄_分割行候補 = True
End Function

' Input is one security, verified split/merge-only history, with original
' account allocation and cost explicitly supplied. Same-day same-account
' components are netted before applying a quantity change.
Private Function MMF銘柄_分割併合試算(ByVal rows As Collection, ByVal genQty As Double, ByVal genCost As Double, _
                                    ByVal specQty As Double, ByVal specCost As Double, _
                                    ByVal startDay As Double, ByVal endDay As Double, _
                                    ByVal confirmed As Boolean, ByRef detail As Collection) As Variant
    Dim grouped As Object, item As Variant, v As Variant, key As Variant, code As String, acct As String
    Dim d As Double, prior As Double, expectedOpen As Double, expectedEnd As Double, delta As Double
    Dim g As Double, sp As Double, startG As Double, startS As Double, endG As Double, endS As Double, before As Double, after As Double, cost As Double
    Dim capturedStart As Boolean, capturedEnd As Boolean
    If Not confirmed Then GoTo Invalid
    If rows.Count = 0 Or startDay > endDay Then GoTo Invalid
    startDay = MMF銘柄_差分日(startDay): endDay = MMF銘柄_差分日(endDay)
    If genQty < 0# Or specQty < 0# Or genCost < 0# Or specCost < 0# Then GoTo Invalid
    If genQty <> Fix(genQty) Or specQty <> Fix(specQty) Then GoTo Invalid
    If (genQty = 0# And genCost <> 0#) Or (genQty > 0# And genCost <= 0#) Then GoTo Invalid
    If (specQty = 0# And specCost <> 0#) Or (specQty > 0# And specCost <= 0#) Then GoTo Invalid
    Set grouped = CreateObject("Scripting.Dictionary"): Set detail = New Collection
    item = rows(1): code = CStr(item(0)): expectedOpen = CDbl(item(11)): expectedEnd = CDbl(item(12))
    If Abs(genQty + specQty - expectedOpen) > 0.000001 Or expectedOpen <= 0# Or expectedEnd <= 0# Then GoTo Invalid
    For Each item In rows
        If CStr(item(0)) <> code Or CDbl(item(11)) <> expectedOpen Or CDbl(item(12)) <> expectedEnd Then GoTo Invalid
        acct = CStr(item(2)): d = MMF銘柄_差分日(item(3)): delta = CDbl(item(5))
        If d < prior Or delta = 0# Or delta <> Fix(delta) Then GoTo Invalid
        prior = d
        If acct <> "一般口座" And acct <> "特定口座" Then GoTo Invalid
        If CStr(item(4)) = "お預り" Then
            If delta <= 0# Then GoTo Invalid
        ElseIf CStr(item(4)) = "お引出し" Then
            If delta >= 0# Then GoTo Invalid
        Else
            GoTo Invalid
        End If
        key = CStr(d) & Chr$(30) & acct
        If Not grouped.Exists(key) Then grouped.Add key, Array(d, acct, 0#, 0&)
        v = grouped(key)
        v(2) = CDbl(v(2)) + delta: v(3) = CLng(v(3)) + 1
        grouped(key) = v
    Next item
    g = genQty: sp = specQty
    For Each key In grouped.Keys
        v = grouped(key): d = CDbl(v(0)): acct = CStr(v(1)): delta = CDbl(v(2))
        If Not capturedStart And d >= startDay Then
            startG = g: startS = sp: capturedStart = True
        End If
        If Not capturedEnd And d > endDay Then
            endG = g: endS = sp: capturedEnd = True
        End If
        If acct = "一般口座" Then
            before = g: cost = genCost
        Else
            before = sp: cost = specCost
        End If
        after = before + delta
        ' Neither a newly opened holding nor a full disposal is a split.
        If before <= 0# Or after <= 0# Or delta = 0# Then GoTo Invalid
        If acct = "一般口座" Then g = after Else sp = after
        If d >= startDay And d <= endDay Then detail.Add Array(d, acct, before, delta, after, cost, cost / after, v(3))
    Next key
    If Abs(g + sp - expectedEnd) > 0.000001 Then GoTo Invalid
    If Not capturedStart Then startG = g: startS = sp
    If Not capturedEnd Then endG = g: endS = sp
    MMF銘柄_分割併合試算 = Array(startG, startS, endG, endS, genCost, specCost)
    Exit Function
Invalid:
    Set detail = Nothing
    Err.Raise vbObjectError + 967, , "分割・併合試算：口座別期首数量・取得費、現金交付なしの確認、数量増減または原本残高が不一致です。"
End Function


' Reference-only mixed equity trial. All rows use settlement order. Refuse
' a split sharing either trade or settlement day with a purchase/disposal.
' No inference of corporate action ratios, price, fees or missing basis.
Private Function MMF銘柄_売買分割混在試算(ByVal rows As Collection, ByVal genQty As Double, ByVal genCost As Double, _
                                  ByVal specQty As Double, ByVal specCost As Double, _
                                  ByVal startDay As Double, ByVal endDay As Double, _
                                  ByVal confirmed As Boolean, ByRef detail As Collection) As Variant
    Dim grouped As Object, actions As Object, tradeDays As Object, item As Variant, v As Variant, key As Variant
    Dim code As String, acct As String, kind As String, d As Double, td As Double, prior As Double
    Dim expectedOpen As Double, expectedEnd As Double, qty As Double, amount As Double, delta As Double
    Dim g As Double, sp As Double, gc As Double, sc As Double, before As Double, after As Double, cost As Double
    Dim sg As Double, ss As Double, sgc As Double, ssc As Double, eg As Double, es As Double, egc As Double, esc As Double
    Dim capturedStart As Boolean, capturedEnd As Boolean, result As Variant, basis As Variant, gain As Variant
    Dim actionCount As Long, tradeCount As Long, i As Long
    If Not confirmed Or rows.Count = 0 Or startDay > endDay Then GoTo Invalid
    startDay = MMF銘柄_差分日(startDay): endDay = MMF銘柄_差分日(endDay)
    If genQty < 0# Or specQty < 0# Or genCost < 0# Or specCost < 0# Then GoTo Invalid
    If genQty > MAX_TRIAL_EXCEL_INTEGER Or specQty > MAX_TRIAL_EXCEL_INTEGER Or _
       genCost > MAX_TRIAL_EXCEL_INTEGER Or specCost > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
    If genQty <> Fix(genQty) Or specQty <> Fix(specQty) Or genCost <> Fix(genCost) Or specCost <> Fix(specCost) Then GoTo Invalid
    If (genQty = 0#) <> (genCost = 0#) Or (specQty = 0#) <> (specCost = 0#) Then GoTo Invalid
    Set grouped = CreateObject("Scripting.Dictionary"): Set actions = CreateObject("Scripting.Dictionary")
    Set tradeDays = CreateObject("Scripting.Dictionary"): Set detail = New Collection
    item = rows(1): code = CStr(item(0)): expectedOpen = CDbl(item(11)): expectedEnd = CDbl(item(12))
    If genQty + specQty <> expectedOpen Then GoTo Invalid
    For Each item In rows
        If CStr(item(0)) <> code Or CDbl(item(11)) <> expectedOpen Or CDbl(item(12)) <> expectedEnd Then GoTo Invalid
        acct = CStr(item(2)): d = MMF銘柄_差分日(item(3)): kind = CStr(item(4)): delta = CDbl(item(5))
        If acct <> "一般口座" And acct <> "特定口座" Then GoTo Invalid
        If d < prior Or delta = 0# Or delta <> Fix(delta) Then GoTo Invalid
        prior = d
        amount = CDbl(item(13))
        If Abs(delta) > MAX_TRIAL_EXCEL_INTEGER Or amount > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
        key = CStr(d) & Chr$(30) & acct
        Select Case kind
            Case "お預り", "お引出し"
                If amount <> 0# Or Not IsEmpty(item(14)) Then GoTo Invalid
                If (kind = "お預り" And delta <= 0#) Or (kind = "お引出し" And delta >= 0#) Then GoTo Invalid
                If Not actions.Exists(CStr(d)) Then actions.Add CStr(d), True
                If Not grouped.Exists(key) Then grouped.Add key, Array(d, acct, "分割併合", 0#, 0#, 0&)
                v = grouped(key)
                If CStr(v(2)) <> "分割併合" Then GoTo Invalid
                v(3) = CDbl(v(3)) + delta: v(5) = CLng(v(5)) + 1
                grouped(key) = v
                actionCount = actionCount + 1
            Case "買付", "売付"
                td = MMF銘柄_差分日(item(14))
                If td > d Or amount <= 0# Or amount <> Fix(amount) Then GoTo Invalid
                If (kind = "買付" And delta <= 0#) Or (kind = "売付" And delta >= 0#) Then GoTo Invalid
                ' Reject any second trade on the same account/day. This avoids
                ' assuming buy-first/sell-first or broker-specific ordering.
                If grouped.Exists(key) Then GoTo Invalid
                grouped.Add key, Array(d, acct, kind, delta, amount, 1&)
                If Not tradeDays.Exists(CStr(td)) Then tradeDays.Add CStr(td), True
                If Not tradeDays.Exists(CStr(d)) Then tradeDays.Add CStr(d), True
                tradeCount = tradeCount + 1
            Case Else
                GoTo Invalid
        End Select
    Next item
    If actionCount = 0 Or tradeCount = 0 Then GoTo Invalid
    For Each key In actions.Keys
        If tradeDays.Exists(key) Then GoTo Invalid
    Next key
    ' Refuse settlement intervals spanning an action: entitlement/order
    ' cannot be determined from dates alone.
    For Each item In rows
        If CStr(item(4)) = "買付" Or CStr(item(4)) = "売付" Then
            td = CDbl(item(14)): d = CDbl(item(3))
            For Each key In actions.Keys
                If CDbl(key) >= td And CDbl(key) <= d Then GoTo Invalid
            Next key
        End If
    Next item
    g = genQty: sp = specQty: gc = genCost: sc = specCost
    For Each key In grouped.Keys
        v = grouped(key): d = CDbl(v(0)): acct = CStr(v(1)): kind = CStr(v(2)): delta = CDbl(v(3)): amount = CDbl(v(4))
        If Not capturedStart And d >= startDay Then
            sg = g: ss = sp: sgc = gc: ssc = sc: capturedStart = True
        End If
        If Not capturedEnd And d > endDay Then
            eg = g: es = sp: egc = gc: esc = sc: capturedEnd = True
        End If
        If acct = "一般口座" Then
            before = g: cost = gc
        Else
            before = sp: cost = sc
        End If
        after = before + delta: basis = Empty: gain = Empty
        Select Case kind
            Case "分割併合"
                If before <= 0# Or after <= 0# Or delta = 0# Then GoTo Invalid
            Case "買付"
                cost = cost + amount
            Case "売付"
                If after < 0# Then GoTo Invalid
                result = MMFDomesticShareDisposal(before, cost, -delta, amount)
                basis = result(1): gain = result(3): cost = CDbl(result(2))
            Case Else
                GoTo Invalid
        End Select
        If after < 0# Or cost < 0# Or (after = 0#) <> (cost = 0#) Then GoTo Invalid
        If after > MAX_TRIAL_EXCEL_INTEGER Or cost > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
        If acct = "一般口座" Then
            g = after: gc = cost
        Else
            sp = after: sc = cost
        End If
        If d >= startDay And d <= endDay Then detail.Add Array(d, acct, kind, before, delta, after, amount, basis, gain, cost, v(5))
    Next key
    If g + sp <> expectedEnd Then GoTo Invalid
    If Not capturedStart Then sg = g: ss = sp: sgc = gc: ssc = sc
    If Not capturedEnd Then eg = g: es = sp: egc = gc: esc = sc
    MMF銘柄_売買分割混在試算 = Array(sg, ss, sgc, ssc, eg, es, egc, esc)
    Exit Function
Invalid:
    Set detail = Nothing
    Err.Raise vbObjectError + 967, , "売買・分割混在試算：原本残高、実額取得費、取引順または分割前後の権利関係を確認してください。"
End Function


' Face amounts are not acquisition costs. Keep the actual cash amount,
' accrued interest and principal confirmation independent of face value.
Private Function MMF銘柄_債券行候補(ByVal acct As String, ByVal ccy As String, ByVal kind As String, _
                                    ByVal note As String, ByVal moneyLabel As String, ByVal buy As Double, ByVal sell As Double, _
                                    ByVal fx As Double, ByVal yen As Double, ByVal tradeDate As Variant) As Boolean
    If acct <> "一般口座" And acct <> "特定口座" Then Exit Function
    If Not ccy Like "[A-Z][A-Z][A-Z]" Then Exit Function
    If InStr(note, "額面100単位当り") = 0 Then Exit Function
    If buy <> Fix(buy) Or sell <> Fix(sell) Or buy < 0# Or sell < 0# Then Exit Function
    If buy > MAX_TRIAL_EXCEL_INTEGER Or sell > MAX_TRIAL_EXCEL_INTEGER Or yen > MAX_TRIAL_EXCEL_INTEGER Then Exit Function
    If ccy = "JPY" Then
        If yen <= 0# Or (fx <> 0# And fx <> yen) Then Exit Function
    Else
        If fx <= 0# Or yen < 0# Then Exit Function
    End If
    Select Case kind
        Case "募集", "買", "買付"
            If buy <= 0# Or sell <> 0# Or moneyLabel <> "お支払金額" Or MMF銘柄_文字(tradeDate) = "" Then Exit Function
        Case "償還"
            If sell <= 0# Or buy <> 0# Or moneyLabel <> "お受取金額" Or MMF銘柄_文字(tradeDate) <> "" Then Exit Function
        Case Else
            Exit Function
    End Select
    MMF銘柄_債券行候補 = True
End Function

' Trial of purchases, subscriptions and full redemptions only. The user must
' independently confirm the principal-only yen amount per source row.
' Return quantity, carrying cost and arithmetic difference, not tax classification.
Private Function MMF銘柄_債券全額償還試算(ByVal rows As Collection, ByVal confirmedAmounts As Object, _
                                    ByVal genQty As Double, ByVal genCost As Double, ByVal specQty As Double, ByVal specCost As Double, _
                                    ByVal startDay As Double, ByVal endDay As Double, ByVal confirmed As Boolean, _
                                    ByRef detail As Collection) As Variant
    Dim item As Variant, code As String, ccy As String, acct As String, kind As String, key As String
    Dim seen As Object, dateAccounts As Object, d As Double, prior As Double, delta As Double, amount As Double
    Dim expectedOpen As Double, expectedEnd As Double, g As Double, gc As Double, sp As Double, sc As Double
    Dim sg As Double, sgc As Double, ss As Double, ssc As Double, eg As Double, egc As Double, es As Double, esc As Double
    Dim before As Double, after As Double, cost As Double, basis As Variant, difference As Variant
    Dim capturedStart As Boolean, capturedEnd As Boolean
    If Not confirmed Or rows.Count = 0 Or startDay > endDay Then GoTo Invalid
    If confirmedAmounts Is Nothing Then GoTo Invalid
    startDay = MMF銘柄_差分日(startDay): endDay = MMF銘柄_差分日(endDay)
    If genQty < 0# Or genCost < 0# Or specQty < 0# Or specCost < 0# Then GoTo Invalid
    If genQty <> Fix(genQty) Or specQty <> Fix(specQty) Or genCost <> Fix(genCost) Or specCost <> Fix(specCost) Then GoTo Invalid
    If genQty > MAX_TRIAL_EXCEL_INTEGER Or specQty > MAX_TRIAL_EXCEL_INTEGER Or genCost > MAX_TRIAL_EXCEL_INTEGER Or specCost > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
    If (genQty = 0#) <> (genCost = 0#) Or (specQty = 0#) <> (specCost = 0#) Then GoTo Invalid
    item = rows(1): code = CStr(item(0)): ccy = CStr(item(3))
    expectedOpen = CDbl(item(12)): expectedEnd = CDbl(item(13))
    If genQty + specQty <> expectedOpen Then GoTo Invalid
    Set seen = CreateObject("Scripting.Dictionary"): Set dateAccounts = CreateObject("Scripting.Dictionary"): Set detail = New Collection
    g = genQty: gc = genCost: sp = specQty: sc = specCost
    For Each item In rows
        If CStr(item(0)) <> code Or CStr(item(3)) <> ccy Or CDbl(item(12)) <> expectedOpen Or CDbl(item(13)) <> expectedEnd Then GoTo Invalid
        acct = CStr(item(2)): kind = CStr(item(5)): d = MMF銘柄_差分日(item(4)): delta = CDbl(item(6))
        If acct <> "一般口座" And acct <> "特定口座" Then GoTo Invalid
        If d < prior Or delta = 0# Or delta <> Fix(delta) Or Abs(delta) > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
        prior = d
        key = CStr(d) & Chr$(30) & acct
        If dateAccounts.Exists(key) Then GoTo Invalid
        dateAccounts.Add key, True
        key = MMF銘柄_選択キー(item(9)) & "|" & CStr(item(10))
        If seen.Exists(key) Or Not confirmedAmounts.Exists(key) Then GoTo Invalid
        seen.Add key, True
        If Not IsNumeric(confirmedAmounts(key)) Then GoTo Invalid
        amount = CDbl(confirmedAmounts(key))
        If amount <= 0# Or amount <> Fix(amount) Or amount > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
        If Not capturedStart And d >= startDay Then
            sg = g: sgc = gc: ss = sp: ssc = sc: capturedStart = True
        End If
        If Not capturedEnd And d > endDay Then
            eg = g: egc = gc: es = sp: esc = sc: capturedEnd = True
        End If
        If acct = "一般口座" Then
            before = g: cost = gc
        Else
            before = sp: cost = sc
        End If
        after = before + delta: basis = Empty: difference = Empty
        Select Case kind
            Case "募集", "買", "買付"
                If delta <= 0# Then GoTo Invalid
                cost = cost + amount
            Case "償還"
                ' No partial-redemption allocation or inferred interest.
                If before <= 0# Or delta <> -before Or after <> 0# Then GoTo Invalid
                basis = cost: difference = amount - cost: cost = 0#
            Case Else
                GoTo Invalid
        End Select
        If after < 0# Or cost < 0# Or after > MAX_TRIAL_EXCEL_INTEGER Or cost > MAX_TRIAL_EXCEL_INTEGER Then GoTo Invalid
        If (after = 0#) <> (cost = 0#) Then GoTo Invalid
        If acct = "一般口座" Then
            g = after: gc = cost
        Else
            sp = after: sc = cost
        End If
        If d >= startDay And d <= endDay Then detail.Add Array(d, acct, kind, before, delta, after, amount, basis, difference, cost, key)
    Next item
    If g + sp <> expectedEnd Or seen.Count <> confirmedAmounts.Count Then GoTo Invalid
    If Not capturedStart Then sg = g: sgc = gc: ss = sp: ssc = sc
    If Not capturedEnd Then eg = g: egc = gc: es = sp: esc = sc
    MMF銘柄_債券全額償還試算 = Array(sg, ss, sgc, ssc, eg, es, egc, esc)
    Exit Function
Invalid:
    Set detail = Nothing
    Err.Raise vbObjectError + 967, , "債券試算：口座別額面・実額取得費・元本のみの円貨額・全額償還・原本残高を確認してください。"
End Function

Private Sub MMF銘柄_全銘柄原本解析(ByVal source As Workbook, ByVal balance As Worksheet, _
                                  ByVal trades As Collection, ByVal openings As Collection, ByVal scope As Collection, _
                                  Optional ByRef coverageStart As Double = 0#, Optional ByVal nisaRows As Collection = Nothing, _
                                  Optional ByVal actionRows As Collection = Nothing, Optional ByVal mixedRows As Collection = Nothing, _
                                  Optional ByVal bondRows As Collection = Nothing)
    Dim indexWs As Worksheet, unionWs As Worksheet, evidence As Worksheet, raw As Worksheet
    Dim labels As Variant, ix As Variant, u As Variant, b As Variant, e As Variant, a As Variant, meta As Variant, rowInfo As Variant, item As Variant
    Dim codes As Object, sheets As Object, counts As Object, metadata As Object, quantities As Object, checked As Object
    Dim stagedRows As Collection, stagedNisa As Collection, stagedActions As Collection, stagedMixed As Collection, stagedBonds As Collection, key As String, code As String, label As String, sheetName As String, ccy As String, rowCcy As String
    Dim nisaAccount As String
    Dim acct As String, kind As String, originalKind As String, note As String, reason As String, fxType As String, rowKey As Variant
    Dim firstDay As Double, lastDay As Double, prior As Double, d As Double, tradeDay As Double, maxReceipt As Double, priorTrade As Double
    Dim declaredStart As Double, declaredEnd As Double, commonStart As Double, coverage As Variant
    Dim openingQty As Double, endingQty As Double, prevQty As Double, qty As Double, delta As Double, actualDelta As Double, diff As Double
    Dim buy As Double, sell As Double, amount As Double, yen As Double, r As Long, i As Long, j As Long, c As Long, last As Long, rawLast As Long
    Dim hits As Long, declaredCount As Long, sourceCount As Long, matched As Long, formula As String, expectedFormula As String
    Set indexWs = source.Worksheets("銘柄一覧")
    Set unionWs = source.Worksheets("取引一覧（統合）")
    Set evidence = source.Worksheets("残高明細")
    labels = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    If Not MMF銘柄_原本見出し(indexWs, Array("銘柄コード", "銘柄名（最終確認名）", "台帳シート名", "取引件数", "配当・分配・利金", "その他記録")) Then GoTo Invalid
    If MMF銘柄_文字(indexWs.Cells(5, 9).Value2) <> "状況" Then GoTo Invalid
    firstDay = MMF銘柄_全銘柄期間日(indexWs.Cells(5, 7).Value2, "期首数量")
    lastDay = MMF銘柄_全銘柄期間日(indexWs.Cells(5, 8).Value2, "期末数量")
    If firstDay >= lastDay Then GoTo Invalid
    If Not MMF銘柄_原本見出し(unionWs, labels) Then GoTo Invalid
    If MMF銘柄_文字(unionWs.Cells(5, 13).Value2) <> "銘柄コード" Or MMF銘柄_文字(unionWs.Cells(5, 14).Value2) <> "銘柄名" Or _
       MMF銘柄_文字(unionWs.Cells(5, 15).Value2) <> "口座区分" Or MMF銘柄_文字(unionWs.Cells(5, 16).Value2) <> "通貨" Then GoTo Invalid
    If Not MMF銘柄_原本見出し(evidence, Array("基準日", "銘柄コード", "銘柄名", "保有数量", "原本数量", "原本銘柄名", "原本記載（参考）", "出典PDF", "PDF頁")) Then GoTo Invalid
    last = MMF銘柄_全銘柄最終行(indexWs, 9)
    If last < 6 Or last - 5 > MAX_SECURITIES Then GoTo Invalid
    Call MMF銘柄_値入力を確認(indexWs.Range("A5:I" & last))
    ix = indexWs.Range("A6:I" & last).Value2
    Set codes = CreateObject("Scripting.Dictionary"): Set sheets = CreateObject("Scripting.Dictionary")
    Set counts = CreateObject("Scripting.Dictionary"): Set metadata = CreateObject("Scripting.Dictionary")
    Set quantities = CreateObject("Scripting.Dictionary"): Set checked = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(ix, 1)
        code = MMF銘柄_文字(ix(i, 1)): sheetName = MMF銘柄_文字(ix(i, 3))
        If code = "" Or sheetName = "" Or MMF銘柄_文字(ix(i, 2)) = "" Then GoTo Invalid
        If codes.Exists(code) Or sheets.Exists(sheetName) Then GoTo Invalid
        codes.Add code, i: sheets.Add sheetName, True
    Next i
    last = MMF銘柄_全銘柄最終行(unionWs, 16)
    Call MMF銘柄_値入力を確認(unionWs.Range("A5:P" & last))
    If last > 5 Then
        u = unionWs.Range("A6:P" & last).Value2
        For r = 1 To UBound(u, 1)
            code = MMF銘柄_文字(u(r, 13)): acct = MMF銘柄_文字(u(r, 15)): ccy = UCase$(MMF銘柄_文字(u(r, 16)))
            If Not codes.Exists(code) Then GoTo Invalid
            If MMF銘柄_文字(u(r, 14)) <> MMF銘柄_文字(ix(CLng(codes(code)), 2)) Then GoTo Invalid
            If Not ccy Like "[A-Z][A-Z][A-Z]" Or acct = "" Then GoTo Invalid
            key = MMF銘柄_全銘柄行鍵(code, u, r)
            If metadata.Exists(key) Then
                rowInfo = metadata(key)
                If CStr(rowInfo(0)) <> acct Or CStr(rowInfo(1)) <> ccy Then GoTo Invalid
            Else
                metadata.Add key, Array(acct, ccy)
            End If
            Call MMF銘柄_差分加算(counts, key)
            sourceCount = sourceCount + 1
        Next r
    End If
    last = MMF銘柄_全銘柄最終行(evidence, 9)
    If last < 6 Then GoTo Invalid
    Call MMF銘柄_値入力を確認(evidence.Range("A5:I" & last))
    e = evidence.Range("A6:I" & last).Value2
    For r = 1 To UBound(e, 1)
        code = MMF銘柄_文字(e(r, 2)): d = MMF銘柄_差分日(e(r, 1))
        If Not codes.Exists(code) Or d < firstDay Or d > lastDay Then GoTo Invalid
        If MMF銘柄_文字(e(r, 8)) = "" Or MMF銘柄_文字(e(r, 9)) = "" Then GoTo Invalid
        key = code & Chr$(30) & CStr(d)
        If quantities.Exists(key) Then GoTo Invalid
        quantities.Add key, MMF銘柄_全銘柄必須数(e(r, 4))
    Next r
    last = MMF銘柄_全銘柄最終行(balance, 10)
    If last < 6 Then GoTo Invalid
    Call MMF銘柄_値入力を確認(balance.Range("A5:F" & last))
    Call MMF銘柄_値入力を確認(balance.Range("I5:J" & last))
    Call MMF銘柄_値入力を確認(balance.Range("G5:H5"))
    b = balance.Range("A6:J" & last).Value2
    For r = 1 To UBound(b, 1)
        code = MMF銘柄_文字(b(r, 2)): d = MMF銘柄_差分日(b(r, 1))
        If Not codes.Exists(code) Or d <= firstDay Or d > lastDay Then GoTo Invalid
        If MMF銘柄_文字(b(r, 3)) <> MMF銘柄_文字(ix(CLng(codes(code)), 2)) Then GoTo Invalid
        If MMF銘柄_文字(b(r, 5)) = "" Or Not IsNumeric(b(r, 5)) Then GoTo Invalid
        diff = MMF銘柄_全銘柄必須数(b(r, 4)) + CDbl(b(r, 5)) - MMF銘柄_全銘柄必須数(b(r, 6))
        If Abs(diff) > 0.000001 Then GoTo Invalid
        If Abs(MMF銘柄_全銘柄数量(quantities, code, d) - CDbl(b(r, 6))) > 0.000001 Then GoTo Invalid
        key = code & Chr$(30) & CStr(d)
        If checked.Exists(key) Then GoTo Invalid
        checked.Add key, True
        For c = 7 To 8
            If c = 7 Then
                expectedFormula = "=D" & r + 5 & "+E" & r + 5 & "-F" & r + 5
            Else
                expectedFormula = "=IF(G" & r + 5 & "=0,""一致"",""要確認"")"
            End If
            If balance.Cells(r + 5, c).HasFormula Then
                If StrComp(CStr(balance.Cells(r + 5, c).Formula), expectedFormula, vbTextCompare) <> 0 Then GoTo Invalid
            ElseIf c = 7 Then
                If Not IsNumeric(b(r, c)) Then GoTo Invalid
                If Abs(CDbl(b(r, c)) - diff) > 0.000001 Then GoTo Invalid
            Else
                If MMF銘柄_文字(b(r, c)) <> "一致" Then GoTo Invalid
            End If
        Next c
    Next r
    For Each rowKey In quantities.Keys
        If CDbl(quantities(rowKey)) > 0# Then
            If Right$(CStr(rowKey), Len(CStr(firstDay)) + 1) <> Chr$(30) & CStr(firstDay) Then
                If Not checked.Exists(rowKey) Then GoTo Invalid
            End If
        End If
    Next rowKey
    For i = 1 To UBound(ix, 1)
        code = MMF銘柄_文字(ix(i, 1)): label = MMF銘柄_文字(ix(i, 2)): sheetName = MMF銘柄_文字(ix(i, 3))
        openingQty = MMF銘柄_全銘柄必須数(ix(i, 7)): endingQty = MMF銘柄_全銘柄必須数(ix(i, 8))
        If Abs(openingQty - MMF銘柄_全銘柄数量(quantities, code, firstDay)) > 0.000001 Then GoTo Invalid
        If Abs(endingQty - MMF銘柄_全銘柄数量(quantities, code, lastDay)) > 0.000001 Then GoTo Invalid
        Set raw = source.Worksheets(sheetName)
        If Not MMF銘柄_原本見出し(raw, labels) Then GoTo Invalid
        meta = Split(MMF銘柄_文字(raw.Range("A2").Value2), "｜")
        If MMF銘柄_文字(meta(0)) <> code Or MMF銘柄_文字(raw.Range("A1").Value2) <> label Then GoTo Invalid
        If UBound(meta) < 1 Then GoTo Invalid
        coverage = Split(Trim$(CStr(meta(1))), "～")
        If UBound(coverage) <> 1 Then GoTo Invalid
        If Not CStr(coverage(0)) Like "####/##/##" Or Not CStr(coverage(1)) Like "####/##/##" Then GoTo Invalid
        declaredStart = MMF銘柄_全銘柄期間日("日（" & CStr(coverage(0)) & "）", "日")
        declaredEnd = MMF銘柄_全銘柄期間日("日（" & CStr(coverage(1)) & "）", "日")
        If declaredStart <= firstDay Or declaredStart > declaredEnd Or declaredEnd <> lastDay Then GoTo Invalid
        If commonStart = 0# Then commonStart = declaredStart
        If declaredStart <> commonStart Then GoTo Invalid
        rawLast = MMF銘柄_全銘柄最終行(raw, 12)
        Call MMF銘柄_値入力を確認(raw.Range("A1:L" & rawLast))
        declaredCount = CLng(MMF銘柄_全銘柄必須数(ix(i, 4)))
        If CDbl(declaredCount) <> CDbl(ix(i, 4)) Or declaredCount <> rawLast - 5 Or declaredCount > 2 * MAX_TRADES Then GoTo Invalid
        Set stagedRows = New Collection: Set stagedNisa = New Collection: Set stagedActions = New Collection: Set stagedMixed = New Collection: Set stagedBonds = New Collection
        a = Empty: ccy = "": reason = "": priorTrade = 0#: maxReceipt = firstDay: nisaAccount = ""
        If declaredCount = 0 Then reason = "無取引：取引通貨の明示確認が必要"
        If rawLast > 5 Then
            a = raw.Range("A6:L" & rawLast).Value2
            For r = 1 To UBound(a, 1)
                key = MMF銘柄_全銘柄行鍵(code, a, r)
                If Not counts.Exists(key) Then GoTo Invalid
                If CLng(counts(key)) <= 0 Then GoTo Invalid
                counts(key) = CLng(counts(key)) - 1: matched = matched + 1
                rowInfo = metadata(key): acct = CStr(rowInfo(0)): rowCcy = CStr(rowInfo(1))
                If ccy = "" Then ccy = rowCcy
                If ccy <> rowCcy Then reason = "複数取引通貨"
                d = MMF銘柄_差分日(a(r, 8))
                If d < declaredStart Or d > declaredEnd Then GoTo Invalid
                If d > maxReceipt Then maxReceipt = d
                buy = MMF銘柄_数値(a(r, 3)): sell = MMF銘柄_数値(a(r, 5))
                If (buy > 0# And sell > 0#) Or (buy = 0# And sell = 0#) Then GoTo Invalid
                originalKind = MMF銘柄_文字(a(r, 2)): kind = originalKind
                note = MMF銘柄_文字(a(r, 10))
                If acct <> "一般口座" And acct <> "特定口座" Then
                    reason = "NISA等：口座別計算の対応が必要"
                ElseIf MMF銘柄_原本口座候補(note) <> acct Or Left$(note, 4) = "NISA" Then
                    GoTo Invalid
                End If
                Select Case kind
                    Case "自動買付": kind = "買付"
                    Case "自動解約": kind = "売付"
                End Select
                Select Case kind
                    Case "買", "買付", "再投資", "累投"
                        If buy <= 0# Or sell <> 0# Then GoTo Invalid
                    Case "売", "売付", "売却"
                        If sell <= 0# Or buy <> 0# Then GoTo Invalid
                    Case Else
                        If reason = "" Then reason = "未対応取引：" & originalKind
                End Select
                If MMF銘柄_文字(a(r, 1)) = "" Then
                    If reason = "" Then reason = "約定日なし：取引日確認が必要"
                Else
                    tradeDay = MMF銘柄_差分日(a(r, 1))
                    If tradeDay < declaredStart Or tradeDay > declaredEnd Or tradeDay > d Then GoTo Invalid
                    If tradeDay < priorTrade Then reason = "約定日順の確認が必要"
                    priorTrade = tradeDay
                End If
                amount = MMF銘柄_数値(a(r, 6)): yen = MMF銘柄_数値(a(r, 7))
                If MMF銘柄_債券行候補(acct, rowCcy, originalKind, note, MMF銘柄_文字(a(r, 9)), buy, sell, amount, yen, a(r, 1)) Then
                    stagedBonds.Add Array("'" & code & "|" & rowCcy, "'" & label, acct, rowCcy, d, originalKind, buy - sell, _
                        a(r, 6), a(r, 7), "'" & sheetName, r + 5, "'" & note, openingQty, endingQty, _
                        "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), a(r, 1), "'" & MMF銘柄_文字(a(r, 9)))
                End If
                If MMF銘柄_分割行候補(acct, rowCcy, originalKind, note, buy, sell, amount, yen, a(r, 1), a(r, 4)) Then
                    stagedActions.Add Array("'" & code & "|JPY", "'" & label, acct, d, originalKind, buy - sell, _
                        "'" & sheetName, r + 5, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), "'" & note, openingQty, endingQty)
                    stagedMixed.Add Array("'" & code & "|JPY", "'" & label, acct, d, originalKind, buy - sell, _
                        "'" & sheetName, r + 5, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), "'" & note, openingQty, endingQty, 0#, Empty)
                ElseIf rowCcy = "JPY" And (acct = "一般口座" Or acct = "特定口座") And yen > 0# And yen = Fix(yen) And _
                       (amount = 0# Or amount = yen) And MMF銘柄_文字(a(r, 1)) <> "" And _
                       buy = Fix(buy) And sell = Fix(sell) Then
                    If (kind = "買" Or kind = "買付") And buy > 0# And sell = 0# Then
                        stagedMixed.Add Array("'" & code & "|JPY", "'" & label, acct, d, "買付", buy, _
                            "'" & sheetName, r + 5, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), "'" & note, openingQty, endingQty, yen, tradeDay)
                    ElseIf (kind = "売" Or kind = "売付" Or kind = "売却") And sell > 0# And buy = 0# Then
                        stagedMixed.Add Array("'" & code & "|JPY", "'" & label, acct, d, "売付", -sell, _
                            "'" & sheetName, r + 5, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), "'" & note, openingQty, endingQty, yen, tradeDay)
                    End If
                End If
                If openingQty = 0# And rowCcy = "JPY" And buy > 0# And sell = 0# And yen > 0# And _
                   (acct = "NISA（つみたて）" Or acct = "NISA（成長）") And Left$(note, Len(acct)) = acct And _
                   (originalKind = "定期買付" Or originalKind = "買" Or originalKind = "買付" Or originalKind = "自動買付") And _
                   MMF銘柄_文字(a(r, 1)) <> "" Then
                    If nisaAccount = "" Then nisaAccount = acct
                    If nisaAccount = acct Then
                        stagedNisa.Add Array("'" & code & "|JPY", "'" & label, acct, tradeDay, d, originalKind, buy, yen, _
                            "'" & sheetName, r + 5, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), "'" & MMF銘柄_文字(a(r, 9)))
                    End If
                End If
                If rowCcy = "JPY" Then
                    If amount > 0# And amount <> yen Then GoTo Invalid
                    amount = yen
                End If
                If amount <= 0# And reason = "" Then reason = "金額の確認が必要"
                If InStr(1, label, "債", vbTextCompare) > 0 Or InStr(1, note, "額面", vbTextCompare) > 0 Then reason = "債券：商品別処理の確認が必要"
                If reason = "" Then
                    fxType = ""
                    If rowCcy <> "JPY" And yen = 0# Then
                        If sell > 0# Then fxType = "TTB" Else fxType = "TTS"
                    End If
                    item = Array("'" & code & "|" & rowCcy, "'" & label, rowCcy, acct, tradeDay, kind, _
                        a(r, 3), a(r, 4), a(r, 5), amount, a(r, 7), fxType, Empty, _
                        "'" & note & "／原本区分：" & originalKind & "／出典：" & MMF銘柄_文字(a(r, 11)) & " p." & MMF銘柄_文字(a(r, 12)) & "／原本行：" & sheetName & "!" & r + 5, _
                        Empty, Empty, "'" & sheetName, r + 5, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), acct & "（参考）", d, "'" & MMF銘柄_文字(a(r, 9)))
                    stagedRows.Add item
                End If
            Next r
        End If
        ' Every security, including excluded securities, must reconcile by settlement date.
        prevQty = openingQty: prior = firstDay: hits = 0
        For j = 1 To UBound(b, 1)
            If MMF銘柄_文字(b(j, 2)) = code Then
                d = MMF銘柄_差分日(b(j, 1))
                If d <= prior Or Abs(prevQty - CDbl(b(j, 4))) > 0.000001 Then GoTo Invalid
                actualDelta = 0#
                If IsArray(a) Then
                    For r = 1 To UBound(a, 1)
                        qty = CDbl(a(r, 8))
                        If qty > prior And qty <= d Then actualDelta = actualDelta + MMF銘柄_数値(a(r, 3)) - MMF銘柄_数値(a(r, 5))
                    Next r
                End If
                If Abs(actualDelta - CDbl(b(j, 5))) > 0.000001 Or Abs(prevQty + actualDelta - CDbl(b(j, 6))) > 0.000001 Then GoTo Invalid
                prevQty = CDbl(b(j, 6)): prior = d: hits = hits + 1
            End If
        Next j
        If hits = 0 Or prior < maxReceipt Or Abs(prevQty - endingQty) > 0.000001 Then GoTo Invalid
        If endingQty > 0# And prior <> lastDay Then GoTo Invalid
        If Not actionRows Is Nothing And declaredCount > 0 And stagedActions.Count = declaredCount And _
           ccy = "JPY" And openingQty > 0# And endingQty > 0# Then
            For Each item In stagedActions
                actionRows.Add item
            Next item
        End If
        If Not mixedRows Is Nothing And stagedActions.Count > 0 And stagedActions.Count < declaredCount And _
           stagedMixed.Count = declaredCount And ccy = "JPY" Then
            For Each item In stagedMixed
                mixedRows.Add item
            Next item
        End If
        If Not bondRows Is Nothing And declaredCount > 0 And stagedBonds.Count = declaredCount Then
            If reason = "債券：商品別処理の確認が必要" And ccy <> "" Then
                For Each item In stagedBonds
                    If CStr(item(3)) <> ccy Then GoTo Invalid
                Next item
                For Each item In stagedBonds
                    bondRows.Add item
                Next item
            End If
        End If
        If reason = "" Then
            If stagedRows.Count <> declaredCount Then GoTo Invalid
            For Each item In stagedRows
                trades.Add item
            Next item
            openings.Add Array("'" & code & "|" & ccy, "'" & label, ccy, "一般口座", Empty, Empty, Empty, Empty, openingQty, Empty, Empty)
            openings.Add Array("'" & code & "|" & ccy, "'" & label, ccy, "特定口座", Empty, Empty, Empty, Empty, openingQty, Empty, Empty)
            scope.Add Array("'" & code, "'" & label, "'" & sheetName, declaredCount, ccy, openingQty, endingQty, "取込対象", "期首・口座配分・金額確認待ち")
        ElseIf Not nisaRows Is Nothing And declaredCount > 0 And stagedNisa.Count = declaredCount And _
               ccy = "JPY" And openingQty = 0# And reason = "NISA等：口座別計算の対応が必要" Then
            For Each item In stagedNisa
                nisaRows.Add item
            Next item
            scope.Add Array("'" & code, "'" & label, "'" & sheetName, declaredCount, ccy, openingQty, endingQty, "NISA参考候補", "一般・特定口座とは別管理")
        Else
            scope.Add Array("'" & code, "'" & label, "'" & sheetName, declaredCount, ccy, openingQty, endingQty, "未取込", "'" & reason)
        End If
    Next i
    If matched <> sourceCount Then GoTo Invalid
    For Each rowKey In counts.Keys
        If CLng(counts(rowKey)) <> 0 Then GoTo Invalid
    Next rowKey
    For Each raw In source.Worksheets
        Select Case raw.Name
            Case "取引一覧（統合）", "分配金・配当・利金（参考）", "資金移動・その他（参考）"
                ' The reference views share A:L, but are not separate security ledgers.
                If sheets.Exists(raw.Name) Then GoTo Invalid
            Case Else
                If MMF銘柄_原本見出し(raw, labels) Then
                    If Not sheets.Exists(raw.Name) Then GoTo Invalid
                End If
        End Select
    Next raw
    If commonStart = 0# Then GoTo Invalid
    coverageStart = commonStart
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 967, , "全銘柄形式の原本照合が不一致です。銘柄コード：" & code & "（元台帳は変更しません）"
End Sub


' Import selection only operates on fully validated native records. Never edits the original.
Private Function MMF銘柄_選択キー(ByVal value As Variant) As String
    Dim t As String
    t = CStr(value)
    If Left$(t, 1) = "'" Then t = Mid$(t, 2)
    MMF銘柄_選択キー = t
End Function

Private Function MMF銘柄_範囲行キー(ByVal item As Variant, ByVal allSecurity As Boolean) As String
    MMF銘柄_範囲行キー = MMF銘柄_選択キー(item(0))
    If allSecurity Then MMF銘柄_範囲行キー = MMF銘柄_範囲行キー & "|" & CStr(item(4))
End Function

' Retain opening quantity evidence but never infer acquisition cost or account allocation.
' For a later start, carry forward only pre-start transaction quantities (trade-date basis).
Private Sub MMF銘柄_対象絞込(ByRef trades As Collection, ByRef openings As Collection, _
                            ByVal selected As Object, ByVal startDay As Double, ByVal endDay As Double, _
                            ByVal sourceStart As Double, ByVal sourceEnd As Double)
    Dim keptTrades As New Collection, keptOpening As New Collection
    Dim totalBefore As Object, accountBefore As Object, counts As Object, available As Object
    Dim item As Variant, key As Variant, code As String, acctKey As String, d As Double, delta As Double, v As Double
    If startDay < sourceStart Or endDay > sourceEnd Or startDay > endDay Or startDay <> Fix(startDay) Or endDay <> Fix(endDay) Then _
        Err.Raise vbObjectError + 967, , "対象期間は原本の収録期間内で指定してください。"
    If selected.Count = 0 Then Err.Raise vbObjectError + 967, , "取込銘柄を1件以上選択してください。"
    Set totalBefore = CreateObject("Scripting.Dictionary"): Set accountBefore = CreateObject("Scripting.Dictionary")
    Set counts = CreateObject("Scripting.Dictionary"): Set available = CreateObject("Scripting.Dictionary")
    For Each item In openings
        code = MMF銘柄_選択キー(item(0))
        If Not available.Exists(code) Then available.Add code, True
    Next item
    For Each key In selected.Keys
        If Not available.Exists(CStr(key)) Then Err.Raise vbObjectError + 967, , "取込未対応の銘柄が選択されています。"
        totalBefore.Add CStr(key), 0#: counts.Add CStr(key), 0&
    Next key
    For Each item In trades
        code = MMF銘柄_選択キー(item(0))
        If selected.Exists(code) Then
            d = MMF銘柄_差分日(item(4))
            If d < startDay Then
                delta = MMF銘柄_数値(item(6)) - MMF銘柄_数値(item(8))
                totalBefore(code) = CDbl(totalBefore(code)) + delta
                acctKey = code & Chr$(30) & CStr(item(3))
                If Not accountBefore.Exists(acctKey) Then accountBefore.Add acctKey, 0#
                accountBefore(acctKey) = CDbl(accountBefore(acctKey)) + delta
            ElseIf d <= endDay Then
                keptTrades.Add item
                counts(code) = CLng(counts(code)) + 1
            End If
        End If
    Next item
    For Each item In openings
        code = MMF銘柄_選択キー(item(0))
        If selected.Exists(code) Then
            If Not IsEmpty(item(9)) Then
                If MMF銘柄_無取引日(item(9)) < endDay Then Err.Raise vbObjectError + 967, , "無取引銘柄の原本基準日を超えています：" & code
            End If
            v = MMF銘柄_数値(item(8)) + CDbl(totalBefore(code))
            If v < -0.000001 Then Err.Raise vbObjectError + 967, , "対象開始前の数量が負になります。移管等の履歴を確認してください：" & code
            If Abs(v) < 0.000001 Then v = 0#
            item(8) = v
            ' An existing account-specific quantity reference may be carried forward, not invented.
            If Not IsEmpty(item(10)) Then
                acctKey = code & Chr$(30) & CStr(item(3))
                v = MMF銘柄_数値(item(10))
                If accountBefore.Exists(acctKey) Then v = v + CDbl(accountBefore(acctKey))
                If v < -0.000001 Then Err.Raise vbObjectError + 967, , "口座別の対象開始数量が負になります：" & code
                If Abs(v) < 0.000001 Then v = 0#
                item(10) = v
            End If
            If CLng(counts(code)) = 0 Then item(9) = endDay
            item(4) = Empty: item(5) = Empty: item(6) = Empty: item(7) = Empty
            keptOpening.Add item
        End If
    Next item
    If keptOpening.Count <> 2 * selected.Count Then Err.Raise vbObjectError + 967, , "選択銘柄の両口座情報が不一致です。"
    Set trades = keptTrades: Set openings = keptOpening
End Sub

Private Function MMF銘柄_選択日入力(ByVal prompt As String, ByVal defaultDay As Double) As Double
    Dim result As Variant, t As String
    result = Application.InputBox(prompt, "取込対象期間（約定日）", Format$(CDate(defaultDay), "yyyy/mm/dd"), Type:=2)
    If VarType(result) = vbBoolean Then Err.Raise vbObjectError + 967, , "取込対象の選択を中止しました。"
    t = Trim$(CStr(result))
    If Not t Like "####/##/##" Then Err.Raise vbObjectError + 967, , "日付は yyyy/mm/dd 形式で入力してください。"
    MMF銘柄_選択日入力 = MMF銘柄_全銘柄期間日("日（" & t & "）", "日")
End Function


' A validated zero-trade security may be registered only after explicit
' currency and taxable-account scope confirmation; never infer currency from valuation.
Private Function MMF銘柄_無取引選択可能(ByVal item As Variant) As Boolean
    If CStr(item(7)) <> "未取込" Or CStr(item(8)) <> "'無取引：取引通貨の明示確認が必要" Then Exit Function
    If CDbl(item(3)) <> 0# Or CStr(item(4)) <> "" Then Exit Function
    If CDbl(item(5)) <= 0# Or Abs(CDbl(item(5)) - CDbl(item(6))) > 0.000001 Then Exit Function
    MMF銘柄_無取引選択可能 = True
End Function

Private Function MMF銘柄_無取引選択追加(ByVal item As Variant, ByVal ccy As String, _
                                          ByVal closingDay As Double, ByVal openings As Collection) As String
    Dim code As String
    If Not MMF銘柄_無取引選択可能(item) Then Err.Raise vbObjectError + 967, , "無取引保有銘柄の原本条件が不一致です。"
    If Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 967, , "通貨コードを半角英字3文字で確認してください。"
    closingDay = MMF銘柄_差分日(closingDay)
    code = MMF銘柄_選択キー(item(0)) & "|" & ccy
    openings.Add Array("'" & code, item(1), ccy, "一般口座", Empty, Empty, Empty, Empty, CDbl(item(5)), closingDay, Empty)
    openings.Add Array("'" & code, item(1), ccy, "特定口座", Empty, Empty, Empty, Empty, CDbl(item(5)), closingDay, Empty)
    MMF銘柄_無取引選択追加 = code
End Function


' Keep NISA purchase history separate from the taxable ledger. No tax-cost
' or annual allowance calculation is performed by this reference report.
Private Sub MMF銘柄_NISA範囲(ByVal rows As Collection, ByVal selected As Object, _
                          ByVal startDay As Double, ByVal endDay As Double, _
                          ByRef details As Collection, ByRef totals As Object)
    Dim item As Variant, code As String, v As Variant, d As Double, k As Variant
    Set details = New Collection: Set totals = CreateObject("Scripting.Dictionary")
    If startDay > endDay Then Err.Raise vbObjectError + 967, , "NISA対象期間が不正です。"
    For Each item In rows
        code = MMF銘柄_選択キー(item(0))
        If selected.Exists(code) Then
            If Not totals.Exists(code) Then totals.Add code, Array(item(0), item(1), item(2), 0#, 0#, 0#, 0#, 0&)
            v = totals(code)
            If CStr(v(2)) <> CStr(item(2)) Then Err.Raise vbObjectError + 967, , "NISA口座の混在は未対応です。"
            d = MMF銘柄_差分日(item(3))
            If d < startDay Then
                v(3) = CDbl(v(3)) + CDbl(item(6)): v(4) = CDbl(v(4)) + CDbl(item(7))
            ElseIf d <= endDay Then
                details.Add item
                v(5) = CDbl(v(5)) + CDbl(item(6)): v(6) = CDbl(v(6)) + CDbl(item(7)): v(7) = CLng(v(7)) + 1
            End If
            totals(code) = v
        End If
    Next item
    If totals.Count <> selected.Count Then Err.Raise vbObjectError + 967, , "NISA選択銘柄の明細がありません。"
End Sub

Private Sub MMF銘柄_NISA参考表(ByVal ws As Worksheet, ByVal details As Collection, ByVal totals As Object, _
                             ByVal startDay As Double, ByVal endDay As Double)
    Dim item As Variant, k As Variant, r As Long, c As Long, data() As Variant, firstDetail As Long
    ws.Name = "NISA取引（参考）"
    ws.Range("A1").Value2 = "NISA購入・保有記録（参考・課税口座の取得費計算対象外）"
    ws.Range("A2").Value2 = Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(endDay), "yyyy/mm/dd") & "（約定日）"
    ws.Range("A3").Value2 = "原本円貨額の合計です。税務取得費・非課税枠・売却損益の計算ではありません。"
    ws.Range("A4:I4").Value = Array("銘柄コード", "銘柄名", "NISA口座", "開始数量", "開始前購入額", "期間購入数量", "期間購入額", "終了数量", "期間取引数")
    r = 5
    For Each k In totals.Keys
        item = totals(k)
        ws.Cells(r, 1).Resize(1, 9).Value = Array(item(0), item(1), item(2), item(3), item(4), item(5), item(6), CDbl(item(3)) + CDbl(item(5)), item(7))
        r = r + 1
    Next k
    firstDetail = r + 2
    ws.Cells(firstDetail, 1).Resize(1, 13).Value = Array("銘柄コード", "銘柄名", "NISA口座", "約定日", "受渡日", "原本取引区分", "購入数量", "原本円貨額", "元シート", "原本行", "出典PDF", "PDF頁", "原本金額欄")
    If details.Count > 0 Then
        ReDim data(1 To details.Count, 1 To 13)
        For r = 1 To details.Count
            item = details(r)
            For c = 1 To 13
                data(r, c) = item(c - 1)
            Next c
        Next r
        ws.Cells(firstDetail + 1, 1).Resize(details.Count, 13).Value2 = data
        ws.Range(ws.Cells(firstDetail + 1, 4), ws.Cells(firstDetail + details.Count, 5)).NumberFormat = "yyyy/mm/dd"
    End If
    ws.Range("A4:I4").Interior.Color = RGB(31, 70, 95): ws.Range("A4:I4").Font.Color = vbWhite
    ws.Cells(firstDetail, 1).Resize(1, 13).Interior.Color = RGB(31, 70, 95)
    ws.Cells(firstDetail, 1).Resize(1, 13).Font.Color = vbWhite
    ws.Columns("A").ColumnWidth = 22: ws.Columns("B").ColumnWidth = 42
    ws.Columns("C:M").ColumnWidth = 17
    ws.Protect Password:="1234"
End Sub


Private Function MMF銘柄_分割実額入力(ByVal prompt As String) As Double
    Dim v As Variant
    v = Application.InputBox(prompt & vbCrLf & "ゼロの場合も0を入力してください。", "原本期首（分割・併合）", Type:=1)
    If VarType(v) = vbBoolean Then Err.Raise vbObjectError + 967, , "分割・併合の入力を中止しました。"
    If Not IsNumeric(v) Then Err.Raise vbObjectError + 967, , "数値を入力してください。"
    MMF銘柄_分割実額入力 = CDbl(v)
End Function

Private Sub MMF銘柄_分割選択試算(ByVal groups As Object, ByVal picked As Object, _
                           ByVal sourceStart As Double, ByVal startDay As Double, ByVal endDay As Double, _
                           ByRef summaries As Collection, ByRef events As Collection, ByRef evidenceRows As Collection)
    Dim k As Variant, item As Variant, detail As Collection, rows As Collection, v As Variant
    Dim label As String, g As Double, gc As Double, sp As Double, sc As Double
    Set summaries = New Collection: Set events = New Collection: Set evidenceRows = New Collection
    For Each k In picked.Keys
        Set rows = groups(k): item = rows(1)
        label = MMF銘柄_選択キー(item(1))
        If MsgBox(label & vbCrLf & "原本期間の全数量異動が株式分割・併合のみであり、端数処分・現金交付・移管・NISA等がないことを資料で確認しましたか？" & vbCrLf & _
            "原本開始時点の両口座の数量と実額取得費を入力します。結果は独立した試算表です。", vbYesNo + vbDefaultButton2 + vbExclamation, "分割・併合の確認") <> vbYes Then _
            Err.Raise vbObjectError + 967, , "分割・併合の確認を中止しました。"
        g = MMF銘柄_分割実額入力(label & "／" & Format$(CDate(sourceStart), "yyyy/mm/dd") & "開始前／一般口座数量（原本両口座合計 " & item(11) & "）")
        gc = MMF銘柄_分割実額入力(label & "／一般口座の原本期首円貨取得費総額")
        sp = MMF銘柄_分割実額入力(label & "／原本期首特定口座数量")
        sc = MMF銘柄_分割実額入力(label & "／特定口座の原本期首円貨取得費総額")
        v = MMF銘柄_分割併合試算(rows, g, gc, sp, sc, startDay, endDay, True, detail)
        summaries.Add Array(item(0), item(1), "一般口座", g, v(0), v(2), v(4), IIf(v(2) = 0#, Empty, v(4) / IIf(v(2) = 0#, 1#, v(2))))
        summaries.Add Array(item(0), item(1), "特定口座", sp, v(1), v(3), v(5), IIf(v(3) = 0#, Empty, v(5) / IIf(v(3) = 0#, 1#, v(3))))
        For Each v In detail
            events.Add Array("'" & CStr(k), v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7))
        Next v
        For Each v In rows
            evidenceRows.Add v
        Next v
    Next k
End Sub

Private Sub MMF銘柄_分割表行(ByVal ws As Worksheet, ByVal top As Long, ByVal rows As Collection, ByVal width As Long)
    Dim r As Long, c As Long, item As Variant, data() As Variant
    If rows.Count = 0 Then Exit Sub
    ReDim data(1 To rows.Count, 1 To width)
    For r = 1 To rows.Count
        item = rows(r)
        For c = 1 To width
            data(r, c) = item(c - 1)
        Next c
    Next r
    ws.Cells(top, 1).Resize(rows.Count, width).Value2 = data
End Sub

Private Sub MMF銘柄_分割試算表(ByVal ws As Worksheet, ByVal summaries As Collection, ByVal events As Collection, _
                          ByVal evidenceRows As Collection, ByVal sourceStart As Double, ByVal startDay As Double, ByVal endDay As Double)
    Dim r As Long, e As Long
    ws.Name = "株式分割併合（試算）"
    ws.Range("A1").Value2 = "株式分割・併合の口座別取得費試算（独立表・申告資料不可）"
    ws.Range("A2").Value2 = "対象期間（受渡日）：" & Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(endDay), "yyyy/mm/dd")
    ws.Range("A3").Value2 = "原本開始 " & Format$(CDate(sourceStart), "yyyy/mm/dd") & " 前の実額取得費を使用。端数処分・現金交付なしの確認が前提。単価は未丸め。"
    ws.Range("A4:H4").Value = Array("銘柄コード", "銘柄名", "口座", "原本期首数量", "対象開始数量", "対象終了数量", "取得費総額（円）", "終了単価（円・未丸め）")
    Call MMF銘柄_分割表行(ws, 5, summaries, 8)
    r = 7 + summaries.Count
    ws.Cells(r, 1).Resize(1, 9).Value = Array("銘柄コード", "受渡日", "口座", "異動前数量", "同日純増減", "異動後数量", "取得費総額（円）", "異動後単価（円）", "原本行数")
    Call MMF銘柄_分割表行(ws, r + 1, events, 9)
    If events.Count > 0 Then ws.Cells(r + 1, 2).Resize(events.Count, 1).NumberFormat = "yyyy/mm/dd"
    e = r + events.Count + 3
    ws.Cells(e - 1, 1).Value2 = "照合用原本全期間の数量異動（対象期間外も含む）"
    ws.Cells(e, 1).Resize(1, 13).Value = Array("銘柄コード", "銘柄名", "口座", "受渡日", "原本区分", "数量増減", "元シート", "原本行", "出典PDF", "PDF頁", "備考", "原本期首合計", "原本期末合計")
    Call MMF銘柄_分割表行(ws, e + 1, evidenceRows, 13)
    If evidenceRows.Count > 0 Then ws.Cells(e + 1, 4).Resize(evidenceRows.Count, 1).NumberFormat = "yyyy/mm/dd"
    ws.Range("A4:H4").Interior.Color = RGB(31, 70, 95): ws.Range("A4:H4").Font.Color = vbWhite
    ws.Cells(r, 1).Resize(1, 9).Interior.Color = RGB(31, 70, 95): ws.Cells(r, 1).Resize(1, 9).Font.Color = vbWhite
    ws.Cells(e, 1).Resize(1, 13).Interior.Color = RGB(31, 70, 95): ws.Cells(e, 1).Resize(1, 13).Font.Color = vbWhite
    ws.Columns("A").ColumnWidth = 23: ws.Columns("B").ColumnWidth = 42
    ws.Columns("C:M").ColumnWidth = 20: ws.Columns("K").ColumnWidth = 55
    ws.Protect Password:="1234"
End Sub


Private Sub MMF銘柄_混在選択試算(ByVal groups As Object, ByVal picked As Object, _
                           ByVal sourceStart As Double, ByVal startDay As Double, ByVal endDay As Double, _
                           ByRef summaries As Collection, ByRef events As Collection, ByRef evidenceRows As Collection)
    Dim k As Variant, item As Variant, detail As Collection, rows As Collection, v As Variant, rec As Variant
    Dim label As String, g As Double, gc As Double, sp As Double, sc As Double
    Set summaries = New Collection: Set events = New Collection: Set evidenceRows = New Collection
    For Each k In picked.Keys
        Set rows = groups(k): item = rows(1): label = MMF銘柄_選択キー(item(1))
        If MsgBox(label & vbCrLf & "円建て1株単位の株式で、金額は取得・譲渡に必要な費用反映済み、現金交付・端数処分・移管なしと確認しましたか？" & vbCrLf & _
            "受渡日順の独立試算です。申告用まとめには連携しません。", vbYesNo + vbDefaultButton2 + vbExclamation, "売買・分割混在確認") <> vbYes Then _
            Err.Raise vbObjectError + 967, , "混在試算の確認を中止しました。"
        g = MMF銘柄_分割実額入力(label & "／" & Format$(CDate(sourceStart), "yyyy/mm/dd") & "開始前／一般口座数量（原本両口座合計 " & item(11) & "）")
        gc = MMF銘柄_分割実額入力(label & "／一般口座の原本期首円貨取得費総額")
        sp = MMF銘柄_分割実額入力(label & "／原本期首特定口座数量")
        sc = MMF銘柄_分割実額入力(label & "／特定口座の原本期首円貨取得費総額")
        v = MMF銘柄_売買分割混在試算(rows, g, gc, sp, sc, startDay, endDay, True, detail)
        summaries.Add Array(item(0), item(1), "一般口座", g, gc, v(0), v(2), v(4), v(6))
        summaries.Add Array(item(0), item(1), "特定口座", sp, sc, v(1), v(3), v(5), v(7))
        For Each rec In detail
            events.Add Array("'" & CStr(k), rec(0), rec(1), rec(2), rec(3), rec(4), rec(5), rec(6), rec(7), rec(8), rec(9), rec(10))
        Next rec
        For Each rec In rows
            evidenceRows.Add rec
        Next rec
    Next k
End Sub

' Reference only: the mixed trial uses settlement dates, not an approved tax report.
Private Function MMF銘柄_混在終了単価(ByVal qty As Double, ByVal cost As Double, ByVal generalAccount As Boolean) As Variant
    Dim rawUnit As Variant, yenUnit As Variant
    If qty = 0# And cost = 0# Then
        MMF銘柄_混在終了単価 = Array(Empty, Empty)
        Exit Function
    End If
    If qty <= 0# Or cost <= 0# Or qty <> Fix(qty) Or cost <> Fix(cost) Then _
        Err.Raise vbObjectError + 967, , "混在試算の終了数量・取得費が不正です。"
    rawUnit = CDec(cost) / CDec(qty)
    yenUnit = Empty
    If generalAccount Then
        yenUnit = Fix(rawUnit)
        If yenUnit * CDec(qty) < CDec(cost) Then yenUnit = yenUnit + CDec(1)
        yenUnit = CDbl(yenUnit)
    End If
    MMF銘柄_混在終了単価 = Array(CDbl(rawUnit), yenUnit)
End Function

Private Sub MMF銘柄_混在試算表(ByVal ws As Worksheet, ByVal summaries As Collection, ByVal events As Collection, _
                          ByVal evidenceRows As Collection, ByVal sourceStart As Double, ByVal startDay As Double, ByVal endDay As Double)
    Dim r As Long, e As Long, i As Long, rec As Variant, units As Variant
    ws.Name = "売買分割混在（試算）"
    ws.Range("A1").Value2 = "売買・分割併合の口座別試算（独立表・申告資料不可）"
    ws.Range("A2").Value2 = "対象期間（受渡日）：" & Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(endDay), "yyyy/mm/dd")
    ws.Range("A3").Value2 = "原本開始 " & Format$(CDate(sourceStart), "yyyy/mm/dd") & " 前の実額取得費。1株単位・費用反映済み・現金交付なしが前提。"
    ws.Range("A4:I4").Value = Array("銘柄コード", "銘柄名", "口座", "原本期首数量", "原本期首取得費", "対象開始数量", "対象開始取得費", "対象終了数量", "対象終了取得費")
    Call MMF銘柄_分割表行(ws, 5, summaries, 9)
    ws.Range("J4:K4").Value = Array("終了単価（円・未丸め）", "一般口座1円切上げ（参考）")
    For i = 1 To summaries.Count
        rec = summaries(i)
        units = MMF銘柄_混在終了単価(CDbl(rec(7)), CDbl(rec(8)), CStr(rec(2)) = "一般口座")
        ws.Cells(i + 4, 10).Value2 = units(0)
        ws.Cells(i + 4, 11).Value2 = units(1)
    Next i
    If summaries.Count > 0 Then
        ws.Range("J5:J" & 4 + summaries.Count).NumberFormat = "0.000000"
        ws.Range("K5:K" & 4 + summaries.Count).NumberFormat = "0"
    End If
    r = 7 + summaries.Count
    ws.Cells(r, 1).Resize(1, 12).Value = Array("銘柄コード", "受渡日", "口座", "区分", "異動前数量", "純増減", "異動後数量", "円貨対価", "譲渡取得費", "譲渡損益", "残存取得費", "原本行数")
    Call MMF銘柄_分割表行(ws, r + 1, events, 12)
    If events.Count > 0 Then ws.Cells(r + 1, 2).Resize(events.Count, 1).NumberFormat = "yyyy/mm/dd"
    e = r + events.Count + 3
    ws.Cells(e - 1, 1).Value2 = "照合用原本全期間の明細（対象期間外も含む）"
    ws.Cells(e, 1).Resize(1, 15).Value = Array("銘柄コード", "銘柄名", "口座", "受渡日", "区分", "数量増減", "元シート", "原本行", "出典PDF", "PDF頁", "備考", "原本期首合計", "原本期末合計", "円貨額", "約定日")
    Call MMF銘柄_分割表行(ws, e + 1, evidenceRows, 15)
    If evidenceRows.Count > 0 Then
        ws.Cells(e + 1, 4).Resize(evidenceRows.Count, 1).NumberFormat = "yyyy/mm/dd"
        ws.Cells(e + 1, 15).Resize(evidenceRows.Count, 1).NumberFormat = "yyyy/mm/dd"
    End If
    ws.Range("A4:K4").Interior.Color = RGB(31, 70, 95): ws.Range("A4:K4").Font.Color = vbWhite
    ws.Cells(r, 1).Resize(1, 12).Interior.Color = RGB(31, 70, 95): ws.Cells(r, 1).Resize(1, 12).Font.Color = vbWhite
    ws.Cells(e, 1).Resize(1, 15).Interior.Color = RGB(31, 70, 95): ws.Cells(e, 1).Resize(1, 15).Font.Color = vbWhite
    ws.Columns("A").ColumnWidth = 23: ws.Columns("B").ColumnWidth = 42
    ws.Columns("C:O").ColumnWidth = 20: ws.Columns("K").ColumnWidth = 48
    ws.Protect Password:="1234"
End Sub


Private Sub MMF銘柄_債券選択試算(ByVal groups As Object, ByVal picked As Object, _
                           ByVal sourceStart As Double, ByVal startDay As Double, ByVal endDay As Double, _
                           ByRef summaries As Collection, ByRef events As Collection, ByRef evidenceRows As Collection)
    Dim k As Variant, item As Variant, detail As Collection, rows As Collection, v As Variant, rec As Variant
    Dim label As String, g As Double, gc As Double, sp As Double, sc As Double, amount As Double
    Dim amounts As Object, rowKey As String, prompt As String
    Set summaries = New Collection: Set events = New Collection: Set evidenceRows = New Collection
    For Each k In picked.Keys
        Set rows = groups(k): item = rows(1): label = MMF銘柄_選択キー(item(1))
        If MsgBox(label & vbCrLf & "買付・募集・口座別全額償還のみの債券で、額面・実額取得費・元本と利金等の区分を原本で確認しましたか？" & vbCrLf & _
            "円貨額は全明細について確認済み実額を入力します。税務区分の判定・自動為替換算は行わない独立試算です。", vbYesNo + vbDefaultButton2 + vbExclamation, "債券試算確認") <> vbYes Then _
            Err.Raise vbObjectError + 967, , "債券試算の確認を中止しました。"
        g = MMF銘柄_分割実額入力(label & "／" & Format$(CDate(sourceStart), "yyyy/mm/dd") & "開始前／一般口座額面数量（原本両口座合計 " & item(12) & "）")
        gc = MMF銘柄_分割実額入力(label & "／一般口座の原本期首円貨取得費総額")
        sp = MMF銘柄_分割実額入力(label & "／原本期首特定口座額面数量")
        sc = MMF銘柄_分割実額入力(label & "／特定口座の原本期首円貨取得費総額")
        Set amounts = CreateObject("Scripting.Dictionary")
        For Each rec In rows
            rowKey = MMF銘柄_選択キー(rec(9)) & "|" & CStr(rec(10))
            prompt = label & "／" & Format$(CDate(rec(4)), "yyyy/mm/dd") & "／" & rec(2) & "／" & rec(5) & vbCrLf & _
                "原本額面増減 " & rec(6) & " " & rec(3) & "、外貨額 " & CStr(rec(7)) & "、円貨額 " & CStr(rec(8)) & vbCrLf & _
                "原本 " & rowKey & "／" & MMF銘柄_選択キー(rec(14)) & " p." & MMF銘柄_選択キー(rec(15)) & vbCrLf
            If CStr(rec(5)) = "募集" Or CStr(rec(5)) = "買" Or CStr(rec(5)) = "買付" Then
                prompt = prompt & "確認済み円貨取得費（必要費用を反映、利金等を除く）"
            Else
                prompt = prompt & "確認済み償還元本の円貨額（利金・経過利息等を除く）"
            End If
            amount = MMF銘柄_分割実額入力(prompt)
            If amounts.Exists(rowKey) Then Err.Raise vbObjectError + 967, , "債券原本行が重複しています。"
            amounts.Add rowKey, amount
            evidenceRows.Add Array(rec(0), rec(1), rec(2), rec(3), rec(4), rec(5), rec(6), rec(7), rec(8), rec(9), rec(10), rec(11), rec(12), rec(13), rec(14), rec(15), rec(16), rec(17), amount)
        Next rec
        v = MMF銘柄_債券全額償還試算(rows, amounts, g, gc, sp, sc, startDay, endDay, True, detail)
        summaries.Add Array(item(0), item(1), "一般口座", item(3), g, gc, v(0), v(2), v(4), v(6))
        summaries.Add Array(item(0), item(1), "特定口座", item(3), sp, sc, v(1), v(3), v(5), v(7))
        For Each rec In detail
            events.Add Array("'" & CStr(k), rec(0), rec(1), rec(2), rec(3), rec(4), rec(5), rec(6), rec(7), rec(8), rec(9), "'" & CStr(rec(10)))
        Next rec
    Next k
End Sub

Private Sub MMF銘柄_債券試算表(ByVal ws As Worksheet, ByVal summaries As Collection, ByVal events As Collection, _
                          ByVal evidenceRows As Collection, ByVal sourceStart As Double, ByVal startDay As Double, ByVal endDay As Double)
    Dim r As Long, e As Long
    ws.Name = "債券募集償還（試算）"
    ws.Range("A1").Value2 = "債券買付・募集・全額償還の口座別試算（独立表・申告資料不可）"
    ws.Range("A2").Value2 = "対象期間（受渡日）：" & Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(endDay), "yyyy/mm/dd")
    ws.Range("A3").Value2 = "原本開始 " & Format$(CDate(sourceStart), "yyyy/mm/dd") & " 前の実額取得費。確認済み円貨額を使用。税務区分・自動為替換算なし。"
    ws.Range("A4:J4").Value = Array("銘柄コード", "銘柄名", "口座", "通貨", "原本期首額面", "原本期首円貨取得費", "対象開始額面", "対象開始取得費", "対象終了額面", "対象終了取得費")
    Call MMF銘柄_分割表行(ws, 5, summaries, 10)
    r = 7 + summaries.Count
    ws.Cells(r, 1).Resize(1, 12).Value = Array("銘柄コード", "受渡日", "口座", "区分", "異動前額面", "純増減", "異動後額面", "確認済円貨額", "償還取得費", "償還差額（参考）", "残存取得費", "原本行キー")
    Call MMF銘柄_分割表行(ws, r + 1, events, 12)
    If events.Count > 0 Then ws.Cells(r + 1, 2).Resize(events.Count, 1).NumberFormat = "yyyy/mm/dd"
    e = r + events.Count + 3
    ws.Cells(e - 1, 1).Value2 = "原本全期間の明細と確認済み円貨額（対象期間外も含む）"
    ws.Cells(e, 1).Resize(1, 19).Value = Array("銘柄コード", "銘柄名", "口座", "通貨", "受渡日", "原本区分", "額面増減", "原本外貨額", "原本円貨額", "元シート", "原本行", "備考", "原本期首合計", "原本期末合計", "出典PDF", "PDF頁", "約定日", "原本金額欄", "確認済円貨額")
    Call MMF銘柄_分割表行(ws, e + 1, evidenceRows, 19)
    If evidenceRows.Count > 0 Then
        ws.Cells(e + 1, 5).Resize(evidenceRows.Count, 1).NumberFormat = "yyyy/mm/dd"
        ws.Cells(e + 1, 17).Resize(evidenceRows.Count, 1).NumberFormat = "yyyy/mm/dd"
    End If
    ws.Range("A4:J4").Interior.Color = RGB(31, 70, 95): ws.Range("A4:J4").Font.Color = vbWhite
    ws.Cells(r, 1).Resize(1, 12).Interior.Color = RGB(31, 70, 95): ws.Cells(r, 1).Resize(1, 12).Font.Color = vbWhite
    ws.Cells(e, 1).Resize(1, 19).Interior.Color = RGB(31, 70, 95): ws.Cells(e, 1).Resize(1, 19).Font.Color = vbWhite
    ws.Columns("A").ColumnWidth = 23: ws.Columns("B").ColumnWidth = 42
    ws.Columns("C:S").ColumnWidth = 20: ws.Columns("L").ColumnWidth = 45
    ws.Protect Password:="1234"
End Sub

Private Sub MMF銘柄_選択画面(ByRef trades As Collection, ByRef openings As Collection, ByRef scope As Collection, _
                            ByVal allSecurity As Boolean, ByVal sourceStart As Double, ByVal sourceEnd As Double, _
                            ByRef startDay As Double, ByRef endDay As Double, ByRef limited As Boolean, _
                            ByVal nisaRows As Collection, ByRef nisaDetails As Collection, ByRef nisaTotals As Object, _
                            ByVal actionRows As Collection, ByRef actionSummaries As Collection, ByRef actionEvents As Collection, ByRef actionEvidence As Collection, _
                            ByVal mixedRows As Collection, ByRef mixedSummaries As Collection, ByRef mixedEvents As Collection, ByRef mixedEvidence As Collection, _
                            ByVal bondRows As Collection, ByRef bondSummaries As Collection, ByRef bondEvents As Collection, ByRef bondEvidence As Collection)
    Dim ws As Worksheet, picked As Range, allowed As Range, overlap As Range, cell As Range
    Dim eligible As Object, selected As Object, countRaw As Object, countKept As Object, endQty As Object, beginQty As Object
    Dim updatedScope As New Collection, item As Variant, key As Variant, code As String, rowNo As Long, pass As Long
    Dim holding As Object, confirmedCurrency As Object, answer As Variant, ccy As String, actualCode As String
    Dim nisaEligible As Object, nisaSelected As Object, nisaTotal As Variant, lastHolding As Long
    Dim actionGroups As Object, actionSelected As Object, actionGroup As Collection, lastNisa As Long
    Dim mixedGroups As Object, mixedSelected As Object, lastAction As Long
    Dim bondGroups As Object, bondSelected As Object, lastMixed As Long
    Dim lastEligible As Long, lastDefault As Long, oldAlerts As Boolean, oldScreen As Boolean, message As String, previousCount As Long
    Dim errNo As Long, errText As String
    oldAlerts = Application.DisplayAlerts: oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    If Not MMF銘柄_シート("取込対象選択") Is Nothing Then Err.Raise vbObjectError + 967, , "取込対象選択シートが既にあります。"
    Set eligible = CreateObject("Scripting.Dictionary"): Set selected = CreateObject("Scripting.Dictionary")
    Set countRaw = CreateObject("Scripting.Dictionary"): Set countKept = CreateObject("Scripting.Dictionary")
    Set endQty = CreateObject("Scripting.Dictionary"): Set beginQty = CreateObject("Scripting.Dictionary")
    For Each item In openings
        code = MMF銘柄_選択キー(item(0))
        If Not eligible.Exists(code) Then
            eligible.Add code, item
            countRaw.Add code, 0&: endQty.Add code, CDbl(item(8))
        End If
    Next item
    For Each item In trades
        code = MMF銘柄_選択キー(item(0))
        countRaw(code) = CLng(countRaw(code)) + 1
        endQty(code) = CDbl(endQty(code)) + MMF銘柄_数値(item(6)) - MMF銘柄_数値(item(8))
    Next item
    If scope.Count = 0 Then
        For Each key In eligible.Keys
            item = eligible(key)
            scope.Add Array(item(0), item(1), Empty, countRaw(key), item(2), item(8), endQty(key), "取込対象", "期首・口座配分・金額確認待ち")
        Next key
    End If
    previousCount = eligible.Count
    Set holding = CreateObject("Scripting.Dictionary"): Set confirmedCurrency = CreateObject("Scripting.Dictionary")
    Set nisaEligible = CreateObject("Scripting.Dictionary"): Set nisaSelected = CreateObject("Scripting.Dictionary")
    Set actionGroups = CreateObject("Scripting.Dictionary"): Set actionSelected = CreateObject("Scripting.Dictionary")
    For Each item In actionRows
        code = MMF銘柄_選択キー(item(0))
        If Not actionGroups.Exists(code) Then
            Set actionGroup = New Collection
            actionGroups.Add code, actionGroup
        End If
        Set actionGroup = actionGroups(code)
        actionGroup.Add item
    Next item
    Set mixedGroups = CreateObject("Scripting.Dictionary"): Set mixedSelected = CreateObject("Scripting.Dictionary")
    For Each item In mixedRows
        code = MMF銘柄_選択キー(item(0))
        If Not mixedGroups.Exists(code) Then
            Set actionGroup = New Collection
            mixedGroups.Add code, actionGroup
        End If
        Set actionGroup = mixedGroups(code)
        actionGroup.Add item
    Next item
    Set bondGroups = CreateObject("Scripting.Dictionary"): Set bondSelected = CreateObject("Scripting.Dictionary")
    For Each item In bondRows
        code = MMF銘柄_選択キー(item(0))
        If Not bondGroups.Exists(code) Then
            Set actionGroup = New Collection
            bondGroups.Add code, actionGroup
        End If
        Set actionGroup = bondGroups(code)
        actionGroup.Add item
    Next item
    For Each item In scope
        If CStr(item(7)) = "NISA参考候補" Then nisaEligible.Add MMF銘柄_範囲行キー(item, allSecurity), True
    Next item
    If allSecurity Then
        For Each item In scope
            If MMF銘柄_無取引選択可能(item) Then
                code = MMF銘柄_範囲行キー(item, True)
                If eligible.Exists(code) Then Err.Raise vbObjectError + 967, , "無取引銘柄の識別が重複しています。"
                holding.Add code, item
            End If
        Next item
    End If
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = "取込対象選択"
    ws.Range("A1").Value2 = "取込対象の銘柄選択"
    ws.Range("A2").Value2 = "黄色の通常銘柄は初期選択。保有のみの銘柄もCtrlで追加選択可（通貨・課税口座の確認が必要）。未対応行は選択不可。"
    ws.Range("A3").Value2 = "原本収録範囲：" & Format$(CDate(sourceStart), "yyyy/mm/dd") & " ～ " & Format$(CDate(sourceEnd), "yyyy/mm/dd")
    ws.Range("A4:F4").Value = Array("選択用コード", "銘柄名", "通貨", "原本取引数", "状態", "理由")
    rowNo = 5
    For pass = 1 To 7
        For Each item In scope
            code = MMF銘柄_範囲行キー(item, allSecurity)
            If (pass = 1 And eligible.Exists(code)) Or (pass = 2 And holding.Exists(code)) Or _
               (pass = 3 And nisaEligible.Exists(code)) Or _
               (pass = 4 And actionGroups.Exists(code)) Or _
               (pass = 5 And mixedGroups.Exists(code)) Or _
               (pass = 6 And bondGroups.Exists(code)) Or _
               (pass = 7 And Not eligible.Exists(code) And Not holding.Exists(code) And Not nisaEligible.Exists(code) And Not actionGroups.Exists(code) And Not mixedGroups.Exists(code) And Not bondGroups.Exists(code)) Then
                ws.Cells(rowNo, 1).Value2 = "'" & code
                ws.Cells(rowNo, 2).Value2 = item(1)
                ws.Cells(rowNo, 3).Value2 = item(4)
                ws.Cells(rowNo, 4).Value2 = item(3)
                ws.Cells(rowNo, 5).Value2 = Choose(pass, "取込可能", "保有のみ・要確認", "NISA参考", "分割併合・試算", "売買分割混在・試算", "債券買付償還・試算", "未対応")
                ws.Cells(rowNo, 6).Value2 = item(8)
                rowNo = rowNo + 1
            End If
        Next item
        If pass = 1 Then lastDefault = rowNo - 1
        If pass = 2 Then lastHolding = rowNo - 1
        If pass = 3 Then lastNisa = rowNo - 1
        If pass = 4 Then lastAction = rowNo - 1
        If pass = 5 Then lastMixed = rowNo - 1
        If pass = 6 Then lastEligible = rowNo - 1
    Next pass
    If lastEligible < 5 Or lastEligible - 4 <> eligible.Count + holding.Count + nisaEligible.Count + actionGroups.Count + mixedGroups.Count + bondGroups.Count Then Err.Raise vbObjectError + 967, , "選択可能銘柄の一覧が不一致です。"
    ws.Range("A4:F4").Interior.Color = RGB(31, 70, 95): ws.Range("A4:F4").Font.Color = vbWhite
    ws.Columns("A").ColumnWidth = 24: ws.Columns("B").ColumnWidth = 48
    ws.Columns("C:E").ColumnWidth = 15: ws.Columns("F").ColumnWidth = 48
    ws.Range("A5:A" & lastEligible).Interior.Color = RGB(255, 244, 202)
    If holding.Count > 0 Then ws.Range("A" & lastDefault + 1 & ":A" & lastHolding).Interior.Color = RGB(214, 233, 247)
    If nisaEligible.Count > 0 Then ws.Range("A" & lastHolding + 1 & ":A" & lastNisa).Interior.Color = RGB(220, 242, 215)
    If actionGroups.Count > 0 Then ws.Range("A" & lastNisa + 1 & ":A" & lastAction).Interior.Color = RGB(238, 222, 250)
    If mixedGroups.Count > 0 Then ws.Range("A" & lastAction + 1 & ":A" & lastMixed).Interior.Color = RGB(255, 224, 196)
    If bondGroups.Count > 0 Then ws.Range("A" & lastMixed + 1 & ":A" & lastEligible).Interior.Color = RGB(215, 241, 239)
    ws.Protect Password:="1234"
    ws.Activate
    Application.ScreenUpdating = True
    Set allowed = ws.Range("A5:A" & lastEligible)
    If lastDefault >= 5 Then
        ws.Range("A5:A" & lastDefault).Select
    Else
        allowed.Select
    End If
    On Error Resume Next
    Set picked = Application.InputBox("色付きA列を選択（Ctrlで複数）。紫・橙・青緑は独立試算（分割併合・売買混在・債券）。", _
                                    "取込対象銘柄", Selection.Address, Type:=8)
    On Error GoTo Failed
    If picked Is Nothing Then Err.Raise vbObjectError + 967, , "取込対象の選択を中止しました。"
    If Not picked.Parent Is ws Then Err.Raise vbObjectError + 967, , "取込対象選択シートのA列を選択してください。"
    Set overlap = Application.Intersect(picked, allowed)
    If overlap Is Nothing Then Err.Raise vbObjectError + 967, , "取込可能な銘柄コードを選択してください。"
    If overlap.CountLarge <> picked.CountLarge Then Err.Raise vbObjectError + 967, , "取込未対応行または選択欄以外を選択しています。"
    For Each cell In overlap.Cells
        code = MMF銘柄_文字(cell.Value2)
        If bondGroups.Exists(code) Then
            If Not bondSelected.Exists(code) Then bondSelected.Add code, True
        ElseIf mixedGroups.Exists(code) Then
            If Not mixedSelected.Exists(code) Then mixedSelected.Add code, True
        ElseIf actionGroups.Exists(code) Then
            If Not actionSelected.Exists(code) Then actionSelected.Add code, True
        ElseIf nisaEligible.Exists(code) Then
            If Not nisaSelected.Exists(code) Then nisaSelected.Add code, True
        ElseIf holding.Exists(code) Then
            If Not confirmedCurrency.Exists(code) Then
                item = holding(code)
                If MsgBox(MMF銘柄_選択キー(item(1)) & vbCrLf & "期間内の売買・数量異動なし。一般・特定口座のみの保有であることを原本で確認しましたか？" & vbCrLf & _
                    "NISA等を含む場合は中止してください。取得費は実額入力します。", vbYesNo + vbDefaultButton2 + vbExclamation, "保有のみ銘柄の確認") <> vbYes Then _
                    Err.Raise vbObjectError + 967, , "保有のみ銘柄の口座確認を中止しました。"
                answer = Application.InputBox(MMF銘柄_選択キー(item(1)) & " の取得費計算通貨（例：JPY、USD、AUD）を原本で確認して入力してください。", _
                                             "保有のみ銘柄の通貨確認", Type:=2)
                If VarType(answer) = vbBoolean Then Err.Raise vbObjectError + 967, , "保有のみ銘柄の通貨確認を中止しました。"
                ccy = UCase$(Trim$(CStr(answer)))
                actualCode = MMF銘柄_無取引選択追加(item, ccy, sourceEnd, openings)
                If selected.Exists(actualCode) Or eligible.Exists(actualCode) Then Err.Raise vbObjectError + 967, , "銘柄識別が重複しています。"
                confirmedCurrency.Add code, ccy
                selected.Add actualCode, True
            End If
        Else
            If Not eligible.Exists(code) Then Err.Raise vbObjectError + 967, , "取込未対応銘柄です。"
            If Not selected.Exists(code) Then selected.Add code, True
        End If
    Next cell
    startDay = MMF銘柄_選択日入力("取込開始日を入力（約定日・両端含む）。開始前の取得費は期首確認で実額入力します。", sourceStart)
    endDay = MMF銘柄_選択日入力("取込終了日を入力（約定日・両端含む）。", sourceEnd)
    If startDay < sourceStart Or endDay > sourceEnd Or startDay > endDay Then Err.Raise vbObjectError + 967, , "対象期間は原本の収録期間内で指定してください。"
    limited = (selected.Count <> scope.Count Or startDay <> sourceStart Or endDay <> sourceEnd Or nisaSelected.Count > 0 Or actionSelected.Count > 0 Or mixedSelected.Count > 0 Or bondSelected.Count > 0)
    If selected.Count > 0 Then
        Call MMF銘柄_対象絞込(trades, openings, selected, startDay, endDay, sourceStart, sourceEnd)
    Else
        If nisaSelected.Count = 0 And actionSelected.Count = 0 And mixedSelected.Count = 0 And bondSelected.Count = 0 Then Err.Raise vbObjectError + 967, , "取込対象を選択してください。"
        Set trades = New Collection: Set openings = New Collection
    End If
    Call MMF銘柄_NISA範囲(nisaRows, nisaSelected, startDay, endDay, nisaDetails, nisaTotals)
    Call MMF銘柄_分割選択試算(actionGroups, actionSelected, sourceStart, startDay, endDay, actionSummaries, actionEvents, actionEvidence)
    Call MMF銘柄_混在選択試算(mixedGroups, mixedSelected, sourceStart, startDay, endDay, mixedSummaries, mixedEvents, mixedEvidence)
    Call MMF銘柄_債券選択試算(bondGroups, bondSelected, sourceStart, startDay, endDay, bondSummaries, bondEvents, bondEvidence)
    For Each item In openings
        code = MMF銘柄_選択キー(item(0))
        If Not beginQty.Exists(code) Then
            beginQty.Add code, item(8): countKept.Add code, 0&
        End If
    Next item
    For Each item In trades
        code = MMF銘柄_選択キー(item(0))
        countKept(code) = CLng(countKept(code)) + 1
    Next item
    For Each item In scope
        code = MMF銘柄_範囲行キー(item, allSecurity)
        If bondSelected.Exists(code) Then
            item(7) = "債券募集償還試算"
            item(8) = "受渡日基準・確認済円貨額の独立試算／通常取得費計算に未連携"
        ElseIf mixedSelected.Exists(code) Then
            item(7) = "売買分割混在試算"
            item(8) = "受渡日基準・独立試算表／通常取得費計算に未連携"
        ElseIf actionSelected.Exists(code) Then
            item(7) = "分割併合試算"
            item(8) = "受渡日基準・独立試算表／通常取得費計算に未連携"
        ElseIf nisaSelected.Exists(code) Then
            nisaTotal = nisaTotals(code)
            item(7) = "NISA参考取込"
            item(8) = "課税口座計算対象外／期間購入 " & nisaTotal(7) & "件"
        ElseIf confirmedCurrency.Exists(code) Then
            item(4) = confirmedCurrency(code)
            code = MMF銘柄_範囲行キー(item, allSecurity)
            item(7) = "取込対象"
            item(8) = "保有のみ・通貨確認済／開始参考数量 " & Format$(CDbl(beginQty(code)), "0.########") & "／口座別簿価入力待ち"
        ElseIf selected.Exists(code) Then
            item(7) = "取込対象"
            item(8) = "対象期間 " & countKept(code) & "件／開始参考数量 " & Format$(CDbl(beginQty(code)), "0.########")
        ElseIf eligible.Exists(code) Or holding.Exists(code) Or nisaEligible.Exists(code) Or actionGroups.Exists(code) Or mixedGroups.Exists(code) Or bondGroups.Exists(code) Then
            item(7) = "対象外（選択）": item(8) = "ユーザーが選択しなかった銘柄"
        End If
        updatedScope.Add item
    Next item
    message = Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(endDay), "yyyy/mm/dd") & vbCrLf & _
              "課税口座 " & selected.Count & "銘柄／" & trades.Count & "件、NISA参考 " & nisaSelected.Count & "銘柄／" & nisaDetails.Count & "件" & vbCrLf & _
              "分割併合独立試算 " & actionSelected.Count & "銘柄／売買分割混在 " & mixedSelected.Count & "銘柄／債券 " & bondSelected.Count & "銘柄（受渡日）" & vbCrLf & _
              "開始前の取得費と口座配分は自動確定しません。対象外・未対応銘柄は原本取込範囲に記録します。"
    If MsgBox(message & vbCrLf & "この範囲で取り込みますか？", vbYesNo + vbDefaultButton2 + vbExclamation, "取込範囲の確定") <> vbYes Then _
        Err.Raise vbObjectError + 967, , "取込対象の選択を中止しました。"
    Set scope = updatedScope
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = oldAlerts: Application.ScreenUpdating = oldScreen
    Exit Sub
Failed:
    errNo = Err.Number: errText = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = oldAlerts: Application.ScreenUpdating = oldScreen
    On Error GoTo 0
    Err.Raise errNo, , errText
End Sub

 ' Scoped comparison is intentionally read-only; ordinary delta application remains blocked.
Private Function MMF銘柄_限定比較鍵(ByVal item As Variant) As String
    MMF銘柄_限定比較鍵 = MMF銘柄_差分署名(Array(MMF銘柄_選択キー(item(0)), MMF銘柄_選択キー(item(1)), _
        item(2), MMF銘柄_差分日(item(4)), item(5), MMF銘柄_数値(item(6)), MMF銘柄_数値(item(7)), _
        MMF銘柄_数値(item(8)), MMF銘柄_数値(item(9)), MMF銘柄_選択キー(item(18)), _
        MMF銘柄_選択キー(item(19)), MMF銘柄_選択キー(item(20)), item(21), MMF銘柄_選択キー(item(22))))
End Function

Private Function MMF銘柄_限定比較行(ByVal trades As Collection, ByVal prior As Collection, _
        ByVal picked As Object, ByVal startDay As Double, ByVal endDay As Double) As Collection
    Dim oldCounts As Object, newCounts As Object, seen As Object, result As New Collection
    Dim oldCode As Object, matched As Object, missing As Object, inside As Object, later As Object
    Dim item As Variant, key As Variant, code As String, day As Double
    Set oldCounts = CreateObject("Scripting.Dictionary"): Set newCounts = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary"): Set oldCode = CreateObject("Scripting.Dictionary")
    Set matched = CreateObject("Scripting.Dictionary"): Set missing = CreateObject("Scripting.Dictionary")
    Set inside = CreateObject("Scripting.Dictionary"): Set later = CreateObject("Scripting.Dictionary")
    If startDay > endDay Or startDay < 61# Or endDay > 2958465# Then Err.Raise vbObjectError + 972, , "保存済み期間が不正です。"
    For Each item In prior
        code = MMF銘柄_選択キー(item(0)): day = MMF銘柄_差分日(item(4))
        If Not picked.Exists(code) Or day < startDay Or day > endDay Then Err.Raise vbObjectError + 972, , "既存確認表と保存済み範囲が不一致です。"
        key = MMF銘柄_限定比較鍵(item)
        Call MMF銘柄_差分加算(oldCounts, CStr(key))
        If Not oldCode.Exists(key) Then oldCode.Add key, code
    Next item
    For Each item In trades
        code = MMF銘柄_選択キー(item(0))
        If picked.Exists(code) Then
            day = MMF銘柄_差分日(item(4))
            If day >= startDay And day <= endDay Then
                key = MMF銘柄_限定比較鍵(item)
                Call MMF銘柄_差分加算(newCounts, CStr(key))
                Call MMF銘柄_差分加算(seen, CStr(key))
                If oldCounts.Exists(key) Then
                    If CLng(seen(key)) <= CLng(oldCounts(key)) Then
                        Call MMF銘柄_差分加算(matched, code)
                    Else
                        Call MMF銘柄_差分加算(inside, code)
                    End If
                Else
                    Call MMF銘柄_差分加算(inside, code)
                End If
            ElseIf day > endDay Then
                Call MMF銘柄_差分加算(later, code)
            End If
        End If
    Next item
    For Each key In oldCounts.Keys
        code = CStr(oldCode(key))
        If Not newCounts.Exists(key) Then
            If Not missing.Exists(code) Then missing.Add code, 0&
            missing(code) = CLng(missing(code)) + CLng(oldCounts(key))
        ElseIf CLng(newCounts(key)) < CLng(oldCounts(key)) Then
            If Not missing.Exists(code) Then missing.Add code, 0&
            missing(code) = CLng(missing(code)) + CLng(oldCounts(key)) - CLng(newCounts(key))
        End If
    Next key
    For Each key In picked.Keys
        code = CStr(key)
        If Not matched.Exists(code) Then matched.Add code, 0&
        If Not missing.Exists(code) Then missing.Add code, 0&
        If Not inside.Exists(code) Then inside.Add code, 0&
        If Not later.Exists(code) Then later.Add code, 0&
        result.Add Array(code, matched(code), missing(code), inside(code), later(code))
    Next key
    Set MMF銘柄_限定比較行 = result
End Function

' Quantity/count equality alone cannot prove that historical moving-average order is unchanged.
' Keep the saved review order per security; ignore other securities and out-of-scope dates.
Private Function MMF銘柄_限定比較順一致(ByVal trades As Collection, ByVal prior As Collection, _
        ByVal picked As Object, ByVal startDay As Double, ByVal endDay As Double) As Boolean
    Dim expected As Object, seen As Object, seq As Collection, item As Variant, key As Variant
    Dim code As String, day As Double, pos As Long
    Set expected = CreateObject("Scripting.Dictionary"): Set seen = CreateObject("Scripting.Dictionary")
    For Each key In picked.Keys
        Set seq = New Collection: expected.Add CStr(key), seq
        seen.Add CStr(key), 0&
    Next key
    For Each item In prior
        code = MMF銘柄_選択キー(item(0)): day = MMF銘柄_差分日(item(4))
        If Not expected.Exists(code) Or day < startDay Or day > endDay Then Exit Function
        Set seq = expected(code)
        seq.Add MMF銘柄_限定比較鍵(item)
    Next item
    For Each item In trades
        code = MMF銘柄_選択キー(item(0))
        If expected.Exists(code) Then
            day = MMF銘柄_差分日(item(4))
            If day >= startDay And day <= endDay Then
                Set seq = expected(code)
                pos = CLng(seen(code)) + 1
                If pos > seq.Count Then Exit Function
                If CStr(seq(pos)) <> MMF銘柄_限定比較鍵(item) Then Exit Function
                seen(code) = pos
            End If
        End If
    Next item
    For Each key In expected.Keys
        Set seq = expected(key)
        If CLng(seen(key)) <> seq.Count Then Exit Function
    Next key
    MMF銘柄_限定比較順一致 = True
End Function

Private Function MMF銘柄_限定追加入力(ByVal item As Variant) As Variant
    Dim row As Variant, ccy As String, buy As Double, sell As Double, yen As Double, amount As Double, rate As Double
    ccy = CStr(item(2)): buy = MMF銘柄_数値(item(6)): sell = MMF銘柄_数値(item(8))
    amount = MMF銘柄_数値(item(9)): yen = MMF銘柄_数値(item(10)): rate = MMF銘柄_数値(item(12))
    If Not ccy Like "[A-Z][A-Z][A-Z]" Or buy < 0# Or sell < 0# Or (buy > 0#) = (sell > 0#) Or amount <= 0# Or yen < 0# Or rate < 0# Then _
        Err.Raise vbObjectError + 975, , "追加取引の数量・金額・通貨が不正です。"
    If ccy = "JPY" Then
        If (yen <> 0# And yen <> amount) Or (rate <> 0# And rate <> 1#) Then Err.Raise vbObjectError + 975, , "円建て取引の金額が不一致です。"
        yen = amount
    End If
    row = Array(MMF銘柄_差分日(item(4)), CStr(item(5)), Empty, Empty, Empty, amount, Empty, Empty, Empty, item(13))
    If yen > 0# Then
        row(6) = yen
    ElseIf rate > 0# Then
        row(8) = rate
    Else
        row(7) = IIf(sell > 0#, "TTB", "TTS")
    End If
    If buy > 0# Then
        row(2) = buy
        If MMF銘柄_数値(item(7)) > 0# Then row(3) = item(7)
    Else
        row(4) = sell
    End If
    If ccy = "JPY" Then row(8) = 1#
    MMF銘柄_限定追加入力 = row
End Function

' Prepare the same 23-column evidence record used by the registered review.
' Preserve blank yen for foreign-currency settlement; the ordinary ledger calculates it.
Private Function MMF銘柄_限定履歴行(ByVal item As Variant) As Variant
    Dim row As Variant, receipt As Double, acct As String, ccy As String
    row = MMF銘柄_限定追加入力(item)
    acct = CStr(item(3)): ccy = CStr(item(2))
    receipt = MMF銘柄_差分日(item(21))
    If receipt < CDbl(row(0)) Then Err.Raise vbObjectError + 975, , "追加明細の受渡日が約定日より前です。"
    If MMF銘柄_選択キー(item(16)) = "" Or MMF銘柄_数値(item(17)) < 6# Then _
        Err.Raise vbObjectError + 975, , "追加明細の原本行が不正です。"
    If CStr(item(20)) <> acct & "（参考）" Then Err.Raise vbObjectError + 975, , "追加明細の原本口座が不一致です。"
    If MMF銘柄_差分入力状態(ccy, acct, CDbl(row(5)), MMF銘柄_数値(row(6)), CStr(row(7)), MMF銘柄_数値(row(8)), "確認済") <> "入力確認済候補" Then _
        Err.Raise vbObjectError + 975, , "追加明細の金額・為替条件が不正です。"
    MMF銘柄_限定履歴行 = Array(MMF銘柄_選択キー(item(0)), MMF銘柄_選択キー(item(1)), ccy, acct, _
        row(0), row(1), row(2), row(3), row(4), row(5), row(6), row(7), row(8), MMF銘柄_選択キー(row(9)), _
        Empty, "確認済", MMF銘柄_選択キー(item(16)), item(17), MMF銘柄_選択キー(item(18)), _
        MMF銘柄_選択キー(item(19)), item(20), receipt, MMF銘柄_選択キー(item(22)))
End Function

Private Function MMF銘柄_限定履歴候補(ByVal trades As Collection, ByVal picked As Object, ByVal endDay As Double) As Collection
    Dim result As New Collection, item As Variant
    For Each item In trades
        If picked.Exists(MMF銘柄_選択キー(item(0))) Then
            If MMF銘柄_差分日(item(4)) > endDay Then result.Add MMF銘柄_限定履歴行(item)
        End If
    Next item
    If result.Count = 0 Then Err.Raise vbObjectError + 975, , "追加履歴候補がありません。"
    Set MMF銘柄_限定履歴候補 = result
End Function

' Both history output and calculation use this exact confirmed input record.
Private Function MMF銘柄_限定履歴入力(ByVal item As Variant) As Variant
    Dim note As Variant
    If Len(CStr(item(13))) > 0 Then note = "'" & CStr(item(13))
    MMF銘柄_限定履歴入力 = Array(item(4), item(5), item(6), item(7), item(8), item(9), item(10), item(11), item(12), note)
End Function

Private Function MMF銘柄_限定指定変更(ByVal item As Variant, ByVal rate As Double) As Variant
    If CStr(item(2)) = "JPY" Or MMF銘柄_数値(item(10)) > 0# Or rate < 0# Then _
        Err.Raise vbObjectError + 975, , "円貨額確定済み・円建て・負の指定レートは変更できません。"
    If rate = 0# Then
        item(12) = Empty
        item(11) = IIf(MMF銘柄_数値(item(8)) > 0#, "TTB", "TTS")
    Else
        item(12) = rate
        item(11) = Empty
    End If
    MMF銘柄_限定指定変更 = item
End Function

' Optional overrides are entered before acquisition; no edits to the registered review.
Private Function MMF銘柄_限定指定確認(ByVal history As Collection) As Collection
    Dim wb As Workbook, ws As Worksheet, item As Variant, rows() As Variant, data() As Variant
    Dim r As Long, n As Long, k As Long, c As Long, eligible As Object, result As New Collection
    Dim answer As Variant, rate As Variant, no As Long, msg As String
    On Error GoTo Failed
    Set eligible = CreateObject("Scripting.Dictionary")
    ReDim rows(1 To history.Count)
    For Each item In history
        r = r + 1: rows(r) = item
        If CStr(item(2)) <> "JPY" And MMF銘柄_数値(item(10)) = 0# Then eligible.Add CStr(r), True
    Next item
    If eligible.Count = 0 Then
        Set MMF銘柄_限定指定確認 = history: Exit Function
    End If
    If MsgBox("円貨額のない外貨取引は自動為替換算します。個別の指定レートを入力しますか？" & vbCrLf & "いいえ：自動換算のまま進む／はい：対象明細を選んで指定", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then
        Set MMF銘柄_限定指定確認 = history: Exit Function
    End If
    Set wb = Application.Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    ws.Name = "追加為替指定"
    ws.Range("A1").Value2 = "指定レートを変更する明細番号を入力（0で完了、キャンセルで中止）"
    ws.Range("A4:H4").Value2 = Array("明細番号", "銘柄", "通貨", "約定日", "口座", "区分", "自動区分", "指定レート")
    ReDim data(1 To eligible.Count, 1 To 8)
    For r = 1 To history.Count
        If eligible.Exists(CStr(r)) Then
            n = n + 1: item = rows(r)
            data(n, 1) = r: data(n, 2) = "'" & CStr(item(1)): data(n, 3) = item(2): data(n, 4) = item(4)
            data(n, 5) = item(3): data(n, 6) = item(5): data(n, 7) = item(11): data(n, 8) = item(12)
            eligible(CStr(r)) = n + 4
        End If
    Next r
    ws.Range("A5").Resize(n, 8).Value2 = data
    ws.Range("D5:D" & n + 4).NumberFormat = "yyyy/mm/dd"
    ws.Columns("A:H").AutoFit
    ws.Protect Password:="1234"
    Do
        ws.Activate
        answer = Application.InputBox("変更する明細番号（0で完了）", "追加為替指定", 0, Type:=1)
        If VarType(answer) = vbBoolean Then Err.Raise vbObjectError + 975, , "指定レート入力を中止しました。"
        If CDbl(answer) = 0# Then Exit Do
        If CDbl(answer) <> Fix(CDbl(answer)) Or CDbl(answer) < 1# Or CDbl(answer) > history.Count Then Err.Raise vbObjectError + 975, , "明細番号が不正です。"
        r = CLng(answer)
        If Not eligible.Exists(CStr(r)) Then Err.Raise vbObjectError + 975, , "指定対象外の明細です。"
        item = rows(r)
        rate = Application.InputBox(CStr(item(1)) & "／" & Format$(CDate(item(4)), "yyyy/mm/dd") & "／" & CStr(item(2)) & vbCrLf & "円／外貨1単位の指定レート（0で自動換算に戻す）", "指定レート", MMF銘柄_数値(item(12)), Type:=1)
        If VarType(rate) = vbBoolean Then Err.Raise vbObjectError + 975, , "指定レート入力を中止しました。"
        item = MMF銘柄_限定指定変更(item, CDbl(rate))
        rows(r) = item: k = CLng(eligible(CStr(r)))
        ws.Unprotect Password:="1234"
        ws.Cells(k, 7).Value2 = item(11): ws.Cells(k, 8).Value2 = item(12)
        ws.Protect Password:="1234"
    Loop
    For r = 1 To history.Count
        result.Add rows(r)
    Next r
    wb.Close SaveChanges:=False
    Set MMF銘柄_限定指定確認 = result
    Exit Function
Failed:
    no = Err.Number: msg = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise no, , msg
End Function

' Use the existing annual acquisition routine on a disposable input-only sheet.
' Public FX data is cached in ThisWorkbook; no customer ledger or source file is saved.
Private Sub MMF銘柄_限定必要為替(ByVal history As Collection)
    Dim wb As Workbook, ws As Worksheet, item As Variant, data() As Variant, r As Long, msg As String, no As Long
    Dim needsFX As Boolean
    On Error GoTo Failed
    For Each item In history
        If CStr(item(2)) <> "JPY" And MMF銘柄_数値(item(10)) = 0# And MMF銘柄_数値(item(12)) = 0# Then needsFX = True
    Next item
    If Not needsFX Then Exit Sub
    ReDim data(1 To history.Count, 1 To 13)
    For Each item In history
        r = r + 1
        data(r, 1) = r
        data(r, 3) = item(2): data(r, 5) = item(4)
        data(r, 11) = item(10): data(r, 12) = item(11): data(r, 13) = item(12)
    Next item
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "追加為替確認（作業用）"
    ws.Range("A5").Resize(history.Count, 13).Value2 = data
    Call MMF為替_必要年取得(ws)
    wb.Close SaveChanges:=False
    Exit Sub
Failed:
    no = Err.Number: msg = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise no, , msg
End Sub

' Rebuild each account from the confirmed opening and original inputs, then verify a true append.
' The source workbook is never saved. Temporary sheets are always removed.
Private Function MMF銘柄_限定追加試算(ByVal trades As Collection, ByVal sourceOpenings As Collection, _
        ByVal sourceScope As Collection, ByVal picked As Object, ByVal startDay As Double, ByVal endDay As Double, _
        ByVal history As Collection, ByVal sourceEnd As Double, ByVal backupFolder As String, ByRef exportPath As String, _
        Optional ByVal newProof As Object = Nothing) As Collection
    Dim ix As Worksheet, template As Worksheet, ws As Worksheet, trial As Worksheet, openingWs As Worksheet
    Dim ledgers As Object, appended As Object, review As Worksheet, scopeWs As Worksheet, scopeTrial As Worksheet
    Dim backupPath As String, summaryCount As Long, oldCalculation As XlCalculation, tempName As String
    Dim oldResults As Object, record As Variant, sheetKey As Variant
    Dim fxJournalOwned As Boolean, fxRestoreFailed As Boolean
    Dim proof As Variant, newGen As Worksheet, newSpec As Worksheet, newSummary As Worksheet, mode As Variant
    Dim allPicked As Object, existingPlan As Object, newTradeCount As Long
    Dim created As New Collection, results As New Collection, rows As Collection, added As Collection
    Dim additions As Object, starts As Object, ends As Object, expected As Object, sourceStartQty As Object
    Dim item As Variant, key As Variant, code As String, acct As String, row As Variant, opening As Variant
    Dim r As Long, c As Long, n As Long, hit As Long, oldLast As Long, oldCount As Long, qty As Double
    Dim prior As Variant, current As Variant, historical As Variant, stateG As Variant, stateS As Variant
    Dim oldVisibility As XlSheetVisibility, oldAlerts As Boolean, oldScreen As Boolean, captured As Boolean
    Dim message As String, cleanupFailed As Boolean, d As Double, result As Variant
    On Error GoTo Failed
    mScopedTrialStage = "preflight"
    Call MMF移管_通常処理停止
    oldCount = MMF銘柄_差分既存照合()
    If newProof Is Nothing Then Set newProof = CreateObject("Scripting.Dictionary")
    Set ix = MMF銘柄_一覧取得(): Set template = MMF銘柄_シート("MMF取引台帳")
    Set openingWs = MMF銘柄_シート(OPENING_SHEET)
    If ix Is Nothing Or template Is Nothing Or openingWs Is Nothing Then Err.Raise vbObjectError + 975, , "既存計算・ひな形がありません。"
    mScopedTrialStage = "source"
    Set additions = CreateObject("Scripting.Dictionary"): Set starts = CreateObject("Scripting.Dictionary")
    Set ledgers = CreateObject("Scripting.Dictionary"): Set appended = CreateObject("Scripting.Dictionary")
    Set ends = CreateObject("Scripting.Dictionary"): Set expected = CreateObject("Scripting.Dictionary")
    Set sourceStartQty = CreateObject("Scripting.Dictionary")
    For Each item In sourceOpenings
        code = MMF銘柄_選択キー(item(0))
        If picked.Exists(code) Then
            If Not sourceStartQty.Exists(code) Then sourceStartQty.Add code, CDbl(item(8))
        End If
    Next item
    For Each item In sourceScope
        code = MMF銘柄_範囲行キー(item, True)
        If picked.Exists(code) And CStr(item(7)) = "取込対象" Then expected.Add code, CDbl(item(6))
    Next item
    For Each item In trades
        code = MMF銘柄_選択キー(item(0))
        If picked.Exists(code) Then
            d = MMF銘柄_差分日(item(4))
            If d < startDay Then
                If Not sourceStartQty.Exists(code) Then Err.Raise vbObjectError + 975, , "原本期首がありません。"
                sourceStartQty(code) = CDbl(sourceStartQty(code)) + MMF銘柄_数値(item(6)) - MMF銘柄_数値(item(8))
            End If
        End If
    Next item
    mScopedTrialStage = "history"
    For Each item In history
        code = CStr(item(0)): acct = CStr(item(3))
        If (Not picked.Exists(code) And Not newProof.Exists(code)) Or MMF銘柄_差分日(item(4)) <= endDay Then Err.Raise vbObjectError + 975, , "追加履歴の範囲が不正です。"
        If acct <> "一般口座" And acct <> "特定口座" Then Err.Raise vbObjectError + 975, , "追加取引の口座が不正です。"
        key = code & Chr$(30) & acct
        If Not additions.Exists(key) Then
            Set added = New Collection: additions.Add key, added
        Else
            Set added = additions(key)
        End If
        added.Add MMF銘柄_限定履歴入力(item)
    Next item
    If additions.Count = 0 Then Err.Raise vbObjectError + 975, , "期間後の追加候補がありません。"
    mScopedTrialStage = "opening"
    For Each key In picked.Keys
        code = CStr(key)
        If Not sourceStartQty.Exists(code) Or Not expected.Exists(code) Then Err.Raise vbObjectError + 975, , "更新原本に銘柄がありません。"
        hit = MMF銘柄_範囲行検索(ix, code)
        If hit = 0 Then Err.Raise vbObjectError + 975, , "既存計算がありません。"
        Set ws = MMF銘柄_シート(CStr(ix.Cells(hit, 4).Value2))
        If ws Is Nothing Then Err.Raise vbObjectError + 975, , "一般口座がありません。"
        qty = MMF銘柄_数値(ws.Range("B4").Value2)
        Set ws = MMF銘柄_シート(CStr(ix.Cells(hit, 5).Value2))
        If ws Is Nothing Then Err.Raise vbObjectError + 975, , "特定口座がありません。"
        qty = qty + MMF銘柄_数値(ws.Range("B4").Value2)
        If Abs(qty - CDbl(sourceStartQty(code))) > 0.000001 Then Err.Raise vbObjectError + 975, , "更新原本と既存期首合計数量が不一致：" & code
    Next key
    mScopedTrialStage = "temps"
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 975, , "既存の一時シートが残っています。"
    Next ws
    oldVisibility = template.Visible: oldAlerts = Application.DisplayAlerts: oldScreen = Application.ScreenUpdating
    oldCalculation = Application.Calculation
    captured = True
    Application.DisplayAlerts = False: Application.ScreenUpdating = False
    If backupFolder <> "" Then
        Application.Calculation = xlCalculationManual
        mScopedTrialStage = "backup"
        Call MMF銘柄_差分バックアップ(backupFolder, backupPath)
    End If
    ' Capture registered ledger calculation cells before the annual cache can change.
    mScopedTrialStage = "snapshot"
    Set oldResults = CreateObject("Scripting.Dictionary")
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        For c = 4 To 5
            Set ws = MMF銘柄_シート(CStr(ix.Cells(r, c).Value2))
            If ws Is Nothing Then Err.Raise vbObjectError + 975, , "既存口座台帳がありません。"
            oldLast = 11
            For n = 1 To 10
                oldLast = Application.Max(oldLast, ws.Cells(ws.Rows.Count, n).End(xlUp).Row)
            Next n
            If oldLast >= 12 Then oldResults.Add ws.Name, Array(oldLast, ws.Range("K12:Y" & oldLast).Value2)
        Next c
    Next r
    mScopedTrialStage = "fxjournal"
    Call MMF為替_限定保全開始
    fxJournalOwned = True
    mScopedTrialStage = "fxacquire"
    Call MMF銘柄_限定必要為替(history)
    mScopedTrialStage = "fxreplay"
    For Each sheetKey In oldResults.Keys
        Set ws = MMF銘柄_シート(CStr(sheetKey))
        record = oldResults(sheetKey)
        ws.Calculate
        Call MMF銘柄_差分保全配列(record(1), ws.Range("K12:Y" & CLng(record(0))).Value2)
    Next sheetKey
    mScopedTrialStage = "replay"
    n = 0
    template.Visible = xlSheetVisible
    For Each key In picked.Keys
        code = CStr(key): hit = MMF銘柄_範囲行検索(ix, code)
        For c = 4 To 5
            Set ws = MMF銘柄_シート(CStr(ix.Cells(hit, c).Value2))
            acct = IIf(c = 4, "一般口座", "特定口座")
            If MMF銘柄_口座種別(ws) <> acct Then Err.Raise vbObjectError + 975, , "口座の対応が不正です。"
            Set rows = New Collection: Set added = New Collection
            If additions.Exists(code & Chr$(30) & acct) Then Set added = additions(code & Chr$(30) & acct)
            oldLast = 11
            For r = 1 To 10
                oldLast = Application.Max(oldLast, ws.Cells(ws.Rows.Count, r).End(xlUp).Row)
            Next r
            If oldLast - 11 + added.Count > MAX_TRADES Then Err.Raise vbObjectError + 975, , "追加明細が上限超過です。"
            opening = Array(ws.Range("B4").Value2, ws.Range("D4").Value2, ws.Range("F4").Value2)
            prior = MMF銘柄_差分試算残高(ws, oldLast)
            If oldLast >= 12 Then historical = ws.Range("K12:Y" & oldLast).Value2
            For r = 12 To oldLast
                row = Array(ws.Cells(r, 1).Value2, ws.Cells(r, 2).Value2, ws.Cells(r, 3).Value2, ws.Cells(r, 4).Value2, ws.Cells(r, 5).Value2, _
                    ws.Cells(r, 6).Value2, ws.Cells(r, 7).Value2, ws.Cells(r, 8).Value2, ws.Cells(r, 9).Value2, ws.Cells(r, 10).Value2)
                If Not IsEmpty(row(9)) Then row(9) = "'" & CStr(row(9))
                rows.Add row
            Next r
            For Each row In added
                rows.Add row
            Next row
            n = n + 1
            mScopedTrialStage = "rebuild"
            Call MMF銘柄_作成台帳(template, "MMF_TMP_D" & Format$(n, "0000"), CStr(ws.Range("B3").Value2), CStr(ws.Range("F3").Value2), rows, created, opening)
            Set trial = MMF銘柄_シート("MMF_TMP_D" & Format$(n, "0000"))
            If trial Is Nothing Then Err.Raise vbObjectError + 975, , "一時台帳がありません。"
            trial.Calculate
            mScopedTrialStage = "past"
            For r = 12 To oldLast
                Dim col As Long
                For col = 11 To 25
                    If Not MMF銘柄_差分計算一致(historical(r - 11, col - 10), trial.Cells(r, col).Value2) Then _
                        Err.Raise vbObjectError + 975, , "既存計算を再現できません：" & ws.Name & "!" & r
                Next col
            Next r
            mScopedTrialStage = "balance"
            current = MMF銘柄_差分試算残高(trial, 11 + rows.Count)
            qty = CDbl(prior(0))
            For Each row In added
                qty = qty + MMF銘柄_数値(row(2)) - MMF銘柄_数値(row(4))
            Next row
            If Abs(qty - CDbl(current(0))) > 0.000001 Then Err.Raise vbObjectError + 975, , "追加数量が不一致です。"
            ledgers.Add code & Chr$(30) & acct, ws
            If added.Count > 0 Then
                tempName = "MMF_TMP_A" & Format$(n, "0000")
                mScopedTrialStage = "append"
                Call MMF銘柄_差分追記検証(ws, trial, added, oldLast, tempName, created)
                appended.Add code & Chr$(30) & acct, MMF銘柄_シート(tempName)
            End If
            ends.Add code & Chr$(30) & acct, current
            result = Array("'" & code, "'" & CStr(picked(code)), acct, added.Count, prior(0), prior(2), current(0), current(2), Empty)
            If acct = "一般口座" And CDbl(current(0)) > 0# Then result(8) = CDbl(current(2)) / CDbl(current(0))
            results.Add result
        Next c
        mScopedTrialStage = "closing"
        stateG = ends(code & Chr$(30) & "一般口座"): stateS = ends(code & Chr$(30) & "特定口座")
        If Abs(CDbl(stateG(0)) + CDbl(stateS(0)) - CDbl(expected(code))) > 0.000001 Then _
            Err.Raise vbObjectError + 975, , "更新原本の期末合計数量が不一致：" & code
    Next key
    mScopedTrialStage = "new"
    ' Reserve G/S/M suffixes 1..newProof.Count for new registrations.
    n = 0
    For Each key In newProof.Keys
        code = CStr(key): proof = newProof(key)
        If picked.Exists(code) Or MMF銘柄_新規識別(ix, code, CStr(proof(0)), CStr(proof(1))) <> "新規候補" Then Err.Raise vbObjectError + 975, , "新規銘柄識別が不正です。"
        n = n + 1: newTradeCount = 0
        For c = 4 To 5
            acct = IIf(c = 4, "一般口座", "特定口座")
            Set added = New Collection
            If additions.Exists(code & Chr$(30) & acct) Then Set added = additions(code & Chr$(30) & acct)
            If added.Count > MAX_TRADES Then Err.Raise vbObjectError + 975, , "新規銘柄の明細が上限超過です。"
            newTradeCount = newTradeCount + added.Count
            tempName = "MMF_TMP_" & IIf(c = 4, "G", "S") & Format$(n, "0000")
            Call MMF銘柄_作成台帳(template, tempName, CStr(proof(0)), CStr(proof(1)), added, created, Array(0#, 0#, 0#))
            Set trial = MMF銘柄_シート(tempName)
            If trial Is Nothing Then Err.Raise vbObjectError + 975, , "新規口座試算シートがありません。"
            trial.Calculate
            current = MMF銘柄_新規口座残高(trial, added.Count)
            If c = 4 Then
                Set newGen = trial: stateG = current
            Else
                Set newSpec = trial: stateS = current
            End If
            result = Array("'" & code, "'" & CStr(proof(0)), acct, added.Count, 0#, 0#, current(0), current(2), Empty)
            If c = 4 And CDbl(current(0)) > 0# Then result(8) = CDbl(current(2)) / CDbl(current(0))
            results.Add result
        Next c
        If newTradeCount <> CLng(proof(3)) Or newTradeCount = 0 Then Err.Raise vbObjectError + 975, , "新規銘柄の履歴件数が不一致です。"
        Call MMF銘柄_差分まとめ数値(CDbl(stateG(0)) + CDbl(stateS(0)), CDbl(proof(2)))
        Set newSummary = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        created.Add newSummary: newSummary.Name = "MMF_TMP_M" & Format$(n, "0000")
        For Each mode In Array("年次", "月次", "明細")
            newSummary.Range("K5").Value2 = CStr(mode)
            If Not MMF口座_まとめ更新(True, Nothing, newGen, newSpec, newSummary) Then Err.Raise vbObjectError + 975, , "新規まとめ試算に失敗しました。"
            Call MMF銘柄_差分まとめ行照合(newGen, newSpec, newSummary)
        Next mode
        newSummary.Range("K5").Value2 = "年次"
        If Not MMF口座_まとめ更新(True, Nothing, newGen, newSpec, newSummary) Then Err.Raise vbObjectError + 975, , "年次まとめ生成に失敗しました。"
        Call MMF銘柄_差分まとめ行照合(newGen, newSpec, newSummary)
    Next key
    If backupFolder <> "" Then
        Set review = MMF銘柄_シート(REVIEW_SHEET): Set scopeWs = MMF銘柄_シート("原本取込範囲")
        Set allPicked = CreateObject("Scripting.Dictionary")
        For Each key In picked.Keys
            allPicked.Add CStr(key), picked(key)
        Next key
        For Each key In newProof.Keys
            proof = newProof(key): allPicked.Add CStr(key), CStr(proof(0))
        Next key
        mScopedTrialStage = "copyhistory"
        Call MMF銘柄_限定複製履歴(review, history, trades, allPicked, startDay, sourceEnd, created)
        mScopedTrialStage = "summary"
        If appended.Count > 0 Then summaryCount = MMF銘柄_差分まとめ検証(ix, ledgers, appended, created, newProof.Count)
        mScopedTrialStage = "scope"
        Set scopeTrial = MMF銘柄_限定複製範囲(scopeWs, sourceScope, picked, startDay, sourceEnd, oldCount + history.Count, created, newProof)
        If newProof.Count = 0 Then
            mScopedTrialStage = "exportexisting"
            Call MMF銘柄_差分複製出力(ix, review, ledgers, appended, created, backupPath, oldVisibility, exportPath, scopeTrial)
        Else
            Set existingPlan = MMF銘柄_差分反映計画(ix, review, ledgers, appended, newProof.Count)
            existingPlan.Remove review.Name
            mScopedTrialStage = "exportnew"
            Call MMF銘柄_新規反映複製(ix, review, openingWs, newProof, history.Count, backupPath, oldVisibility, exportPath, existingPlan, scopeTrial)
        End If
    End If
Finish:
    On Error Resume Next
    If captured Then
        For Each trial In created
            Err.Clear: trial.Delete
            If Err.Number <> 0 Then cleanupFailed = True
        Next trial
        ' The copy has its own new cache; restore the caller even on success.
        If fxJournalOwned Then
            Err.Clear
            Call MMF為替_限定保全復元
            If Err.Number <> 0 Then fxRestoreFailed = True
            For Each sheetKey In oldResults.Keys
                Err.Clear
                Set ws = MMF銘柄_シート(CStr(sheetKey))
                record = oldResults(sheetKey)
                ws.Calculate
                Call MMF銘柄_差分保全配列(record(1), ws.Range("K12:Y" & CLng(record(0))).Value2)
                If Err.Number <> 0 Then fxRestoreFailed = True
            Next sheetKey
        End If
        template.Visible = oldVisibility
        Application.Calculation = oldCalculation
        Application.DisplayAlerts = oldAlerts: Application.ScreenUpdating = oldScreen
    End If
    On Error GoTo 0
    If fxRestoreFailed Then mScopedTrialStage = "fxrestore"
    If fxRestoreFailed Then Err.Raise vbObjectError + 975, , "為替・過年度計算の復元確認に失敗しました。元ブックを保存せず閉じてください。"
    If cleanupFailed Then mScopedTrialStage = "cleanup"
    If cleanupFailed Then Err.Raise vbObjectError + 975, , "一時シートの削除に失敗しました。保存せず終了してください。"
    If message <> "" Then Err.Raise vbObjectError + 975, , message
    Set MMF銘柄_限定追加試算 = results
    Exit Function
Failed:
    message = Err.Description
    Resume Finish
End Function

' Build the proposed history on a disposable copy and simulate matching the full source again.
Private Sub MMF銘柄_限定複製履歴(ByVal review As Worksheet, ByVal history As Collection, ByVal trades As Collection, _
        ByVal picked As Object, ByVal startDay As Double, ByVal sourceEnd As Double, ByVal created As Collection)
    Dim target As Worksheet, oldLast As Long, r As Long, c As Long, item As Variant, v As Variant
    Dim combined As New Collection, result As Collection, fields(0 To 22) As Variant, a As Variant, data() As Variant
    If Not review.ProtectContents Or history.Count < 1 Then Err.Raise vbObjectError + 975, , "履歴追記条件が不正です。"
    oldLast = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    If oldLast < 4 Or oldLast + history.Count > 100004 Then Err.Raise vbObjectError + 975, , "履歴件数が上限超過です。"
    Set target = MMF銘柄_複製新規特定(review)
    created.Add target: target.Name = "MMF_TMP_H0001": target.Visible = xlSheetVisible
    target.Unprotect Password:="1234"
    If Application.CountA(target.Cells(oldLast + 1, 1).Resize(history.Count, 23)) <> 0 Then Err.Raise vbObjectError + 975, , "履歴追記先が空欄ではありません。"
    ReDim data(1 To history.Count, 1 To 23)
    For Each item In history
        r = r + 1
        For c = 1 To 23
            v = item(c - 1)
            If VarType(v) = vbString Then
                If Len(CStr(v)) > 0 Then data(r, c) = "'" & CStr(v)
            Else
                data(r, c) = v
            End If
        Next c
    Next item
    target.Cells(oldLast + 1, 1).Resize(history.Count, 23).Value2 = data
    target.Range("E" & oldLast + 1 & ":E" & oldLast + history.Count & ",V" & oldLast + 1 & ":V" & oldLast + history.Count).NumberFormat = "yyyy/mm/dd"
    For r = 5 To oldLast + history.Count
        Call MMF銘柄_値入力を確認(target.Cells(r, 1).Resize(1, 23))
        a = target.Cells(r, 1).Resize(1, 23).Value2
        For c = 0 To 22
            fields(c) = a(1, c + 1)
            If r <= oldLast Then
                Call MMF銘柄_差分セル照合(target.Cells(r, c + 1), review.Cells(r, c + 1).Value2)
            Else
                item = history(r - oldLast): v = item(c)
                If VarType(v) = vbString Then
                    If Len(CStr(v)) = 0 Then v = Empty
                End If
                Call MMF銘柄_差分セル照合(target.Cells(r, c + 1), v)
            End If
        Next c
        combined.Add fields
    Next r
    Set result = MMF銘柄_限定比較行(trades, combined, picked, startDay, sourceEnd)
    For Each item In result
        If item(2) <> 0 Or item(3) <> 0 Or item(4) <> 0 Then Err.Raise vbObjectError + 975, , "同一原本の再照合で差分が発生しました。"
    Next item
    If Not MMF銘柄_限定比較順一致(trades, combined, picked, startDay, sourceEnd) Then Err.Raise vbObjectError + 975, , "追記後の取引順が不一致です。"
    target.Range("A3").Value2 = MMF銘柄_限定履歴表示(startDay, sourceEnd, picked.Count, combined.Count)
    target.Protect Password:="1234", AllowFiltering:=True
End Sub

' Shared period caption for the copied history; the source caption is never changed.
Private Function MMF銘柄_限定履歴表示(ByVal startDay As Double, ByVal endDay As Double, ByVal securities As Long, ByVal count As Long) As String
    If startDay > endDay Or securities < 1 Or count < 1 Then Err.Raise vbObjectError + 975, , "履歴表示の期間・件数が不正です。"
    MMF銘柄_限定履歴表示 = "対象：" & Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(endDay), "yyyy/mm/dd") & "（約定日）／" & securities & "銘柄／" & count & "件。検証専用。"
End Function

' Native scope A contains the bare security code; currency is in E, not C as in the index.
Private Function MMF銘柄_限定範囲行(ByVal ws As Worksheet, ByVal code As String) As Long
    Dim r As Long
    For r = 5 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If MMF銘柄_範囲コード(CStr(ws.Cells(r, 1).Value2), CStr(ws.Cells(r, 5).Value2)) = code Then
            If MMF銘柄_限定範囲行 <> 0 Then Err.Raise vbObjectError + 975, , "取込範囲の銘柄が重複しています。"
            MMF銘柄_限定範囲行 = r
        End If
    Next r
End Function

Private Function MMF銘柄_限定複製範囲(ByVal original As Worksheet, ByVal sourceScope As Collection, _
        ByVal picked As Object, ByVal startDay As Double, ByVal sourceEnd As Double, ByVal count As Long, ByVal created As Collection, _
        Optional ByVal newProof As Object = Nothing) As Worksheet
    Dim target As Worksheet, r As Long, code As String, item As Variant, updated As Long
    Dim newCount As Long, c As Long, proof As Variant
    If newProof Is Nothing Then Set newProof = CreateObject("Scripting.Dictionary")
    If original Is Nothing Then Err.Raise vbObjectError + 975, , "取込範囲がありません。"
    If Not original.ProtectContents Or sourceEnd <= MMF銘柄_差分日(original.Range("N2").Value2) Then Err.Raise vbObjectError + 975, , "取込範囲の延長条件が不正です。"
    Set target = MMF銘柄_複製新規特定(original)
    created.Add target: target.Name = "MMF_TMP_Q0001": target.Visible = xlSheetVisible
    target.Unprotect Password:="1234"
    For Each item In sourceScope
        code = MMF銘柄_範囲行キー(item, True)
        If picked.Exists(code) Then
            r = MMF銘柄_限定範囲行(target, code)
            If r = 0 Or CStr(item(7)) <> "取込対象" Then Err.Raise vbObjectError + 975, , "延長対象銘柄が不一致です。"
            If MMF銘柄_選択キー(item(1)) <> CStr(picked(code)) Or CStr(target.Cells(r, 2).Value2) <> CStr(picked(code)) Then Err.Raise vbObjectError + 975, , "延長対象銘柄名が不一致です。"
            target.Cells(r, 3).Value2 = item(2)
            target.Cells(r, 4).Value2 = item(3)
            target.Cells(r, 6).Value2 = item(5): target.Cells(r, 7).Value2 = item(6)
            target.Cells(r, 9).Value2 = "期間延長・複製試験（申告不可）"
            updated = updated + 1
        ElseIf newProof.Exists(code) Then
            proof = newProof(code)
            If MMF銘柄_限定範囲行(target, code) <> 0 Or CStr(item(7)) <> "取込対象" Or CDbl(item(5)) <> 0# Then Err.Raise vbObjectError + 975, , "新規原本範囲が不正です。"
            If MMF銘柄_選択キー(item(1)) <> CStr(proof(0)) Or CStr(item(4)) <> CStr(proof(1)) Then Err.Raise vbObjectError + 975, , "新規原本識別が不一致です。"
            Call MMF銘柄_差分まとめ数値(CDbl(item(6)), CDbl(proof(2)))
            r = target.Cells(target.Rows.Count, "A").End(xlUp).Row + 1
            If Application.CountA(target.Cells(r, 1).Resize(1, 9)) <> 0 Then Err.Raise vbObjectError + 975, , "新規範囲追記先が空欄ではありません。"
            For c = 0 To 7
                target.Cells(r, c + 1).Value2 = item(c)
            Next c
            target.Cells(r, 9).Value2 = "新規期首ゼロ・複製試験（申告不可）"
            newCount = newCount + 1
        End If
    Next item
    If updated <> picked.Count Or newCount <> newProof.Count Then Err.Raise vbObjectError + 975, , "延長対象件数が不一致です。"
    If target.AutoFilterMode Then target.AutoFilterMode = False
    target.Range("A4:I" & target.Cells(target.Rows.Count, "A").End(xlUp).Row).AutoFilter
    target.Range("N2").Value2 = sourceEnd
    target.Range("O2").Value2 = "はい"
    target.Range("A2").Value2 = "範囲記録 " & target.Cells(target.Rows.Count, "A").End(xlUp).Row - 4 & "銘柄／課税口座登録 " & picked.Count + newProof.Count & "銘柄。対象外行は旧原本の記録。"
    target.Range("A3").Value2 = "対象期間（約定日）： " & Format$(CDate(startDay), "yyyy/mm/dd") & " ～ " & Format$(CDate(sourceEnd), "yyyy/mm/dd") & "／" & count & "件。対象外行は旧原本の記録。"
    target.Protect Password:="1234", AllowFiltering:=True
    Set MMF銘柄_限定複製範囲 = target
End Function

' Distinguish genuinely new securities from previously excluded holdings.
' Zero opening and no old-period trades are necessary, not sufficient, for registration.
Private Function MMF銘柄_限定新規状態(ByVal identity As String, ByVal priorScope As Boolean, _
        ByVal sourceStatus As String, ByVal openingQty As Double, ByVal beforeCount As Long, _
        ByVal laterCount As Long, ByVal validRows As Boolean) As String
    If priorScope Then
        MMF銘柄_限定新規状態 = "従前対象外・選択と期首確認が必要"
    ElseIf identity <> "新規候補" Then
        MMF銘柄_限定新規状態 = "銘柄識別要確認"
    ElseIf sourceStatus <> "取込対象" Then
        MMF銘柄_限定新規状態 = "通常計算対象外・個別確認"
    ElseIf Abs(openingQty) > 0.000001 Or beforeCount > 0 Then
        MMF銘柄_限定新規状態 = "過去保有・取得費確認が必要"
    ElseIf laterCount = 0 Or Not validRows Then
        MMF銘柄_限定新規状態 = "取引・口座・数量要確認"
    Else
        MMF銘柄_限定新規状態 = "期首ゼロ新規候補・未登録"
    End If
End Function

Private Function MMF銘柄_限定新規候補(ByVal scope As Collection, ByVal trades As Collection, _
        ByVal picked As Object, ByVal scopeWs As Worksheet, ByVal ix As Worksheet, ByVal endDay As Double) As Collection
    Dim result As New Collection, item As Variant, tx As Variant, code As String, label As String, ccy As String
    Dim beforeCount As Long, laterCount As Long, validRows As Boolean, identity As String, acct As String
    Dim generalQty As Double, specialQty As Double, delta As Double, status As String, oldScope As Boolean
    For Each item In scope
        code = MMF銘柄_範囲行キー(item, True)
        If Not picked.Exists(code) Then
            label = MMF銘柄_選択キー(item(1)): ccy = CStr(item(4))
            oldScope = (MMF銘柄_限定範囲行(scopeWs, code) <> 0)
            identity = MMF銘柄_新規識別(ix, code, label, ccy)
            beforeCount = 0: laterCount = 0: validRows = True: generalQty = 0#: specialQty = 0#
            For Each tx In trades
                If MMF銘柄_選択キー(tx(0)) = code Then
                    If MMF銘柄_差分日(tx(4)) <= endDay Then
                        beforeCount = beforeCount + 1
                    Else
                        laterCount = laterCount + 1
                        acct = CStr(tx(3))
                        delta = MMF銘柄_数値(tx(6)) - MMF銘柄_数値(tx(8))
                        If acct = "一般口座" Then
                            generalQty = generalQty + delta
                            If generalQty < -0.000001 Then validRows = False
                        ElseIf acct = "特定口座" Then
                            specialQty = specialQty + delta
                            If specialQty < -0.000001 Then validRows = False
                        Else
                            validRows = False
                        End If
                    End If
                End If
            Next tx
            If Abs(generalQty + specialQty - CDbl(item(6))) > 0.000001 Then validRows = False
            status = MMF銘柄_限定新規状態(identity, oldScope, CStr(item(7)), CDbl(item(5)), beforeCount, laterCount, validRows)
            result.Add Array("'" & code, "'" & label, ccy, item(5), item(6), beforeCount, laterCount, status)
        End If
    Next item
    Set MMF銘柄_限定新規候補 = result
End Function

Private Function MMF銘柄_限定新規試算選択(ByVal candidates As Collection, ByVal ix As Worksheet) As Object
    Dim result As Object, item As Variant, code As String
    Set result = CreateObject("Scripting.Dictionary")
    For Each item In candidates
        If CStr(item(7)) = "期首ゼロ新規候補・未登録" Then
            code = MMF銘柄_選択キー(item(0))
            If MsgBox(MMF銘柄_選択キー(item(1)) & " (" & code & ")" & vbCrLf & _
                "両口座の期首数量・取得費がゼロで最初の買付から全資料が揃い、移管がないことを確認済みですか？" & vbCrLf & _
                "はい：既存銘柄と一緒に試算／いいえ：対象外のまま", vbYesNo + vbDefaultButton2 + vbQuestion) = vbYes Then
                result.Add code, Array(MMF銘柄_選択キー(item(1)), CStr(item(2)), CDbl(item(4)), CLng(item(6)))
            End If
        End If
    Next item
    If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row - FIRST_INDEX + 1 + result.Count > MAX_SECURITIES Then _
        Err.Raise vbObjectError + 975, , "新規銘柄を含む試算上限を超過しています。"
    Set MMF銘柄_限定新規試算選択 = result
End Function

Public Sub MMF銘柄_限定追加比較()
    Call MMF銘柄_限定追加比較本体(False)
End Sub

Public Sub MMF銘柄_限定追加試算表示()
    Call MMF銘柄_限定追加比較本体(True)
End Sub

Public Sub MMF銘柄_限定追加複製試験()
    Call MMF銘柄_限定追加比較本体(True, True)
End Sub

' Only previously saved scoped rehearsal copies may enter this separate chain.
' Ordinary delta candidates and the existing synthetic-only routes remain unchanged.
Private Sub MMF銘柄_限定連続条件(ByVal marker As Worksheet, Optional ByVal scoped As Worksheet = Nothing)
    Dim scopeWs As Worksheet, sh As Worksheet, oldEnd As Double
    If marker Is Nothing Then Err.Raise vbObjectError + 975, , "限定連続更新の警告がありません。"
    If Not (marker.Parent Is ThisWorkbook) Or Not marker.ProtectContents Then Err.Raise vbObjectError + 975, , "限定連続更新の警告保護が不正です。"
    Call MMF銘柄_値入力を確認(marker.Range("A1:A3"))
    If CStr(marker.Range("A1").Value2) <> "検証専用：申告資料・正式台帳として使用禁止" Or _
       CStr(marker.Range("A3").Value2) <> "限定取込期間延長 v1" Then Err.Raise vbObjectError + 975, , "限定期間延長の検証専用ブックではありません。"
    If ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Or ThisWorkbook.FileFormat <> xlOpenXMLWorkbookMacroEnabled Then Err.Raise vbObjectError + 975, , "書込可能な検証専用xlsmが必要です。"
    If ThisWorkbook.Name <> "MMF_反映試験_申告不可.xlsm" Or ThisWorkbook.Path = "" Then Err.Raise vbObjectError + 975, , "保存済みの検証専用ファイル名が必要です。"
    If Not MMF銘柄_シート("差分取込候補") Is Nothing Then Err.Raise vbObjectError + 975, , "旧差分候補が残っています。"
    Set scopeWs = MMF銘柄_シート("原本取込範囲")
    If scopeWs Is Nothing Then Err.Raise vbObjectError + 975, , "保存済み範囲がありません。"
    If Not scopeWs.ProtectContents Then Err.Raise vbObjectError + 975, , "保存済み範囲の保護が不正です。"
    Call MMF銘柄_値入力を確認(scopeWs.Range("M1:O2"))
    If CStr(scopeWs.Range("O1").Value2) <> "対象限定" Or CStr(scopeWs.Range("O2").Value2) <> "はい" Then Err.Raise vbObjectError + 975, , "限定取込範囲が不正です。"
    oldEnd = MMF銘柄_差分日(scopeWs.Range("N2").Value2)
    If MMF銘柄_差分日(scopeWs.Range("M2").Value2) > oldEnd Then Err.Raise vbObjectError + 975, , "保存済み期間が不正です。"
    If scoped Is Nothing Then
        If Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 975, , "連続更新時は他のExcelブックを閉じてください。"
        For Each sh In ThisWorkbook.Worksheets
            If sh.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 975, , "一時シートが残っています。"
        Next sh
    Else
        If Not (scoped.Parent Is ThisWorkbook) Or scoped.Name <> "MMF_TMP_Q0001" Or Not scoped.ProtectContents Then Err.Raise vbObjectError + 975, , "延長範囲の保護が不正です。"
        Call MMF銘柄_値入力を確認(scoped.Range("M1:O2"))
        If CStr(scoped.Range("O1").Value2) <> "対象限定" Or CStr(scoped.Range("O2").Value2) <> "はい" Or _
           MMF銘柄_差分日(scoped.Range("M2").Value2) <> MMF銘柄_差分日(scopeWs.Range("M2").Value2) Or _
           MMF銘柄_差分日(scoped.Range("N2").Value2) <= oldEnd Then Err.Raise vbObjectError + 975, , "連続更新の期間が不正です。"
    End If
End Sub

' Recalculate the saved baseline before accepting a further append.
Private Sub MMF銘柄_限定連続台帳確認(ByVal ix As Worksheet, ByVal scopeWs As Worksheet, ByVal picked As Object)
    Dim key As Variant, r As Long, sr As Long, c As Long, lastRow As Long, ws As Worksheet
    Dim gen As Worksheet, spec As Worksheet, summary As Worksheet, state As Variant, qty As Double, checked As Long
    Application.CalculateFullRebuild
    If Application.CalculationState <> xlDone Then Err.Raise vbObjectError + 975, , "連続更新前の再計算が未完了です。"
    checked = MMF銘柄_差分既存照合()
    If checked <= 0 Or picked.Count <> ix.Cells(ix.Rows.Count, "A").End(xlUp).Row - FIRST_INDEX + 1 Then Err.Raise vbObjectError + 975, , "保存済み銘柄・履歴が不一致です。"
    For Each key In picked.Keys
        r = MMF銘柄_範囲行検索(ix, CStr(key)): sr = MMF銘柄_限定範囲行(scopeWs, CStr(key))
        If r = 0 Or sr = 0 Then Err.Raise vbObjectError + 975, , "連続更新の登録銘柄がありません。"
        If CStr(ix.Cells(r, 2).Value2) <> CStr(picked(key)) Then Err.Raise vbObjectError + 975, , "保存済み銘柄名が不一致です。"
        Set gen = MMF銘柄_シート(CStr(ix.Cells(r, 4).Value2)): Set spec = MMF銘柄_シート(CStr(ix.Cells(r, 5).Value2))
        Set summary = MMF銘柄_シート(CStr(ix.Cells(r, 6).Value2))
        If gen Is Nothing Or spec Is Nothing Or summary Is Nothing Then Err.Raise vbObjectError + 975, , "登録口座・まとめ表がありません。"
        Call MMF銘柄_差分まとめ行照合(gen, spec, summary)
        qty = 0#
        For c = 4 To 5
            If c = 4 Then Set ws = gen Else Set ws = spec
            lastRow = Application.Max(11, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)
            state = MMF銘柄_差分試算残高(ws, lastRow)
            qty = qty + CDbl(state(0))
            If lastRow >= 12 Then Call MMF銘柄_再取込計算エラー(ws.Range("K12:Y" & lastRow).Value2)
        Next c
        Call MMF銘柄_差分まとめ数値(qty, MMF銘柄_数値(scopeWs.Cells(sr, 7).Value2))
    Next key
End Sub

Private Sub MMF銘柄_限定追加比較本体(ByVal calculateTrial As Boolean, Optional ByVal exportCopy As Boolean = False)
    Dim scopeWs As Worksheet, review As Worksheet, source As Workbook, sourceView As ProtectedViewWindow
    Dim report As Workbook, ws As Worksheet, balance As Worksheet, picked As Object, available As Object
    Dim trades As New Collection, openings As New Collection, scope As New Collection, prior As New Collection, result As Collection
    Dim r As Long, c As Long, last As Long, startDay As Double, endDay As Double, sourceStart As Double, sourceEnd As Double
    Dim item As Variant, a As Variant, fields(0 To 22) As Variant, data() As Variant, code As String, file As Variant
    Dim oldEvents As Boolean, oldSecurity As Long, captured As Boolean, message As String
    Dim trialResults As Collection, trialWs As Worksheet, trialData() As Variant
    Dim history As Collection, historyWs As Worksheet, historyData() As Variant, v As Variant, oldOrder As Boolean
    Dim trialCount As Long, backupFolder As String, exportPath As String
    Dim newCandidates As Collection, newWs As Worksheet, newData() As Variant, ix As Worksheet
    Dim newProof As Object, historyPicked As Object, selectedCode As Variant
    Dim chainMarker As Worksheet
    If mBusy Then Exit Sub
    On Error GoTo Failed
    If calculateTrial Then
        If MsgBox("既存期間を含む更新原本の追加明細について、口座・原本金額（費用反映済み）・取引順を確認しましたか？" & vbCrLf & _
            "外貨決済で円貨額が空欄の場合は既存年次為替データのTTS／TTBを使用します。通常売買のみ。元ブックは保存しません。", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    End If
    If exportCopy Then
        If ThisWorkbook.Path = "" Or ThisWorkbook.ReadOnly Or ThisWorkbook.FileFormat <> xlOpenXMLWorkbookMacroEnabled Then _
            Err.Raise vbObjectError + 975, , "保存済みxlsmが必要です。"
        If Not MMF銘柄_シート("差分取込候補") Is Nothing Then _
            Err.Raise vbObjectError + 975, , "既存差分候補があるため中止します。"
        Set chainMarker = MMF銘柄_シート("反映試験・申告不可")
        If Not chainMarker Is Nothing Then Call MMF銘柄_限定連続条件(chainMarker)
        If MsgBox("申告不可の検証用複製を作成します。元台帳は保存しません。同期対象外のローカル保存先を選択してください。", vbYesNo + vbDefaultButton2 + vbExclamation) <> vbYes Then Exit Sub
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Title = "反映前バックアップと検証複製の保存先"
            .AllowMultiSelect = False
            If .Show <> -1 Then Exit Sub
            backupFolder = .SelectedItems(1)
        End With
    End If
    Set scopeWs = MMF銘柄_シート("原本取込範囲"): Set review = MMF銘柄_シート(REVIEW_SHEET)
    If scopeWs Is Nothing Or review Is Nothing Then Err.Raise vbObjectError + 972, , "原本取込範囲と確認表が必要です。"
    If Not scopeWs.ProtectContents Or Not review.ProtectContents Then Err.Raise vbObjectError + 972, , "既存確認表の保護を確認してください。"
    If CStr(scopeWs.Range("A1").Value2) <> "全銘柄原本の取込範囲（残高照合済み・取得費未確定）" Or _
       CStr(review.Range("A1").Value2) <> REVIEW_TITLE Then Err.Raise vbObjectError + 972, , "既存確認表の形式が異なります。"
    Call MMF銘柄_値入力を確認(scopeWs.Range("M1:O2"))
    If CStr(scopeWs.Range("O1").Value2) <> "対象限定" Then Err.Raise vbObjectError + 972, , "保存済み取込期間がありません。"
    startDay = MMF銘柄_差分日(scopeWs.Range("M2").Value2): endDay = MMF銘柄_差分日(scopeWs.Range("N2").Value2)
    Set picked = CreateObject("Scripting.Dictionary"): Set available = CreateObject("Scripting.Dictionary")
    last = scopeWs.Cells(scopeWs.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        Call MMF銘柄_値入力を確認(scopeWs.Cells(r, 1).Resize(1, 9))
        If CStr(scopeWs.Cells(r, 8).Value2) = "取込対象" Then
            code = MMF銘柄_範囲コード(CStr(scopeWs.Cells(r, 1).Value2), CStr(scopeWs.Cells(r, 5).Value2))
            picked.Add code, CStr(scopeWs.Cells(r, 2).Value2)
        ElseIf exportCopy Then
            Select Case CStr(scopeWs.Cells(r, 8).Value2)
                Case "対象外（選択）", "未取込"
                Case Else
                    Err.Raise vbObjectError + 975, , "独立試算・NISA参考表を含むブックの期間延長は未対応です。"
            End Select
        End If
    Next r
    If picked.Count = 0 Then Err.Raise vbObjectError + 972, , "通常取込対象がありません。"
    last = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    If last > 100004 Then Err.Raise vbObjectError + 972, , "確認表が上限超過です。"
    For r = 5 To last
        Call MMF銘柄_値入力を確認(review.Cells(r, 1).Resize(1, 23))
        a = review.Cells(r, 1).Resize(1, 23).Value2
        For c = 0 To 22
            fields(c) = a(1, c + 1)
        Next c
        prior.Add fields
    Next r
    file = Application.GetOpenFilename("Excel ブック (*.xlsm;*.xlsx),*.xlsm;*.xlsx", , "既存期間を含む更新原本を選択")
    If VarType(file) = vbBoolean Then Exit Sub
    oldEvents = Application.EnableEvents: oldSecurity = Application.AutomationSecurity: captured = True
    mBusy = True: Application.EnableEvents = False: Application.AutomationSecurity = 3
    Set sourceView = MMF原本_保護ビューで開く(CStr(file))
    Set source = sourceView.Workbook
    If source.Date1904 Then Err.Raise vbObjectError + 972, , "1904日付方式は未対応です。"
    Set balance = source.Worksheets("残高照合")
    If Not MMF銘柄_全銘柄残高形式(balance) Then Err.Raise vbObjectError + 972, , "全銘柄形式の更新原本を選択してください。"
    Call MMF銘柄_全銘柄原本解析(source, balance, trades, openings, scope, sourceStart)
    sourceEnd = MMF銘柄_全銘柄期間日(source.Worksheets("銘柄一覧").Cells(5, 8).Value2, "期末数量")
    If sourceStart > startDay Or sourceEnd < endDay Then Err.Raise vbObjectError + 972, , "更新原本が既存対象期間をすべて含んでいません。"
    If calculateTrial And sourceEnd <= endDay Then Err.Raise vbObjectError + 975, , "更新原本の期末が延長されていません。同じ原本は追加反映しません。"
    For Each item In scope
        If CStr(item(7)) = "取込対象" Then
            code = MMF銘柄_範囲行キー(item, True)
            available.Add code, MMF銘柄_選択キー(item(1))
        End If
    Next item
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 975, , "既存銘柄一覧がありません。"
    Set newCandidates = MMF銘柄_限定新規候補(scope, trades, picked, scopeWs, ix, endDay)
    Set result = MMF銘柄_限定比較行(trades, prior, picked, startDay, endDay)
    oldOrder = MMF銘柄_限定比較順一致(trades, prior, picked, startDay, endDay)
    ReDim data(1 To result.Count, 1 To 7)
    r = 0
    For Each item In result
        r = r + 1: code = CStr(item(0))
        data(r, 1) = "'" & code: data(r, 2) = "'" & CStr(picked(code))
        data(r, 3) = item(1): data(r, 4) = item(2): data(r, 5) = item(3): data(r, 6) = item(4)
        If Not available.Exists(code) Then
            data(r, 7) = "更新原本で未対応／欠落"
        ElseIf CStr(available(code)) <> CStr(picked(code)) Then
            data(r, 7) = "銘柄名不一致"
        ElseIf item(2) > 0 Or item(3) > 0 Then
            data(r, 7) = "既存期間の差異・要確認"
        Else
            data(r, 7) = "件数照合一致・追加反映未承認"
        End If
    Next item
    Set balance = Nothing: Set source = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    If calculateTrial Then
        If Not chainMarker Is Nothing Then Call MMF銘柄_限定連続台帳確認(ix, scopeWs, picked)
        For r = 1 To UBound(data, 1)
            If CStr(data(r, 7)) <> "件数照合一致・追加反映未承認" Then _
                Err.Raise vbObjectError + 975, , "既存期間の差異があるため追加試算を中止します。"
        Next r
        If Not oldOrder Then _
            Err.Raise vbObjectError + 975, , "既存期間の銘柄別取引順が異なるため追加試算を中止します。"
        Set newProof = MMF銘柄_限定新規試算選択(newCandidates, ix)
        If exportCopy And newCandidates.Count > 0 Then
            If MsgBox("選択した新規銘柄 " & newProof.Count & " 件と既存銘柄を検証専用複製へ登録します。対象外 " & newCandidates.Count - newProof.Count & " 件は登録しません。続行しますか？", vbYesNo + vbDefaultButton2 + vbExclamation) <> vbYes Then GoTo Finish
        End If
        Set historyPicked = CreateObject("Scripting.Dictionary")
        For Each selectedCode In picked.Keys
            historyPicked.Add CStr(selectedCode), True
        Next selectedCode
        For Each selectedCode In newProof.Keys
            historyPicked.Add CStr(selectedCode), True
        Next selectedCode
        Set history = MMF銘柄_限定履歴候補(trades, historyPicked, endDay)
        Set history = MMF銘柄_限定指定確認(history)
        Set trialResults = MMF銘柄_限定追加試算(trades, openings, scope, picked, startDay, endDay, history, sourceEnd, backupFolder, exportPath, newProof)
        For Each item In trialResults
            trialCount = trialCount + CLng(item(3))
        Next item
        If trialCount <> history.Count Then Err.Raise vbObjectError + 975, , "追加履歴と口座別試算の件数が不一致です。"
    End If
    Set report = Workbooks.Add(xlWBATWorksheet): Set ws = report.Worksheets(1)
    With ws
        .Name = "限定取込追加比較"
        .Range("A1").Value2 = "限定取込の更新原本比較（未反映・申告資料不可）"
        .Range("A2").Value2 = "既存期間：" & Format$(CDate(startDay), "yyyy/mm/dd") & "～" & Format$(CDate(endDay), "yyyy/mm/dd")
        .Range("A3").Value2 = "約定日基準。対象外銘柄は比較外。期首・口座別取得費・追加反映は未確認。取引順：" & IIf(oldOrder, "一致", "差異・要確認")
        If exportPath <> "" Then .Range("A2").Value2 = "検証専用複製：" & exportPath
        .Range("A4:G4").Value2 = Array("銘柄コード", "銘柄名", "一致", "既存欠落", "期間内追加・変更", "期間後候補", "確認状態")
        .Range("A5").Resize(result.Count, 7).Value2 = data
        .Range("A4:G4").Interior.Color = RGB(31, 70, 95): .Range("A4:G4").Font.Color = vbWhite
        .Columns("A").ColumnWidth = 22: .Columns("B").ColumnWidth = 40
        .Columns("C:F").ColumnWidth = 18: .Columns("G").ColumnWidth = 38
        .Range("A4:G" & result.Count + 4).AutoFilter
        .Protect Password:="1234", AllowFiltering:=True
    End With
    If newCandidates.Count > 0 Then
        Set newWs = report.Worksheets.Add(After:=ws)
        ReDim newData(1 To newCandidates.Count, 1 To 8)
        r = 0
        For Each item In newCandidates
            r = r + 1
            For c = 1 To 8
                newData(r, c) = item(c - 1)
            Next c
            If Not newProof Is Nothing Then
                If newProof.Exists(MMF銘柄_選択キー(item(0))) Then newData(r, 8) = IIf(exportPath <> "", "検証専用複製へ登録済", "新規取得費試算済・未登録")
            End If
        Next item
        With newWs
            .Name = "対象外・新規銘柄候補"
            .Range("A1").Value2 = "対象外・新規銘柄の確認（未登録・申告不可）"
            .Range("A2").Value2 = "期首数量・取得費ゼロを確認した選択銘柄のみ試算または検証複製へ登録。正式登録は未承認。"
            .Range("A4:H4").Value2 = Array("銘柄コード", "銘柄名", "通貨", "原本期首数量", "原本期末数量", "既存期間以前の件数", "期間後件数", "確認状態")
            .Range("A5").Resize(newCandidates.Count, 8).Value2 = newData
            .Range("A4:H4").Interior.Color = RGB(31, 70, 95): .Range("A4:H4").Font.Color = vbWhite
            .Columns("A:H").ColumnWidth = 20: .Columns("B").ColumnWidth = 35: .Columns("H").ColumnWidth = 48
            .Range("A4:H" & newCandidates.Count + 4).AutoFilter
            .Protect Password:="1234", AllowFiltering:=True
        End With
    End If
    If calculateTrial Then
        Set trialWs = report.Worksheets.Add(After:=ws)
        ReDim trialData(1 To trialResults.Count, 1 To 9)
        r = 0
        For Each item In trialResults
            r = r + 1
            For c = 1 To 9
                trialData(r, c) = item(c - 1)
            Next c
        Next item
        With trialWs
            .Name = "限定追加取得費試算"
            .Range("A1").Value2 = "限定追加取得費試算（元台帳未反映・申告資料不可）"
            .Range("A2").Value2 = "旧計算列の再現・追加数量・原本期末合計数量を照合。税務丸め・口座別原本残高の独立照合は未確定。"
            .Range("A4:I4").Value2 = Array("銘柄コード", "銘柄名", "口座", "追加件数", "旧数量", "旧円貨簿価", "新数量", "新円貨簿価", "一般台帳単価（未丸め）")
            .Range("A5").Resize(trialResults.Count, 9).Value2 = trialData
            .Range("A4:I4").Interior.Color = RGB(31, 70, 95): .Range("A4:I4").Font.Color = vbWhite
            .Columns("A:I").ColumnWidth = 20: .Columns("B").ColumnWidth = 35
            .Range("E5:I" & 4 + trialResults.Count).NumberFormat = "#,##0.#########"
            .Protect Password:="1234"
        End With
        Set historyWs = report.Worksheets.Add(After:=trialWs)
        ReDim historyData(1 To history.Count, 1 To 23)
        r = 0
        For Each item In history
            r = r + 1
            For c = 1 To 23
                v = item(c - 1)
                If VarType(v) = vbString Then
                    If Len(CStr(v)) > 0 Then historyData(r, c) = "'" & CStr(v)
                Else
                    historyData(r, c) = v
                End If
            Next c
        Next item
        With historyWs
            .Name = "限定追加履歴候補"
            .Range("A1").Value2 = "追加履歴候補（元台帳未反映・申告不可）"
            .Range("A2").Value2 = "口座・原本金額・取引順の確認と試算結果をもとに生成。円貨額空欄は為替区分／指定レートで計算。正式な追記ではありません。"
            .Range("A4:W4").Value2 = review.Range("A4:W4").Value2
            .Range("A5").Resize(history.Count, 23).Value2 = historyData
            .Range("E5:E" & history.Count + 4).NumberFormat = "yyyy/mm/dd"
            .Range("V5:V" & history.Count + 4).NumberFormat = "yyyy/mm/dd"
            .Range("A4:W4").Interior.Color = RGB(31, 70, 95): .Range("A4:W4").Font.Color = vbWhite
            .Columns("A:W").ColumnWidth = 18: .Columns("B").ColumnWidth = 35: .Columns("N").ColumnWidth = 55
            .Range("A4:W" & history.Count + 4).AutoFilter
            .Protect Password:="1234", AllowFiltering:=True
        End With
    End If
Finish:
    On Error Resume Next
    Set source = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    If captured Then
        Application.EnableEvents = oldEvents: Application.AutomationSecurity = oldSecurity
        mBusy = False
    End If
    If message <> "" Then
        If Not report Is Nothing Then report.Close SaveChanges:=False
        MsgBox "追加比較を中止：" & message, vbExclamation
    End If
    Exit Sub
Failed:
    message = Err.Description
    Resume Finish
End Sub

' Persisted scope is not an ordinary full-history delta baseline.
Private Sub MMF銘柄_限定取込差分停止()
    Dim ws As Worksheet
    Set ws = MMF銘柄_シート("原本取込範囲")
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Range("O1").Value2) = "対象限定" Then
        If ws.Range("O2").HasFormula Or CStr(ws.Range("O2").Value2) <> "いいえ" Then _
            Err.Raise vbObjectError + 972, , "期間・銘柄限定取込の追加取込は未対応です。全履歴を含む原本から別ブックで取り込んでください。"
    End If
End Sub

Private Sub MMF銘柄_原本取込(ByRef source As Workbook, ByRef sourceView As ProtectedViewWindow)
    Dim raw As Worksheet, balance As Worksheet, review As Worksheet, opening As Worksheet, ix As Worksheet
    Dim headers As Variant, balanceHeaders As Variant, meta As Variant, a As Variant, data() As Variant
    Dim allTrades As New Collection, allOpening As New Collection, item As Variant
    Dim scope As New Collection, scopeWs As Worksheet, partialScope As Boolean
    Dim nisaRows As New Collection, nisaDetails As New Collection, nisaTotals As Object, nisaWs As Worksheet
    Dim actionRows As New Collection, actionSummaries As New Collection, actionEvents As New Collection, actionEvidence As New Collection, actionWs As Worksheet
    Dim mixedRows As New Collection, mixedSummaries As New Collection, mixedEvents As New Collection, mixedEvidence As New Collection, mixedWs As Worksheet
    Dim bondRows As New Collection, bondSummaries As New Collection, bondEvents As New Collection, bondEvidence As New Collection, bondWs As Worksheet
    Dim allSecurity As Boolean, limited As Boolean, sourceStart As Double, sourceEnd As Double, selectedStart As Double, selectedEnd As Double
    Dim coverageDay As Double
    Dim c As Long, r As Long, k As Long, last As Long, outRow As Long, n As Long
    Dim label As String, ccy As String, code As String, kind As String, note As String, page As String
    Dim qty As Double, dt As Double, prior As Double, expected As Double, detail As String
    Dim noTradeDay As Double
    Dim genOpening As Variant, specOpening As Variant
    Dim oldAlerts As Boolean
    oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    If Not MMF銘柄_シート(REVIEW_SHEET) Is Nothing Or Not MMF銘柄_シート(OPENING_SHEET) Is Nothing Then
        Err.Raise vbObjectError + 967, , "確認シートが既に存在します。上書きしません。"
    End If
    headers = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", _
                    "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    balanceHeaders = Array("基準日", "銘柄", "通貨", "期末数量（原本）", "前期末数量", _
                           "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    On Error Resume Next
    If mSmokeDiagnostic Then mSmokeStage = "native_balance"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set balance = source.Worksheets("残高照合")
    On Error GoTo Failed
    If balance Is Nothing Then Err.Raise vbObjectError + 967, , "原本の残高照合シートがありません。"
    If Not MMF銘柄_シート("債券募集償還（試算）") Is Nothing Then Err.Raise vbObjectError + 967, , "債券試算表が既にあります。上書きしません。"
    If Not MMF銘柄_シート("売買分割混在（試算）") Is Nothing Then Err.Raise vbObjectError + 967, , "混在試算表が既にあります。上書きしません。"
    If Not MMF銘柄_シート("株式分割併合（試算）") Is Nothing Then Err.Raise vbObjectError + 967, , "分割併合試算表が既にあります。上書きしません。"
    If Not MMF銘柄_シート("NISA取引（参考）") Is Nothing Then Err.Raise vbObjectError + 967, , "NISA参考表が既にあります。上書きしません。"
    If Not MMF銘柄_シート("原本取込範囲") Is Nothing Then Err.Raise vbObjectError + 967, , "取込範囲が既にあります。上書きしません。"
    allSecurity = MMF銘柄_全銘柄残高形式(balance)
    If allSecurity Then
        sourceEnd = MMF銘柄_全銘柄期間日(source.Worksheets("銘柄一覧").Cells(5, 8).Value2, "期末数量")
        If mSmokeMode Then
            Call MMF銘柄_全銘柄原本解析(source, balance, allTrades, allOpening, scope, sourceStart)
        Else
            Call MMF銘柄_全銘柄原本解析(source, balance, allTrades, allOpening, scope, sourceStart, nisaRows, actionRows, mixedRows, bondRows)
        End If
        n = allOpening.Count \ 2
        partialScope = (n <> scope.Count)
        If n = 0 And mSmokeMode Then Err.Raise vbObjectError + 967, , "全銘柄形式：自動試験で承認済みの計算対応銘柄がありません。"
        If partialScope And mSmokeMode Then Err.Raise vbObjectError + 967, , "全銘柄形式：一部未対応。自動試験では部分取込を承認しません。"
        GoTo ParsedNative
    End If
    If MMF銘柄_口座別残高形式(balance) Then
        Call MMF銘柄_口座別残高検証(balance)
    Else
        If Not MMF銘柄_原本見出し(balance, balanceHeaders) Then Err.Raise vbObjectError + 967, , "残高照合の列構成が異なります。"
        Call MMF銘柄_値入力を確認(balance.Range("A5:L" & balance.Cells(balance.Rows.Count, "A").End(xlUp).Row))
    End If
    For Each raw In source.Worksheets
        Select Case raw.Name
            Case "取引一覧（統合）", "分配金（参考）", "残高照合", "資料収録状況", "原本検証", "集計・注記"
                ' 統合・参考・監査シートから取引を二重取込しない。
            Case Else
                If Not raw.Name Like "今回追加（*）" Then
                    If MMF銘柄_原本見出し(raw, headers) Then
                        meta = Split(MMF銘柄_文字(raw.Range("A2").Value2), "｜")
                        If UBound(meta) < 2 Then Err.Raise vbObjectError + 967, , "銘柄別通貨の表示がありません：" & raw.Name
                        ccy = UCase$(Trim$(CStr(meta(1))))
                        If Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 967, , "銘柄別通貨を特定できません：" & raw.Name
                        label = MMF銘柄_文字(raw.Range("A1").Value2)
                        If label = "" Then Err.Raise vbObjectError + 967, , "銘柄名がありません。"
                        code = raw.Name & "|" & ccy
                        last = 5
                        For c = 1 To 12
                            last = Application.Max(last, raw.Cells(raw.Rows.Count, c).End(xlUp).Row)
                        Next c
                        If last - 5 > 2 * MAX_TRADES Then Err.Raise vbObjectError + 967, , "原本明細が上限超過です。"
                        Call MMF銘柄_値入力を確認(raw.Range("A1:L" & last))
                        noTradeDay = 0#
                        a = Empty
                        genOpening = Empty: specOpening = Empty
                        If last > 5 Then
                        a = raw.Range("A6:L" & last).Value2
                        prior = 0#
                        For r = 1 To UBound(a, 1)
                            detail = raw.Name & "!" & r + 5
                            dt = MMF銘柄_数値(a(r, 1))
                            If dt < 61# Or dt > 2958465# Or dt <> Fix(dt) Or dt < prior Then Err.Raise vbObjectError + 967, , "約定日が不正または逆順です。"
                            prior = dt
                            kind = MMF銘柄_文字(a(r, 2))
                            Select Case kind
                                Case "買", "買付", "再投資", "累投"
                                    If MMF銘柄_数値(a(r, 3)) <= 0 Or MMF銘柄_数値(a(r, 5)) <> 0 Then Err.Raise vbObjectError + 967, , "買付・売付数量の不整合"
                                Case "売", "売付", "売却"
                                    If MMF銘柄_数値(a(r, 5)) <= 0 Or MMF銘柄_数値(a(r, 3)) <> 0 Then Err.Raise vbObjectError + 967, , "売付・買付数量の不整合"
                                Case Else
                                    Err.Raise vbObjectError + 967, , "未対応取引区分：" & kind
                            End Select
                            If MMF銘柄_数値(a(r, 6)) <= 0 Then Err.Raise vbObjectError + 967, , "外貨約定額がありません。"
                            note = MMF銘柄_文字(a(r, 10))
                            page = MMF銘柄_文字(a(r, 12))
                            ' D・L・M・Pは確認入力。明記された口座・標準為替区分は候補を初期表示する。
                            item = Array("'" & code, "'" & label, ccy, Empty, dt, kind, _
                                         a(r, 3), a(r, 4), a(r, 5), a(r, 6), a(r, 7), Empty, Empty, _
                                         "'" & note & "／出典：" & MMF銘柄_文字(a(r, 11)) & " p." & page & "／原本行：" & detail, _
                                         Empty, Empty, "'" & raw.Name, r + 5, "'" & MMF銘柄_文字(a(r, 11)), _
                                         "'" & page, IIf(MMF銘柄_原本口座候補(note) <> "", MMF銘柄_原本口座候補(note) & "（参考）", "口座未確認"), _
                                         a(r, 8), "'" & MMF銘柄_文字(a(r, 9)))
                            ' Prefill explicit account and standard FX category, keeping the rate override editable.
                            If MMF銘柄_原本口座候補(note) <> "" Then item(3) = MMF銘柄_原本口座候補(note)
                            If ccy <> "JPY" And MMF銘柄_数値(a(r, 7)) = 0# Then
                                If MMF銘柄_数値(a(r, 5)) > 0# Then item(11) = "TTB" Else item(11) = "TTS"
                            End If
                            allTrades.Add item
                            If allTrades.Count > 100000 Then Err.Raise vbObjectError + 967, , "全明細上限を超えました。"
                        Next r
                        expected = MMF銘柄_原本期首(balance, raw.Name, ccy, a)
                        Else
                            If MMF銘柄_口座別残高形式(balance) Then
                                expected = MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "全体")
                                For r = 6 To balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
                                    If MMF銘柄_文字(balance.Cells(r, 2).Value2) = raw.Name & "／全体" And _
                                       MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then noTradeDay = MMF銘柄_数値(balance.Cells(r, 1).Value2)
                                Next r
                            Else
                                expected = MMF銘柄_無取引原本残高(balance, raw.Name, ccy, noTradeDay)
                            End If
                        End If
                        If MMF銘柄_口座別残高形式(balance) Then
                            genOpening = MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "一般口座")
                            specOpening = MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "特定口座")
                            If Abs(CDbl(genOpening) + CDbl(specOpening) - expected) > 0.000001 Then Err.Raise vbObjectError + 967, , "口座別開始数量と全体の不一致：" & raw.Name
                        End If
                        n = n + 1
                        If n > MAX_SECURITIES Then Err.Raise vbObjectError + 967, , "銘柄数上限を超えました。"
                        allOpening.Add Array("'" & code, "'" & label, ccy, "一般口座", Empty, Empty, Empty, Empty, expected, IIf(noTradeDay = 0#, Empty, noTradeDay), genOpening)
                        allOpening.Add Array("'" & code, "'" & label, ccy, "特定口座", Empty, Empty, Empty, Empty, expected, IIf(noTradeDay = 0#, Empty, noTradeDay), specOpening)
                    ElseIf MMF銘柄_文字(raw.Cells(5, 1).Value2) = "約定日" Then
                        Err.Raise vbObjectError + 967, , "未知の明細列構成：" & raw.Name
                    End If
                End If
        End Select
    Next raw
    If n = 0 Then Err.Raise vbObjectError + 967, , "対応する銘柄別台帳がありません。"
ParsedNative:
    If Not allSecurity Then
        For r = 6 To balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
            coverageDay = MMF銘柄_差分日(balance.Cells(r, 1).Value2)
            If sourceStart = 0# Or coverageDay < sourceStart Then sourceStart = coverageDay
            If coverageDay > sourceEnd Then sourceEnd = coverageDay
        Next r
        If sourceStart > 0# Then sourceStart = CDbl(DateSerial(Year(CDate(sourceStart)), 3 * ((Month(CDate(sourceStart)) - 1) \ 3) + 1, 1))
    End If
    If Not allSecurity Then
        For Each item In allTrades
            If sourceStart = 0# Or CDbl(item(4)) < sourceStart Then sourceStart = CDbl(item(4))
        Next item
    End If
    Set raw = Nothing: Set balance = Nothing: Set source = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    If Not mSmokeMode Then
        If sourceStart < 61# Or sourceEnd < sourceStart Then Err.Raise vbObjectError + 967, , "原本収録期間が特定できません。"
        Call MMF銘柄_選択画面(allTrades, allOpening, scope, allSecurity, sourceStart, sourceEnd, selectedStart, selectedEnd, limited, nisaRows, nisaDetails, nisaTotals, actionRows, actionSummaries, actionEvents, actionEvidence, mixedRows, mixedSummaries, mixedEvents, mixedEvidence, bondRows, bondSummaries, bondEvents, bondEvidence)
        n = allOpening.Count \ 2
        partialScope = (n <> scope.Count)
    End If

    If allOpening.Count = 0 Then GoTo ScopeOnly
    If mSmokeDiagnostic Then mSmokeStage = "native_review"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set review = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    review.Name = REVIEW_SHEET
    review.Range("A1").Value2 = REVIEW_TITLE
    review.Range("A3").Value2 = "特定記載あり＝特定口座、記載なし＝一般口座（一般口座明記を優先）。TTS/TTBは初期表示済。期首残高を入力し、移管履歴・金額を確認してください。"
    review.Range("A4:W4").Value = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "約定日", "取引区分", "買付数量", "買付単価", _
                                        "売付数量", "外貨約定額", "円貨約定額", "為替区分", "指定レート", "備考", "期首ゼロ確認", "金額確認", _
                                        "元シート", "原本行", "出典PDF", "PDF頁", "口座参考", "受渡日", "原本金額欄")
    outRow = 4 + allTrades.Count
    If allTrades.Count > 0 Then
    ReDim data(1 To allTrades.Count, 1 To 23)
    For r = 1 To allTrades.Count
        item = allTrades(r)
        For c = 1 To 23
            data(r, c) = item(c - 1)
        Next c
    Next r
    outRow = 4 + allTrades.Count
    review.Range("A5").Resize(allTrades.Count, 23).Value2 = data
    review.Range("E5:E" & outRow & ",V5:V" & outRow).NumberFormat = "yyyy/mm/dd"
    End If
    review.Columns("A").ColumnWidth = 20: review.Columns("B").ColumnWidth = 48
    review.Columns("C:M").ColumnWidth = 14: review.Columns("N").ColumnWidth = 60
    review.Columns("O").Hidden = True
    review.Columns("P:W").ColumnWidth = 18
    review.Columns("S").ColumnWidth = 40
    review.Range("A4:W4").Interior.Color = RGB(31, 70, 95)
    review.Range("A4:W4").Font.Color = vbWhite
    If allTrades.Count > 0 Then
    review.Range("D5:D" & outRow & ",K5:M" & outRow & ",P5:P" & outRow).Interior.Color = RGB(255, 244, 202)
    With review.Range("D5:D" & outRow).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="一般口座,特定口座"
    End With
    With review.Range("L5:L" & outRow).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="TTS,TTB,TTM"
    End With
    With review.Range("P5:P" & outRow).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="確認済"
    End With
    End If
    review.Range("A4:W" & outRow).AutoFilter
    review.Rows(2).RowHeight = 30
    Call MMF銘柄_確認ボタン(review, "MMF_ConfirmCalc", review.Range("A2:B2"), "確認済計算", "MMF銘柄_確認済計算")
    Call MMF銘柄_確認ボタン(review, "MMF_Opening", review.Range("C2:D2"), "期首残高確認へ", "MMF銘柄_期首表示")
    Call MMF銘柄_確認ボタン(review, "MMF_Index", review.Range("E2:F2"), "銘柄一覧へ", "MMF銘柄_一覧表示")
    Call MMF銘柄_一括ボタン配置(review)
    review.Cells.Locked = True
    If allTrades.Count > 0 Then review.Range("D5:D" & outRow & ",K5:M" & outRow & ",P5:P" & outRow).Locked = False
    review.Protect Password:="1234", AllowFiltering:=True

    If mSmokeDiagnostic Then mSmokeStage = "native_opening"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set opening = ThisWorkbook.Worksheets.Add(After:=review)
    opening.Name = OPENING_SHEET
    opening.Range("A1").Value2 = OPENING_TITLE
    opening.Range("A3").Value2 = "E:Gを口座別に実額入力（ゼロも明記）。Hは移管・分割等の未記録なし、期首簿価・配分確認後のみ確認済。Iは参考の両口座合計数量。"
    opening.Range("A4:J4").Value = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "期首数量", "期首外貨簿価", "期首円貨簿価", "履歴・簿価確認", "原本から逆算した期首合計数量", "無取引原本基準日")
    opening.Range("K4").Value2 = "原本の口座別開始数量（参考）"
    ReDim data(1 To allOpening.Count, 1 To 11)
    For r = 1 To allOpening.Count
        item = allOpening(r)
        For c = 1 To 11
            data(r, c) = item(c - 1)
        Next c
    Next r
    opening.Range("A5").Resize(allOpening.Count, 11).Value2 = data
    opening.Columns("K").ColumnWidth = 28
    opening.Range("K4").Interior.Color = RGB(31, 70, 95)
    opening.Range("K4").Font.Color = vbWhite
    opening.Columns("J").ColumnWidth = 20
    opening.Range("J5:J" & 4 + allOpening.Count).NumberFormat = "yyyy/mm/dd"
    opening.Columns("A").ColumnWidth = 20: opening.Columns("B").ColumnWidth = 48
    opening.Columns("C:H").ColumnWidth = 16: opening.Columns("I").ColumnWidth = 30
    opening.Range("A4:J4").Interior.Color = RGB(31, 70, 95)
    opening.Range("A4:J4").Font.Color = vbWhite
    opening.Range("E5:H" & 4 + allOpening.Count).Interior.Color = RGB(255, 244, 202)
    With opening.Range("H5:H" & 4 + allOpening.Count).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="確認済"
    End With
    opening.Rows(2).RowHeight = 30
    Call MMF銘柄_確認ボタン(opening, "MMF_BackReview", opening.Range("A2:B2"), "取込確認へ戻る", "MMF銘柄_確認表示")
    Call MMF銘柄_確認ボタン(opening, "MMF_ConfirmCalc", opening.Range("C2:D2"), "全銘柄を計算", "MMF銘柄_開始残高から計算")
    Call MMF銘柄_確認ボタン(opening, "MMF_CarryLoad", opening.Range("E2:G2"), "前年簿価を読込", "MMF銘柄_繰越読込")
    opening.Cells.Locked = True
    opening.Range("E5:H" & 4 + allOpening.Count).Locked = False
    opening.Protect Password:="1234"
ScopeOnly:
    If bondSummaries.Count > 0 Then
        Set bondWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        Call MMF銘柄_債券試算表(bondWs, bondSummaries, bondEvents, bondEvidence, sourceStart, selectedStart, selectedEnd)
    End If
    If mixedSummaries.Count > 0 Then
        Set mixedWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        Call MMF銘柄_混在試算表(mixedWs, mixedSummaries, mixedEvents, mixedEvidence, sourceStart, selectedStart, selectedEnd)
    End If
    If actionSummaries.Count > 0 Then
        Set actionWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        Call MMF銘柄_分割試算表(actionWs, actionSummaries, actionEvents, actionEvidence, sourceStart, selectedStart, selectedEnd)
    End If
    If Not nisaTotals Is Nothing Then
        If nisaTotals.Count > 0 Then
            Set nisaWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            Call MMF銘柄_NISA参考表(nisaWs, nisaDetails, nisaTotals, selectedStart, selectedEnd)
        End If
    End If
    If scope.Count > 0 Then
        Set scopeWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        scopeWs.Name = "原本取込範囲"
        scopeWs.Range("A1").Value2 = "全銘柄原本の取込範囲（残高照合済み・取得費未確定）"
        scopeWs.Range("A2").Value2 = "全" & scope.Count & "銘柄／課税口座取込 " & n & "銘柄。NISA参考・対象外・未対応はH列参照。"
        If Not nisaTotals Is Nothing Then scopeWs.Range("A2").Value2 = scopeWs.Range("A2").Value2 & " NISA参考 " & nisaTotals.Count & "銘柄。"
        If selectedStart > 0# Then
            scopeWs.Range("A3").Value2 = "対象期間（約定日・両端含む）：" & Format$(CDate(selectedStart), "yyyy/mm/dd") & " ～ " & Format$(CDate(selectedEnd), "yyyy/mm/dd") & "／" & allTrades.Count & "件"
            scopeWs.Range("M1:O1").Value = Array("選択開始日", "選択終了日", "対象限定")
            scopeWs.Range("M2:N2").Value2 = Array(selectedStart, selectedEnd)
            scopeWs.Range("M2:N2").NumberFormat = "yyyy/mm/dd"
            scopeWs.Range("O2").Value2 = IIf(limited, "はい", "いいえ")
            scopeWs.Columns("M:O").ColumnWidth = 16
        End If
        scopeWs.Range("A4:I4").Value = Array("銘柄コード", "銘柄名", "原本シート", "原本取引数", "通貨", "原本期首総数量", "原本期末総数量", "取込状態", "理由・確認事項")
        ReDim data(1 To scope.Count, 1 To 9)
        For r = 1 To scope.Count
            item = scope(r)
            For c = 1 To 9
                data(r, c) = item(c - 1)
            Next c
        Next r
        scopeWs.Range("A5").Resize(scope.Count, 9).Value2 = data
        scopeWs.Range("A4:I4").Interior.Color = RGB(31, 70, 95)
        scopeWs.Range("A4:I4").Font.Color = vbWhite
        scopeWs.Columns("A").ColumnWidth = 18: scopeWs.Columns("B:C").ColumnWidth = 45
        scopeWs.Columns("D:H").ColumnWidth = 16: scopeWs.Columns("I").ColumnWidth = 55
        Call MMF銘柄_管理画面設定(scopeWs)
        scopeWs.Range("A4:J" & 4 + scope.Count).AutoFilter
        scopeWs.Protect Password:="1234", AllowFiltering:=True
        If selectedStart > 0# And Not review Is Nothing Then
            review.Unprotect Password:="1234"
            review.Range("A3").Value2 = "対象：" & Format$(CDate(selectedStart), "yyyy/mm/dd") & " ～ " & Format$(CDate(selectedEnd), "yyyy/mm/dd") & "（約定日）／" & n & "銘柄。原本取込範囲を参照。"
            review.Protect Password:="1234", AllowFiltering:=True
            opening.Unprotect Password:="1234"
            opening.Range("A3").Value2 = "開始日 " & Format$(CDate(selectedStart), "yyyy/mm/dd") & " の取引前数量・外貨簿価・円貨簿価をE:Gに口座別実額入力。Iは開始前の明細増減反映後の参考数量。"
            opening.Protect Password:="1234"
        End If
    End If
    Set ix = MMF銘柄_一覧取得()
    If Not ix Is Nothing Then
        ' 正式計算のA:Fは未生成のまま、右側に確認待ち銘柄を示す。
        If Application.CountA(ix.Range("G4:I" & FIRST_INDEX + MAX_SECURITIES - 1)) = 0 Then
            ix.Range("G4:I4").Value = Array("取込確認中の銘柄コード", "銘柄名", "計算状態")
            ix.Range("G4:I4").Interior.Color = RGB(31, 70, 95)
            ix.Range("G4:I4").Font.Color = vbWhite
            ix.Columns("G").ColumnWidth = 24
            ix.Columns("H").ColumnWidth = 48
            ix.Columns("I").ColumnWidth = 14
            For r = 1 To allOpening.Count Step 2
                item = allOpening(r)
                outRow = FIRST_INDEX + (r - 1) \ 2
                ix.Cells(outRow, 7).Value2 = item(0)
                ix.Cells(outRow, 8).Value2 = item(1)
                ix.Cells(outRow, 9).Value2 = "確認待ち"
            Next r
        End If
    End If
    Exit Sub
Failed:
    detail = detail & "：" & Err.Description
    On Error Resume Next
    Application.DisplayAlerts = False
    Call MMF銘柄_確認待ち表示解除
    If Not scopeWs Is Nothing Then scopeWs.Delete
    If Not nisaWs Is Nothing Then nisaWs.Delete
    If Not actionWs Is Nothing Then actionWs.Delete
    If Not mixedWs Is Nothing Then mixedWs.Delete
    If Not bondWs Is Nothing Then bondWs.Delete
    If Not opening Is Nothing Then opening.Delete
    If Not review Is Nothing Then review.Delete
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    Err.Raise vbObjectError + 967, , detail
End Sub

Private Function MMF銘柄_期首読込(ByVal names As Object, ByVal currencies As Object) As Object
    Dim ws As Worksheet, result As Object, totals As Object, expected As Object
    Dim r As Long, c As Long, last As Long, code As String, acct As String, key As String, k As Variant
    Dim qty As Double, fx As Double, yen As Double, referenceQty As Double
    Set ws = MMF銘柄_シート(OPENING_SHEET)
    If ws Is Nothing Then Err.Raise vbObjectError + 968, , "期首残高確認がありません。"
    If CStr(ws.Range("A1").Value2) <> OPENING_TITLE Then Err.Raise vbObjectError + 968, , "期首残高確認の形式が異なります。"
    Set result = CreateObject("Scripting.Dictionary")
    Set totals = CreateObject("Scripting.Dictionary")
    Set expected = CreateObject("Scripting.Dictionary")
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If last - 4 <> 2 * names.Count Then Err.Raise vbObjectError + 968, , "銘柄と期首残高の行数が一致しません。"
    Call MMF銘柄_値入力を確認(ws.Range("A4:J" & last))
    For r = 5 To last
        code = MMF銘柄_文字(ws.Cells(r, 1).Value2)
        acct = MMF銘柄_文字(ws.Cells(r, 4).Value2)
        If Not names.Exists(code) Then Err.Raise vbObjectError + 968, , "不明な期首銘柄：" & code
        If MMF銘柄_文字(ws.Cells(r, 2).Value2) <> CStr(names(code)) Or _
           MMF銘柄_文字(ws.Cells(r, 3).Value2) <> CStr(currencies(code)) Then Err.Raise vbObjectError + 968, , "期首銘柄名または通貨不一致：" & code
        If acct <> "一般口座" And acct <> "特定口座" Then Err.Raise vbObjectError + 968, , "期首口座が不明です。"
        key = code & Chr$(30) & acct
        If result.Exists(key) Then Err.Raise vbObjectError + 968, , "期首口座重複：" & key
        If MMF銘柄_文字(ws.Cells(r, 8).Value2) <> "確認済" Then Err.Raise vbObjectError + 968, , "期首簿価・配分・未記録移管等の確認が必要：" & code & " " & acct
        For c = 5 To 7
            If MMF銘柄_文字(ws.Cells(r, c).Value2) = "" Then Err.Raise vbObjectError + 968, , "期首数量・外貨簿価・円貨簿価はゼロも明記してください。"
        Next c
        qty = MMF銘柄_数値(ws.Cells(r, 5).Value2)
        If CStr(ws.Range("K4").Value2) = "原本の口座別開始数量（参考）" Then
            Call MMF銘柄_値入力を確認(ws.Cells(r, 11))
            If MMF銘柄_文字(ws.Cells(r, 11).Value2) <> "" Then
                If Abs(qty - MMF銘柄_数値(ws.Cells(r, 11).Value2)) > 0.000001 Then Err.Raise vbObjectError + 968, , "口座別の開始数量が原本と不一致：" & code & " " & acct
            End If
        End If
        fx = MMF銘柄_数値(ws.Cells(r, 6).Value2)
        yen = MMF銘柄_数値(ws.Cells(r, 7).Value2)
        If qty = 0 And (fx <> 0 Or yen <> 0) Then Err.Raise vbObjectError + 968, , "数量ゼロなのに期首簿価があります。"
        If qty > 0 And (fx <= 0 Or yen <= 0) Then Err.Raise vbObjectError + 968, , "非ゼロ数量には正の外貨・円貨期首簿価が必要です。"
        If MMF銘柄_文字(ws.Cells(r, 9).Value2) = "" Then Err.Raise vbObjectError + 968, , "原本期首合計数量がありません。"
        referenceQty = MMF銘柄_数値(ws.Cells(r, 9).Value2)
        If Not totals.Exists(code) Then
            totals.Add code, qty
            expected.Add code, referenceQty
        Else
            totals(code) = CDbl(totals(code)) + qty
            If CDbl(expected(code)) <> referenceQty Then Err.Raise vbObjectError + 968, , "原本期首数量の表示が不一致です。"
        End If
        result.Add key, Array(qty, fx, yen)
    Next r
    For Each k In names.Keys
        code = CStr(k)
        If Not result.Exists(code & Chr$(30) & "一般口座") Or Not result.Exists(code & Chr$(30) & "特定口座") Then
            Err.Raise vbObjectError + 968, , "両口座の期首情報が必要：" & code
        End If
        If Abs(CDbl(totals(code)) - CDbl(expected(code))) > 0.000001 Then Err.Raise vbObjectError + 968, , "期首口座別数量合計と原本逆算数量が不一致：" & code
    Next k
    Set MMF銘柄_期首読込 = result
End Function

Private Sub MMF銘柄_確認待ち表示解除()
    Dim ix As Worksheet
    On Error Resume Next
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    If CStr(ix.Range("G4").Value2) = "取込確認中の銘柄コード" Then
        ix.Range("G4:I" & FIRST_INDEX + MAX_SECURITIES - 1).ClearContents
        ix.Range("G4:I4").Interior.Pattern = xlNone
        ix.Range("G4:I4").Font.ColorIndex = xlAutomatic
    End If
    On Error GoTo 0
End Sub

' 一括設定は表示中の取込確認だけを対象とし、入力済みの値は変更しない。
Private Sub MMF銘柄_一括ボタン配置(ByVal ws As Worksheet)
    Call MMF銘柄_確認ボタン(ws, "MMF_BulkAccount", ws.Range("G2:H2"), "口座一括設定", "MMF銘柄_口座一括")
    Call MMF銘柄_確認ボタン(ws, "MMF_BulkFX", ws.Range("I2:J2"), "為替一括設定", "MMF銘柄_為替一括")
    Call MMF銘柄_確認ボタン(ws, "MMF_BulkAmount", ws.Range("K2:M2"), "金額一括確認", "MMF銘柄_金額一括")
    Call MMF銘柄_確認ボタン(ws, "MMF_BulkStatus", ws.Range("N2"), "未確認件数", "MMF銘柄_未確認集計")
End Sub

Private Sub MMF銘柄_一括ボタン更新()
    Dim ws As Worksheet, wasProtected As Boolean, changedProtection As Boolean
    On Error GoTo Finish
    Set ws = MMF銘柄_シート(REVIEW_SHEET)
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Range("A1").Value2) <> REVIEW_TITLE Then Exit Sub
    wasProtected = ws.ProtectContents Or ws.ProtectDrawingObjects
    If wasProtected Then
        ws.Unprotect Password:="1234"
        changedProtection = True
    End If
    Call MMF銘柄_一括ボタン配置(ws)
Finish:
    On Error Resume Next
    If changedProtection Then ws.Protect Password:="1234", AllowFiltering:=True
    On Error GoTo 0
End Sub

Private Function MMF銘柄_一括対象表() As Worksheet
    Dim ws As Worksheet, ix As Worksheet
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Function
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
    Set ws = MMF銘柄_シート(REVIEW_SHEET)
    If ws Is Nothing Then Exit Function
    If Not (ActiveSheet Is ws) Then Exit Function
    If CStr(ws.Range("A1").Value2) <> REVIEW_TITLE Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Function
    ' 計算済みデータと取込確認の内容が分岐しないよう再設定を止める。
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then
        MsgBox "既に計算済みです。確認表からの一括変更はできません。", vbExclamation
        Exit Function
    End If
    Set MMF銘柄_一括対象表 = ws
End Function

Public Sub MMF銘柄_口座一括()
    Call MMF銘柄_一括設定("口座")
End Sub

Public Sub MMF銘柄_為替一括()
    Call MMF銘柄_一括設定("為替")
End Sub

Public Sub MMF銘柄_金額一括()
    Call MMF銘柄_一括設定("金額")
End Sub

Private Sub MMF銘柄_一括設定(ByVal mode As String)
    Dim ws As Worksheet, sel As Range, hit As Range, area As Range, cell As Range
    Dim rows As Object, targets As New Collection, k As Variant, v As Variant
    Dim last As Long, r As Long, rr As Long, targetCol As Long, skipped As Long, written As Long
    Dim answer As VbMsgBoxResult, chosen As String, scopeText As String, direction As String
    Dim buy As Double, sell As Double, oldEvents As Boolean, captured As Boolean, msg As String
    If mBusy Then Exit Sub
    On Error GoTo Failed
    Set ws = MMF銘柄_一括対象表()
    If ws Is Nothing Then Exit Sub
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If last < 5 Then Exit Sub
    Set rows = CreateObject("Scripting.Dictionary")
    answer = MsgBox("対象を選択してください。" & vbCrLf & _
                    "はい：選択範囲の表示行のみ" & vbCrLf & _
                    "いいえ：フィルター後の全表示行" & vbCrLf & _
                    "キャンセル：中止" & vbCrLf & _
                    "非表示行・入力済みセルは変更しません。", vbYesNoCancel + vbQuestion + vbDefaultButton3)
    If answer = vbCancel Then Exit Sub
    If answer = vbYes Then
        If TypeName(Selection) <> "Range" Then Exit Sub
        Set sel = Selection
        Set hit = Application.Intersect(sel, ws.Range("A5:W" & last))
        If hit Is Nothing Then Err.Raise vbObjectError + 969, , "明細行を選択してください。"
        For Each area In hit.Areas
            For rr = area.Row To area.Row + area.Rows.Count - 1
                If Not ws.Rows(rr).Hidden Then
                    If Not rows.Exists(CStr(rr)) Then rows.Add CStr(rr), rr
                End If
            Next rr
        Next area
        scopeText = "選択範囲の表示行"
    Else
        For rr = 5 To last
            If Not ws.Rows(rr).Hidden Then rows.Add CStr(rr), rr
        Next rr
        scopeText = "フィルター後の全表示行"
    End If
    If rows.Count = 0 Then
        MsgBox "対象となる表示行がありません。", vbInformation
        Exit Sub
    End If

    Select Case mode
        Case "口座"
            answer = MsgBox("実際の口座を選択してください。" & vbCrLf & _
                            "はい：一般口座／いいえ：特定口座" & vbCrLf & _
                            "原本取込時は特定記載で初期判定します。実際の口座・移管履歴を確認してください。", _
                            vbYesNoCancel + vbQuestion + vbDefaultButton3)
            If answer = vbCancel Then Exit Sub
            If answer = vbYes Then chosen = "一般口座" Else chosen = "特定口座"
            targetCol = 4
        Case "為替"
            v = Application.InputBox("適用区分を入力：TTS / TTB / TTM" & vbCrLf & _
                                     "円貨約定額・指定レート・為替区分の入力済み行は除外します。", _
                                     "為替区分の一括設定", Type:=2)
            If VarType(v) = vbBoolean Then Exit Sub
            chosen = UCase$(Trim$(CStr(v)))
            Select Case chosen
                Case "TTS", "TTB", "TTM"
                Case Else: Err.Raise vbObjectError + 969, , "TTS・TTB・TTMから指定してください。"
            End Select
            answer = MsgBox("売買方向を選択してください。" & vbCrLf & _
                            "はい：買付・再投資のみ／いいえ：売付のみ" & vbCrLf & _
                            "キャンセル：中止", vbYesNoCancel + vbQuestion + vbDefaultButton3)
            If answer = vbCancel Then Exit Sub
            If answer = vbYes Then direction = "買付・再投資" Else direction = "売付"
            targetCol = 12
        Case "金額"
            chosen = "確認済"
            targetCol = 16
        Case Else
            Exit Sub
    End Select

    For Each k In rows.Keys
        r = CLng(rows(k))
        Set cell = ws.Cells(r, targetCol)
        ' 式や既存入力を空欄として扱わない。
        If cell.HasFormula Or Not IsEmpty(cell.Value2) Then GoTo SkipRow
        If cell.Locked Then GoTo SkipRow
        If mode = "為替" Then
            If UCase$(MMF銘柄_文字(ws.Cells(r, 3).Value2)) = "JPY" Then GoTo SkipRow
            If Not IsEmpty(ws.Cells(r, 11).Value2) Or Not IsEmpty(ws.Cells(r, 13).Value2) Then GoTo SkipRow
            buy = MMF銘柄_数値(ws.Cells(r, 7).Value2)
            sell = MMF銘柄_数値(ws.Cells(r, 9).Value2)
            If direction = "買付・再投資" Then
                If buy <= 0 Or sell <> 0 Then GoTo SkipRow
            Else
                If sell <= 0 Or buy <> 0 Then GoTo SkipRow
            End If
        ElseIf mode = "金額" Then
            If MMF銘柄_数値(ws.Cells(r, 10).Value2) <= 0 Then GoTo SkipRow
        End If
        targets.Add cell
        GoTo NextRow
SkipRow:
        skipped = skipped + 1
NextRow:
    Next k

    If targets.Count = 0 Then
        MsgBox "未設定の対象セルはありません（除外 " & skipped & " 行）。", vbInformation
        Exit Sub
    End If
    msg = scopeText & "：" & rows.Count & " 行" & vbCrLf & _
          "設定：" & mode & " = " & chosen & " " & direction & vbCrLf & _
          "変更 " & targets.Count & " 行／除外 " & skipped & " 行"
    If mode = "金額" Then msg = msg & vbCrLf & _
        "対象全件について取得費・譲渡額への手数料等の反映を確認した場合のみ実行してください。"
    If MsgBox(msg & vbCrLf & "実行しますか？", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub

    mBusy = True
    oldEvents = Application.EnableEvents
    captured = True
    Application.EnableEvents = False
    For Each cell In targets
        cell.Value2 = chosen
        written = written + 1
    Next cell
    msg = written & " 行を設定しました。入力済みの値は保持しています。"
Finish:
    On Error Resume Next
    If captured Then Application.EnableEvents = oldEvents
    mBusy = False
    On Error GoTo 0
    If Len(msg) > 0 Then MsgBox msg, vbInformation
    Exit Sub
Failed:
    msg = "一括設定を中止しました：" & Err.Description
    If written > 0 Then
        On Error Resume Next
        For r = 1 To written
            Set cell = targets(r)
            cell.ClearContents
        Next r
        On Error GoTo 0
        msg = msg & vbCrLf & "今回の入力を元の空欄に戻しました。"
    End If
    Resume Finish
End Sub

Public Sub MMF銘柄_未確認集計()
    Dim ws As Worksheet, opening As Worksheet, last As Long, r As Long
    Dim noAccount As Long, noFX As Long, noAmount As Long, noOpening As Long
    Dim acct As String, fxType As String, ccy As String, v As Variant
    On Error GoTo Failed
    Set ws = MMF銘柄_一括対象表()
    If ws Is Nothing Then Exit Sub
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        acct = MMF銘柄_文字(ws.Cells(r, 4).Value2)
        If acct <> "一般口座" And acct <> "特定口座" Then noAccount = noAccount + 1
        ccy = UCase$(MMF銘柄_文字(ws.Cells(r, 3).Value2))
        fxType = MMF銘柄_文字(ws.Cells(r, 12).Value2)
        If MMF銘柄_数値(ws.Cells(r, 11).Value2) = 0 Then
            If ccy = "JPY" Then
                noFX = noFX + 1
            ElseIf MMF銘柄_数値(ws.Cells(r, 13).Value2) = 0 Then
                If fxType <> "TTS" And fxType <> "TTB" And fxType <> "TTM" Then noFX = noFX + 1
            End If
        End If
        If MMF銘柄_文字(ws.Cells(r, 16).Value2) <> "確認済" Then noAmount = noAmount + 1
    Next r
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    If Not opening Is Nothing Then
        For r = 5 To opening.Cells(opening.Rows.Count, "A").End(xlUp).Row
            If Application.CountA(opening.Range("E" & r & ":G" & r)) <> 3 Or _
               MMF銘柄_文字(opening.Cells(r, 8).Value2) <> "確認済" Then noOpening = noOpening + 1
        Next r
    End If
    MsgBox "全明細（非表示行を含む）：" & Application.Max(0, last - 4) & " 件" & vbCrLf & _
           "口座未確認：" & noAccount & " 件" & vbCrLf & _
           "円貨額・換算条件未設定：" & noFX & " 件" & vbCrLf & _
           "金額未確認：" & noAmount & " 件" & vbCrLf & _
           "期首残高未確認：" & noOpening & " 口座" & vbCrLf & _
           "※未確認件数は入力状況の目安です。確定時の数値・残高検証は別途実行します。", vbInformation
    Exit Sub
Failed:
    MsgBox "未確認件数を集計できません：" & Err.Description, vbExclamation
End Sub

' 全銘柄の口座別期末候補を新規シートへ出す。既存台帳・期首確認欄は上書きしない。
Public Sub MMF銘柄_繰越候補()
    Dim ix As Worksheet, ws As Worksheet, out As Worksheet
    Dim inputYear As Variant, yearNo As Long, closingDay As Double, lastDate As Double
    Dim r As Long, c As Long, n As Long, last As Long, i As Long
    Dim code As String, label As String, ccy As String, acct As String, sheetName As String
    Dim state As Variant, rows As New Collection, item As Variant, data() As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, message As String
    If mBusy Then Exit Sub
    On Error GoTo Failed
    Call MMF移管_通常処理停止
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 969, , "銘柄一覧がありません。"
    last = ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
    If last < FIRST_INDEX Or last >= FIRST_INDEX + MAX_SECURITIES Then Err.Raise vbObjectError + 969, , "確定済み銘柄一覧を確認してください。"
    inputYear = Application.InputBox("繰越先の西暦を入力してください（前年12月31日時点の候補を作成）", Type:=1)
    If VarType(inputYear) = vbBoolean Then Exit Sub
    If CDbl(inputYear) < 1902# Or CDbl(inputYear) > 9999# Or CDbl(inputYear) <> Fix(CDbl(inputYear)) Then _
        Err.Raise vbObjectError + 969, , "西暦年を確認してください。"
    yearNo = CLng(inputYear)
    closingDay = CDbl(DateSerial(yearNo - 1, 12, 31))
    sheetName = "繰越候補_" & CStr(yearNo)
    If Not MMF銘柄_シート(sheetName) Is Nothing Then Err.Raise vbObjectError + 969, , "同年の候補シートが既にあります。自動上書きしません。"
    mBusy = True
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    captured = True
    Application.EnableEvents = False
    ' 全口座を先に検証し、一部の銘柄だけの出力を防止する。
    For r = FIRST_INDEX To last
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        label = MMF銘柄_文字(ix.Cells(r, 2).Value2)
        ccy = MMF銘柄_文字(ix.Cells(r, 3).Value2)
        If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 969, , "銘柄一覧の情報が不足しています。"
        For c = 4 To 5
            acct = IIf(c = 4, "一般口座", "特定口座")
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            If ws Is Nothing Then Err.Raise vbObjectError + 969, , "口座シートが不足しています。"
            If MMF銘柄_登録行(ws) <> r Or MMF銘柄_口座種別(ws) <> acct Then Err.Raise vbObjectError + 969, , "銘柄・口座の関連付けが不整合です。"
            If MMF銘柄_文字(ws.Range("B3").Value2) <> label Or MMF銘柄_文字(ws.Range("F3").Value2) <> ccy Then Err.Raise vbObjectError + 969, , "銘柄名・通貨が一致しません。"
            state = MMF繰越_口座残高(ws, closingDay, lastDate)
            item = Array("'" & code, "'" & label, ccy, acct, state(0), state(1), state(2), Empty, closingDay, Empty, "未確認・候補")
            If lastDate > 0# Then item(9) = lastDate
            rows.Add item
        Next c
    Next r
    Set out = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    out.Name = sheetName
    out.Range("A1").Value2 = "翌年繰越候補（未反映・申告資料不可）"
    out.Range("A2").Value2 = "前年末までの資料収録・口座別残高・簿価を確認してください。作成時点の静的候補です。"
    out.Range("A3").Value2 = "期首確認欄へは自動転記しません。台帳を変更した場合は候補を再作成してください。"
    out.Range("A4:K4").Value = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "期首数量候補", "期首外貨簿価候補", "期首円貨簿価候補", "履歴・簿価確認", "基準日", "最終取引日", "状態")
    ReDim data(1 To rows.Count, 1 To 11)
    For n = 1 To rows.Count
        item = rows(n)
        For i = 1 To 11
            data(n, i) = item(i - 1)
        Next i
    Next n
    out.Range("A5").Resize(rows.Count, 11).Value2 = data
    out.Range("I5:J" & 4 + rows.Count).NumberFormat = "yyyy/mm/dd"
    out.Columns("A").ColumnWidth = 22: out.Columns("B").ColumnWidth = 48
    out.Columns("C:K").ColumnWidth = 19
    out.Range("A4:K4").Interior.Color = RGB(31, 70, 95)
    out.Range("A4:K4").Font.Color = vbWhite
    out.Range("A4:K" & 4 + rows.Count).AutoFilter
    out.Protect Password:="1234", AllowFiltering:=True
    out.Activate
    GoTo Finish
Failed:
    message = Err.Description
    On Error Resume Next
    If Not out Is Nothing Then
        Application.DisplayAlerts = False
        out.Delete
    End If
Finish:
    On Error Resume Next
    If captured Then
        Application.EnableEvents = oldEvents
        Application.DisplayAlerts = oldAlerts
    End If
    mBusy = False
    On Error GoTo 0
    If message <> "" Then MsgBox "翌年繰越候補の作成を中止しました：" & message, vbExclamation
End Sub

' 既存の取込確認ブックにもボタンを追加する。
Private Sub MMF銘柄_繰越ボタン更新()
    Dim ws As Worksheet, restoreProtection As Boolean
    On Error GoTo Finish
    Set ws = MMF銘柄_シート(OPENING_SHEET)
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Range("A1").Value2) <> OPENING_TITLE Then Exit Sub
    If ws.ProtectContents Or ws.ProtectDrawingObjects Then
        ws.Unprotect Password:="1234"
        restoreProtection = True
    End If
    Call MMF銘柄_確認ボタン(ws, "MMF_CarryLoad", ws.Range("E2:G2"), "前年簿価を読込", "MMF銘柄_繰越読込")
Finish:
    On Error Resume Next
    If restoreProtection Then ws.Protect Password:="1234"
    On Error GoTo 0
End Sub

' 単一年の新規取込確認に限り、前年度の保存済み繰越候補をE:Gへ仮転記する。
' H確認済は設定しない。新規ゼロ・前年末ゼロ以外の集合不一致は自動推測しない。
Public Sub MMF銘柄_繰越読込()
    Dim ws As Worksheet, review As Worksheet, ix As Worksheet, src As Worksheet
    Dim priorBook As Workbook, file As Variant, headers As Variant
    Dim sourceView As ProtectedViewWindow
    Dim records As Object, totals As Object, used As Object, targetCodes As Object
    Dim entry As Variant, other As Variant, k As Variant
    Dim r As Long, c As Long, last As Long, srcLast As Long, yearNo As Long
    Dim newCount As Long, retiredCount As Long
    Dim dayNo As Double, closingDay As Double, qty As Double, fx As Double, yen As Double, refQty As Double
    Dim code As String, label As String, ccy As String, acct As String, key As String
    Dim oldEvents As Boolean, oldSecurity As Long, captured As Boolean, unprotected As Boolean
    Dim started As Boolean, committed As Boolean, msg As String, staged() As Variant
    If mBusy Then Exit Sub
    On Error GoTo Failed
    Dim scopeCheck As Worksheet, chosenDay As Double
    Set scopeCheck = MMF銘柄_シート("原本取込範囲")
    If Not scopeCheck Is Nothing Then
        If CStr(scopeCheck.Range("M1").Value2) = "選択開始日" Then
            chosenDay = MMF銘柄_差分日(scopeCheck.Range("M2").Value2)
            If Month(CDate(chosenDay)) <> 1 Or Day(CDate(chosenDay)) <> 1 Then Err.Raise vbObjectError + 970, , "前年簿価の繰越は1月1日開始の対象期間のみ対応します。"
        End If
    End If
    Set ix = MMF銘柄_一覧取得()
    Set ws = MMF銘柄_シート(OPENING_SHEET)
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    If ix Is Nothing Or ws Is Nothing Or review Is Nothing Then Err.Raise vbObjectError + 970, , "先に翌年分の原本台帳を取り込んでください。"
    If ThisWorkbook.Date1904 Then Err.Raise vbObjectError + 970, , "1904日付方式は未対応です。"
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then Err.Raise vbObjectError + 970, , "計算済みブックには転記しません。"
    If CStr(ws.Range("A1").Value2) <> OPENING_TITLE Or CStr(review.Range("A1").Value2) <> REVIEW_TITLE Then Err.Raise vbObjectError + 970, , "確認シートの形式が異なります。"
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If last < 6 Or last > 4 + 2 * MAX_SECURITIES Or (last - 4) Mod 2 <> 0 Then Err.Raise vbObjectError + 970, , "期首確認の行数が不正です。"
    If Application.CountA(ws.Range("E5:H" & last)) <> 0 Then Err.Raise vbObjectError + 970, , "期首入力済みのため上書きしません。"
    srcLast = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    If srcLast < 4 Or srcLast > 100004 Then Err.Raise vbObjectError + 970, , "取込明細が上限超過です。"
    For r = 5 To srcLast
        dayNo = MMF銘柄_数値(review.Cells(r, 5).Value2)
        If dayNo < 61# Or dayNo > 2958465# Or dayNo <> Fix(dayNo) Then Err.Raise vbObjectError + 970, , "明細の日付が不正です。"
        If yearNo = 0 Then yearNo = Year(CDate(dayNo))
        If Year(CDate(dayNo)) <> yearNo Then Err.Raise vbObjectError + 970, , "繰越先は単一年の明細に限ります。"
    Next r
    For r = 5 To last
        dayNo = MMF銘柄_無取引日(ws.Cells(r, 10).Value2)
        If dayNo > 0# Then
            If yearNo = 0 Then yearNo = Year(CDate(dayNo))
            If Year(CDate(dayNo)) <> yearNo Then Err.Raise vbObjectError + 970, , "無取引銘柄の基準年が翌年明細と異なります。"
        End If
    Next r
    If yearNo < 1902 Then Err.Raise vbObjectError + 970, , "対象年が不正です。"
    closingDay = CDbl(DateSerial(yearNo - 1, 12, 31))
    file = Application.GetOpenFilename("Excel ブック (*.xlsm;*.xlsx),*.xlsm;*.xlsx", , "前年の繰越候補を保存したブックを選択")
    If VarType(file) = vbBoolean Then Exit Sub
    mBusy = True
    oldEvents = Application.EnableEvents: oldSecurity = Application.AutomationSecurity
    captured = True
    Application.EnableEvents = False: Application.AutomationSecurity = 3
    Set sourceView = MMF原本_保護ビューで開く(CStr(file))
    Set priorBook = sourceView.Workbook
    If priorBook.Date1904 Then Err.Raise vbObjectError + 970, , "前年ブックの日付方式が異なります。"
    Set src = priorBook.Worksheets("繰越候補_" & CStr(yearNo))
    If CStr(src.Range("A1").Value2) <> "翌年繰越候補（未反映・申告資料不可）" Then Err.Raise vbObjectError + 970, , "繰越候補の形式が異なります。"
    headers = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "期首数量候補", "期首外貨簿価候補", "期首円貨簿価候補", "履歴・簿価確認", "基準日", "最終取引日", "状態")
    For c = 1 To 11
        If MMF銘柄_文字(src.Cells(4, c).Value2) <> CStr(headers(c - 1)) Then Err.Raise vbObjectError + 970, , "繰越候補の列構成が異なります。"
    Next c
    srcLast = src.Cells(src.Rows.Count, "A").End(xlUp).Row
    If srcLast < 6 Or srcLast > 4 + 2 * MAX_SECURITIES Or (srcLast - 4) Mod 2 <> 0 Then Err.Raise vbObjectError + 970, , "前年の銘柄口座行数が不正です。"
    Set records = CreateObject("Scripting.Dictionary")
    Set totals = CreateObject("Scripting.Dictionary")
    Set used = CreateObject("Scripting.Dictionary")
    Set targetCodes = CreateObject("Scripting.Dictionary")
    For r = 5 To srcLast
        For c = 1 To 11
            If src.Cells(r, c).HasFormula Then Err.Raise vbObjectError + 970, , "数式を含む繰越候補は読み込みません。"
        Next c
        code = MMF銘柄_文字(src.Cells(r, 1).Value2)
        label = MMF銘柄_文字(src.Cells(r, 2).Value2)
        ccy = MMF銘柄_文字(src.Cells(r, 3).Value2)
        acct = MMF銘柄_文字(src.Cells(r, 4).Value2)
        If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 970, , "前年の銘柄情報が不正です。"
        If acct <> "一般口座" And acct <> "特定口座" Then Err.Raise vbObjectError + 970, , "前年の口座区分が不正です。"
        key = code & Chr$(30) & acct
        If records.Exists(key) Then Err.Raise vbObjectError + 970, , "前年の銘柄・口座が重複しています。"
        If MMF銘柄_数値(src.Cells(r, 9).Value2) <> closingDay Then Err.Raise vbObjectError + 970, , "前年末基準日が一致しません。"
        If MMF銘柄_文字(src.Cells(r, 10).Value2) <> "" Then
            dayNo = MMF銘柄_数値(src.Cells(r, 10).Value2)
            If dayNo < 61# Or dayNo > closingDay Or dayNo <> Fix(dayNo) Then Err.Raise vbObjectError + 970, , "前年の最終取引日が不正です。"
        End If
        For c = 5 To 7
            If MMF銘柄_文字(src.Cells(r, c).Value2) = "" Then Err.Raise vbObjectError + 970, , "前年簿価に空欄があります。"
        Next c
        qty = MMF銘柄_数値(src.Cells(r, 5).Value2)
        fx = MMF銘柄_数値(src.Cells(r, 6).Value2)
        yen = MMF銘柄_数値(src.Cells(r, 7).Value2)
        If qty = 0# And (fx <> 0# Or yen <> 0#) Then Err.Raise vbObjectError + 970, , "数量ゼロと簿価が不整合です。"
        If qty > 0# And (fx <= 0# Or yen <= 0#) Then Err.Raise vbObjectError + 970, , "非ゼロ数量と簿価が不整合です。"
        If ccy = "JPY" And fx <> yen Then Err.Raise vbObjectError + 970, , "円建て簿価が不一致です。"
        records.Add key, Array(label, ccy, qty, fx, yen)
        If Not totals.Exists(code) Then totals.Add code, 0#
        totals(code) = CDbl(totals(code)) + qty
    Next r
    ' 前年側に両口座が存在することと銘柄メタデータの一致を確認。
    For Each k In totals.Keys
        code = CStr(k)
        If Not records.Exists(code & Chr$(30) & "一般口座") Or Not records.Exists(code & Chr$(30) & "特定口座") Then _
            Err.Raise vbObjectError + 970, , "前年の両口座が揃っていません。"
        entry = records(code & Chr$(30) & "一般口座")
        other = records(code & Chr$(30) & "特定口座")
        If entry(0) <> other(0) Or entry(1) <> other(1) Then Err.Raise vbObjectError + 970, , "前年の両口座で銘柄名・通貨が不一致です。"
    Next k
    ReDim staged(1 To last - 4, 1 To 3)
    For r = 5 To last
        code = MMF銘柄_文字(ws.Cells(r, 1).Value2)
        acct = MMF銘柄_文字(ws.Cells(r, 4).Value2)
        label = MMF銘柄_文字(ws.Cells(r, 2).Value2)
        ccy = MMF銘柄_文字(ws.Cells(r, 3).Value2)
        If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 970, , "翌年の銘柄情報が不正です。"
        If acct <> "一般口座" And acct <> "特定口座" Then Err.Raise vbObjectError + 970, , "翌年の口座区分が不正です。"
        key = code & Chr$(30) & acct
        If used.Exists(key) Then Err.Raise vbObjectError + 970, , "翌年の銘柄・口座が重複しています。"
        used.Add key, True
        If MMF銘柄_文字(ws.Cells(r, 9).Value2) = "" Then Err.Raise vbObjectError + 970, , "翌年原本期首数量がありません。"
        refQty = MMF銘柄_数値(ws.Cells(r, 9).Value2)
        If Not targetCodes.Exists(code) Then
            targetCodes.Add code, Array(label, ccy, refQty)
            If Not totals.Exists(code) Then newCount = newCount + 1
        Else
            other = targetCodes(code)
            If other(0) <> label Or other(1) <> ccy Or other(2) <> refQty Then Err.Raise vbObjectError + 970, , "翌年の両口座で銘柄情報が不一致です。"
        End If
        If totals.Exists(code) Then
            If Not records.Exists(key) Then Err.Raise vbObjectError + 970, , "前年の対応口座がありません。"
            entry = records(key)
            If label <> entry(0) Or ccy <> entry(1) Then Err.Raise vbObjectError + 970, , "銘柄名または通貨が一致しません。"
            If Abs(CDbl(totals(code)) - refQty) > 0.000001 Then Err.Raise vbObjectError + 970, , "前年末数量と翌年原本期首数量が一致しません。"
        Else
            ' 新規銘柄は原本期首数量が厳密にゼロの場合のみゼロ候補。
            If refQty <> 0# Then Err.Raise vbObjectError + 970, , "前年にない銘柄の期首数量がゼロではありません。手動確認が必要です。"
            entry = Array(label, ccy, 0#, 0#, 0#)
        End If
        For c = 1 To 3
            staged(r - 4, c) = entry(c + 1)
        Next c
    Next r
    For Each k In targetCodes.Keys
        code = CStr(k)
        If Not used.Exists(code & Chr$(30) & "一般口座") Or Not used.Exists(code & Chr$(30) & "特定口座") Then _
            Err.Raise vbObjectError + 970, , "翌年の両口座が揃っていません。"
    Next k
    For Each k In totals.Keys
        code = CStr(k)
        If Not targetCodes.Exists(code) Then
            ' 前年残高が非ゼロの無取引銘柄を落とさない。自動追加機能は別工程。
            If CDbl(totals(code)) <> 0# Then Err.Raise vbObjectError + 970, , "前年保有銘柄が翌年台帳にありません：" & code & "。無取引銘柄の残高確認が必要です。"
            retiredCount = retiredCount + 1
        End If
    Next k
    Set src = Nothing: Set priorBook = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    If MsgBox("前年の候補は最新の台帳から再作成したものですか？" & vbCrLf & _
              "新規ゼロ候補：" & newCount & "銘柄／前年末ゼロ・翌年未掲載：" & retiredCount & "銘柄" & vbCrLf & _
              "照合済みの数量・簿価だけを仮入力します。履歴と簿価の確認は別途必要です。", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then GoTo Finish
    If ws.ProtectContents Or ws.ProtectDrawingObjects Then
        ws.Unprotect Password:="1234"
        unprotected = True
    End If
    started = True
    ws.Range("E5:G" & last).Value2 = staged
    committed = True
    msg = "前年候補から期首数量・簿価を仮入力しました。H列は未確認のままです。"
    GoTo Finish
Failed:
    msg = "前年簿価の読込を中止しました：" & Err.Description
Finish:
    On Error Resume Next
    If started And Not committed Then ws.Range("E5:G" & last).ClearContents
    If unprotected Then ws.Protect Password:="1234"
    If Not sourceView Is Nothing Then sourceView.Close
    If captured Then
        Application.AutomationSecurity = oldSecurity
        Application.EnableEvents = oldEvents
    End If
    mBusy = False
    On Error GoTo 0
    If msg <> "" Then MsgBox msg, vbInformation
End Sub

Private Function MMF銘柄_無取引日(ByVal v As Variant) As Double
    Dim d As Double
    If MMF銘柄_文字(v) = "" Then Exit Function
    d = MMF銘柄_数値(v)
    If d < 61# Or d > 2958465# Or d <> Fix(d) Then Err.Raise vbObjectError + 971, , "無取引原本基準日が不正です。"
    MMF銘柄_無取引日 = d
End Function

' 空の銘柄別明細を受け入れるのは、単一年・原本残高一定・明示的な増減ゼロの場合だけ。
Private Function MMF銘柄_無取引原本残高(ByVal balance As Worksheet, ByVal sheetName As String, _
                                     ByVal ccy As String, ByRef closingDay As Double) As Double
    Dim r As Long, col As Long, last As Long, hits As Long, dayNo As Double, qty As Double, baseQty As Double
    closingDay = 0#
    last = balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
    For r = 6 To last
        If MMF銘柄_文字(balance.Cells(r, 2).Value2) = sheetName And MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then
            dayNo = MMF銘柄_無取引日(balance.Cells(r, 1).Value2)
            If dayNo <= closingDay Then GoTo Invalid
            If hits > 0 Then
                If Year(CDate(dayNo)) <> Year(CDate(closingDay)) Then GoTo Invalid
            End If
            For col = 4 To 9
                If MMF銘柄_文字(balance.Cells(r, col).Value2) = "" Then GoTo Invalid
            Next col
            qty = MMF銘柄_数値(balance.Cells(r, 4).Value2)
            If MMF銘柄_数値(balance.Cells(r, 5).Value2) <> qty Then GoTo Invalid
            For col = 6 To 9
                If MMF銘柄_数値(balance.Cells(r, col).Value2) <> 0# Then GoTo Invalid
            Next col
            If MMF銘柄_文字(balance.Cells(r, 11).Value2) = "" Or MMF銘柄_文字(balance.Cells(r, 12).Value2) = "" Then GoTo Invalid
            If hits = 0 Then baseQty = qty
            If qty <> baseQty Then GoTo Invalid
            hits = hits + 1
            closingDay = dayNo
        End If
    Next r
    If hits = 0 Then GoTo Invalid
    MMF銘柄_無取引原本残高 = baseQty
    Exit Function
Invalid:
    Err.Raise vbObjectError + 971, , "無取引銘柄の原本残高・増減ゼロ・基準日・出典を確認できません：" & sheetName
End Function

' 無取引銘柄のまとめ日付を現在日ではなく原本の最終基準日に固定する。
Public Function MMF銘柄_無取引基準日(ByVal context As Worksheet) As Double
    Dim ix As Worksheet, opening As Worksheet, r As Long, i As Long, hits As Long, d As Double, code As String
    r = MMF銘柄_登録行(context)
    If r = 0 Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    If opening Is Nothing Then Exit Function
    code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
    For i = 5 To opening.Cells(opening.Rows.Count, "A").End(xlUp).Row
        If MMF銘柄_文字(opening.Cells(i, 1).Value2) = code Then
            d = MMF銘柄_無取引日(opening.Cells(i, 10).Value2)
            If hits > 0 And d <> MMF銘柄_無取引基準日 Then Err.Raise vbObjectError + 971, , "無取引基準日が口座間で一致しません。"
            MMF銘柄_無取引基準日 = d
            hits = hits + 1
        End If
    Next i
    If MMF銘柄_無取引基準日 > 0# And hits <> 2 Then Err.Raise vbObjectError + 971, , "無取引銘柄の両口座が揃っていません。"
End Function

' 原本の取込時に保存した変更不可欄だけを比較する。口座・円貨補正等は別途確認。
Private Function MMF銘柄_差分署名(ByVal fields As Variant) As String
    Dim i As Long, valueText As String, result As String
    For i = LBound(fields) To UBound(fields)
        valueText = MMF銘柄_文字(fields(i))
        result = result & CStr(Len(valueText)) & ":" & valueText
    Next i
    MMF銘柄_差分署名 = result
End Function

Private Function MMF銘柄_差分日(ByVal v As Variant) As Double
    Dim d As Double
    d = MMF銘柄_数値(v)
    If d < 61# Or d > 2958465# Or d <> Fix(d) Then Err.Raise vbObjectError + 972, , "差分候補の約定日が不正です。"
    MMF銘柄_差分日 = d
End Function

Private Sub MMF銘柄_差分加算(ByVal counts As Object, ByVal key As String)
    If Not counts.Exists(key) Then counts.Add key, 0&
    counts(key) = CLng(counts(key)) + 1
End Sub

' 同じ署名の件数を消費して比較する。1件一致を根拠に全重複を除外しない。
Private Function MMF銘柄_差分分類(ByVal oldCounts As Object, ByVal seen As Object, _
                                ByVal newCounts As Object, ByVal key As String, _
                                ByVal dayNo As Double, ByVal cutoff As Double) As String
    MMF銘柄_差分加算 seen, key
    If oldCounts.Exists(key) Then
        If CLng(seen(key)) <= CLng(oldCounts(key)) Then
            MMF銘柄_差分分類 = "取込確認表一致候補"
            Exit Function
        End If
    End If
    If dayNo <= cutoff Then
        MMF銘柄_差分分類 = "過去日付・要確認"
    ElseIf CLng(newCounts(key)) > 1 Then
        MMF銘柄_差分分類 = "同内容複数・要確認"
    Else
        MMF銘柄_差分分類 = "追加候補・未確認"
    End If
End Function

' 原本比較のプレビューのみ。既存計算、確認表、出典、元ファイルを変更しない。
Public Sub MMF銘柄_追加取込案内()
    Dim choice As VbMsgBoxResult
    Dim ix As Worksheet, pending As Worksheet
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) = 0 Then
        MsgBox "先に取引台帳を取り込み、開始残高から計算してください。", vbInformation
        Exit Sub
    End If
    Set pending = MMF銘柄_シート("差分取込候補")
    If Not pending Is Nothing Then
        pending.Activate
        Exit Sub
    End If
    choice = MsgBox("追加する台帳の期間を選択してください。" & vbCrLf & _
                    "はい：翌年1月からの台帳" & vbCrLf & _
                    "いいえ：既存最終年1月からの更新台帳", vbYesNoCancel + vbQuestion + vbDefaultButton3)
    If choice = vbYes Then
        Call MMF銘柄_翌年差分候補
    ElseIf choice = vbNo Then
        Call MMF銘柄_年内差分候補
    End If
End Sub

Public Sub MMF銘柄_翌年差分候補()
    Dim msg As String
    If mBusy Or mNextYearPreview Then Exit Sub
    If MsgBox("前年12月31日までの全取引・口座別簿価を確認済みで、翌年1月1日からの原本を使用しますか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    On Error GoTo Failed
    mNextYearPreview = True
    Call MMF銘柄_差分候補
Finish:
    mNextYearPreview = False
    If msg <> "" Then MsgBox msg, vbExclamation
    Exit Sub
Failed:
    msg = Err.Description
    Resume Finish
End Sub

Public Sub MMF銘柄_年内差分候補()
    Dim msg As String
    If mBusy Or mNextYearPreview Or mCurrentYearPreview Then Exit Sub
    If MsgBox("既存最終取引年の1月1日からの全明細を含む更新原本ですか？前年末までの全取引・口座別簿価も確認済みですか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    On Error GoTo Failed
    mCurrentYearPreview = True
    Call MMF銘柄_差分候補
Finish:
    mCurrentYearPreview = False
    If msg <> "" Then MsgBox msg, vbExclamation
    Exit Sub
Failed:
    msg = Err.Description
    Resume Finish
End Sub

' Only normalize separators/spacing, never substantive security name text.
Private Function MMF銘柄_名称整形(ByVal label As String) As String
    MMF銘柄_名称整形 = Replace(Replace(Replace(Trim$(label), "｜", ""), "　", ""), " ", "")
End Function

Private Function MMF銘柄_既存銘柄照合行(ByVal ix As Worksheet, ByVal code As String, ByVal label As String, ByVal ccy As String) As Long
    Dim r As Long
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        If MMF銘柄_文字(ix.Cells(r, 1).Value2) = code Then
            If MMF銘柄_文字(ix.Cells(r, 3).Value2) <> ccy Or _
               MMF銘柄_名称整形(MMF銘柄_文字(ix.Cells(r, 2).Value2)) <> MMF銘柄_名称整形(label) Then _
                Err.Raise vbObjectError + 972, , "同一銘柄コードの名称・通貨が不一致：" & code
            MMF銘柄_既存銘柄照合行 = r
            Exit Function
        End If
    Next r
End Function

Public Sub MMF銘柄_差分候補()
    Dim ix As Worksheet, review As Worksheet, raw As Worksheet, balance As Worksheet, out As Worksheet
    Dim source As Workbook, file As Variant, a As Variant, meta As Variant
    Dim sourceView As ProtectedViewWindow
    Dim oldCounts As Object, newCounts As Object, seen As Object, snapshots As Object, rows As New Collection
    Dim headers As Variant, balanceHeaders As Variant, oldHeaders As Variant, item As Variant, data() As Variant, evidence() As Variant
    Dim closingDay As Double, snapshot As Variant, scopeYear As Long, excluded As Long
    Dim newEvidence As Object, identityState As String, newCount As Long
    Dim accountLayout As Boolean, genStart As Double, specStart As Double, regRow As Long
    Dim genEnd As Double, specEnd As Double, genDay As Double, specDay As Double
    Dim accountEvidence As Object, accountRecord As Variant
    Dim gen As Worksheet, spec As Worksheet
    Dim r As Long, c As Long, n As Long, last As Long, lastOld As Long, lastRaw As Long, countMissing As Long
    Dim code As String, ccy As String, label As String, kind As String, key As String, k As Variant
    Dim dayNo As Double, cutoff As Double, buy As Double, sell As Double, expected As Double, prior As Double, fx As Double
    Dim oldEvents As Boolean, oldAlerts As Boolean, oldSecurity As Long, captured As Boolean, msg As String
    If mBusy Then Exit Sub
    On Error GoTo Failed
    Call MMF銘柄_限定取込差分停止
    Call MMF移管_通常処理停止
    Set ix = MMF銘柄_一覧取得()
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    If ix Is Nothing Or review Is Nothing Then Err.Raise vbObjectError + 972, , "原本取込済みの計算ブックが必要です。"
    If ThisWorkbook.Date1904 Or ThisWorkbook.ProtectStructure Then Err.Raise vbObjectError + 972, , "1904日付方式・構成保護は未対応です。"
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) = 0 Then Err.Raise vbObjectError + 972, , "先に既存取引の確認済計算を行ってください。"
    If CStr(review.Range("A1").Value2) <> REVIEW_TITLE Or Not review.ProtectContents Then Err.Raise vbObjectError + 972, , "原本取込確認表の保護・形式を確認してください。"
    If Not MMF銘柄_シート("差分取込候補") Is Nothing Then Err.Raise vbObjectError + 972, , "既存の差分候補を自動上書きしません。"
    oldHeaders = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "為替区分", "指定レート", "備考", "期首ゼロ確認", "金額確認", "元シート", "原本行", "出典PDF", "PDF頁", "口座参考", "受渡日", "原本金額欄")
    For c = 1 To 23
        If MMF銘柄_文字(review.Cells(4, c).Value2) <> CStr(oldHeaders(c - 1)) Then Err.Raise vbObjectError + 972, , "既存確認表の見出しが不一致です。"
    Next c
    lastOld = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    If lastOld < 5 Or lastOld > 100004 Then Err.Raise vbObjectError + 972, , "既存の照合可能な取引がありません。"
    Set oldCounts = CreateObject("Scripting.Dictionary")
    Set newCounts = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    Set snapshots = CreateObject("Scripting.Dictionary")
    Set newEvidence = CreateObject("Scripting.Dictionary")
    Set accountEvidence = CreateObject("Scripting.Dictionary")
    For r = 5 To lastOld
        dayNo = MMF銘柄_差分日(review.Cells(r, 5).Value2)
        cutoff = Application.Max(cutoff, dayNo)
        key = MMF銘柄_差分署名(Array(review.Cells(r, 1).Value2, review.Cells(r, 2).Value2, review.Cells(r, 3).Value2, dayNo, review.Cells(r, 6).Value2, _
            MMF銘柄_数値(review.Cells(r, 7).Value2), MMF銘柄_数値(review.Cells(r, 8).Value2), MMF銘柄_数値(review.Cells(r, 9).Value2), _
            MMF銘柄_数値(review.Cells(r, 10).Value2), review.Cells(r, 19).Value2, review.Cells(r, 20).Value2, review.Cells(r, 22).Value2, review.Cells(r, 23).Value2))
        MMF銘柄_差分加算 oldCounts, key
    Next r
    If mNextYearPreview Then
        If MMF銘柄_差分既存照合() <> lastOld - 4 Then Err.Raise vbObjectError + 987, , "既存履歴の照合件数が不一致です。"
        scopeYear = Year(CDate(cutoff)) + 1
        If scopeYear > 9999 Then Err.Raise vbObjectError + 987, , "翌年を指定できません。"
    ElseIf mCurrentYearPreview Then
        If MMF銘柄_差分既存照合() <> lastOld - 4 Then Err.Raise vbObjectError + 987, , "既存履歴の照合件数が不一致です。"
        scopeYear = Year(CDate(cutoff))
        excluded = MMF銘柄_年以前件数(review, scopeYear)
    End If
    If mSmokeMode Then
        If mSmokeSource = "" Then Err.Raise vbObjectError + 986, , "合成原本の指定がありません。"
        file = mSmokeSource
    Else
        file = Application.GetOpenFilename("Excel ブック (*.xlsm;*.xlsx),*.xlsm;*.xlsx", , "追加・更新後の有価証券取引台帳を選択")
    End If
    If VarType(file) = vbBoolean Then Exit Sub
    mBusy = True
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: oldSecurity = Application.AutomationSecurity
    captured = True
    Application.EnableEvents = False: Application.AutomationSecurity = 3
    Set sourceView = MMF原本_保護ビューで開く(CStr(file))
    Set source = sourceView.Workbook
    If source.Date1904 Then Err.Raise vbObjectError + 972, , "原本の日付方式が異なります。"
    headers = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    balanceHeaders = Array("基準日", "銘柄", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    Set balance = source.Worksheets("残高照合")
    If MMF銘柄_全銘柄残高形式(balance) Then Err.Raise vbObjectError + 972, , "全銘柄形式の追加取込は未対応です。既存台帳を変更しません。"
    accountLayout = MMF銘柄_口座別残高形式(balance)
    If accountLayout Then
        If scopeYear = 0 Then Err.Raise vbObjectError + 972, , "口座別の原本は翌年分または同一年の更新原本として取り込んでください。"
        Call MMF銘柄_口座別残高検証(balance)
    Else
        If Not MMF銘柄_原本見出し(balance, balanceHeaders) Then Err.Raise vbObjectError + 972, , "残高照合の列構成が異なります。"
        Call MMF銘柄_値入力を確認(balance.Range("A5:L" & balance.Cells(balance.Rows.Count, "A").End(xlUp).Row))
    End If
    For Each raw In source.Worksheets
        Select Case raw.Name
            Case "取引一覧（統合）", "分配金（参考）", "残高照合", "資料収録状況", "原本検証", "集計・注記"
                ' 集計・参考シートを重複取込しない。
            Case Else
                If Not raw.Name Like "今回追加（*）" Then
                    If MMF銘柄_原本見出し(raw, headers) Then
                        meta = Split(MMF銘柄_文字(raw.Range("A2").Value2), "｜")
                        If UBound(meta) < 2 Then Err.Raise vbObjectError + 972, , "銘柄情報が不足しています。"
                        ccy = UCase$(Trim$(CStr(meta(1))))
                        label = MMF銘柄_文字(raw.Range("A1").Value2)
                        If label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 972, , "銘柄名・通貨が不正です。"
                        code = raw.Name & "|" & ccy
                        regRow = 0
                        If accountLayout Then
                            regRow = MMF銘柄_既存銘柄照合行(ix, code, label, ccy)
                            If regRow > 0 Then label = MMF銘柄_文字(ix.Cells(regRow, 2).Value2)
                        End If
                        a = Empty
                        lastRaw = 5
                        For c = 1 To 12
                            lastRaw = Application.Max(lastRaw, raw.Cells(raw.Rows.Count, c).End(xlUp).Row)
                        Next c
                        If lastRaw - 5 > 2 * MAX_TRADES Then Err.Raise vbObjectError + 972, , "原本明細が上限超過です。"
                        Call MMF銘柄_値入力を確認(raw.Range("A1:L" & lastRaw))
                        If lastRaw > 5 Then
                            a = raw.Range("A6:L" & lastRaw).Value2
                            prior = 0#
                            For r = 1 To UBound(a, 1)
                                dayNo = MMF銘柄_差分日(a(r, 1))
                                If scopeYear > 0 Then
                                    If Year(CDate(dayNo)) <> scopeYear Then Err.Raise vbObjectError + 987, , "翌年以外の取引が混在しています。"
                                End If
                                If dayNo < prior Then Err.Raise vbObjectError + 972, , "原本明細が日付逆順です。"
                                prior = dayNo
                                kind = MMF銘柄_文字(a(r, 2))
                                buy = MMF銘柄_数値(a(r, 3)): sell = MMF銘柄_数値(a(r, 5))
                                fx = MMF銘柄_数値(a(r, 6))
                                Select Case kind
                                    Case "買", "買付", "再投資", "累投"
                                        If buy <= 0# Or sell <> 0# Then Err.Raise vbObjectError + 972, , "買付数量が不整合です。"
                                    Case "売", "売付", "売却"
                                        If sell <= 0# Or buy <> 0# Then Err.Raise vbObjectError + 972, , "売付数量が不整合です。"
                                    Case Else
                                        Err.Raise vbObjectError + 972, , "特殊取引は差分対象外です。"
                                End Select
                                If fx <= 0# Then Err.Raise vbObjectError + 972, , "外貨約定額が不足しています。"
                                If MMF銘柄_文字(a(r, 11)) = "" Or MMF銘柄_文字(a(r, 12)) = "" Then Err.Raise vbObjectError + 972, , "出典PDF・頁が不足しています。"
                                key = MMF銘柄_差分署名(Array(code, label, ccy, dayNo, kind, buy, MMF銘柄_数値(a(r, 4)), sell, fx, a(r, 11), a(r, 12), a(r, 8), a(r, 9)))
                                If MMF銘柄_文字(a(r, 7)) <> "" Then a(r, 7) = MMF銘柄_数値(a(r, 7))
                                If MMF銘柄_文字(a(r, 8)) <> "" Then a(r, 8) = MMF銘柄_差分日(a(r, 8))
                                MMF銘柄_差分加算 newCounts, key
                                rows.Add Array(key, "'" & code, "'" & label, ccy, dayNo, kind, buy, sell, fx, "'" & MMF銘柄_文字(a(r, 11)), "'" & MMF銘柄_文字(a(r, 12)), _
                                    MMF銘柄_数値(a(r, 4)), a(r, 7), a(r, 8), "'" & MMF銘柄_文字(a(r, 9)), "'" & MMF銘柄_文字(a(r, 10)), "'" & raw.Name, r + 5)
                                If rows.Count > 100000 Then Err.Raise vbObjectError + 972, , "差分明細上限を超えました。"
                            Next r
                            expected = MMF銘柄_原本期首(balance, raw.Name, ccy, a)
                        Else
                            If accountLayout Then
                                expected = MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "全体")
                            Else
                                expected = MMF銘柄_無取引原本残高(balance, raw.Name, ccy, closingDay)
                            End If
                        End If
                        If accountLayout Then
                            genStart = MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "一般口座", genEnd, genDay)
                            specStart = MMF銘柄_口座別期首(balance, raw.Name, ccy, a, "特定口座", specEnd, specDay)
                            If Abs(genStart + specStart - expected) > 0.000001 Then Err.Raise vbObjectError + 972, , "原本の口座別年初数量と全体が不一致です。"
                            If regRow > 0 Then
                                Set gen = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(regRow, 4).Value2))
                                Set spec = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(regRow, 5).Value2))
                                If gen Is Nothing Or spec Is Nothing Then Err.Raise vbObjectError + 972, , "既存口座がありません。"
                                If Abs(genStart - MMF銘柄_年初数量(gen, scopeYear)) > 0.000001 Or _
                                   Abs(specStart - MMF銘柄_年初数量(spec, scopeYear)) > 0.000001 Then _
                                    Err.Raise vbObjectError + 972, , "既存台帳と原本の口座別年初数量が不一致：" & raw.Name
                            End If
                        End If
                        If scopeYear > 0 Then Call MMF銘柄_翌年原本期間確認(balance, raw.Name, ccy, scopeYear, expected)
                        snapshot = MMF銘柄_差分原本末(balance, raw.Name, ccy)
                        If accountLayout Then
                            If genDay <> CDbl(snapshot(0)) Or specDay <> CDbl(snapshot(0)) Or _
                               Abs(genEnd + specEnd - CDbl(snapshot(1))) > 0.000001 Then _
                                Err.Raise vbObjectError + 972, , "口座別原本の最終基準日・数量合計が不一致：" & code
                            accountEvidence.Add code, Array(genStart, specStart, genEnd, specEnd)
                        End If
                        If snapshots.Exists(code) Or snapshots.Count >= MAX_SECURITIES Then Err.Raise vbObjectError + 972, , "原本銘柄の重複または上限超過です。"
                        snapshots.Add code, Array("'" & code, "'" & label, ccy, snapshot(0), snapshot(1), "'" & snapshot(2), "'" & snapshot(3), expected)
                        identityState = MMF銘柄_新規識別(ix, code, label, ccy)
                        If identityState <> "登録済" Then newCount = newCount + 1
                        If identityState = "新規候補" Then
                            If lastRaw <= 5 Or expected <> 0# Or Not MMF銘柄_新規原本ゼロ(balance, raw.Name, ccy) Then identityState = "新規・期首要確認"
                        End If
                        newEvidence.Add code, identityState
                    ElseIf MMF銘柄_文字(raw.Cells(5, 1).Value2) = "約定日" Then
                        Err.Raise vbObjectError + 972, , "未知の明細形式です。"
                    End If
                End If
        End Select
    Next raw
    If rows.Count = 0 Then Err.Raise vbObjectError + 972, , "比較対象明細がありません。"
    ReDim data(1 To rows.Count, 1 To 23)
    For n = 1 To rows.Count
        item = rows(n)
        key = CStr(item(0))
        data(n, 1) = MMF銘柄_差分分類(oldCounts, seen, newCounts, key, CDbl(item(4)), cutoff)
        For c = 1 To 17
            data(n, c + 1) = item(c)
        Next c
        If data(n, 1) = "追加候補・未確認" Then
            data(n, 20) = item(12)
            data(n, 19) = MMF銘柄_原本口座候補(Mid$(CStr(item(15)), 2))
            If CStr(item(3)) <> "JPY" And MMF銘柄_数値(item(12)) = 0# Then
                If CDbl(item(7)) > 0# Then data(n, 21) = "TTB" Else data(n, 21) = "TTS"
            End If
        End If
    Next n
    For Each k In oldCounts.Keys
        If Not seen.Exists(k) Then
            countMissing = countMissing + CLng(oldCounts(k))
        ElseIf CLng(seen(k)) < CLng(oldCounts(k)) Then
            countMissing = countMissing + CLng(oldCounts(k)) - CLng(seen(k))
        End If
    Next k
    If scopeYear > 0 Then
        If mNextYearPreview Then
            If countMissing <> lastOld - 4 Then Err.Raise vbObjectError + 987, , "翌年原本に既存履歴が混在しています。"
            excluded = countMissing
            countMissing = 0
        Else
            If countMissing < excluded Then Err.Raise vbObjectError + 987, , "期間外の件数が不正です。"
            countMissing = countMissing - excluded
        End If
    End If
    Set raw = Nothing: Set balance = Nothing: Set source = Nothing
    Call MMF原本_保護ビューを閉じる(sourceView)
    Set out = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    out.Name = "差分取込候補"
    out.Range("A1").Value2 = "差分取込候補（未反映・申告資料不可）"
    out.Range("A2").Value2 = "既存取込確認表との比較です。現行台帳との一致・口座・円貨額・取得費は未確認です。黄色欄のみ入力できます。"
    out.Range("A3").Value2 = "今回原本にない既存明細：" & countMissing & "件（期間限定資料・訂正等を要確認）。既存明細を削除しません。"
    out.Range("A4:W4").Value = Array("判定", "銘柄コード", "銘柄名", "通貨", "約定日", "取引区分", "買付数量", "売付数量", "外貨約定額", "出典PDF", "PDF頁", _
        "買付単価", "原本円貨額", "受渡日", "原本金額欄", "原本備考", "元シート", "原本行", "口座区分", "確認円貨額", "為替区分", "指定レート", "金額確認")
    out.Range("A5").Resize(rows.Count, 23).Value2 = data
    ' 原本の最終残高と出典を確認入力から分離し、保護対象にする。
    out.Range("Y1").Value2 = "差分原本残高証跡 v1"
    out.Range("Y2").Value2 = countMissing
    out.Range("Z2").Value2 = "今回原本にない既存明細件数"
    If scopeYear > 0 Then
        out.Range("AG1").Value2 = IIf(mNextYearPreview, "翌年限定 v1", "年内限定 v1")
        out.Range("AG2").Value2 = scopeYear
        out.Range("AG3").Value2 = excluded
        out.Range("AH2").Value2 = "対象年"
        out.Range("AH3").Value2 = "期間外として保全する既存件数"
        out.Range("A3").Value2 = scopeYear & "年限定：前年以前の" & excluded & "件を保全／対象年の欠落" & countMissing & "件。既存明細を削除しません。"
        out.Columns("AG:AH").ColumnWidth = 25
    End If
    out.Range("Y4:AF4").Value = Array("銘柄コード", "銘柄名", "通貨", "原本基準日", "原本期末数量", "出典PDF", "PDF頁", "原本期首数量")
    ReDim evidence(1 To snapshots.Count, 1 To 8)
    n = 0
    For Each k In snapshots.Keys
        n = n + 1
        snapshot = snapshots(k)
        For c = 1 To 8
            evidence(n, c) = snapshot(c - 1)
        Next c
    Next k
    out.Range("Y5").Resize(snapshots.Count, 8).Value2 = evidence
    If accountLayout Then
        out.Range("BA1").Value2 = "口座別原本証跡 v1"
        out.Range("BA4:BD4").Value = Array("一般年初数量", "特定年初数量", "一般期末数量", "特定期末数量")
        n = 0
        For Each k In snapshots.Keys
            n = n + 1
            accountRecord = accountEvidence(k)
            For c = 0 To 3
                out.Cells(4 + n, 53 + c).Value2 = accountRecord(c)
            Next c
        Next k
    End If
    out.Range("AI1").Value2 = "新規銘柄証跡 v1"
    out.Range("AI2").Value2 = newCount
    out.Range("AI4").Value2 = "銘柄登録判定"
    n = 0
    For Each k In snapshots.Keys
        n = n + 1
        out.Cells(4 + n, "AI").Value2 = CStr(newEvidence(k))
    Next k
    out.Columns("AI:AL").ColumnWidth = 22
    If newCount > 0 Then out.Range("A3").Value2 = CStr(out.Range("A3").Value2) & "／新規・識別要確認：" & newCount & "銘柄"
    out.Range("AB5:AB" & 4 + snapshots.Count).NumberFormat = "yyyy/mm/dd"
    out.Columns("Y:AF").ColumnWidth = 20
    out.Columns("Z").ColumnWidth = 42
    out.Columns("AD").ColumnWidth = 40
    out.Range("Y4:AF4").Interior.Color = RGB(31, 70, 95)
    out.Range("Y4:AF4").Font.Color = vbWhite
    out.Range("N5:N" & 4 + rows.Count).NumberFormat = "yyyy/mm/dd"
    out.Range("E5:E" & 4 + rows.Count).NumberFormat = "yyyy/mm/dd"
    out.Columns("A:B").ColumnWidth = 25: out.Columns("C").ColumnWidth = 48
    out.Columns("D:I").ColumnWidth = 16: out.Columns("J").ColumnWidth = 40
    out.Range("A4:W4").Interior.Color = RGB(31, 70, 95)
    out.Range("A4:W4").Font.Color = vbWhite
    out.Columns("L:W").ColumnWidth = 16
    out.Columns("P").ColumnWidth = 40
    out.Cells.Locked = True
    For n = 1 To rows.Count
        If data(n, 1) = "追加候補・未確認" Then
            With out.Range("S" & n + 4 & ":W" & n + 4)
                .Locked = False
                .Interior.Color = RGB(255, 244, 202)
            End With
            If accountLayout Then out.Cells(n + 4, 19).Locked = True
        End If
    Next n
    With out.Range("S5:S" & 4 + rows.Count).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="一般口座,特定口座"
    End With
    With out.Range("U5:U" & 4 + rows.Count).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="TTS,TTB,TTM"
    End With
    With out.Range("W5:W" & 4 + rows.Count).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="確認済"
    End With
    out.Range("A4:W" & 4 + rows.Count).AutoFilter
    out.Rows(2).RowHeight = 30
    Call MMF銘柄_確認ボタン(out, "MMF_DeltaCheck", out.Range("S2:W2"), "追加候補の入力チェック", "MMF銘柄_差分入力確認")
    Call MMF銘柄_確認ボタン(out, "MMF_DeltaLedgerCheck", out.Range("L2:R2"), "既存台帳の照合", "MMF銘柄_差分台帳確認")
    Call MMF銘柄_確認ボタン(out, "MMF_DeltaTrial", out.Range("G2:K2"), "追加取引を一括確認・試算", "MMF銘柄_追加一括確認試算")
    Call MMF銘柄_確認ボタン(out, "MMF_DeltaPrepare", out.Range("B2:F2"), "反映準備・バックアップ", "MMF銘柄_差分反映準備")
    If newCount > 0 Then
        Call MMF銘柄_確認ボタン(out, "MMF_NewSecurityTrial", out.Range("AJ2:AL2"), "新規銘柄のみ試算", "MMF銘柄_新規差分試算")
        Call MMF銘柄_確認ボタン(out, "MMF_NewSecurityExport", out.Range("AM2:AO2"), "新規銘柄の反映試験", "MMF銘柄_新規差分複製試験")
    End If
    out.Protect Password:="1234", AllowFiltering:=True
    out.Activate
    GoTo Finish
Failed:
    msg = Err.Description
    On Error Resume Next
    If Not out Is Nothing Then
        Application.DisplayAlerts = False
        out.Delete
    End If
Finish:
    On Error Resume Next
    If Not sourceView Is Nothing Then sourceView.Close
    If captured Then
        Application.AutomationSecurity = oldSecurity
        Application.EnableEvents = oldEvents
        Application.DisplayAlerts = oldAlerts
    End If
    mBusy = False
    On Error GoTo 0
    If mSmokeMode And msg <> "" Then Err.Raise vbObjectError + 986, , msg
    If msg <> "" Then MsgBox "差分候補の作成を中止しました：" & msg, vbExclamation
End Sub

' 追加候補だけを検証する。結果は件数表示のみで、取込済・正式確定には変更しない。
Private Function MMF銘柄_差分入力状態(ByVal ccy As String, ByVal acct As String, _
    ByVal fx As Double, ByVal yen As Double, ByVal fxType As String, ByVal rate As Double, _
    ByVal confirmed As String) As String
    If acct <> "一般口座" And acct <> "特定口座" Then
        MMF銘柄_差分入力状態 = "口座未確認"
    ElseIf Not ccy Like "[A-Z][A-Z][A-Z]" Or fx <= 0# Or yen < 0# Or rate < 0# Then
        MMF銘柄_差分入力状態 = "金額・通貨不正"
    ElseIf fxType <> "" And fxType <> "TTS" And fxType <> "TTB" And fxType <> "TTM" Then
        MMF銘柄_差分入力状態 = "為替区分不正"
    ElseIf ccy = "JPY" Then
        If yen <> fx Or (rate <> 0# And rate <> 1#) Then
            MMF銘柄_差分入力状態 = "円建て不整合"
        End If
    ElseIf yen = 0# And rate = 0# And fxType = "" Then
        MMF銘柄_差分入力状態 = "為替条件未確認"
    End If
    If MMF銘柄_差分入力状態 <> "" Then Exit Function
    If confirmed <> "確認済" Then
        MMF銘柄_差分入力状態 = "金額未確認"
    Else
        MMF銘柄_差分入力状態 = "入力確認済候補"
    End If
End Function

Public Sub MMF銘柄_追加一括確認試算()
    Dim ws As Worksheet, r As Long, last As Long, status As String, inputState As String
    Dim pending As New Collection, rowKey As Variant, target As Range
    On Error GoTo Failed
    If mBusy Then Exit Sub
    Set ws = MMF銘柄_シート("差分取込候補")
    If ws Is Nothing Then Err.Raise vbObjectError + 973, , "先に追加台帳を取り込んでください。"
    If Not ws.ProtectContents Or CStr(ws.Range("A1").Value2) <> "差分取込候補（未反映・申告資料不可）" Then Err.Raise vbObjectError + 973, , "差分候補の形式・保護が異なります。"
    If Not MMF銘柄_シート("差分追加試算") Is Nothing Then Err.Raise vbObjectError + 973, , "既存の試算があります。上書きしません。"
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If last < 5 Or last > 100004 Then Err.Raise vbObjectError + 973, , "差分候補行数が不正です。"
    Call MMF銘柄_値入力を確認(ws.Range("A4:W" & last))
    For r = 5 To last
        status = MMF銘柄_文字(ws.Cells(r, 1).Value2)
        If status = "追加候補・未確認" Then
            inputState = MMF銘柄_差分入力状態(MMF銘柄_文字(ws.Cells(r, 4).Value2), MMF銘柄_文字(ws.Cells(r, 19).Value2), _
                MMF銘柄_数値(ws.Cells(r, 9).Value2), MMF銘柄_数値(ws.Cells(r, 20).Value2), MMF銘柄_文字(ws.Cells(r, 21).Value2), _
                MMF銘柄_数値(ws.Cells(r, 22).Value2), "確認済")
            If inputState <> "入力確認済候補" Then
                ws.Activate
                Application.Goto ws.Cells(r, 19), True
                Err.Raise vbObjectError + 973, , r & " 行：" & inputState
            End If
            Set target = ws.Cells(r, 23)
            If target.Locked Then Err.Raise vbObjectError + 973, , "確認欄が保護されています。"
            If MMF銘柄_文字(target.Value2) <> "確認済" Then pending.Add r
        ElseIf status = "取込確認表一致候補" Then
            If Application.CountA(ws.Range("S" & r & ":W" & r)) <> 0 Then Err.Raise vbObjectError + 973, , "対象外の確認入力があります。"
        Else
            ws.Activate
            Application.Goto ws.Cells(r, 1), True
            Err.Raise vbObjectError + 973, , "要確認明細があります：" & r & " 行"
        End If
    Next r
    If MsgBox("追加取引の口座区分・費用反映後の金額・指定レートを確認しましたか？" & vbCrLf & _
              "はい：未確認 " & pending.Count & " 件を一括確認し、既存台帳を変更せず試算します。", _
              vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    For Each rowKey In pending
        ws.Cells(CLng(rowKey), 23).Value2 = "確認済"
    Next rowKey
    Call MMF銘柄_差分試算
    Exit Sub
Failed:
    MsgBox "追加取引の一括確認を中止しました：" & Err.Description, vbExclamation
End Sub

Public Sub MMF銘柄_差分入力確認()
    Dim ws As Worksheet, r As Long, col As Long, last As Long, status As String
    Dim ready As Long, pending As Long, excluded As Long, firstIssue As String
    Dim headers As Variant
    On Error GoTo Failed
    Set ws = MMF銘柄_シート("差分取込候補")
    If ws Is Nothing Then Err.Raise vbObjectError + 973, , "先に差分候補を再作成してください。"
    If Not ws.ProtectContents Or CStr(ws.Range("A1").Value2) <> "差分取込候補（未反映・申告資料不可）" Then Err.Raise vbObjectError + 973, , "差分候補の形式・保護が異なります。"
    headers = Array("口座区分", "確認円貨額", "為替区分", "指定レート", "金額確認")
    For col = 19 To 23
        If MMF銘柄_文字(ws.Cells(4, col).Value2) <> headers(col - 19) Then Err.Raise vbObjectError + 973, , "新形式の差分候補を作成してください。"
    Next col
    last = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If last < 5 Or last > 100004 Then Err.Raise vbObjectError + 973, , "差分候補行数が不正です。"
    For r = 5 To last
        If MMF銘柄_文字(ws.Cells(r, 1).Value2) = "追加候補・未確認" Then
            For col = 19 To 23
                If ws.Cells(r, col).HasFormula Then Err.Raise vbObjectError + 973, , "確認入力に数式を使用しないでください。"
            Next col
            status = MMF銘柄_差分入力状態(MMF銘柄_文字(ws.Cells(r, 4).Value2), MMF銘柄_文字(ws.Cells(r, 19).Value2), _
                MMF銘柄_数値(ws.Cells(r, 9).Value2), MMF銘柄_数値(ws.Cells(r, 20).Value2), MMF銘柄_文字(ws.Cells(r, 21).Value2), _
                MMF銘柄_数値(ws.Cells(r, 22).Value2), MMF銘柄_文字(ws.Cells(r, 23).Value2))
            If status = "入力確認済候補" Then
                ready = ready + 1
            Else
                pending = pending + 1
                If firstIssue = "" Then firstIssue = CStr(r) & "行：" & status
            End If
        Else
            If Application.CountA(ws.Range("S" & r & ":W" & r)) <> 0 Then Err.Raise vbObjectError + 973, , "対象外の行に確認入力があります。"
            excluded = excluded + 1
        End If
    Next r
    MsgBox "入力確認済候補：" & ready & "件" & vbCrLf & "未確認：" & pending & "件" & vbCrLf & _
        "照合済候補・要確認：" & excluded & "件" & vbCrLf & firstIssue & vbCrLf & _
        "現行台帳との照合・再計算・正式反映は未実施です。", vbInformation
    Exit Sub
Failed:
    MsgBox "差分入力確認を中止しました：" & Err.Description, vbExclamation
End Sub

' 取込時と同じ入力表現を比較する。数式・空欄と数値ゼロの置換も拒否する。
Private Sub MMF銘柄_差分セル照合(ByVal cell As Range, ByVal expected As Variant)
    Dim actual As Variant
    If cell.HasFormula Then GoTo Invalid
    actual = cell.Value2
    If IsError(actual) Or IsNull(actual) Then GoTo Invalid
    If IsEmpty(expected) Then
        If Not IsEmpty(actual) Then GoTo Invalid
    ElseIf VarType(expected) = vbString Then
        If VarType(actual) <> vbString Then GoTo Invalid
        If StrComp(CStr(actual), CStr(expected), vbBinaryCompare) <> 0 Then GoTo Invalid
    Else
        If IsEmpty(actual) Or VarType(actual) = vbString Or VarType(actual) = vbBoolean Then GoTo Invalid
        If Not IsNumeric(actual) Then GoTo Invalid
        If CDbl(actual) <> CDbl(expected) Then GoTo Invalid
    End If
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 974, , cell.Parent.Name & "!" & cell.Address(False, False) & "：確認表と現行台帳が不一致です。"
End Sub

' 読み取りだけで口座ごとの明細順序・入力値・期首を照合する。
' 数式の正しさ・現在の為替値・原本収録範囲を保証するものではない。
Private Function MMF銘柄_台帳入力次行(ByVal ws As Worksheet, ByVal rowNo As Long, _
                                       Optional ByVal lastRow As Long = 11 + MAX_TRADES) As Long
    ' A:Jが実際に空の行だけを飛ばす。空文字を返す数式や備考だけの行も検査する。
    Do While rowNo <= lastRow
        If Application.CountA(ws.Cells(rowNo, 1).Resize(1, 10)) > 0 Then Exit Do
        rowNo = rowNo + 1
    Loop
    MMF銘柄_台帳入力次行 = rowNo
End Function

Public Sub MMF銘柄_株式元台帳照合()
    Dim ix As Worksheet, review As Worksheet, openingWs As Worksheet, ws As Worksheet
    Dim checked As Long, stamp As Variant, title As Variant
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set openingWs = MMF銘柄_シート(OPENING_SHEET)
    If review Is Nothing And openingWs Is Nothing Then
        Set ix = MMF銘柄_一覧取得()
        If ix Is Nothing Then GoTo MissingEvidence
        stamp = ix.Range("D3").Value2
        If VarType(stamp) = vbString Then
            If stamp = NATIVE_IMPORT_MARKER Then GoTo MissingEvidence
        End If
        For Each ws In ThisWorkbook.Worksheets
            title = ws.Range("A1").Value2
            If VarType(title) = vbString Then
                If title = REVIEW_TITLE Or title = OPENING_TITLE Then GoTo MissingEvidence
            End If
        Next ws
        ' 取得費連携の直接取込では、元資料と台帳値を利用者が確認する。
        Exit Sub
    End If
    checked = MMF銘柄_差分既存照合()
    Exit Sub
MissingEvidence:
    Err.Raise vbObjectError + 974, , "原本取込で使用した確認表または期首確認が見つかりません。"
End Sub

Private Function MMF銘柄_受渡日証跡(ByVal code As String, ByVal account As String) As Object
    Dim dates As Object, checked As Long, saved As Collection
    Set dates = CreateObject("Scripting.Dictionary")
    checked = MMF銘柄_差分既存照合(dates, code, account)
    If MMF移管_履歴候補あり(True) Then Set saved = MMF移管_保存済統合候補(True, dates, code)
    Set MMF銘柄_受渡日証跡 = dates
End Function

Private Function MMF銘柄_差分既存照合(Optional ByVal dates As Object = Nothing, _
        Optional ByVal selectedCode As String = "", Optional ByVal selectedAccount As String = "") As Long
    Dim ix As Worksheet, review As Worksheet, openingWs As Worksheet, ws As Worksheet
    Dim names As Object, currencies As Object, ledgers As Object, nextRows As Object, openings As Object
    Dim code As String, label As String, ccy As String, acct As String, key As String, kind As String, fxType As String, note As String
    Dim r As Long, c As Long, last As Long, lastInput As Long, rowNo As Long, indexLast As Long, openingLast As Long
    Dim dayNo As Double, buy As Double, sell As Double, unitPrice As Double, fx As Double, yen As Double, rate As Double
    Dim item As Variant, state As Variant, k As Variant, headers As Variant, receipt As Double
    Set ix = MMF銘柄_一覧取得()
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set openingWs = MMF銘柄_シート(OPENING_SHEET)
    If ix Is Nothing Or review Is Nothing Or openingWs Is Nothing Then Err.Raise vbObjectError + 974, , "原本取込確認表・期首確認・銘柄一覧が必要です。"
    If ThisWorkbook.Date1904 Then Err.Raise vbObjectError + 974, , "1904日付方式は未対応です。"
    If CStr(review.Range("A1").Value2) <> REVIEW_TITLE Or Not review.ProtectContents Or Not openingWs.ProtectContents Then Err.Raise vbObjectError + 974, , "既存確認表の形式・保護を確認してください。"
    headers = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "約定日", "取引区分", "買付数量", "買付単価", _
        "売付数量", "外貨約定額", "円貨約定額", "為替区分", "指定レート", "備考", "期首ゼロ確認", "金額確認")
    For c = 1 To 16
        If MMF銘柄_文字(review.Cells(4, c).Value2) <> CStr(headers(c - 1)) Then Err.Raise vbObjectError + 974, , "既存確認表の見出しが不一致です。"
    Next c
    Set names = CreateObject("Scripting.Dictionary")
    Set currencies = CreateObject("Scripting.Dictionary")
    Set ledgers = CreateObject("Scripting.Dictionary")
    Set nextRows = CreateObject("Scripting.Dictionary")
    indexLast = ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
    If indexLast < FIRST_INDEX Or indexLast >= FIRST_INDEX + MAX_SECURITIES Then Err.Raise vbObjectError + 974, , "銘柄一覧の件数が不正です。"
    For r = FIRST_INDEX To indexLast
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        label = MMF銘柄_文字(ix.Cells(r, 2).Value2)
        ccy = MMF銘柄_文字(ix.Cells(r, 3).Value2)
        If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Or names.Exists(code) Then Err.Raise vbObjectError + 974, , "銘柄一覧の識別情報が不正です。"
        names.Add code, label: currencies.Add code, ccy
        For c = 4 To 5
            acct = IIf(c = 4, "一般口座", "特定口座")
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            If ws Is Nothing Then Err.Raise vbObjectError + 974, , "登録台帳がありません。"
            If MMF銘柄_登録行(ws) <> r Or MMF銘柄_口座種別(ws) <> acct Then Err.Raise vbObjectError + 974, , "銘柄・口座の関連付けが不一致です。"
            Call MMF銘柄_差分セル照合(ws.Range("B3"), label)
            Call MMF銘柄_差分セル照合(ws.Range("F3"), ccy)
            key = code & Chr$(30) & acct
            ledgers.Add key, ws
            nextRows.Add key, 12&
        Next c
    Next r
    openingLast = openingWs.Cells(openingWs.Rows.Count, "A").End(xlUp).Row
    If openingLast <> 4 + 2 * names.Count Then Err.Raise vbObjectError + 974, , "期首確認の件数が不正です。"
    For r = 5 To openingLast
        For c = 1 To 9
            If openingWs.Cells(r, c).HasFormula Then Err.Raise vbObjectError + 974, , "期首確認に数式があります。"
        Next c
    Next r
    Set openings = MMF銘柄_期首読込(names, currencies)
    For Each k In ledgers.Keys
        Set ws = ledgers(k)
        state = openings(k)
        Call MMF銘柄_差分セル照合(ws.Range("B4"), state(0))
        Call MMF銘柄_差分セル照合(ws.Range("D4"), state(1))
        Call MMF銘柄_差分セル照合(ws.Range("F4"), state(2))
    Next k
    last = 4
    For c = 1 To 16
        last = Application.Max(last, review.Cells(review.Rows.Count, c).End(xlUp).Row)
    Next c
    If last > 100004 Then Err.Raise vbObjectError + 974, , "既存確認表が上限超過です。"
    For r = 5 To last
        For c = 1 To 16
            If review.Cells(r, c).HasFormula Then Err.Raise vbObjectError + 974, , "既存確認表に数式があります。"
        Next c
        code = MMF銘柄_文字(review.Cells(r, 1).Value2)
        acct = MMF銘柄_文字(review.Cells(r, 4).Value2)
        key = code & Chr$(30) & acct
        If Not ledgers.Exists(key) Then Err.Raise vbObjectError + 974, , "確認表に未登録の銘柄・口座があります。"
        ccy = CStr(currencies(code))
        If MMF銘柄_文字(review.Cells(r, 2).Value2) <> CStr(names(code)) Or MMF銘柄_文字(review.Cells(r, 3).Value2) <> ccy Then Err.Raise vbObjectError + 974, , "確認表の銘柄名・通貨が不一致です。"
        dayNo = MMF銘柄_差分日(review.Cells(r, 5).Value2)
        kind = MMF銘柄_文字(review.Cells(r, 6).Value2)
        buy = MMF銘柄_数値(review.Cells(r, 7).Value2): unitPrice = MMF銘柄_数値(review.Cells(r, 8).Value2)
        sell = MMF銘柄_数値(review.Cells(r, 9).Value2): fx = MMF銘柄_数値(review.Cells(r, 10).Value2)
        yen = MMF銘柄_数値(review.Cells(r, 11).Value2): fxType = MMF銘柄_文字(review.Cells(r, 12).Value2)
        rate = MMF銘柄_数値(review.Cells(r, 13).Value2)
        note = MMF銘柄_文字(review.Cells(r, 14).Value2)
        If MMF銘柄_差分入力状態(ccy, acct, fx, yen, fxType, rate, MMF銘柄_文字(review.Cells(r, 16).Value2)) <> "入力確認済候補" Then Err.Raise vbObjectError + 974, , "既存確認表の金額・為替条件が不正です。"
        Select Case kind
            Case "買", "買付", "再投資", "累投"
                If buy <= 0# Or sell <> 0# Then Err.Raise vbObjectError + 974, , "既存買付数量が不正です。"
            Case "売", "売付", "売却"
                If sell <= 0# Or buy <> 0# Or unitPrice <> 0# Then Err.Raise vbObjectError + 974, , "既存売付数量が不正です。"
            Case Else
                Err.Raise vbObjectError + 974, , "特殊取引は差分追加の対象外です。"
        End Select
        If ccy = "JPY" Then rate = 1#
        item = Array(dayNo, kind, Empty, Empty, Empty, fx, Empty, Empty, Empty, Empty)
        If buy > 0# Then item(2) = buy
        If unitPrice > 0# Then item(3) = unitPrice
        If sell > 0# Then item(4) = sell
        If yen > 0# Then item(6) = yen
        If fxType <> "" Then item(7) = fxType
        If rate > 0# Then item(8) = rate
        If note <> "" Then item(9) = note
        Set ws = ledgers(key)
        rowNo = MMF銘柄_台帳入力次行(ws, CLng(nextRows(key)))
        If rowNo > 11 + MAX_TRADES Then Err.Raise vbObjectError + 974, , "既存口座の明細が上限超過です。"
        For c = 1 To 10
            Call MMF銘柄_差分セル照合(ws.Cells(rowNo, c), item(c - 1))
        Next c
        If Not ws.Cells(rowNo, "K").HasFormula Or Not ws.Cells(rowNo, "T").HasFormula Or Not ws.Cells(rowNo, "U").HasFormula Or Not ws.Cells(rowNo, "V").HasFormula Then Err.Raise vbObjectError + 974, , "現行台帳に必要な計算式がありません。"
        If MMF銘柄_文字(ws.Cells(rowNo, "K").Value2) <> "OK" Then Err.Raise vbObjectError + 974, , "現行台帳に未解決の入力エラーがあります。"
        If Not dates Is Nothing Then
            If code = selectedCode And acct = selectedAccount Then
                If CStr(review.Range("V4").Value2) <> "受渡日" Or review.Range("V4").HasFormula Or Not review.Range("V4").Locked Then _
                    Err.Raise vbObjectError + 974, , "受渡日欄の見出し・保護が不正です。"
                If review.Cells(r, "V").HasFormula Or Not review.Cells(r, "V").Locked Then _
                    Err.Raise vbObjectError + 974, , "受渡日の原本証跡を確認できません。"
                If Not IsEmpty(review.Cells(r, "V").Value2) Then
                    receipt = MMF銘柄_差分日(review.Cells(r, "V").Value2)
                    If receipt < dayNo Then Err.Raise vbObjectError + 974, , "受渡日が約定日より前です。"
                    dates.Add CStr(rowNo), receipt
                End If
            End If
        End If
        nextRows(key) = rowNo + 1
        MMF銘柄_差分既存照合 = MMF銘柄_差分既存照合 + 1
    Next r
    For Each k In ledgers.Keys
        Set ws = ledgers(k)
        lastInput = 11
        For c = 1 To 10
            lastInput = Application.Max(lastInput, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
        Next c
        If lastInput <> CLng(nextRows(k)) - 1 Then Err.Raise vbObjectError + 974, , ws.Name & "：取込確認表にない明細または行削除があります。"
    Next k
End Function

Public Sub MMF銘柄_差分台帳確認()
    Dim count As Long
    If mBusy Then Exit Sub
    On Error GoTo Failed
    count = MMF銘柄_差分既存照合()
    MsgBox "既存入力・期首照合：" & count & "件一致" & vbCrLf & _
        "数式の正しさ・取得費再計算・正式反映は未検証です。", vbInformation
    Exit Sub
Failed:
    MsgBox "既存台帳の照合を中止しました：" & Err.Description, vbExclamation
End Sub

' 既存の計算結果と一時台帳の過去計算結果を厳密に比較する。
Private Function MMF銘柄_差分計算一致(ByVal oldValue As Variant, ByVal newValue As Variant) As Boolean
    If IsError(oldValue) Or IsError(newValue) Or IsNull(oldValue) Or IsNull(newValue) Then Exit Function
    If VarType(oldValue) <> VarType(newValue) Then Exit Function
    If IsEmpty(oldValue) Then
        MMF銘柄_差分計算一致 = True
    ElseIf VarType(oldValue) = vbString Then
        MMF銘柄_差分計算一致 = (StrComp(CStr(oldValue), CStr(newValue), vbBinaryCompare) = 0)
    ElseIf IsNumeric(oldValue) Then
        MMF銘柄_差分計算一致 = (CDbl(oldValue) = CDbl(newValue))
    End If
End Function

' 一時台帳の残高列を検証する。口座別の数量・外貨簿価・円貨簿価を返す。
Private Function MMF銘柄_差分試算残高(ByVal ws As Worksheet, ByVal rowNo As Long) As Variant
    Dim qty As Double, fx As Double, yen As Double
    If rowNo = 11 Then
        qty = MMF銘柄_数値(ws.Range("B4").Value2)
        fx = MMF銘柄_数値(ws.Range("D4").Value2)
        yen = MMF銘柄_数値(ws.Range("F4").Value2)
    Else
        If Not ws.Cells(rowNo, "T").HasFormula Or Not ws.Cells(rowNo, "U").HasFormula Or Not ws.Cells(rowNo, "V").HasFormula Then Err.Raise vbObjectError + 975, , "残高計算式が不足しています。"
        If MMF銘柄_文字(ws.Cells(rowNo, "K").Value2) <> "OK" Then Err.Raise vbObjectError + 975, , "試算の入力判定が不正です。"
        If MMF銘柄_文字(ws.Cells(rowNo, "T").Value2) = "" Or MMF銘柄_文字(ws.Cells(rowNo, "U").Value2) = "" Or MMF銘柄_文字(ws.Cells(rowNo, "V").Value2) = "" Then Err.Raise vbObjectError + 975, , "試算残高が空欄です。"
        qty = MMF銘柄_数値(ws.Cells(rowNo, "T").Value2)
        fx = MMF銘柄_数値(ws.Cells(rowNo, "U").Value2)
        yen = MMF銘柄_数値(ws.Cells(rowNo, "V").Value2)
    End If
    If qty = 0# And (fx <> 0# Or yen <> 0#) Then Err.Raise vbObjectError + 975, , "数量ゼロと簿価が不整合です。"
    If qty > 0# And (fx <= 0# Or yen <= 0#) Then Err.Raise vbObjectError + 975, , "数量と簿価が不整合です。"
    If CStr(ws.Range("F3").Value2) = "JPY" And fx <> yen Then Err.Raise vbObjectError + 975, , "円建て簿価が不一致です。"
    MMF銘柄_差分試算残高 = Array(qty, fx, yen)
End Function

' 既存銘柄・既存口座への追加入力だけを一時台帳で再現する。正式反映・保存はしない。
Public Sub MMF銘柄_差分試算()
    Call MMF銘柄_差分試算本体(False)
End Sub

Public Sub MMF銘柄_差分反映準備()
    Call MMF銘柄_差分試算本体(True)
End Sub

Public Sub MMF銘柄_差分反映複製試験()
    Call MMF銘柄_差分試算本体(True, 0, , True)
End Sub

Private Sub MMF銘柄_差分試算本体(ByVal prepareBackup As Boolean, Optional ByVal injectStage As Long = 0, Optional ByRef probeResult As String = "", Optional ByVal exportCopy As Boolean = False)
    Dim ix As Worksheet, review As Worksheet, candidate As Worksheet, template As Worksheet, ws As Worksheet, trial As Worksheet, out As Worksheet
    Dim ledgers As Object, additions As Object, dates As Object, names As Object, currencies As Object
    Dim snapshots As Object, finalStates As Object, openingTotals As Object, coverageDates As Object, evidence As Variant, genState As Variant, specState As Variant
    Dim rows As Collection, added As Collection, created As New Collection, results As New Collection, reconciled As New Collection
    Dim r As Long, col As Long, last As Long, lastOld As Long, indexLast As Long, rowNo As Long, n As Long, oldLast As Long, checked As Long
    Dim code As String, ccy As String, label As String, acct As String, key As String, kind As String, fxType As String, note As String, tmpName As String
    Dim cutoff As Double, dayNo As Double, buy As Double, sell As Double, unitPrice As Double, fx As Double, yen As Double, rate As Double, qty As Double
    Dim item As Variant, opening As Variant, previous As Variant, current As Variant, historical As Variant, result As Variant, k As Variant, data() As Variant
    Dim headers As Variant, combinedQty As Double, status As String, oldEvents As Boolean, oldAlerts As Boolean, oldScreen As Boolean, captured As Boolean
    Dim oldVisibility As XlSheetVisibility, templateCaptured As Boolean, oldCalculation As XlCalculation, msg As String, cleanupFailed As Boolean
    Dim reportName As String, backupFolder As String, backupPath As String, historyCount As Long, summaryCount As Long
    Dim rebuiltLedgers As Object, appendedLedgers As Object, appended As Worksheet, integratedCount As Long
    Dim failureNumber As Long, exportPath As String, sh As Object, scopeYear As Long
    If mBusy Then Exit Sub
    On Error GoTo Failed
    Call MMF移管_通常処理停止
    probeResult = ""
    If injectStage < 0 Or injectStage > 3 Or (prepareBackup And injectStage <> 0) Then Err.Raise vbObjectError + 983, , "中断試験条件が不正です。"
    reportName = IIf(prepareBackup, "差分反映前再試算", "差分追加試算")
    If exportCopy Then reportName = "差分反映複製試験結果"
    If exportCopy And (Not prepareBackup Or injectStage <> 0) Then Err.Raise vbObjectError + 984, , "複製反映条件が不正です。"
    If prepareBackup Then
        If ThisWorkbook.Path = "" Or ThisWorkbook.ReadOnly Or ThisWorkbook.FileFormat <> xlOpenXMLWorkbookMacroEnabled Then Err.Raise vbObjectError + 976, , "保存済みの書込み可能なxlsmブックが必要です。"
        If mSmokeMode Then
            If Not exportCopy Then Err.Raise vbObjectError + 986, , "合成試験は複製反映に限定します。"
            backupFolder = ThisWorkbook.Path
        Else
        If exportCopy Then
            If MsgBox("検証専用の別xlsmへ差分を反映します。元ブックは保存せず、出力も申告資料には使用できません。同期対象外のローカル保存先を選んでください。続行しますか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
        Else
            If MsgBox("現在の入力値から全件再試算を行い、合格時のみローカルにバックアップを作成します。正式反映は行いません。続行しますか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
        End If
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Title = "顧客情報を含むバックアップの保存先を選択"
            .AllowMultiSelect = False
            If .Show <> -1 Then Exit Sub
            backupFolder = .SelectedItems(1)
        End With
        End If
    End If
    If mSmokeDiagnostic Then mSmokeStage = "delta_existing_check"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    checked = MMF銘柄_差分既存照合()
    Set ix = MMF銘柄_一覧取得()
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set candidate = MMF銘柄_シート("差分取込候補")
    Set template = MMF銘柄_シート("MMF取引台帳")
    If candidate Is Nothing Or template Is Nothing Then Err.Raise vbObjectError + 975, , "差分候補または計算式ひな形がありません。"
    If ThisWorkbook.ProtectStructure Then Err.Raise vbObjectError + 975, , "ブック構成保護を確認してください。"
    If Not candidate.ProtectContents Or CStr(candidate.Range("A1").Value2) <> "差分取込候補（未反映・申告資料不可）" Then Err.Raise vbObjectError + 975, , "差分候補の形式・保護が異なります。"
    If injectStage = 0 Then
        If Not MMF銘柄_シート(reportName) Is Nothing Then Err.Raise vbObjectError + 975, , "既存の試算を上書きしません。"
    End If
    headers = Array("判定", "銘柄コード", "銘柄名", "通貨", "約定日", "取引区分", "買付数量", "売付数量", "外貨約定額", "出典PDF", "PDF頁", _
        "買付単価", "原本円貨額", "受渡日", "原本金額欄", "原本備考", "元シート", "原本行", "口座区分", "確認円貨額", "為替区分", "指定レート", "金額確認")
    For col = 1 To 23
        If MMF銘柄_文字(candidate.Cells(4, col).Value2) <> CStr(headers(col - 1)) Then Err.Raise vbObjectError + 975, , "新形式の差分候補を再作成してください。"
    Next col
    If InStr(1, CStr(template.Range("K12").Formula), "売買数量が重複") = 0 Or InStr(1, CStr(template.Range("Y12").Formula), "MMF為替_取得") = 0 Then Err.Raise vbObjectError + 975, , "計算式ひな形を更新してください。"
    Set ledgers = CreateObject("Scripting.Dictionary")
    Set rebuiltLedgers = CreateObject("Scripting.Dictionary")
    Set appendedLedgers = CreateObject("Scripting.Dictionary")
    Set additions = CreateObject("Scripting.Dictionary")
    Set dates = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    Set currencies = CreateObject("Scripting.Dictionary")
    Set finalStates = CreateObject("Scripting.Dictionary")
    Set openingTotals = CreateObject("Scripting.Dictionary")
    Set coverageDates = CreateObject("Scripting.Dictionary")
    indexLast = ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
    For r = FIRST_INDEX To indexLast
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        names.Add code, MMF銘柄_文字(ix.Cells(r, 2).Value2)
        currencies.Add code, MMF銘柄_文字(ix.Cells(r, 3).Value2)
        openingTotals.Add code, 0#
        coverageDates.Add code, 0#
        For col = 4 To 5
            acct = IIf(col = 4, "一般口座", "特定口座")
            key = code & Chr$(30) & acct
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, col).Value2))
            ledgers.Add key, ws
            openingTotals(code) = CDbl(openingTotals(code)) + MMF銘柄_数値(ws.Range("B4").Value2)
            oldLast = 11
            For rowNo = 1 To 10
                oldLast = Application.Max(oldLast, ws.Cells(ws.Rows.Count, rowNo).End(xlUp).Row)
            Next rowNo
            finalStates.Add key, MMF銘柄_差分試算残高(ws, oldLast)
            dayNo = MMF銘柄_無取引基準日(ws)
            If oldLast > 11 Then dayNo = Application.Max(dayNo, MMF銘柄_差分日(ws.Cells(oldLast, 1).Value2))
            coverageDates(code) = Application.Max(CDbl(coverageDates(code)), dayNo)
        Next col
    Next r
    lastOld = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    For r = 5 To lastOld
        cutoff = Application.Max(cutoff, MMF銘柄_差分日(review.Cells(r, 5).Value2))
    Next r
    scopeYear = MMF銘柄_翌年範囲確認(candidate, cutoff, lastOld - 4)
    If scopeYear > 0 Then
        For Each k In names.Keys
            code = CStr(k)
            If CStr(candidate.Range("AG1").Value2) = "翌年限定 v1" Then
                If CDbl(coverageDates(code)) >= CDbl(DateSerial(scopeYear, 1, 1)) Then Err.Raise vbObjectError + 987, , "既存台帳の基準日が対象年に達しています。"
                genState = finalStates(code & Chr$(30) & "一般口座")
                specState = finalStates(code & Chr$(30) & "特定口座")
                openingTotals(code) = CDbl(genState(0)) + CDbl(specState(0))
            Else
                openingTotals(code) = MMF銘柄_年初数量(ledgers(code & Chr$(30) & "一般口座"), scopeYear) + _
                                      MMF銘柄_年初数量(ledgers(code & Chr$(30) & "特定口座"), scopeYear)
            End If
        Next k
    End If
    If mSmokeDiagnostic Then mSmokeStage = "delta_evidence"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set snapshots = MMF銘柄_差分証跡読込(candidate, names, currencies, openingTotals)
    Call MMF銘柄_差分口座別照合(candidate, ledgers, finalStates, scopeYear, False)
    last = candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row
    If last < 5 Or last > 100004 Then Err.Raise vbObjectError + 975, , "差分候補行数が不正です。"
    For r = 5 To last
        For col = 1 To 23
            If candidate.Cells(r, col).HasFormula Then Err.Raise vbObjectError + 975, , "差分候補に数式があります。"
        Next col
        status = MMF銘柄_文字(candidate.Cells(r, 1).Value2)
        If scopeYear > 0 Then
            If Year(CDate(MMF銘柄_差分日(candidate.Cells(r, 5).Value2))) <> scopeYear Then Err.Raise vbObjectError + 987, , "年限定候補の期間が不正です。"
            If CStr(candidate.Range("AG1").Value2) = "翌年限定 v1" And status = "取込確認表一致候補" Then Err.Raise vbObjectError + 987, , "翌年限定候補の判定が不正です。"
        End If
        If status = "取込確認表一致候補" Then
            If Application.CountA(candidate.Range("S" & r & ":W" & r)) <> 0 Then Err.Raise vbObjectError + 975, , "対象外の確認入力があります。"
        ElseIf status = "追加候補・未確認" Then
            code = MMF銘柄_文字(candidate.Cells(r, 2).Value2)
            label = MMF銘柄_文字(candidate.Cells(r, 3).Value2)
            ccy = MMF銘柄_文字(candidate.Cells(r, 4).Value2)
            acct = MMF銘柄_文字(candidate.Cells(r, 19).Value2)
            key = code & Chr$(30) & acct
            If Not ledgers.Exists(key) Then Err.Raise vbObjectError + 975, , "新規銘柄・未登録口座は今回の試算対象外です。"
            If label <> CStr(names(code)) Or ccy <> CStr(currencies(code)) Then Err.Raise vbObjectError + 975, , "銘柄名・通貨が不一致です。"
            Set ws = ledgers(key)
            dayNo = MMF銘柄_差分日(candidate.Cells(r, 5).Value2)
            If dayNo <= cutoff Or dayNo <= MMF銘柄_無取引基準日(ws) Then Err.Raise vbObjectError + 975, , "既存期間内への差分追加は試算対象外です。"
            kind = MMF銘柄_文字(candidate.Cells(r, 6).Value2)
            buy = MMF銘柄_数値(candidate.Cells(r, 7).Value2): sell = MMF銘柄_数値(candidate.Cells(r, 8).Value2)
            fx = MMF銘柄_数値(candidate.Cells(r, 9).Value2): unitPrice = MMF銘柄_数値(candidate.Cells(r, 12).Value2)
            yen = MMF銘柄_数値(candidate.Cells(r, 20).Value2): fxType = MMF銘柄_文字(candidate.Cells(r, 21).Value2)
            rate = MMF銘柄_数値(candidate.Cells(r, 22).Value2)
            If MMF銘柄_差分入力状態(ccy, acct, fx, yen, fxType, rate, MMF銘柄_文字(candidate.Cells(r, 23).Value2)) <> "入力確認済候補" Then Err.Raise vbObjectError + 975, , "追加候補の確認入力が未完了です。"
            Select Case kind
                Case "買", "買付", "再投資", "累投"
                    If buy <= 0# Or sell <> 0# Then Err.Raise vbObjectError + 975, , "買付数量が不整合です。"
                Case "売", "売付", "売却"
                    If sell <= 0# Or buy <> 0# Or unitPrice <> 0# Then Err.Raise vbObjectError + 975, , "売付数量が不整合です。"
                Case Else
                    Err.Raise vbObjectError + 975, , "特殊取引は試算対象外です。"
            End Select
            If ccy = "JPY" Then rate = 1#
            If Not additions.Exists(key) Then
                Set added = New Collection
                additions.Add key, added
                dates.Add key, 0#
            Else
                Set added = additions(key)
            End If
            If dayNo < CDbl(dates(key)) Then Err.Raise vbObjectError + 975, , "追加候補の日付順が不正です。"
            dates(key) = dayNo
            coverageDates(code) = Application.Max(CDbl(coverageDates(code)), dayNo)
            note = MMF銘柄_文字(candidate.Cells(r, 16).Value2) & "／出典：" & MMF銘柄_文字(candidate.Cells(r, 10).Value2) & " p." & MMF銘柄_文字(candidate.Cells(r, 11).Value2) & "／原本行：" & MMF銘柄_文字(candidate.Cells(r, 17).Value2) & "!" & MMF銘柄_文字(candidate.Cells(r, 18).Value2)
            item = Array(dayNo, kind, Empty, Empty, Empty, fx, Empty, Empty, Empty, "'" & note)
            If buy > 0# Then item(2) = buy
            If unitPrice > 0# Then item(3) = unitPrice
            If sell > 0# Then item(4) = sell
            If yen > 0# Then item(6) = yen
            If fxType <> "" Then item(7) = fxType
            If rate > 0# Then item(8) = rate
            added.Add item
        Else
            Err.Raise vbObjectError + 975, , "過去日付・同内容複数等の要確認明細が残っています。試算を中止します。"
        End If
    Next r
    If additions.Count = 0 Then Err.Raise vbObjectError + 975, , "追加対象がありません。"
    If Not mSmokeMode And injectStage = 0 Then Call MMF為替_必要年取得(candidate, True)
    For n = 1 To additions.Count
        If Not MMF銘柄_シート("MMF_TMP_D" & Format$(n, "0000")) Is Nothing Then Err.Raise vbObjectError + 975, , "一時台帳名が衝突しています。"
        If Not MMF銘柄_シート("MMF_TMP_A" & Format$(n, "0000")) Is Nothing Then Err.Raise vbObjectError + 975, , "追記検証台帳名が衝突しています。"
    Next n
    mBusy = True
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating: oldCalculation = Application.Calculation
    captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False: Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    If exportCopy Then
        For Each sh In ThisWorkbook.Sheets
            If sh.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 984, , "既存一時シートが残っています。"
        Next sh
        If mSmokeDiagnostic Then mSmokeStage = "delta_backup"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Call MMF銘柄_差分バックアップ(backupFolder, backupPath)
    End If
    oldVisibility = template.Visible: templateCaptured = True
    template.Visible = xlSheetVisible
    n = 0
    For Each k In additions.Keys
        Set ws = ledgers(k)
        Set added = additions(k)
        Set rows = New Collection
        oldLast = 11
        For col = 1 To 10
            oldLast = Application.Max(oldLast, ws.Cells(ws.Rows.Count, col).End(xlUp).Row)
        Next col
        If oldLast - 11 + added.Count > MAX_TRADES Then Err.Raise vbObjectError + 975, , "追加後の口座明細が上限超過です。"
        opening = Array(ws.Range("B4").Value2, ws.Range("D4").Value2, ws.Range("F4").Value2)
        previous = MMF銘柄_差分試算残高(ws, oldLast)
        If oldLast >= 12 Then historical = ws.Range("K12:Y" & oldLast).Value2
        For r = 12 To oldLast
            item = Array(ws.Cells(r, 1).Value2, ws.Cells(r, 2).Value2, ws.Cells(r, 3).Value2, ws.Cells(r, 4).Value2, ws.Cells(r, 5).Value2, _
                ws.Cells(r, 6).Value2, ws.Cells(r, 7).Value2, ws.Cells(r, 8).Value2, ws.Cells(r, 9).Value2, ws.Cells(r, 10).Value2)
            If Not IsEmpty(item(9)) Then item(9) = "'" & CStr(item(9))
            rows.Add item
        Next r
        For Each item In added
            rows.Add item
        Next item
        n = n + 1
        tmpName = "MMF_TMP_D" & Format$(n, "0000")
        label = CStr(ws.Range("B3").Value2): ccy = CStr(ws.Range("F3").Value2)
        If mSmokeDiagnostic Then mSmokeStage = "delta_rebuild"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Call MMF銘柄_作成台帳(template, tmpName, label, ccy, rows, created, opening)
        Set trial = MMF銘柄_シート(tmpName)
        If trial Is Nothing Then Err.Raise vbObjectError + 975, , "一時台帳の生成に失敗しました。"
        For r = 12 To oldLast
            For col = 11 To 25
                If Not MMF銘柄_差分計算一致(historical(r - 11, col - 10), trial.Cells(r, col).Value2) Then Err.Raise vbObjectError + 975, , ws.Name & "!" & r & "：過去計算結果が再現できません。"
            Next col
        Next r
        qty = CDbl(previous(0))
        For r = oldLast + 1 To 11 + rows.Count
            qty = qty + MMF銘柄_数値(trial.Cells(r, "C").Value2) - MMF銘柄_数値(trial.Cells(r, "E").Value2)
            current = MMF銘柄_差分試算残高(trial, r)
            If Abs(qty - CDbl(current(0))) > 0.000001 Then Err.Raise vbObjectError + 975, , "試算の残高数量が一致しません。"
        Next r
        If mSmokeDiagnostic Then mSmokeStage = "delta_append"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Call MMF銘柄_差分追記検証(ws, trial, added, oldLast, "MMF_TMP_A" & Format$(n, "0000"), created)
        acct = MMF銘柄_口座種別(ws)
        code = CStr(ix.Cells(MMF銘柄_登録行(ws), 1).Value2)
        result = Array("'" & code, "'" & label, ccy, acct, added.Count, previous(0), previous(1), previous(2), current(0), current(1), current(2), Empty)
        If acct = "一般口座" And CDbl(current(0)) > 0# Then result(11) = CDbl(current(2)) / CDbl(current(0))
        results.Add result
        finalStates(k) = current
        rebuiltLedgers.Add k, trial
        Set appended = MMF銘柄_シート("MMF_TMP_A" & Format$(n, "0000"))
        If appended Is Nothing Then Err.Raise vbObjectError + 981, , "末尾追記台帳がありません。"
        appendedLedgers.Add k, appended
    Next k
    Call MMF銘柄_差分中断地点(injectStage, 1)
    ' 追加なしの口座・銘柄も含めて原本最終残高を検証する。
    For Each k In names.Keys
        code = CStr(k)
        evidence = snapshots(code)
        If CDbl(evidence(0)) < CDbl(coverageDates(code)) Then Err.Raise vbObjectError + 975, , "原本基準日が取引・残高基準日より前です。"
        genState = finalStates(code & Chr$(30) & "一般口座")
        specState = finalStates(code & Chr$(30) & "特定口座")
        combinedQty = CDbl(genState(0)) + CDbl(specState(0))
        If Abs(combinedQty - CDbl(evidence(1))) > 0.000001 Then Err.Raise vbObjectError + 975, , "原本期末数量と両口座合計が不一致：" & code
        reconciled.Add Array("'" & code, "'" & CStr(names(code)), CStr(currencies(code)), evidence(0), evidence(1), genState(0), specState(0), combinedQty, combinedQty - CDbl(evidence(1)), "'" & evidence(2), "'" & evidence(3), "数量一致")
    Next k
    Call MMF銘柄_差分口座別照合(candidate, ledgers, finalStates, scopeYear, True)
    If mSmokeDiagnostic Then mSmokeStage = "delta_history"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    historyCount = MMF銘柄_差分履歴検証(review, candidate, additions, created)
    Call MMF銘柄_差分中断地点(injectStage, 2)
    ' 末尾追記した実体を使用し、履歴・全件再計算・集計を同じ状態で検証する。
    If mSmokeDiagnostic Then mSmokeStage = "delta_integrated"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    integratedCount = MMF銘柄_差分一体照合(ledgers, appendedLedgers, rebuiltLedgers, finalStates, checked + historyCount)
    If mSmokeDiagnostic Then mSmokeStage = "delta_summary"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    summaryCount = MMF銘柄_差分まとめ検証(ix, ledgers, appendedLedgers, created)
    Call MMF銘柄_差分中断地点(injectStage, 3)
    If injectStage <> 0 Then Err.Raise vbObjectError + 983, , "指定中断地点に到達しませんでした。"
    If mSmokeDiagnostic Then mSmokeStage = "delta_copy"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If exportCopy And mSmokeMode And ThisWorkbook.Name = "smoke.xlsm" Then
        Call MMF銘柄_正式反映計画試験(ix, review, ledgers, appendedLedgers, checked + historyCount, backupPath)
    End If
    If exportCopy Then Call MMF銘柄_差分複製出力(ix, review, ledgers, appendedLedgers, created, backupPath, oldVisibility, exportPath)
    If mSmokeDiagnostic Then mSmokeStage = "copy_returned"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    ' 一時台帳をすべて削除してから結果表を作成する。
    ix.Activate
    For Each trial In created
        trial.Delete
    Next trial
    Set created = New Collection
    If prepareBackup Then
        ' 一時台帳を含めない。元の表示状態に戻してからバックアップする。
        template.Visible = oldVisibility
        templateCaptured = False
        If Not exportCopy Then Call MMF銘柄_差分バックアップ(backupFolder, backupPath)
    End If
    Set out = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    out.Name = reportName
    out.Range("A1").Value2 = reportName & "（未反映・申告資料不可）"
    If prepareBackup Then
        out.Range("AA1").Value2 = "バックアップ作成・再読込確認（正式反映不可）"
        out.Range("AA2").Value2 = "'" & backupPath
        out.Range("AA3").Value2 = "再試算後の変更は未確認。正式反映時に再検証と新規バックアップが必要です。"
        out.Columns("AA").ColumnWidth = 65
    End If
    out.Range("A2").Value2 = "追加対象口座の試算と全銘柄の原本期末数量照合を表示。円貨簿価の外部照合・正式反映は未実施です。"
    out.Range("A3").Value2 = "全件再計算と複製台帳への末尾追記・復元試験を比較。既存台帳を変更・保存しません。"
    out.Range("AA5").Value2 = "複製取込確認表の履歴追加・再取込照合件数（未反映）"
    out.Range("AA6").Value2 = historyCount
    out.Range("AA7").Value2 = "一時まとめ表の全3表示単位・照合済銘柄数（未反映）"
    out.Range("AA8").Value2 = summaryCount
    out.Range("AA9").Value2 = "一体照合済みの全履歴件数（未反映）"
    out.Range("AA10").Value2 = integratedCount
    If exportCopy Then
        out.Range("AA11").Value2 = "反映試験ファイル（申告不可・マクロ実行再検証待ち）"
        out.Range("AA12").Value2 = "'" & exportPath
    End If
    out.Columns("AA").ColumnWidth = 65
    out.Range("A4:L4").Value = Array("銘柄コード", "銘柄名", "通貨", "口座", "追加件数", "従前数量", "従前外貨簿価", "従前円貨簿価", "試算数量", "試算外貨簿価", "試算円貨簿価", "一般口座取得単価（円）")
    ReDim data(1 To results.Count, 1 To 12)
    For r = 1 To results.Count
        result = results(r)
        For col = 1 To 12
            data(r, col) = result(col - 1)
        Next col
    Next r
    out.Range("A5").Resize(results.Count, 12).Value2 = data
    out.Range("N1").Value2 = "全銘柄・原本期末数量照合（試算時点）"
    out.Range("N4:Y4").Value = Array("銘柄コード", "銘柄名", "通貨", "原本基準日", "原本期末数量", "一般数量", "特定数量", "合計数量", "差額", "出典PDF", "PDF頁", "判定")
    ReDim data(1 To reconciled.Count, 1 To 12)
    For r = 1 To reconciled.Count
        result = reconciled(r)
        For col = 1 To 12
            data(r, col) = result(col - 1)
        Next col
    Next r
    out.Range("N5").Resize(reconciled.Count, 12).Value2 = data
    out.Range("Q5:Q" & 4 + reconciled.Count).NumberFormat = "yyyy/mm/dd"
    out.Columns("N:Y").ColumnWidth = 20
    out.Columns("O").ColumnWidth = 42
    out.Columns("W").ColumnWidth = 40
    out.Range("N4:Y4").Interior.Color = RGB(31, 70, 95)
    out.Range("N4:Y4").Font.Color = vbWhite
    out.Columns("A:B").ColumnWidth = 42
    out.Columns("C:L").ColumnWidth = 20
    out.Range("A4:L4").Interior.Color = RGB(31, 70, 95)
    out.Range("A4:L4").Font.Color = vbWhite
    out.Range("A4:L" & 4 + results.Count).AutoFilter
    out.Protect Password:="1234", AllowFiltering:=True
    out.Activate
    GoTo Finish
Failed:
    failureNumber = Err.Number
    msg = Err.Description
    On Error Resume Next
    If Not ix Is Nothing Then ix.Activate
    If Not out Is Nothing Then
        If Not MMF銘柄_差分一時削除(out) Then cleanupFailed = True
    End If
    For Each trial In created
        Err.Clear
        If Not MMF銘柄_差分一時削除(trial) Then cleanupFailed = True
        If Err.Number <> 0 Then cleanupFailed = True
    Next trial
Finish:
    On Error Resume Next
    If templateCaptured Then template.Visible = oldVisibility
    If captured Then
        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreen
        Application.DisplayAlerts = oldAlerts
        Application.EnableEvents = oldEvents
    End If
    mBusy = False
    On Error GoTo 0
    If cleanupFailed Then msg = msg & "／一時台帳の削除失敗。保存せず状態を確認してください。"
    If injectStage <> 0 Then
        If failureNumber = vbObjectError + 982 And Not cleanupFailed And msg = "意図的な一体処理中断：" & CStr(injectStage) Then
            probeResult = "PASS"
        Else
            probeResult = "FAIL：" & msg
        End If
        Exit Sub
    End If
    If mSmokeMode Then
        If msg <> "" Then Err.Raise vbObjectError + 986, , msg
        If exportPath = "" Then Err.Raise vbObjectError + 986, , "合成試験の複製出力がありません。"
        probeResult = exportPath
        Exit Sub
    End If
    If msg <> "" Then
        If backupPath <> "" Then msg = msg & vbCrLf & "バックアップ候補は削除しません：" & backupPath
        If exportPath <> "" Then msg = msg & vbCrLf & "試験出力候補（申告不可）：" & exportPath
        MsgBox "差分追加試算を中止しました：" & msg, vbExclamation
    ElseIf exportCopy Then
        MsgBox "反映試験ファイルを作成しました。元ブックの正式台帳は未反映です。申告資料不可：" & vbCrLf & exportPath, vbInformation
    ElseIf prepareBackup Then
        MsgBox "再試算とバックアップの再読込確認が完了しました。正式反映は行っていません。", vbInformation
    End If
End Sub

' 既に明細と残高を照合した原本から、最後の残高の実値と出典を保持する。
Private Function MMF銘柄_差分原本末(ByVal balance As Worksheet, ByVal sheetName As String, ByVal ccy As String) As Variant
    Dim r As Long, last As Long, hit As Long, dayNo As Double, qty As Double, pdf As String, page As String
    last = balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
    For r = 6 To last
        If MMF銘柄_文字(balance.Cells(r, 2).Value2) = MMF銘柄_原本残高名(balance, sheetName) And MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then hit = r
    Next r
    If hit = 0 Then Err.Raise vbObjectError + 975, , "原本期末残高がありません。"
    dayNo = MMF銘柄_差分日(balance.Cells(hit, 1).Value2)
    If MMF銘柄_文字(balance.Cells(hit, 4).Value2) = "" Then Err.Raise vbObjectError + 975, , "原本期末数量が空欄です。"
    qty = MMF銘柄_数値(balance.Cells(hit, 4).Value2)
    pdf = MMF銘柄_文字(balance.Cells(hit, 11).Value2): page = MMF銘柄_文字(balance.Cells(hit, 12).Value2)
    If pdf = "" Or page = "" Then Err.Raise vbObjectError + 975, , "原本期末残高の出典が不足しています。"
    MMF銘柄_差分原本末 = Array(dayNo, qty, pdf, page)
End Function

' 全履歴を含む更新原本だけを対象にする。期間限定・欠落・新規銘柄は別工程。
Private Sub MMF銘柄_差分口座別照合(ByVal candidate As Worksheet, ByVal ledgers As Object, _
                                    ByVal states As Object, ByVal scopeYear As Long, ByVal closing As Boolean)
    Dim r As Long, c As Long, code As String, key As String, acct As String
    Dim actual As Double, state As Variant, ws As Worksheet, marker As String
    marker = MMF銘柄_文字(candidate.Range("BA1").Value2)
    If marker = "" Then Exit Sub
    If marker <> "口座別原本証跡 v1" Or scopeYear <= 0 Or Not candidate.ProtectContents Then _
        Err.Raise vbObjectError + 975, , "口座別原本証跡の形式・期間が不正です。"
    Call MMF銘柄_値入力を確認(candidate.Range("BA1:BD" & candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row))
    If Not candidate.Range("BA1").Locked Then Err.Raise vbObjectError + 975, , "口座別原本証跡の保護が不正です。"
    For r = 5 To candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row
        code = MMF銘柄_文字(candidate.Cells(r, "Y").Value2)
        For c = 0 To 1
            acct = IIf(c = 0, "一般口座", "特定口座")
            key = code & Chr$(30) & acct
            If Not ledgers.Exists(key) Or Not states.Exists(key) Then Err.Raise vbObjectError + 975, , "口座別原本証跡の対象がありません。"
            If closing Then
                state = states(key)
                actual = CDbl(state(0))
            Else
                Set ws = ledgers(key)
                actual = MMF銘柄_年初数量(ws, scopeYear)
            End If
            With candidate.Cells(r, 53 + c + IIf(closing, 2, 0))
                If Not .Locked Or MMF銘柄_文字(.Value2) = "" Or Not IsNumeric(.Value2) Then _
                    Err.Raise vbObjectError + 975, , "口座別原本数量の証跡が不正です。"
                If Abs(actual - MMF銘柄_数値(.Value2)) > 0.000001 Then _
                    Err.Raise vbObjectError + 975, , "原本と口座別数量が不一致：" & code & " " & acct
            End With
        Next c
    Next r
End Sub

Private Function MMF銘柄_差分証跡読込(ByVal candidate As Worksheet, ByVal names As Object, ByVal currencies As Object, ByVal openingTotals As Object) As Object
    Dim result As Object, headers As Variant, last As Long, r As Long, c As Long
    Dim code As String, pdf As String, page As String, dayNo As Double, qty As Double, baseQty As Double
    If CStr(candidate.Range("Y1").Value2) <> "差分原本残高証跡 v1" Then Err.Raise vbObjectError + 975, , "原本残高証跡付きの差分候補を作成してください。"
    If candidate.Range("Y2").HasFormula Or MMF銘柄_文字(candidate.Range("Y2").Value2) = "" Then Err.Raise vbObjectError + 975, , "既存明細の欠落件数を確認できません。"
    If MMF銘柄_数値(candidate.Range("Y2").Value2) <> 0# Then Err.Raise vbObjectError + 975, , "今回原本にない既存明細があります。全履歴を含む原本で試算してください。"
    headers = Array("銘柄コード", "銘柄名", "通貨", "原本基準日", "原本期末数量", "出典PDF", "PDF頁", "原本期首数量")
    For c = 25 To 32
        If MMF銘柄_文字(candidate.Cells(4, c).Value2) <> headers(c - 25) Then Err.Raise vbObjectError + 975, , "原本残高証跡の形式が不正です。"
    Next c
    last = candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row
    If last <> 4 + names.Count Then Err.Raise vbObjectError + 975, , "原本と既存の銘柄集合が一致しません。"
    Set result = CreateObject("Scripting.Dictionary")
    For r = 5 To last
        For c = 25 To 32
            If candidate.Cells(r, c).HasFormula Or Not candidate.Cells(r, c).Locked Then Err.Raise vbObjectError + 975, , "原本証跡の数式・保護が不正です。"
            If MMF銘柄_文字(candidate.Cells(r, c).Value2) = "" Then Err.Raise vbObjectError + 975, , "原本証跡が空欄です。"
        Next c
        code = MMF銘柄_文字(candidate.Cells(r, 25).Value2)
        If Not names.Exists(code) Or result.Exists(code) Then Err.Raise vbObjectError + 975, , "原本銘柄が未登録または重複しています。"
        If MMF銘柄_文字(candidate.Cells(r, 26).Value2) <> CStr(names(code)) Or MMF銘柄_文字(candidate.Cells(r, 27).Value2) <> CStr(currencies(code)) Then Err.Raise vbObjectError + 975, , "原本証跡の銘柄名・通貨が不一致です。"
        dayNo = MMF銘柄_差分日(candidate.Cells(r, 28).Value2)
        qty = MMF銘柄_数値(candidate.Cells(r, 29).Value2)
        pdf = MMF銘柄_文字(candidate.Cells(r, 30).Value2): page = MMF銘柄_文字(candidate.Cells(r, 31).Value2)
        baseQty = MMF銘柄_数値(candidate.Cells(r, 32).Value2)
        If Abs(baseQty - CDbl(openingTotals(code))) > 0.000001 Then Err.Raise vbObjectError + 975, , "原本期首数量と既存両口座の照合基準数量が不一致です。"
        If CStr(candidate.Range("AG1").Value2) = "翌年限定 v1" Or CStr(candidate.Range("AG1").Value2) = "年内限定 v1" Then
            If Year(CDate(dayNo)) <> CLng(candidate.Range("AG2").Value2) Then Err.Raise vbObjectError + 987, , "翌年原本の期末基準日が対象年外です。"
        End If
        result.Add code, Array(dayNo, qty, pdf, page)
    Next r
    Set MMF銘柄_差分証跡読込 = result
End Function

' バックアップはユーザー指定の固定ローカルドライブ上に新規フォルダを作成。
' SaveCopyAs で現在の未保存入力も含む複製を作る。元ブックの Save/SaveAs は行わない。
Private Sub MMF銘柄_差分バックアップ(ByVal folder As String, ByRef backupPath As String)
    Dim fs As Object, drive As Object, newFolder As Object
    Dim copyBook As Workbook, checkSheet As Worksheet, ws As Worksheet
    Dim targetFolder As String, fileName As String, stem As String, oldSecurity As Long, captured As Boolean
    Dim n As Long, msg As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not folder Like "[A-Za-z]:\*" Then Err.Raise vbObjectError + 976, , "固定ローカルドライブを選択してください。"
    If Not fs.FolderExists(folder) Then Err.Raise vbObjectError + 976, , "保存先がありません。"
    Set drive = fs.GetDrive(fs.GetDriveName(folder))
    If drive.DriveType <> 2 Then Err.Raise vbObjectError + 976, , "ネットワーク・リムーバブルドライブは対象外です。"
    stem = "MMF_差分反映前_" & Format$(Now, "yyyymmdd_hhnnss")
    For n = 0 To 99
        targetFolder = fs.BuildPath(folder, stem & "_" & Format$(n, "00"))
        If Not fs.FolderExists(targetFolder) And Not fs.FileExists(targetFolder) Then Exit For
    Next n
    If n > 99 Then Err.Raise vbObjectError + 976, , "バックアップ用フォルダを作成できません。"
    ' CreateFolder は既存フォルダに対して失敗する。上書きしない。
    Set newFolder = fs.CreateFolder(targetFolder)
    fileName = "MMF_差分反映前_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & Format$(n, "00") & ".xlsm"
    If StrComp(fileName, ThisWorkbook.Name, vbTextCompare) = 0 Then fileName = "copy_" & fileName
    backupPath = fs.BuildPath(newFolder.Path, fileName)
    If fs.FileExists(backupPath) Then Err.Raise vbObjectError + 976, , "既存ファイルを上書きしません。"
    ThisWorkbook.SaveCopyAs backupPath
    If Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 976, , "バックアップファイルが作成されていません。"
    If fs.GetFile(backupPath).Size <= 0 Then Err.Raise vbObjectError + 976, , "バックアップファイルが空です。"
    oldSecurity = Application.AutomationSecurity
    captured = True
    Application.AutomationSecurity = 3
    Set copyBook = Application.Workbooks.Open(Filename:=backupPath, UpdateLinks:=0, ReadOnly:=True)
    If Not copyBook.ReadOnly Or copyBook.Date1904 <> ThisWorkbook.Date1904 Or copyBook.FileFormat <> ThisWorkbook.FileFormat Then Err.Raise vbObjectError + 976, , "バックアップ形式が一致しません。"
    If copyBook.Worksheets.Count <> ThisWorkbook.Worksheets.Count Then Err.Raise vbObjectError + 976, , "バックアップのシート数が不一致です。"
    For Each ws In ThisWorkbook.Worksheets
        Set checkSheet = copyBook.Worksheets(ws.Name)
    Next ws
    Set checkSheet = copyBook.Worksheets(INDEX_NAME)
    If CStr(checkSheet.Range("A1").Value2) <> INDEX_TITLE Then Err.Raise vbObjectError + 976, , "バックアップの銘柄一覧が不正です。"
    Set checkSheet = copyBook.Worksheets(REVIEW_SHEET)
    If CStr(checkSheet.Range("A1").Value2) <> REVIEW_TITLE Then Err.Raise vbObjectError + 976, , "バックアップの取込確認表が不正です。"
    copyBook.Close SaveChanges:=False
    Set copyBook = Nothing
    Application.AutomationSecurity = oldSecurity
    Exit Sub
Failed:
    msg = Err.Description
    On Error Resume Next
    If Not copyBook Is Nothing Then copyBook.Close SaveChanges:=False
    If captured Then Application.AutomationSecurity = oldSecurity
    On Error GoTo 0
    Err.Raise vbObjectError + 976, , "バックアップの作成・再読込確認に失敗：" & msg
End Sub

' 追記の試験は登録済み台帳の複製だけで実行する。実機検証前に本番へ接続しない。
Private Sub MMF銘柄_差分追記検証(ByVal original As Worksheet, ByVal rebuilt As Worksheet, _
    ByVal added As Collection, ByVal oldLast As Long, ByVal tmpName As String, ByVal created As Collection)
    Dim target As Worksheet, oldFormulas As Variant, afterFormulas As Variant, r As Long, col As Long, lastRow As Long
    Dim probeError As Long, originalInput As Variant, originalResult As Variant, originalFormulas As Variant
    mScopedAppendStage = "bounds"
    lastRow = oldLast + added.Count
    If oldLast < 11 Or added.Count < 1 Or lastRow > 11 + MAX_TRADES Then Err.Raise vbObjectError + 977, , "追記範囲が不正です。"
    If oldLast >= 12 Then
        originalInput = original.Range("A12:J" & oldLast).Value2
        originalResult = original.Range("K12:Y" & oldLast).Value2
        originalFormulas = original.Range("K12:Y" & oldLast).FormulaR1C1
    End If
    mScopedAppendStage = "copy"
    Set target = MMF銘柄_複製新規特定(original)
    If target Is original Then Err.Raise vbObjectError + 977, , "元台帳を複製できませんでした。"
    created.Add target
    mScopedAppendStage = "rename"
    target.Name = tmpName
    target.Visible = xlSheetVisible
    If target.ProtectContents Then target.Unprotect Password:="1234"
    mScopedAppendStage = "clonepre"
    Call MMF銘柄_差分複製過年度確認(original, target, oldLast, originalInput, originalResult, originalFormulas, True)
    mScopedAppendStage = "snapshot"
    oldFormulas = target.Range("K" & oldLast + 1 & ":Y" & lastRow).FormulaR1C1
    ' 意図的な中断で書込後の復元経路を試験してから、正常追記を実施する。
    mScopedAppendStage = "probe"
    On Error Resume Next
    Call MMF銘柄_差分追記本体(target, rebuilt, added, oldLast, True)
    probeError = Err.Number
    Err.Clear
    On Error GoTo 0
    If probeError <> vbObjectError + 978 Then Err.Raise vbObjectError + 977, , "追記の中断・復元試験が成立しません。"
    mScopedAppendStage = "rollbackinput"
    If Application.CountA(target.Range("A" & oldLast + 1 & ":J" & lastRow)) <> 0 Then Err.Raise vbObjectError + 977, , "中断後に入力値が残っています。"
    mScopedAppendStage = "rollbackformula"
    afterFormulas = target.Range("K" & oldLast + 1 & ":Y" & lastRow).FormulaR1C1
    For r = 1 To added.Count
        For col = 1 To 15
            mScopedAppendStage = "rollbackformula" & LCase$(Chr$(64 + col))
            If Not MMF銘柄_差分計算一致(oldFormulas(r, col), afterFormulas(r, col)) Then Err.Raise vbObjectError + 977, , "中断後に計算式が復元されていません。"
        Next col
    Next r
    mScopedAppendStage = "cloneafterrollback"
    Call MMF銘柄_差分複製過年度確認(original, target, oldLast, originalInput, originalResult, originalFormulas, True)
    mScopedAppendStage = "write"
    Call MMF銘柄_差分追記本体(target, rebuilt, added, oldLast, False)
    mScopedAppendStage = "cloneafterwrite"
    Call MMF銘柄_差分複製過年度確認(original, target, oldLast, originalInput, originalResult, originalFormulas, False)
    mScopedAppendStage = "compare"
    ' 原本を変更せず、全行について全件再計算方式と照合する。
    For r = 12 To lastRow
        For col = 1 To 25
            mScopedAppendStage = IIf(r <= oldLast, "comparepast", "comparenew") & LCase$(Chr$(64 + col))
            If Not MMF銘柄_差分計算一致(rebuilt.Cells(r, col).Value2, target.Cells(r, col).Value2) Then _
                Err.Raise vbObjectError + 977, , "末尾追記と全件再計算が不一致：" & target.Cells(r, col).Address(False, False)
        Next col
    Next r
    mScopedAppendStage = "original"
    For r = 12 To oldLast
        For col = 1 To 10
            mScopedAppendStage = "originalinput" & LCase$(Chr$(64 + col))
            If Not MMF銘柄_差分計算一致(originalInput(r - 11, col), original.Cells(r, col).Value2) Then Err.Raise vbObjectError + 977, , "元台帳の入力値が変化しました。"
        Next col
        For col = 11 To 25
            mScopedAppendStage = "originalresult" & LCase$(Chr$(64 + col))
            If Not MMF銘柄_差分計算一致(originalResult(r - 11, col - 10), original.Cells(r, col).Value2) Then Err.Raise vbObjectError + 977, , "元台帳の計算結果が変化しました。"
        Next col
    Next r
End Sub

' 追記対象は一時複製に限定。既存登録台帳への書込を拒否する。
' 書込範囲は空のA:Jと、対応するK:Yだけ。エラー時は入力消去と式復元を行う。

' Only a disposable worksheet may be rebound. The registered ledger's
' historical formulas, inputs and cached results are the acceptance oracle.
Private Sub MMF銘柄_差分複製過年度確認(ByVal original As Worksheet, ByVal target As Worksheet, _
    ByVal oldLast As Long, ByVal inputs As Variant, ByVal results As Variant, _
    ByVal formulas As Variant, ByVal allowRebind As Boolean)
    Dim r As Long, c As Long, key As Variant, candidate As Variant, actual As Variant
    Dim rebind As Boolean, probe As String, prefix As String
    prefix = mScopedAppendStage
    If Not (original.Parent Is ThisWorkbook) Or Not (target.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 977, , "過年度照合のブックが不正です。"
    If target Is original Or Not target.Name Like "MMF_TMP_A####" Or MMF銘柄_登録行(target) <> 0 Then Err.Raise vbObjectError + 977, , "過年度照合は一時台帳のみ可能です。"
    For Each key In Array("B3", "F3", "B4", "D4", "F4")
        mScopedAppendStage = prefix & "header"
        If Not MMF銘柄_差分計算一致(original.Range(CStr(key)).Value2, target.Range(CStr(key)).Value2) Then _
            Err.Raise vbObjectError + 977, , "複製台帳の期首情報が不一致です。"
    Next key
    If oldLast < 12 Then Exit Sub
    mScopedAppendStage = prefix & "inputs"
    Call MMF銘柄_差分保全配列(inputs, target.Range("A12:J" & oldLast).Value2)
    candidate = target.Range("K12:Y" & oldLast).FormulaR1C1
    target.Calculate
    actual = target.Range("K12:Y" & oldLast).Value2
    For r = 1 To oldLast - 11
        For c = 1 To 15
            If Not MMF銘柄_差分計算一致(formulas(r, c), candidate(r, c)) Or _
               Not MMF銘柄_差分計算一致(results(r, c), actual(r, c)) Then rebind = True
        Next c
    Next r
    If rebind And allowRebind Then
        mScopedAppendStage = prefix & "rebind"
        ' Preserve precisely the registered ledger's formulas, not inferred
        ' opening balances or reconstructed historical amounts.
        target.Range("K12:Y" & oldLast).FormulaR1C1 = formulas
        Application.CalculateFullRebuild
        target.Calculate
    End If
    candidate = target.Range("K12:Y" & oldLast).FormulaR1C1
    actual = target.Range("K12:Y" & oldLast).Value2
    For r = 1 To oldLast - 11
        For c = 1 To 15
            mScopedAppendStage = prefix & "formula" & LCase$(Chr$(74 + c))
            If Not MMF銘柄_差分計算一致(formulas(r, c), candidate(r, c)) Then _
                Err.Raise vbObjectError + 977, , "複製台帳の過年度計算式が不一致です。"
            mScopedAppendStage = prefix & "value" & LCase$(Chr$(74 + c))
            If Not MMF銘柄_差分計算一致(results(r, c), actual(r, c)) Then _
                Err.Raise vbObjectError + 977, , "複製台帳の過年度残高が不一致です。"
        Next c
    Next r
    mScopedAppendStage = prefix & "original"
    Call MMF銘柄_差分保全配列(inputs, original.Range("A12:J" & oldLast).Value2)
    Call MMF銘柄_差分保全配列(formulas, original.Range("K12:Y" & oldLast).FormulaR1C1)
    Call MMF銘柄_差分保全配列(results, original.Range("K12:Y" & oldLast).Value2)
End Sub

Private Sub MMF銘柄_差分追記本体(ByVal target As Worksheet, ByVal rebuilt As Worksheet, _
    ByVal added As Collection, ByVal oldLast As Long, ByVal injectFailure As Boolean)
    Dim inputRange As Range, calcRange As Range, oldFormulas As Variant, newFormulas As Variant
    Dim data() As Variant, item As Variant, r As Long, col As Long, lastRow As Long
    Dim writeStarted As Boolean, savedError As Long, savedMessage As String, restoreFailed As Boolean
    Dim needsRecalc As Boolean, canonicalFormulas As Variant, actualFormulas As Variant, priorFormulas As Variant
    On Error GoTo Failed
    mScopedAppendStage = "bodyguard"
    If Not (target.Parent Is ThisWorkbook) Or Not (rebuilt.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 977, , "追記検証ブックが不正です。"
    If Not target.Name Like "MMF_TMP_A####" Or MMF銘柄_登録行(target) <> 0 Then Err.Raise vbObjectError + 977, , "正式台帳への追記はまだ許可されていません。"
    If Not rebuilt.Name Like "MMF_TMP_D####" Then Err.Raise vbObjectError + 977, , "全件再計算台帳が不正です。"
    lastRow = oldLast + added.Count
    If oldLast < 11 Or added.Count < 1 Or lastRow > 11 + MAX_TRADES Then Err.Raise vbObjectError + 977, , "追記範囲が不正です。"
    Set inputRange = target.Range("A" & oldLast + 1 & ":J" & lastRow)
    Set calcRange = target.Range("K" & oldLast + 1 & ":Y" & lastRow)
    mScopedAppendStage = "bodyempty"
    If Application.CountA(inputRange) <> 0 Then Err.Raise vbObjectError + 977, , "追記先に既存入力があります。"
    mScopedAppendStage = "bodyformulas"
    oldFormulas = calcRange.FormulaR1C1
    If oldLast >= 12 Then priorFormulas = target.Range("K12:Y" & oldLast).FormulaR1C1
    newFormulas = rebuilt.Range("K" & oldLast + 1 & ":Y" & lastRow).FormulaR1C1
    mScopedAppendStage = "bodyprepare"
    ReDim data(1 To added.Count, 1 To 10)
    For r = 1 To added.Count
        item = added(r)
        For col = 1 To 10
            data(r, col) = item(col - 1)
        Next col
        For col = 1 To 15
            If InStr(1, CStr(newFormulas(r, col)), rebuilt.Name, vbTextCompare) > 0 Then Err.Raise vbObjectError + 977, , "一時台帳への直接参照を転記できません。"
        Next col
    Next r
    writeStarted = True
    mScopedAppendStage = "bodyinput"
    inputRange.Value2 = data
    mScopedAppendStage = "bodyformula"
    calcRange.FormulaR1C1 = newFormulas
    mScopedAppendStage = "bodyinject"
    If injectFailure Then Err.Raise vbObjectError + 978, , "意図的な追記中断試験"
    mScopedAppendStage = "bodycalculate"
    target.Calculate
    mScopedAppendStage = "bodyvalidate"
    ' The independent rebuild uses the same row addresses. Verify literal inputs
    ' before any calculation recovery; never accept coerced values or formulas.
    For r = oldLast + 1 To lastRow
        For col = 1 To 10
            mScopedAppendStage = "bodyinputformula" & LCase$(Chr$(64 + col))
            If target.Cells(r, col).HasFormula Then Err.Raise vbObjectError + 977, , "追記入力に数式があります。"
            mScopedAppendStage = "bodyinputvalue" & LCase$(Chr$(64 + col))
            If Not MMF銘柄_差分計算一致(rebuilt.Cells(r, col).Value2, target.Cells(r, col).Value2) Then _
                Err.Raise vbObjectError + 977, , "追記入力と全件再計算入力が不一致です。"
        Next col
        If MMF銘柄_文字(target.Cells(r, "K").Value2) <> "OK" Then needsRecalc = True
    Next r
    If needsRecalc Then
        ' A copied/reopened sheet can retain a different dependency graph.
        ' Re-enter the already validated formulas using the identical A1 addresses,
        ' and calculate the whole used ledger chain, not just the new cells.
        mScopedAppendStage = "bodyrecover"
        canonicalFormulas = rebuilt.Range("K" & oldLast + 1 & ":Y" & lastRow).Formula
        For r = 1 To added.Count
            For col = 1 To 15
                If InStr(1, CStr(canonicalFormulas(r, col)), rebuilt.Name, vbTextCompare) > 0 Then _
                    Err.Raise vbObjectError + 977, , "一時台帳への直接参照を転記できません。"
            Next col
        Next r
        calcRange.Formula = canonicalFormulas
        If oldLast >= 12 Then target.Range("K12:Y" & oldLast).FormulaR1C1 = priorFormulas
        Application.CalculateFullRebuild
        target.Range("K12:Y" & lastRow).Calculate
        target.Calculate
    End If
    mScopedAppendStage = "bodyformulaequal"
    actualFormulas = calcRange.FormulaR1C1
    For r = 1 To added.Count
        For col = 1 To 15
            If Not MMF銘柄_差分計算一致(newFormulas(r, col), actualFormulas(r, col)) Then _
                Err.Raise vbObjectError + 977, , "追記計算式が全件再計算と不一致です。"
        Next col
    Next r
    For r = oldLast + 1 To lastRow
        If MMF銘柄_文字(target.Cells(r, "K").Value2) <> "OK" Then
            mScopedAppendStage = "bodyinvalidk"
            If IsError(target.Cells(r, "K").Value2) Then mScopedAppendStage = "bodykerror"
            If Not target.Cells(r, "K").HasFormula Then mScopedAppendStage = "bodykformula"
            If r > 12 Then
                If Not MMF銘柄_差分計算一致(rebuilt.Cells(r - 1, "K").Value2, target.Cells(r - 1, "K").Value2) Then mScopedAppendStage = "bodypriork"
                For col = 20 To 22
                    If Not MMF銘柄_差分計算一致(rebuilt.Cells(r - 1, col).Value2, target.Cells(r - 1, col).Value2) Then mScopedAppendStage = "bodypriorbalance"
                Next col
            End If
            If Not MMF銘柄_差分計算一致(rebuilt.Cells(r, "L").Value2, target.Cells(r, "L").Value2) Then mScopedAppendStage = "bodyrate"
            Err.Raise vbObjectError + 977, , "追記先の計算に失敗しました。"
        End If
    Next r
    Exit Sub
Failed:
    savedError = Err.Number: savedMessage = Err.Description
    If writeStarted Then
        On Error Resume Next
        Err.Clear
        inputRange.ClearContents
        If Err.Number <> 0 Then restoreFailed = True
        Err.Clear
        calcRange.FormulaR1C1 = oldFormulas
        If Err.Number <> 0 Then restoreFailed = True
        Err.Clear
        target.Calculate
        If Err.Number <> 0 Then restoreFailed = True
        On Error GoTo 0
    End If
    If restoreFailed Then mScopedAppendStage = "bodyrestore"
    If restoreFailed Then Err.Raise vbObjectError + 977, , "追記範囲の復元に失敗しました。"
    Err.Raise savedError, , savedMessage
End Sub

' 履歴の追記も一時複製に限定し、既存確認表の出典・確認値を変更しない。
Private Function MMF銘柄_差分履歴検証(ByVal review As Worksheet, ByVal candidate As Worksheet, _
    ByVal additions As Object, ByVal created As Collection) As Long
    Dim target As Worksheet, oldData As Variant, expected As Variant, item As Variant, fields As Variant, data() As Variant
    Dim counts As Object, seen As Object, newCounts As Object, offsets As Object, added As Collection
    Dim lastOld As Long, last As Long, total As Long, r As Long, c As Long, n As Long, col As Long
    Dim key As String, signature As String, note As String, k As Variant, cutoff As Double, v As Variant
    If Not (review.Parent Is ThisWorkbook) Or Not (candidate.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 979, , "履歴検証ブックが不正です。"
    If review.Name <> REVIEW_SHEET Or Not review.ProtectContents Then Err.Raise vbObjectError + 979, , "取込確認表が不正です。"
    If Not MMF銘柄_シート("MMF_TMP_H0001") Is Nothing Then Err.Raise vbObjectError + 979, , "一時履歴名が衝突しています。"
    lastOld = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    last = candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row
    Set offsets = CreateObject("Scripting.Dictionary")
    For Each k In additions.Keys
        Set added = additions(k)
        total = total + added.Count
        offsets.Add k, 0&
    Next k
    If lastOld < 5 Or total < 1 Or lastOld + total > 100004 Then Err.Raise vbObjectError + 979, , "履歴追記範囲が不正です。"
    oldData = review.Range("A5:W" & lastOld).Value2
    ReDim data(1 To total, 1 To 23)
    For r = 5 To last
        If MMF銘柄_文字(candidate.Cells(r, 1).Value2) = "追加候補・未確認" Then
            key = MMF銘柄_文字(candidate.Cells(r, 2).Value2) & Chr$(30) & MMF銘柄_文字(candidate.Cells(r, 19).Value2)
            If Not additions.Exists(key) Then Err.Raise vbObjectError + 979, , "履歴追加の口座が不正です。"
            Set added = additions(key)
            offsets(key) = CLng(offsets(key)) + 1
            item = added(CLng(offsets(key)))
            note = Mid$(CStr(item(9)), 2)
            ' 試算済みの入力値・出典を、既存取込確認表と同じ23列へ変換する。
            expected = Array(candidate.Cells(r, 2).Value2, candidate.Cells(r, 3).Value2, candidate.Cells(r, 4).Value2, _
                candidate.Cells(r, 19).Value2, item(0), item(1), item(2), item(3), item(4), item(5), item(6), item(7), item(8), note, _
                Empty, candidate.Cells(r, 23).Value2, candidate.Cells(r, 17).Value2, candidate.Cells(r, 18).Value2, _
                candidate.Cells(r, 10).Value2, candidate.Cells(r, 11).Value2, _
                MMF銘柄_原本口座候補(MMF銘柄_文字(candidate.Cells(r, 16).Value2)) & "（参考）", _
                candidate.Cells(r, 14).Value2, candidate.Cells(r, 15).Value2)
            n = n + 1
            If n > total Then Err.Raise vbObjectError + 979, , "履歴追加件数が不一致です。"
            For c = 1 To 23
                v = expected(c - 1)
                If VarType(v) = vbString Then
                    If Len(CStr(v)) > 0 Then data(n, c) = "'" & CStr(v)
                Else
                    data(n, c) = v
                End If
            Next c
        End If
    Next r
    If n <> total Then Err.Raise vbObjectError + 979, , "履歴追加件数が不一致です。"
    For Each k In additions.Keys
        Set added = additions(k)
        If CLng(offsets(k)) <> added.Count Then Err.Raise vbObjectError + 979, , "口座別履歴追加件数が不一致です。"
    Next k
    Set target = MMF銘柄_複製新規特定(review)
    If target Is review Then Err.Raise vbObjectError + 979, , "正式確認表への書込は禁止です。"
    created.Add target
    target.Name = "MMF_TMP_H0001"
    target.Visible = xlSheetVisible
    If target.ProtectContents Then target.Unprotect Password:="1234"
    If Application.CountA(target.Range("A" & lastOld + 1 & ":W" & lastOld + total)) <> 0 Then Err.Raise vbObjectError + 979, , "履歴追記先が空欄ではありません。"
    target.Range("A" & lastOld + 1).Resize(total, 23).Value2 = data
    target.Range("E" & lastOld + 1 & ":E" & lastOld + total & ",V" & lastOld + 1 & ":V" & lastOld + total).NumberFormat = "yyyy/mm/dd"
    For r = 5 To lastOld
        For c = 1 To 23
            Call MMF銘柄_差分セル照合(target.Cells(r, c), oldData(r - 4, c))
            Call MMF銘柄_差分セル照合(review.Cells(r, c), oldData(r - 4, c))
        Next c
    Next r
    For n = 1 To total
        For c = 1 To 23
            v = data(n, c)
            If VarType(v) = vbString Then v = Mid$(CStr(v), 2)
            Call MMF銘柄_差分セル照合(target.Cells(lastOld + n, c), v)
        Next c
    Next n
    If review.Cells(review.Rows.Count, "A").End(xlUp).Row <> lastOld Then Err.Raise vbObjectError + 979, , "正式確認表の件数が変化しました。"
    ' 再取込時と同じ署名・件数消費を使い、今回原本の全明細が一致候補になることを検証。
    Set counts = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    Set newCounts = CreateObject("Scripting.Dictionary")
    For r = 5 To lastOld + total
        cutoff = Application.Max(cutoff, MMF銘柄_差分日(target.Cells(r, 5).Value2))
        signature = MMF銘柄_差分署名(Array(target.Cells(r, 1).Value2, target.Cells(r, 2).Value2, target.Cells(r, 3).Value2, _
            MMF銘柄_差分日(target.Cells(r, 5).Value2), target.Cells(r, 6).Value2, _
            MMF銘柄_数値(target.Cells(r, 7).Value2), MMF銘柄_数値(target.Cells(r, 8).Value2), MMF銘柄_数値(target.Cells(r, 9).Value2), _
            MMF銘柄_数値(target.Cells(r, 10).Value2), target.Cells(r, 19).Value2, target.Cells(r, 20).Value2, target.Cells(r, 22).Value2, target.Cells(r, 23).Value2))
        MMF銘柄_差分加算 counts, signature
    Next r
    For r = 5 To last
        signature = MMF銘柄_差分署名(Array(candidate.Cells(r, 2).Value2, candidate.Cells(r, 3).Value2, candidate.Cells(r, 4).Value2, _
            MMF銘柄_差分日(candidate.Cells(r, 5).Value2), candidate.Cells(r, 6).Value2, _
            MMF銘柄_数値(candidate.Cells(r, 7).Value2), MMF銘柄_数値(candidate.Cells(r, 12).Value2), MMF銘柄_数値(candidate.Cells(r, 8).Value2), _
            MMF銘柄_数値(candidate.Cells(r, 9).Value2), candidate.Cells(r, 10).Value2, candidate.Cells(r, 11).Value2, candidate.Cells(r, 14).Value2, candidate.Cells(r, 15).Value2))
        If MMF銘柄_差分分類(counts, seen, newCounts, signature, MMF銘柄_差分日(candidate.Cells(r, 5).Value2), cutoff) <> "取込確認表一致候補" Then _
            Err.Raise vbObjectError + 979, , "履歴追記後の再取込で不一致が発生しました。"
    Next r
    target.Protect Password:="1234", AllowFiltering:=True
    MMF銘柄_差分履歴検証 = total
End Function

' 変更銘柄だけを対象に、両口座の複製と専用出力で既存まとめ処理を試す。
Private Function MMF銘柄_差分まとめ検証(ByVal ix As Worksheet, ByVal ledgers As Object, _
    ByVal rebuiltLedgers As Object, ByVal created As Collection, Optional ByVal offset As Long = 0) As Long
    Dim r As Long, n As Long, code As String, genKey As String, specKey As String, suffix As String
    Dim gen As Worksheet, spec As Worksheet, sourceWs As Worksheet, out As Worksheet, originalOut As Worksheet
    Dim mode As Variant, oldMode As String, oldData As Variant, addr As String, afterData As Variant, i As Long, c As Long
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        genKey = code & Chr$(30) & "一般口座"
        specKey = code & Chr$(30) & "特定口座"
        If rebuiltLedgers.Exists(genKey) Or rebuiltLedgers.Exists(specKey) Then
            n = n + 1
            suffix = Format$(n + offset, "0000")
            Set originalOut = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 6).Value2))
            If originalOut Is Nothing Then Err.Raise vbObjectError + 980, , "既存まとめ表がありません。"
            If Not MMF銘柄_まとめ対象(originalOut) Then Err.Raise vbObjectError + 980, , "既存まとめ表の登録が不正です。"
            addr = originalOut.UsedRange.Address
            oldData = originalOut.Range(addr).Formula
            oldMode = MMF銘柄_文字(originalOut.Range("K5").Value2)
            If oldMode <> "年次" And oldMode <> "月次" And oldMode <> "明細" Then Err.Raise vbObjectError + 980, , "既存まとめ表の表示単位が不正です。"
            Set sourceWs = ledgers(genKey)
            If rebuiltLedgers.Exists(genKey) Then Set sourceWs = rebuiltLedgers(genKey)
            Set gen = MMF銘柄_差分まとめ複製(sourceWs, "MMF_TMP_G" & suffix, created)
            Set sourceWs = ledgers(specKey)
            If rebuiltLedgers.Exists(specKey) Then Set sourceWs = rebuiltLedgers(specKey)
            Set spec = MMF銘柄_差分まとめ複製(sourceWs, "MMF_TMP_S" & suffix, created)
            If Not MMF銘柄_シート("MMF_TMP_M" & suffix) Is Nothing Then Err.Raise vbObjectError + 980, , "一時まとめ表名が衝突しています。"
            Set out = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            created.Add out
            out.Name = "MMF_TMP_M" & suffix
            For Each mode In Array("年次", "月次", "明細")
                out.Range("K5").Value2 = CStr(mode)
                If Not MMF口座_まとめ更新(True, Nothing, gen, spec, out) Then Err.Raise vbObjectError + 980, , "一時まとめ表の再生成に失敗：" & code
                If CStr(out.Range("K5").Value2) <> CStr(mode) Then Err.Raise vbObjectError + 980, , "まとめ表の表示単位が不一致です。"
                Call MMF銘柄_差分まとめ行照合(gen, spec, out)
            Next mode
            ' 最後に利用者の既存表示単位を復元して検証。正式まとめ表は書き換えない。
            out.Range("K5").Value2 = oldMode
            If Not MMF口座_まとめ更新(True, Nothing, gen, spec, out) Then Err.Raise vbObjectError + 980, , "既存表示単位の再生成に失敗しました。"
            Call MMF銘柄_差分まとめ行照合(gen, spec, out)
            If originalOut.UsedRange.Address <> addr Then Err.Raise vbObjectError + 980, , "正式まとめ表の範囲が変化しました。"
            afterData = originalOut.Range(addr).Formula
            For i = 1 To UBound(oldData, 1)
                For c = 1 To UBound(oldData, 2)
                    If Not MMF銘柄_差分計算一致(oldData(i, c), afterData(i, c)) Then Err.Raise vbObjectError + 980, , "正式まとめ表の内容が変化しました。"
                Next c
            Next i
        End If
    Next r
    If n = 0 Then Err.Raise vbObjectError + 980, , "まとめ試算対象がありません。"
    MMF銘柄_差分まとめ検証 = n
End Function

Private Function MMF銘柄_差分まとめ複製(ByVal sourceWs As Worksheet, ByVal tmpName As String, ByVal created As Collection) As Worksheet
    Dim target As Worksheet
    If Not (sourceWs.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 980, , "まとめ試算元が不正です。"
    If Not MMF銘柄_シート(tmpName) Is Nothing Then Err.Raise vbObjectError + 980, , "一時口座名が衝突しています。"
    Set target = MMF銘柄_複製新規特定(sourceWs)
    created.Add target
    target.Name = tmpName
    target.Visible = xlSheetVisible
    Set MMF銘柄_差分まとめ複製 = target
End Function

' まとめの全行を、口座台帳の時系列（同日一般→特定）を独立に消費して照合する。
Private Sub MMF銘柄_差分まとめ行照合(ByVal gen As Worksheet, ByVal spec As Worksheet, ByVal out As Worksheet)
    Dim ws As Worksheet, nextRow(1 To 2) As Long, lastRow(1 To 2) As Long, qty(1 To 2) As Double, cost(1 To 2) As Double
    Dim dates(1 To 2) As Double, inc(1 To 2) As Double, wanted(1 To 2) As Double
    Dim r As Long, i As Long, c As Long, chosen As Long, consumed As Long, dayStart As Double, dayEnd As Double
    Dim d As Double, firstDay As Double, lastDay As Double, v As Variant, delta As Double
    For i = 1 To 2
        If i = 1 Then Set ws = gen Else Set ws = spec
        qty(i) = MMF銘柄_数値(ws.Range("B4").Value2)
        cost(i) = MMF銘柄_数値(ws.Range("F4").Value2)
        lastRow(i) = 11
        For c = 1 To 10
            lastRow(i) = Application.Max(lastRow(i), ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
        Next c
        nextRow(i) = MMF銘柄_台帳入力次行(ws, 12, lastRow(i))
    Next i
    If CStr(out.Range("H5").Value2) <> "合計取得費（円）" Then Err.Raise vbObjectError + 980, , "H列の集計仕様が不一致です。"
    For r = 6 To out.Cells(out.Rows.Count, "A").End(xlUp).Row
        dayStart = MMF銘柄_差分日(out.Cells(r, "A").Value2)
        If IsEmpty(out.Cells(r, "B").Value2) Then
            For i = 1 To 2
                If i = 1 Then Set ws = gen Else Set ws = spec
                If nextRow(i) <= lastRow(i) Then
                    If MMF銘柄_差分日(ws.Cells(nextRow(i), "A").Value2) <= dayStart Then Err.Raise vbObjectError + 980, , "まとめ基準日に未集計の取引があります。"
                End If
            Next i
            Call MMF銘柄_差分まとめ数値(out.Cells(r, "D").Value2, qty(2))
            Call MMF銘柄_差分まとめ数値(out.Cells(r, "E").Value2, qty(1))
        Else
            dayEnd = MMF銘柄_差分日(out.Cells(r, "B").Value2)
            wanted(1) = CDbl(out.Cells(r, "E").Value2): wanted(2) = CDbl(out.Cells(r, "D").Value2)
            inc(1) = 0#: inc(2) = 0#: firstDay = 0#: lastDay = 0#
            Do
                For i = 1 To 2
                    dates(i) = 3000000#
                    If i = 1 Then Set ws = gen Else Set ws = spec
                    If nextRow(i) <= lastRow(i) Then dates(i) = MMF銘柄_差分日(ws.Cells(nextRow(i), "A").Value2)
                Next i
                chosen = 1
                If dates(2) < dates(1) Then chosen = 2
                d = dates(chosen)
                If d > dayEnd Or d < dayStart Then Err.Raise vbObjectError + 980, , "まとめ取引日が台帳と不一致です。"
                If chosen = 1 Then Set ws = gen Else Set ws = spec
                delta = MMF銘柄_数値(ws.Cells(nextRow(chosen), "C").Value2) - MMF銘柄_数値(ws.Cells(nextRow(chosen), "E").Value2)
                If delta * wanted(chosen) <= 0# Then Err.Raise vbObjectError + 980, , "まとめの口座別増減方向が不一致です。"
                inc(chosen) = inc(chosen) + delta
                If Abs(inc(chosen)) > Abs(wanted(chosen)) + 0.0000001 Then Err.Raise vbObjectError + 980, , "まとめの口座別増減数量が不一致です。"
                qty(chosen) = MMF銘柄_数値(ws.Cells(nextRow(chosen), "T").Value2)
                cost(chosen) = MMF銘柄_数値(ws.Cells(nextRow(chosen), "V").Value2)
                nextRow(chosen) = MMF銘柄_台帳入力次行(ws, nextRow(chosen) + 1, lastRow(chosen))
                consumed = consumed + 1
                If firstDay = 0# Then firstDay = d
                lastDay = d
                If Abs(inc(1) - wanted(1)) <= 0.0000001 And Abs(inc(2) - wanted(2)) <= 0.0000001 Then Exit Do
            Loop
            If firstDay <> dayStart Or lastDay <> dayEnd Then Err.Raise vbObjectError + 980, , "まとめの開始・終了日が不一致です。"
        End If
        v = out.Cells(r, "F").Value2
        If qty(1) = 0# Then
            If IsError(v) Then Err.Raise vbObjectError + 980, , "F列がエラーです。"
            If Len(CStr(v)) <> 0 Then Err.Raise vbObjectError + 980, , "一般口座数量ゼロ時のF列が空欄ではありません。"
        Else
            Call MMF銘柄_差分まとめ数値(v, cost(1) / qty(1))
        End If
        Call MMF銘柄_差分まとめ数値(out.Cells(r, "G").Value2, qty(1) + qty(2))
        Call MMF銘柄_差分まとめ数値(out.Cells(r, "H").Value2, cost(1) + cost(2))
    Next r
    If nextRow(1) <= lastRow(1) Or nextRow(2) <= lastRow(2) Then
        Err.Raise vbObjectError + 980, , "まとめ表に未集計の取引があります。"
    End If
    Call MMF銘柄_差分まとめ数値(out.Range("K4").Value2, CDbl(consumed))
End Sub

Private Sub MMF銘柄_差分まとめ数値(ByVal v As Variant, ByVal expected As Double)
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Err.Raise vbObjectError + 980, , "まとめ表の数値が不足しています。"
    If Not IsNumeric(v) Or VarType(v) = vbString Or VarType(v) = vbBoolean Then Err.Raise vbObjectError + 980, , "まとめ表の数値形式が不正です。"
    If Abs(CDbl(v) - expected) > Application.Max(0.0000001, Abs(expected) * 0.000000000001) Then Err.Raise vbObjectError + 980, , "まとめ表の数値が台帳と不一致です。"
End Sub

' 一体照合は更新済み一時履歴を実際の末尾追記コピーに対して全件照合する。
' 未変更口座は読取りのみ。変更口座は全件再計算コピーとも比較する。
Private Function MMF銘柄_差分一体照合(ByVal ledgers As Object, ByVal appendedLedgers As Object, _
    ByVal rebuiltLedgers As Object, ByVal finalStates As Object, ByVal expectedCount As Long) As Long
    Dim history As Worksheet, ws As Worksheet, original As Worksheet, rebuilt As Worksheet
    Dim actualLedgers As Object, nextRows As Object, key As String, k As Variant, r As Long, c As Long, rowNo As Long, last As Long
    Dim item As Variant, state As Variant, expected As Variant, ccy As String, acct As String, kind As String, note As String
    Dim buy As Double, sell As Double, unitPrice As Double, fx As Double, yen As Double, rate As Double, fxType As String
    Set history = MMF銘柄_シート("MMF_TMP_H0001")
    If history Is Nothing Then Err.Raise vbObjectError + 981, , "更新済み一時履歴がありません。"
    If Not history.ProtectContents Then Err.Raise vbObjectError + 981, , "一時履歴の保護が不正です。"
    If appendedLedgers.Count <> rebuiltLedgers.Count Or appendedLedgers.Count = 0 Then Err.Raise vbObjectError + 981, , "追記と再計算の口座数が不一致です。"
    Set actualLedgers = CreateObject("Scripting.Dictionary")
    Set nextRows = CreateObject("Scripting.Dictionary")
    For Each k In ledgers.Keys
        Set original = ledgers(k)
        Set ws = original
        If appendedLedgers.Exists(k) Then
            If Not rebuiltLedgers.Exists(k) Then Err.Raise vbObjectError + 981, , "全件再計算台帳がありません。"
            Set ws = appendedLedgers(k)
            Set rebuilt = rebuiltLedgers(k)
            If Not ws.Name Like "MMF_TMP_A####" Or Not rebuilt.Name Like "MMF_TMP_D####" Or MMF銘柄_登録行(ws) <> 0 Then Err.Raise vbObjectError + 981, , "一体照合の台帳が不正です。"
            If ws Is original Then Err.Raise vbObjectError + 981, , "正式台帳への反映は禁止です。"
            For Each item In Array("B3", "F3", "B4", "D4", "F4")
                Call MMF銘柄_差分セル照合(ws.Range(CStr(item)), original.Range(CStr(item)).Value2)
            Next item
        ElseIf rebuiltLedgers.Exists(k) Then
            Err.Raise vbObjectError + 981, , "末尾追記台帳がありません。"
        End If
        actualLedgers.Add k, ws
        nextRows.Add k, 12&
    Next k
    last = history.Cells(history.Rows.Count, "A").End(xlUp).Row
    If last - 4 <> expectedCount Then Err.Raise vbObjectError + 981, , "一体照合の履歴件数が不一致です。"
    For r = 5 To last
        acct = MMF銘柄_文字(history.Cells(r, 4).Value2)
        key = MMF銘柄_文字(history.Cells(r, 1).Value2) & Chr$(30) & acct
        If Not actualLedgers.Exists(key) Then Err.Raise vbObjectError + 981, , "一時履歴に未登録口座があります。"
        Set ws = actualLedgers(key)
        rowNo = MMF銘柄_台帳入力次行(ws, CLng(nextRows(key)))
        If rowNo > 11 + MAX_TRADES Then Err.Raise vbObjectError + 981, , "一体照合の口座明細が上限超過です。"
        Call MMF銘柄_差分セル照合(ws.Range("B3"), history.Cells(r, 2).Value2)
        Call MMF銘柄_差分セル照合(ws.Range("F3"), history.Cells(r, 3).Value2)
        ccy = MMF銘柄_文字(history.Cells(r, 3).Value2)
        kind = MMF銘柄_文字(history.Cells(r, 6).Value2)
        buy = MMF銘柄_数値(history.Cells(r, 7).Value2): unitPrice = MMF銘柄_数値(history.Cells(r, 8).Value2)
        sell = MMF銘柄_数値(history.Cells(r, 9).Value2): fx = MMF銘柄_数値(history.Cells(r, 10).Value2)
        yen = MMF銘柄_数値(history.Cells(r, 11).Value2): fxType = MMF銘柄_文字(history.Cells(r, 12).Value2)
        rate = MMF銘柄_数値(history.Cells(r, 13).Value2): note = MMF銘柄_文字(history.Cells(r, 14).Value2)
        If MMF銘柄_差分入力状態(ccy, acct, fx, yen, fxType, rate, MMF銘柄_文字(history.Cells(r, 16).Value2)) <> "入力確認済候補" Then Err.Raise vbObjectError + 981, , "一時履歴の確認入力が不正です。"
        If ccy = "JPY" Then rate = 1#
        item = Array(MMF銘柄_差分日(history.Cells(r, 5).Value2), kind, Empty, Empty, Empty, fx, Empty, Empty, Empty, Empty)
        If buy > 0# Then item(2) = buy
        If unitPrice > 0# Then item(3) = unitPrice
        If sell > 0# Then item(4) = sell
        If yen > 0# Then item(6) = yen
        If fxType <> "" Then item(7) = fxType
        If rate > 0# Then item(8) = rate
        If note <> "" Then item(9) = note
        For c = 1 To 10
            Call MMF銘柄_差分セル照合(ws.Cells(rowNo, c), item(c - 1))
        Next c
        If MMF銘柄_文字(ws.Cells(rowNo, "K").Value2) <> "OK" Then Err.Raise vbObjectError + 981, , "一体照合の入力判定が不正です。"
        If appendedLedgers.Exists(key) Then
            Set rebuilt = rebuiltLedgers(key)
            For c = 1 To 25
                If Not MMF銘柄_差分計算一致(ws.Cells(rowNo, c).Value2, rebuilt.Cells(rowNo, c).Value2) Then Err.Raise vbObjectError + 981, , "一体照合の全件再計算結果が不一致です。"
            Next c
        End If
        nextRows(key) = rowNo + 1
        MMF銘柄_差分一体照合 = MMF銘柄_差分一体照合 + 1
    Next r
    For Each k In actualLedgers.Keys
        Set ws = actualLedgers(k)
        last = 11
        For c = 1 To 10
            last = Application.Max(last, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
        Next c
        If last <> CLng(nextRows(k)) - 1 Then Err.Raise vbObjectError + 981, , "一時履歴と台帳の件数が不一致です。"
        state = MMF銘柄_差分試算残高(ws, last)
        expected = finalStates(k)
        For c = 0 To 2
            If Not MMF銘柄_差分計算一致(state(c), expected(c)) Then Err.Raise vbObjectError + 981, , "一体照合の最終残高が不一致です。"
        Next c
    Next k
End Function

' 診断専用。通常処理では注入しない。バックアップ・正式反映・結果表作成も行わない。
Private Sub MMF銘柄_差分中断地点(ByVal injectStage As Long, ByVal currentStage As Long)
    If injectStage = currentStage Then Err.Raise vbObjectError + 982, , "意図的な一体処理中断：" & CStr(currentStage)
End Sub

' 削除済みの参照を再削除しない。名前検索で利用者の既存シートを削除しない。
Private Function MMF銘柄_差分一時削除(ByVal target As Worksheet) As Boolean
    Dim live As Worksheet
    On Error GoTo Failed
    For Each live In ThisWorkbook.Worksheets
        If live Is target Then
            live.Delete
            Exit For
        End If
    Next live
    For Each live In ThisWorkbook.Worksheets
        If live Is target Then Exit Function
    Next live
    MMF銘柄_差分一時削除 = True
Failed:
End Function

' 利用者または実機テストから明示的に実行する診断。差分候補の入力確認が必要。
Public Function MMFDeltaRollbackSelfTest() As String
    Dim roster As Object, contents As Object, ix As Worksheet, ws As Worksheet, sh As Object, activeBefore As Object
    Dim r As Long, c As Long, stage As Long, probeResult As String, cellsTotal As Double, oldEvents As Boolean
    Dim oldAlerts As Boolean, oldScreen As Boolean, oldCalculation As XlCalculation, oldSecurity As Long
    Dim captured As Boolean, savedNumber As Long, savedMessage As String
    If mBusy Then Err.Raise vbObjectError + 983, , "別の処理が実行中です。"
    On Error GoTo Failed
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 983, , "銘柄一覧が必要です。"
    Set roster = CreateObject("Scripting.Dictionary")
    Set contents = CreateObject("Scripting.Dictionary")
    For Each sh In ThisWorkbook.Sheets
        If sh.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 983, , "既存一時シートが残っています。自動削除しません。"
        roster.Add sh.Name, CLng(sh.Visible)
    Next sh
    Call MMF銘柄_差分保全記録(ix, contents, cellsTotal)
    Set ws = MMF銘柄_シート(REVIEW_SHEET)
    Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
    Set ws = MMF銘柄_シート(OPENING_SHEET)
    Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
    Set ws = MMF銘柄_シート("差分取込候補")
    Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
    Set ws = MMF銘柄_シート("MMF取引台帳")
    Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        For c = 4 To 6
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
        Next c
    Next r
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating: oldCalculation = Application.Calculation
    oldSecurity = Application.AutomationSecurity
    Set activeBefore = ActiveSheet
    captured = True
    For stage = 1 To 3
        probeResult = ""
        Call MMF銘柄_差分試算本体(False, stage, probeResult)
        If probeResult <> "PASS" Then Err.Raise vbObjectError + 983, , "中断地点" & stage & "：" & probeResult
        Call MMF銘柄_差分保全照合(roster, contents)
        If mBusy Or Application.EnableEvents <> oldEvents Or Application.DisplayAlerts <> oldAlerts Or _
            Application.ScreenUpdating <> oldScreen Or Application.Calculation <> oldCalculation Or _
            Application.AutomationSecurity <> oldSecurity Then Err.Raise vbObjectError + 983, , "中断後にExcel設定が復元されていません。"
    Next stage
    Application.EnableEvents = False
    activeBefore.Activate
    Application.EnableEvents = oldEvents
    MMFDeltaRollbackSelfTest = "PASS"
    Exit Function
Failed:
    savedNumber = Err.Number: savedMessage = Err.Description
    If captured Then
        On Error Resume Next
        Application.EnableEvents = False
        activeBefore.Activate
        Application.Calculation = oldCalculation
        Application.DisplayAlerts = oldAlerts
        Application.ScreenUpdating = oldScreen
        Application.AutomationSecurity = oldSecurity
        Application.EnableEvents = oldEvents
        On Error GoTo 0
    End If
    Err.Raise savedNumber, , savedMessage & "／保存せず既存台帳を確認してください。"
End Function

Public Sub MMF銘柄_差分全体復元試験()
    Dim result As String
    On Error GoTo Failed
    If MsgBox("3段階の中断試験を実行します。正式反映・保存は行いません。続行しますか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    result = MMFDeltaRollbackSelfTest()
    MsgBox "全体中断試験：" & result & "（正式反映なし）", vbInformation
    Exit Sub
Failed:
    MsgBox "全体中断試験：FAIL" & vbCrLf & Err.Description, vbExclamation
End Sub

' 大規模な UsedRange の無制限読込を避ける。上限超過は合格扱いしない。
Private Sub MMF銘柄_差分保全記録(ByVal ws As Worksheet, ByVal contents As Object, ByRef cellsTotal As Double)
    Dim area As Range
    If ws Is Nothing Then Err.Raise vbObjectError + 983, , "保全確認対象シートがありません。"
    If contents.Exists(ws.Name) Then Err.Raise vbObjectError + 983, , "保全確認対象が重複しています。"
    Set area = ws.UsedRange
    cellsTotal = cellsTotal + CDbl(area.Cells.CountLarge)
    If cellsTotal > 2000000# Then Err.Raise vbObjectError + 983, , "保全診断のセル上限を超えています。小規模な検証ブックを使用してください。"
    contents.Add ws.Name, Array(area.Address, area.Formula, area.Value2, ws.ProtectContents, ws.ProtectDrawingObjects, ws.ProtectScenarios)
End Sub

Private Sub MMF銘柄_差分保全照合(ByVal roster As Object, ByVal contents As Object)
    Dim sh As Object, ws As Worksheet, k As Variant, record As Variant
    If ThisWorkbook.Sheets.Count <> roster.Count Then Err.Raise vbObjectError + 983, , "中断後のシート件数が不一致です。"
    For Each sh In ThisWorkbook.Sheets
        If Not roster.Exists(sh.Name) Then Err.Raise vbObjectError + 983, , "中断後に新規シートが残っています。"
        If CLng(sh.Visible) <> CLng(roster(sh.Name)) Then Err.Raise vbObjectError + 983, , "中断後のシート表示状態が不一致です。"
    Next sh
    For Each k In contents.Keys
        Set ws = MMF銘柄_シート(CStr(k))
        If ws Is Nothing Then Err.Raise vbObjectError + 983, , "中断後に既存シートがありません。"
        record = contents(k)
        If ws.UsedRange.Address <> CStr(record(0)) Then Err.Raise vbObjectError + 983, , "中断後の使用範囲が不一致です。"
        If ws.ProtectContents <> CBool(record(3)) Or ws.ProtectDrawingObjects <> CBool(record(4)) Or ws.ProtectScenarios <> CBool(record(5)) Then Err.Raise vbObjectError + 983, , "中断後のシート保護が不一致です。"
        Call MMF銘柄_差分保全配列(record(1), ws.Range(CStr(record(0))).Formula)
        Call MMF銘柄_差分保全配列(record(2), ws.Range(CStr(record(0))).Value2)
    Next k
End Sub

Private Sub MMF銘柄_差分保全配列(ByVal priorValue As Variant, ByVal laterValue As Variant)
    Dim r As Long, c As Long
    If IsArray(priorValue) <> IsArray(laterValue) Then Err.Raise vbObjectError + 983, , "中断後のセル範囲が不一致です。"
    If IsArray(priorValue) Then
        If UBound(priorValue, 1) <> UBound(laterValue, 1) Or UBound(priorValue, 2) <> UBound(laterValue, 2) Then Err.Raise vbObjectError + 983, , "中断後のセル件数が不一致です。"
        For r = 1 To UBound(priorValue, 1)
            For c = 1 To UBound(priorValue, 2)
                Call MMF銘柄_差分保全値(priorValue(r, c), laterValue(r, c))
            Next c
        Next r
    Else
        Call MMF銘柄_差分保全値(priorValue, laterValue)
    End If
End Sub

Private Sub MMF銘柄_差分保全値(ByVal priorValue As Variant, ByVal laterValue As Variant)
    If VarType(priorValue) <> VarType(laterValue) Then Err.Raise vbObjectError + 983, , "中断後のセル型が不一致です。"
    If IsEmpty(priorValue) Or IsNull(priorValue) Then Exit Sub
    If IsError(priorValue) Then
        If CStr(priorValue) = CStr(laterValue) Then Exit Sub
    ElseIf VarType(priorValue) = vbBoolean Then
        If CBool(priorValue) = CBool(laterValue) Then Exit Sub
    ElseIf MMF銘柄_差分計算一致(priorValue, laterValue) Then
        Exit Sub
    End If
    Err.Raise vbObjectError + 983, , "中断後の既存セル内容が不一致です。"
End Sub

' 元ブックは一時シートを含む状態で SaveCopyAs するだけ。登録シートの書込み先は別ブックに限定。
' マクロ無効・手動計算で保存構造を検証する。再読込後のUDF計算は別途実機検証が必要。
Private Function MMF銘柄_差分反映計画(ByVal ix As Worksheet, ByVal review As Worksheet, ByVal ledgers As Object, ByVal appendedLedgers As Object, Optional ByVal offset As Long = 0) As Object
    Dim plan As Object, k As Variant, src As Worksheet, original As Worksheet
    Dim lastOld As Long, lastNew As Long, c As Long, r As Long, n As Long, lastSummary As Long
    Dim code As String, genKey As String, specKey As String
    Set plan = CreateObject("Scripting.Dictionary")
    For Each k In appendedLedgers.Keys
        Set src = appendedLedgers(k)
        Set original = ledgers(k)
        lastOld = 11: lastNew = 11
        For c = 1 To 10
            lastOld = Application.Max(lastOld, original.Cells(original.Rows.Count, c).End(xlUp).Row)
            lastNew = Application.Max(lastNew, src.Cells(src.Rows.Count, c).End(xlUp).Row)
        Next c
        If lastNew <= lastOld Then Err.Raise vbObjectError + 984, , "反映試験の追記範囲が不正です。"
        plan.Add original.Name, Array(src.Name, "A" & lastOld + 1 & ":Y" & lastNew, "ledger")
    Next k
    Set src = MMF銘柄_シート("MMF_TMP_H0001")
    If src Is Nothing Then Err.Raise vbObjectError + 984, , "一時履歴がありません。"
    lastOld = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    lastNew = src.Cells(src.Rows.Count, "A").End(xlUp).Row
    If lastNew <= lastOld Then Err.Raise vbObjectError + 984, , "反映試験の履歴範囲が不正です。"
    plan.Add review.Name, Array(src.Name, "A" & lastOld + 1 & ":W" & lastNew, "history")
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        genKey = code & Chr$(30) & "一般口座": specKey = code & Chr$(30) & "特定口座"
        If appendedLedgers.Exists(genKey) Or appendedLedgers.Exists(specKey) Then
            n = n + 1
            Set src = MMF銘柄_シート("MMF_TMP_M" & Format$(n + offset, "0000"))
            If src Is Nothing Then Err.Raise vbObjectError + 984, , "一時まとめ表がありません。"
            lastSummary = Application.Max(13, src.Cells(src.Rows.Count, "A").End(xlUp).Row)
            plan.Add MMF銘柄_文字(ix.Cells(r, 6).Value2), Array(src.Name, "A1:K" & lastSummary, "summary")
        End If
    Next r
    Set MMF銘柄_差分反映計画 = plan
End Function

' Run an actual write-and-restore rehearsal only on the existing isolated synthetic CI workbook.
' No ordinary workbook can enter this routine. Formal user-facing commit remains disabled.
Private Sub MMF銘柄_正式反映計画試験(ByVal ix As Worksheet, ByVal review As Worksheet, _
        ByVal ledgers As Object, ByVal appendedLedgers As Object, ByVal expectedCount As Long, ByVal backupPath As String)
    Dim fs As Object, plan As Object, saved As Object, copies As New Collection
    Dim targets As Object, snapshots As Object
    Dim k As Variant, rec As Variant, old As Variant, target As Worksheet, src As Worksheet, snap As Worksheet
    Dim addr As String, restoreAddr As String, n As Long, initialCount As Long, r As Long
    Dim gen As Worksheet, spec As Worksheet, summary As Worksheet
    Dim errNo As Long, errText As String, restoreError As Boolean, started As Boolean
    Dim used As Range, changeRange As Range, restoreRange As Range
    Dim firstR As Long, firstC As Long, lastR As Long, lastC As Long, failureStage As String
    Dim restoreStage As String, restoreCode As Long, phase As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not mSmokeMode Or ThisWorkbook.ReadOnly Or ThisWorkbook.Name <> "smoke.xlsm" Or _
        Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Or Application.Workbooks.Count <> 1 Then _
        Err.Raise vbObjectError + 984, , "正式反映の試験は隔離合成ブックに限定します。"
    If Application.EnableEvents Or Application.DisplayAlerts Or Application.Calculation <> xlCalculationManual Or _
        Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 984, , "正式反映試験の前提が不正です。"
    If mSmokeDiagnostic Then mSmokeOriginalError = 0
    If mSmokeDiagnostic Then mSmokeStage = "inbook_preflight"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    initialCount = MMF銘柄_差分既存照合()
    Set plan = MMF銘柄_差分反映計画(ix, review, ledgers, appendedLedgers)
    Set saved = CreateObject("Scripting.Dictionary")
    Set targets = CreateObject("Scripting.Dictionary")
    Set snapshots = CreateObject("Scripting.Dictionary")
    Application.Calculate
    If Application.CalculationState <> xlDone Then Err.Raise vbObjectError + 984, , "復元試験前の再計算が未完了です。"
    If mSmokeDiagnostic Then mSmokeStage = "inbook_snapshot"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    ' Capture all affected ranges and protections before the first write.
    For Each k In plan.Keys
        rec = plan(k)
        Set target = ThisWorkbook.Worksheets(CStr(k))
        Set src = ThisWorkbook.Worksheets(CStr(rec(0)))
        If Not src.Name Like "MMF_TMP_*" Or target.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 984, , "正式反映計画の対象が不正です。"
        addr = CStr(rec(1))
        restoreAddr = addr
        If CStr(rec(2)) = "summary" Then
            Set used = target.UsedRange
            Set changeRange = target.Range(addr)
            firstR = Application.Min(used.Row, changeRange.Row)
            firstC = Application.Min(used.Column, changeRange.Column)
            lastR = Application.Max(used.Row + used.Rows.Count - 1, changeRange.Row + changeRange.Rows.Count - 1)
            lastC = Application.Max(used.Column + used.Columns.Count - 1, changeRange.Column + changeRange.Columns.Count - 1)
            Set restoreRange = target.Range(target.Cells(firstR, firstC), target.Cells(lastR, lastC))
            restoreAddr = restoreRange.Address
        End If
        If InStr(restoreAddr, ",") > 0 Then Err.Raise vbObjectError + 984, , "復元範囲が連続していません。"
        ' The history plan is strictly append-only. Check the real destination too,
        ' not just the temporary history copy, before any in-book writes.
        If CStr(rec(2)) = "history" Then
            If Application.CountA(target.Range(restoreAddr)) <> 0 Then Err.Raise vbObjectError + 984, , "履歴の追記先に既存入力があります。"
        End If
        n = n + 1
        If Not MMF銘柄_シート("MMF_TMP_R" & Format$(n, "0000")) Is Nothing Then Err.Raise vbObjectError + 984, , "復元用シートが衝突しています。"
        ' Worksheets.Copy can insert before hidden trailing sheets. Use the
        ' object returned by Add and copy only the exact rollback range.
        Set snap = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        copies.Add snap
        snap.Name = "MMF_TMP_R" & Format$(n, "0000")
        If snap Is target Or snap Is src Then Err.Raise vbObjectError + 984, , "退避先が既存シートです。"
        target.Range(restoreAddr).Copy Destination:=snap.Range(restoreAddr)
        If CStr(rec(2)) = "history" Then
            If Application.CountA(snap.Range(restoreAddr)) <> 0 Then Err.Raise vbObjectError + 984, , "履歴の退避先が空欄ではありません。"
        End If
        Call MMF銘柄_差分保全配列(target.Range(restoreAddr).FormulaR1C1, snap.Range(restoreAddr).FormulaR1C1)
        targets.Add CStr(k), target
        snapshots.Add CStr(k), snap
        saved.Add CStr(k), Array(snap.Name, restoreAddr, target.ProtectContents, target.PageSetup.PrintArea, target.PageSetup.PrintTitleRows, target.Range(restoreAddr).FormulaR1C1, target.AutoFilterMode, target.Range(restoreAddr).Value2)
    Next k
    started = True
    If mSmokeDiagnostic Then mSmokeStage = "inbook_apply"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For Each k In plan.Keys
        rec = plan(k)
        Set target = ThisWorkbook.Worksheets(CStr(k))
        Set src = ThisWorkbook.Worksheets(CStr(rec(0)))
        addr = CStr(rec(1))
        If target.ProtectContents Then target.Unprotect Password:="1234"
        If CStr(rec(2)) = "summary" Then
            target.UsedRange.UnMerge
            target.UsedRange.Clear
        End If
        src.Range(addr).Copy Destination:=target.Range(addr)
        If CStr(rec(2)) = "history" Then
            If target.AutoFilterMode Then target.AutoFilterMode = False
            target.Range("A4:W" & target.Cells(target.Rows.Count, "A").End(xlUp).Row).AutoFilter
        ElseIf CStr(rec(2)) = "summary" Then
            target.PageSetup.PrintArea = src.PageSetup.PrintArea
            target.PageSetup.PrintTitleRows = src.PageSetup.PrintTitleRows
        End If
        old = saved(k)
        If CBool(old(2)) Then target.Protect Password:="1234", AllowFiltering:=(CStr(rec(2)) = "history")
        target.Calculate
        Call MMF銘柄_差分保全配列(src.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1)
    Next k
    If mSmokeDiagnostic Then mSmokeStage = "inbook_history"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If MMF銘柄_差分既存照合() <> expectedCount Then Err.Raise vbObjectError + 984, , "正式反映試験の全履歴件数が不一致です。"
    If mSmokeDiagnostic Then mSmokeStage = "inbook_summary"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        Set gen = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 4).Value2))
        Set spec = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 5).Value2))
        Set summary = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 6).Value2))
        Call MMF銘柄_差分まとめ行照合(gen, spec, summary)
    Next r
    GoTo Restore
Failed:
    errNo = Err.Number: errText = Err.Description
    If mSmokeDiagnostic Then mSmokeOriginalError = errNo: failureStage = mSmokeStage
Restore:
    If mSmokeDiagnostic Then mSmokeStage = "inbook_restore"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    On Error Resume Next
    If started Then
        ' Restore all affected sheets before checking any calculated values.
        For Each k In saved.Keys
            Err.Clear
            rec = plan(CStr(k)): old = saved(CStr(k))
            phase = "inbook_restore_ref_" & CStr(rec(2))
            Set target = Nothing: Set snap = Nothing
            Set target = targets(CStr(k))
            Set snap = snapshots(CStr(k))
            If Err.Number = 0 And Not target Is Nothing And Not snap Is Nothing Then
                phase = "inbook_restore_" & CStr(rec(2))
                Call MMF銘柄_正式反映範囲復元(target, snap, rec, old)
            ElseIf Err.Number = 0 Then
                Err.Raise vbObjectError + 984, , "復元シート参照がありません。"
            End If
            If Err.Number <> 0 Then
                If restoreStage = "" Then restoreStage = phase: restoreCode = Err.Number
                restoreError = True
            End If
        Next k
        Err.Clear
        Application.Calculate
        If Err.Number <> 0 Or Application.CalculationState <> xlDone Then
            If restoreStage = "" Then restoreStage = "inbook_restore_calc": restoreCode = Err.Number
            restoreError = True
        End If
        For Each k In saved.Keys
            Err.Clear
            rec = plan(CStr(k)): old = saved(CStr(k))
            Set target = targets(CStr(k))
            addr = CStr(old(1))
            Call MMF銘柄_差分保全配列(old(5), target.Range(addr).FormulaR1C1)
            If Err.Number <> 0 Or target.ProtectContents <> CBool(old(2)) Then
                If restoreStage = "" Then restoreStage = "inbook_restore_formula_" & CStr(rec(2)): restoreCode = Err.Number
                restoreError = True
            End If
            Err.Clear
            Call MMF銘柄_差分保全配列(old(7), target.Range(addr).Value2)
            If Err.Number <> 0 Then
                If restoreStage = "" Then restoreStage = "inbook_restore_value_" & CStr(rec(2)): restoreCode = Err.Number
                restoreError = True
            End If
        Next k
        Err.Clear
        If MMF銘柄_差分既存照合() <> initialCount Or Err.Number <> 0 Then
            If restoreStage = "" Then restoreStage = "inbook_restore_history": restoreCode = Err.Number
            restoreError = True
        End If
    End If
    ix.Activate
    For Each snap In copies
        Err.Clear
        If Not MMF銘柄_差分一時削除(snap) Then
            If restoreStage = "" Then restoreStage = "inbook_restore_cleanup": restoreCode = Err.Number
            restoreError = True
        End If
    Next snap
    Application.CutCopyMode = False
    On Error GoTo 0
    If restoreError Then
        If mSmokeDiagnostic Then
            mSmokeStage = restoreStage
            mSmokeOriginalError = restoreCode
            MMFDeltaWriteCheckpoint
        End If
        Err.Raise vbObjectError + 984, , "正式反映試験の復元が不合格です。バックアップを保持してください。"
    End If
    If errNo <> 0 Then
        If mSmokeDiagnostic Then mSmokeStage = failureStage
        Err.Raise errNo, , errText
    End If
    If mSmokeDiagnostic Then mSmokeStage = "inbook_pass"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
End Sub

' Strict per-sheet restore; the caller continues other restores even if one fails.
Private Sub MMF銘柄_正式反映範囲復元(ByVal target As Worksheet, ByVal snap As Worksheet, ByVal rec As Variant, ByVal old As Variant)
    Dim addr As String
    If Not mSmokeMode Or ThisWorkbook.Name <> "smoke.xlsm" Then Err.Raise vbObjectError + 984, , "隔離試験以外の復元は禁止です。"
    If Not (target.Parent Is ThisWorkbook) Or Not (snap.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 984, , "復元対象が不正です。"
    If Not snap.Name Like "MMF_TMP_R####" Or target.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 984, , "復元シート名が不正です。"
    addr = CStr(old(1))
    If target.ProtectContents Then target.Unprotect Password:="1234"
    If CStr(rec(2)) = "summary" Then
        target.Range(addr).UnMerge
        target.Range(addr).Clear
    End If
    snap.Range(addr).Copy Destination:=target.Range(addr)
    If CStr(rec(2)) = "history" Then
        ' The original history append range was verified empty before writing.
        ' Explicitly clear appended cells, including any empty-text/prefix artifacts.
        ' Keep the snapshot formatting and the existing history above this range.
        If Application.CountA(snap.Range(addr)) <> 0 Then Err.Raise vbObjectError + 984, , "履歴復元元が空欄ではありません。"
        target.Range(addr).ClearContents
        If Application.CountA(target.Range(addr)) <> 0 Then Err.Raise vbObjectError + 984, , "履歴追記範囲を空欄に復元できません。"
        If target.AutoFilterMode Then target.AutoFilterMode = False
        If CBool(old(6)) Then target.Range("A4:W" & target.Cells(target.Rows.Count, "A").End(xlUp).Row).AutoFilter
    ElseIf CStr(rec(2)) = "summary" Then
        target.PageSetup.PrintArea = CStr(old(3))
        target.PageSetup.PrintTitleRows = CStr(old(4))
    End If
    If CBool(old(2)) Then target.Protect Password:="1234", AllowFiltering:=(CStr(rec(2)) = "history")
End Sub


Private Sub MMF銘柄_差分複製出力(ByVal ix As Worksheet, ByVal review As Worksheet, ByVal ledgers As Object, _
    ByVal appendedLedgers As Object, ByVal created As Collection, ByVal backupPath As String, _
    ByVal oldVisibility As XlSheetVisibility, ByRef exportPath As String, Optional ByVal scoped As Worksheet = Nothing)
    Dim fs As Object, copyBook As Workbook, target As Worksheet, src As Worksheet, original As Worksheet, marker As Worksheet
    Dim plan As Object, k As Variant, record As Variant, sh As Worksheet, copied As Worksheet
    Dim folder As String, partialPath As String, finalPath As String, srcAddr As String, destName As String
    Dim copyExcel As Excel.Application, ownedExcel As Boolean, r As Long, c As Long, n As Long, lastOld As Long, lastNew As Long
    Dim code As String, genKey As String, specKey As String, msg As String, lastSummary As Long
    On Error GoTo Failed
    If backupPath = "" Or Application.EnableEvents Or Application.Calculation <> xlCalculationManual Or Application.DisplayAlerts Then Err.Raise vbObjectError + 984, , "複製出力の安全条件が未達です。"
    If mSmokeDiagnostic Then mSmokeStage = "copy_preflight"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 984, , "反映前バックアップがありません。"
    folder = fs.GetParentFolderName(backupPath)
    partialPath = fs.BuildPath(folder, "MMF_反映試験_作業中_申告不可.xlsm")
    finalPath = fs.BuildPath(folder, "MMF_反映試験_申告不可.xlsm")
    If fs.FileExists(partialPath) Or fs.FileExists(finalPath) Then Err.Raise vbObjectError + 984, , "既存試験ファイルを上書きしません。"
    Set marker = MMF銘柄_シート("反映試験・申告不可")
    If Not marker Is Nothing Then
        ' Scoped chains are separate from ordinary/synthetic delta chains.
        If scoped Is Nothing Then
            If Not mSmokeMode Or Not mSmokeChain Then Err.Raise vbObjectError + 984, , "既存試験ブックを再反映できません。"
            Call MMF銘柄_合成連続隔離確認
        Else
            Call MMF銘柄_限定連続条件(marker, scoped)
        End If
    End If
    If mSmokeDiagnostic Then mSmokeStage = "copy_plan"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set plan = MMF銘柄_差分反映計画(ix, review, ledgers, appendedLedgers)
    If Not scoped Is Nothing Then
        If scoped.Name <> "MMF_TMP_Q0001" Or Not (scoped.Parent Is ThisWorkbook) Then Err.Raise vbObjectError + 984, , "期間延長の一時シートが不正です。"
        plan.Add "原本取込範囲", Array(scoped.Name, "A1:O" & scoped.Cells(scoped.Rows.Count, "A").End(xlUp).Row, "scope")
    End If
    If mSmokeDiagnostic Then mSmokeStage = "copy_save_as"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    ThisWorkbook.SaveCopyAs partialPath
    exportPath = partialPath
    If mSmokeDiagnostic Then mSmokeStage = "copy_new_instance"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    ' Never edit a macro-bearing copy in the caller's Excel process.
    Set copyExcel = CreateObject("Excel.Application")
    If copyExcel Is Application Then Err.Raise vbObjectError + 984, , "元Excelの再利用は禁止です。"
    If copyExcel.Hwnd = Application.Hwnd Or copyExcel.Workbooks.Count <> 0 Then Err.Raise vbObjectError + 984, , "専用Excelを確保できません。"
    ownedExcel = True
    copyExcel.Visible = False
    copyExcel.DisplayAlerts = False
    copyExcel.EnableEvents = False
    copyExcel.AskToUpdateLinks = False
    copyExcel.AutomationSecurity = 3
    If mSmokeDiagnostic Then mSmokeStage = "copy_open_write"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyBook = copyExcel.Workbooks.Open(Filename:=partialPath, UpdateLinks:=0, ReadOnly:=False)
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 984, , "元ブックへの反映は禁止です。"
    If copyBook.ReadOnly Or StrComp(copyBook.FullName, partialPath, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 984, , "試験複製の書込み先が不正です。"
    If Not (copyBook.Application Is copyExcel) Or copyBook.ProtectStructure Then Err.Raise vbObjectError + 984, , "試験複製の隔離・構造保護が不正です。"
    copyExcel.Calculation = xlCalculationManual
    copyExcel.CalculateBeforeSave = False
    If mSmokeDiagnostic Then mSmokeStage = "copy_apply"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For Each k In plan.Keys
        destName = CStr(k): record = plan(k)
        Set target = copyBook.Worksheets(destName)
        Set copied = copyBook.Worksheets(CStr(record(0)))
        If Not (target.Parent Is copyBook) Or Not (copied.Parent Is copyBook) Then Err.Raise vbObjectError + 984, , "試験複製のシートが不正です。"
        srcAddr = CStr(record(1))
        If target.ProtectContents Then target.Unprotect Password:="1234"
        If CStr(record(2)) = "summary" Then
            target.UsedRange.UnMerge
            target.UsedRange.Clear
        End If
        If mSmokeDiagnostic Then mSmokeStage = "copy_range"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        copied.Range(srcAddr).Copy Destination:=target.Range(srcAddr)
        If CStr(record(2)) = "history" Then
            If Not scoped Is Nothing Then target.Range("A3").Value2 = copied.Range("A3").Value2
            If target.AutoFilterMode Then target.AutoFilterMode = False
            target.Range("A4:W" & target.Cells(target.Rows.Count, "A").End(xlUp).Row).AutoFilter
            target.Protect Password:="1234", AllowFiltering:=True
        ElseIf CStr(record(2)) = "summary" Then
            target.PageSetup.PrintArea = copied.PageSetup.PrintArea
            target.PageSetup.PrintTitleRows = copied.PageSetup.PrintTitleRows
        ElseIf CStr(record(2)) = "scope" Then
            target.Protect Password:="1234", AllowFiltering:=True
        ElseIf ThisWorkbook.Worksheets(destName).ProtectContents Then
            target.Protect Password:="1234"
        End If
        Set src = ThisWorkbook.Worksheets(CStr(record(0)))
        If mSmokeDiagnostic Then mSmokeStage = "copy_compare"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Call MMF銘柄_差分保全配列(src.Range(srcAddr).FormulaR1C1, target.Range(srcAddr).FormulaR1C1)
    Next k
    If mSmokeDiagnostic Then mSmokeStage = "copy_remove_temp"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If mSmokeDiagnostic Then mSmokeStage = "copy_clear_clipboard"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyExcel.CutCopyMode = False
    Set target = Nothing: Set copied = Nothing
    If mSmokeDiagnostic Then mSmokeStage = "copy_activate_index"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyBook.Worksheets(INDEX_NAME).Activate
    For Each sh In created
        If mSmokeDiagnostic Then mSmokeStage = "copy_lookup_temp"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Set target = copyBook.Worksheets(sh.Name)
        If Not (target.Parent Is copyBook) Or Not target.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 984, , "削除対象が不正です。"
        If mSmokeDiagnostic Then mSmokeStage = "copy_delete_temp"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        target.Delete
        Set target = Nothing
        If mSmokeDiagnostic Then mSmokeStage = "copy_deleted_temp"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Next sh
    ' 旧候補は反映済み。再取込診断に使う新候補と混同しないよう、複製側だけ削除する。
    If mSmokeDiagnostic Then mSmokeStage = "copy_remove_candidate"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If scoped Is Nothing Then
        Set target = copyBook.Worksheets("差分取込候補")
        If Not (target.Parent Is copyBook) Then Err.Raise vbObjectError + 984, , "候補の削除先が不正です。"
        target.Delete
    End If
    copyBook.Worksheets("MMF取引台帳").Visible = oldVisibility
    If mSmokeDiagnostic Then mSmokeStage = "copy_warning"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If marker Is Nothing Then
        Set marker = copyBook.Worksheets.Add(Before:=copyBook.Worksheets(1))
        marker.Name = "反映試験・申告不可"
    Else
        Set marker = copyBook.Worksheets("反映試験・申告不可")
        If Not (marker.Parent Is copyBook) Then Err.Raise vbObjectError + 984, , "試験警告の書込先が不正です。"
        marker.Unprotect Password:="1234"
    End If
    marker.Range("A1").Value2 = "検証専用：申告資料・正式台帳として使用禁止"
    marker.Range("A2").Value2 = "差分反映後の数式・入力値の保存試験。再計算・実際の再取込・印刷検証は未実施。"
    If Not scoped Is Nothing Then marker.Range("A3").Value2 = "限定取込期間延長 v1"
    marker.Columns("A").ColumnWidth = 100
    marker.Range("A1").Font.Color = vbRed
    marker.Protect Password:="1234"
    marker.Activate
    If mSmokeDiagnostic Then mSmokeStage = "copy_save"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyBook.Save
    If mSmokeDiagnostic Then mSmokeStage = "copy_close_write"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 984, , "元ブックの終了は禁止です。"
    If Not (copyBook.Application Is copyExcel) Then Err.Raise vbObjectError + 984, , "別Excelの終了は禁止です。"
    Set target = Nothing: Set copied = Nothing: Set marker = Nothing: Set sh = Nothing
    Call MMF銘柄_保存済み書込Excel終了(copyBook, copyExcel)
    ownedExcel = False
    If mSmokeDiagnostic Then mSmokeStage = "copy_new_read_instance"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyExcel = CreateObject("Excel.Application")
    If copyExcel Is Application Then Err.Raise vbObjectError + 984, , "元Excelの再利用は禁止です。"
    If copyExcel.Hwnd = Application.Hwnd Or copyExcel.Workbooks.Count <> 0 Then Err.Raise vbObjectError + 984, , "検証専用Excelを確保できません。"
    ownedExcel = True
    copyExcel.Visible = False
    copyExcel.DisplayAlerts = False
    copyExcel.EnableEvents = False
    copyExcel.AskToUpdateLinks = False
    copyExcel.AutomationSecurity = 3
    If mSmokeDiagnostic Then mSmokeStage = "copy_open_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyBook = copyExcel.Workbooks.Open(Filename:=partialPath, UpdateLinks:=0, ReadOnly:=True)
    If Not copyBook.ReadOnly Or Not (copyBook.Application Is copyExcel) Or StrComp(copyBook.FullName, partialPath, vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 984, , "試験複製の再読込が不正です。"
    If mSmokeDiagnostic Then mSmokeStage = "copy_verify_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For Each sh In copyBook.Worksheets
        If sh.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 984, , "試験複製に一時シートが残っています。"
    Next sh
    For Each k In plan.Keys
        record = plan(k): srcAddr = CStr(record(1))
        Set src = ThisWorkbook.Worksheets(CStr(record(0)))
        Set target = copyBook.Worksheets(CStr(k))
        Call MMF銘柄_差分保全配列(src.Range(srcAddr).FormulaR1C1, target.Range(srcAddr).FormulaR1C1)
    Next k
    If CStr(copyBook.Worksheets("反映試験・申告不可").Range("A1").Value2) <> "検証専用：申告資料・正式台帳として使用禁止" Then Err.Raise vbObjectError + 984, , "試験表示が不正です。"
    If Not scoped Is Nothing Then
        Set target = copyBook.Worksheets(REVIEW_SHEET)
        Set src = ThisWorkbook.Worksheets("MMF_TMP_H0001")
        If Not target.ProtectContents Or Not copyBook.Worksheets("原本取込範囲").ProtectContents Then Err.Raise vbObjectError + 984, , "限定履歴・範囲の保存後保護が不正です。"
        Call MMF銘柄_差分セル照合(target.Range("A3"), src.Range("A3").Value2)
    End If
    If mSmokeDiagnostic Then mSmokeStage = "copy_close_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 984, , "元ブックの終了は禁止です。"
    If Not (copyBook.Application Is copyExcel) Then Err.Raise vbObjectError + 984, , "別Excelの終了は禁止です。"
    Set target = Nothing: Set copied = Nothing: Set marker = Nothing: Set sh = Nothing
    copyBook.Close SaveChanges:=False
    Set copyBook = Nothing
    If mSmokeDiagnostic Then mSmokeStage = "copy_shutdown"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyExcel.Quit
    ownedExcel = False
    Set copyExcel = Nothing
    If fs.FileExists(finalPath) Then Err.Raise vbObjectError + 984, , "既存試験ファイルを上書きしません。"
    If mSmokeDiagnostic Then mSmokeStage = "copy_publish"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    fs.MoveFile partialPath, finalPath
    exportPath = finalPath
    If mSmokeDiagnostic Then mSmokeStage = "copy_restore"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Exit Sub
Failed:
    If mSmokeDiagnostic Then mSmokeOriginalError = Err.Number
    msg = Err.Description
    On Error Resume Next
    If ownedExcel Then
        If Not copyBook Is Nothing Then
            If Not (copyBook Is ThisWorkbook) And (copyBook.Application Is copyExcel) Then copyBook.Close SaveChanges:=False
        End If
        copyExcel.Quit
    End If
    Set copyBook = Nothing
    Set copyExcel = Nothing
    On Error GoTo 0
    Err.Raise vbObjectError + 984, , "反映試験複製の出力失敗：" & msg
End Sub

' 保存完了後の終了時にExcelが異常終了した場合は、その子プロセスの終了を待つ。
' 書き込んだファイルは呼出側の別Excelによる照合を通るまで公開しない。
Public Sub MMF銘柄_保存済み書込Excel終了(ByRef copyBook As Workbook, ByRef copyExcel As Excel.Application)
    Dim processId As Long, processHandle As LongPtr, errNo As Long, msg As String
    If (copyBook Is ThisWorkbook) Or (copyExcel Is Application) Or Not (copyBook.Application Is copyExcel) Then _
        Err.Raise vbObjectError + 984, , "別Excelの終了は禁止です。"
    If copyBook.ReadOnly Then Err.Raise vbObjectError + 984, , "書込み用複製が読取専用になっています。"

    ' HWND interrogation is needed only to establish exit after a disconnected COM call.
    ' Successful synchronous Close and Quit are followed by a separate read-only validation.
    On Error Resume Next
    If GetWindowThreadProcessId(CLngPtr(copyExcel.Hwnd), processId) <> 0 And processId <> 0 Then
        processHandle = OpenProcess(PROCESS_SYNCHRONIZE, 0, processId)
    End If
    If mSmokeDiagnostic Then mSmokeStage = "copy_writer_close"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Err.Clear
    copyBook.Close SaveChanges:=False
    errNo = Err.Number: msg = Err.Description
    If errNo = 0 Then
        Set copyBook = Nothing
        If mSmokeDiagnostic Then mSmokeStage = "copy_writer_quit"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Err.Clear
        copyExcel.Quit
        errNo = Err.Number: msg = Err.Description
    End If
    If errNo = RPC_CALL_FAILED Or errNo = RPC_OBJECT_DISCONNECTED Then
        If mSmokeDiagnostic Then mSmokeStage = "copy_writer_wait_after_disconnect"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        If processHandle <> 0 Then
            If WaitForSingleObject(processHandle, 30000) = WAIT_PROCESS_EXIT Then
                errNo = 0
                If mSmokeDiagnostic Then mSmokeStage = "copy_writer_process_exited_after_disconnect"
                If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
            End If
        End If
    End If
    If processHandle <> 0 Then Call CloseHandle(processHandle)
    On Error GoTo 0
    If errNo <> 0 Then Err.Raise errNo, , msg
    Set copyBook = Nothing
    Set copyExcel = Nothing
End Sub

' 反映試験ファイルを信頼済みの隔離Excelで読取専用に開いて実行する。
' 通常ブック・作業中ファイル・他ブックとの同時実行は拒否する。
Public Sub MMF銘柄_差分再取込試験()
    Dim result As String
    On Error GoTo Failed
    If MsgBox("反映時と同じ全期間の原本を選択してください。保存・正式反映はしません。続行しますか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    result = MMFDeltaReimportSelfTest()
    MsgBox "再計算・再取込試験：" & result & "（正式反映なし）", vbInformation
    Exit Sub
Failed:
    MsgBox "再計算・再取込試験：FAIL" & vbCrLf & Err.Description, vbExclamation
End Sub

Public Sub MMF銘柄_年内再取込試験()
    Dim result As String, msg As String
    If mBusy Or mNextYearPreview Or mCurrentYearPreview Then Exit Sub
    If MsgBox("反映時と同じ対象年1月1日からの原本を選択してください。保存・正式反映はしません。続行しますか？", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    On Error GoTo Failed
    mCurrentYearPreview = True
    result = MMFDeltaReimportSelfTest()
Finish:
    mCurrentYearPreview = False
    If msg <> "" Then
        MsgBox "年内再取込試験：FAIL" & vbCrLf & msg, vbExclamation
    Else
        MsgBox "年内再取込試験：" & result, vbInformation
    End If
    Exit Sub
Failed:
    msg = Err.Description
    Resume Finish
End Sub

Public Function MMFDeltaReimportSelfTest() As String
    Dim marker As Worksheet, ix As Worksheet, ws As Worksheet, gen As Worksheet, spec As Worksheet, out As Worksheet
    Dim roster As Object, contents As Object, sh As Object, activeBefore As Object
    Dim checked As Long, r As Long, c As Long, lastRow As Long, indexLast As Long, lastCandidate As Long
    Dim review As Worksheet, cutoff As Double, scopeYear As Long, expectedRows As Long
    Dim cellsTotal As Double, oldEvents As Boolean, oldAlerts As Boolean, oldCalculation As XlCalculation
    Dim oldSecurity As Long, captured As Boolean, candidateOwned As Boolean, savedNumber As Long, savedMessage As String
    Dim v As Variant, state As Variant
    On Error GoTo Failed
    If mBusy Or Not ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 985, , "隔離Excelで試験ブックだけを読取専用に開いてください。"
    If ThisWorkbook.Name <> "MMF_反映試験_申告不可.xlsm" Then Err.Raise vbObjectError + 985, , "反映試験済みファイル名が必要です。"
    Set marker = MMF銘柄_シート("反映試験・申告不可")
    If marker Is Nothing Then Err.Raise vbObjectError + 985, , "申告不可マーカーがありません。"
    If Not marker.ProtectContents Or CStr(marker.Range("A1").Value2) <> "検証専用：申告資料・正式台帳として使用禁止" Then Err.Raise vbObjectError + 985, , "申告不可マーカーが不正です。"
    If Not MMF銘柄_シート("差分取込候補") Is Nothing Then Err.Raise vbObjectError + 985, , "旧候補が存在するため、新版で反映試験複製を再生成してください。"
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 985, , "銘柄一覧がありません。"
    Set roster = CreateObject("Scripting.Dictionary")
    Set contents = CreateObject("Scripting.Dictionary")
    For Each sh In ThisWorkbook.Sheets
        If sh.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 985, , "一時シートが残っています。"
        roster.Add sh.Name, CLng(sh.Visible)
    Next sh
    Set activeBefore = ActiveSheet
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    oldCalculation = Application.Calculation: oldSecurity = Application.AutomationSecurity
    captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    ' 保存キャッシュを合格根拠にせず、UDFを含め実際に再計算する。
    Application.CalculateFullRebuild
    If Application.CalculationState <> xlDone Then Err.Raise vbObjectError + 985, , "再計算が完了していません。"
    checked = MMF銘柄_差分既存照合()
    If checked <= 0 Then Err.Raise vbObjectError + 985, , "照合済明細がありません。"
    indexLast = ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
    For r = FIRST_INDEX To indexLast
        Set gen = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 4).Value2))
        Set spec = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 5).Value2))
        Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 6).Value2))
        If gen Is Nothing Or spec Is Nothing Or ws Is Nothing Then Err.Raise vbObjectError + 985, , "登録シートがありません。"
        Call MMF銘柄_差分まとめ行照合(gen, spec, ws)
        For c = 4 To 5
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            If lastRow < 11 Then lastRow = 11
            state = MMF銘柄_差分試算残高(ws, lastRow)
            If lastRow >= 12 Then
                v = ws.Range("K12:Y" & lastRow).Value2
                Call MMF銘柄_再取込計算エラー(v)
            End If
        Next c
    Next r
    ' 全登録台帳、履歴、まとめ等を含む既存シートの値・数式・保護を記録する。
    For Each ws In ThisWorkbook.Worksheets
        Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
    Next ws
    candidateOwned = True
    ' 実際の原本ファイル選択・読取専用取込・多重集合比較を既存処理で実行する。
    If CStr(marker.Range("A3").Value2) = "限定取込期間延長 v1" Then
        If mCurrentYearPreview Or mNextYearPreview Then Err.Raise vbObjectError + 985, , "限定取込は全期間を含む同一原本で再照合してください。"
        Call MMF銘柄_限定保存後再照合(ix, checked)
        candidateOwned = False
        GoTo ReimportVerified
    End If
    Call MMF銘柄_差分候補
    Set out = MMF銘柄_シート("差分取込候補")
    If out Is Nothing Then Err.Raise vbObjectError + 985, , "再取込が中止または失敗しました。"
    If Not out.ProtectContents Or CStr(out.Range("Y1").Value2) <> "差分原本残高証跡 v1" Then Err.Raise vbObjectError + 985, , "再取込結果の形式が不正です。"
    Call MMF銘柄_差分まとめ数値(out.Range("Y2").Value2, 0#)
    lastCandidate = out.Cells(out.Rows.Count, "A").End(xlUp).Row
    If mCurrentYearPreview Then
        Set review = MMF銘柄_シート(REVIEW_SHEET)
        For r = 5 To review.Cells(review.Rows.Count, "A").End(xlUp).Row
            cutoff = Application.Max(cutoff, MMF銘柄_差分日(review.Cells(r, 5).Value2))
        Next r
        scopeYear = MMF銘柄_翌年範囲確認(out, cutoff, checked)
        If scopeYear <> Year(CDate(cutoff)) Then Err.Raise vbObjectError + 987, , "年内再取込の対象年が不正です。"
        expectedRows = checked - MMF銘柄_年以前件数(review, scopeYear)
        If lastCandidate - 4 <> expectedRows Then Err.Raise vbObjectError + 985, , "年内再取込の明細件数が一致しません。"
        Call MMF銘柄_年内再取込残高(ix, out, scopeYear)
    Else
        If lastCandidate - 4 <> checked Then Err.Raise vbObjectError + 985, , "再取込の明細件数が一致しません。"
    End If
    For r = 5 To lastCandidate
        If CStr(out.Cells(r, 1).Value2) <> "取込確認表一致候補" Then Err.Raise vbObjectError + 985, , "追加・過去訂正・同内容複数の要確認行が残っています。"
    Next r
    out.Delete
    Set out = Nothing
    candidateOwned = False
ReimportVerified:
    Application.CalculateFullRebuild
    If Application.CalculationState <> xlDone Then Err.Raise vbObjectError + 985, , "再取込後の計算が完了していません。"
    If MMF銘柄_差分既存照合() <> checked Then Err.Raise vbObjectError + 985, , "再取込後の履歴照合件数が不一致です。"
    Call MMF銘柄_差分保全照合(roster, contents)
    activeBefore.Activate
    Application.Calculation = oldCalculation
    Application.AutomationSecurity = oldSecurity
    Application.DisplayAlerts = oldAlerts
    Application.EnableEvents = oldEvents
    MMFDeltaReimportSelfTest = "PASS"
    Exit Function
Failed:
    savedNumber = Err.Number: savedMessage = Err.Description
    If captured Then
        On Error Resume Next
        Application.EnableEvents = False: Application.DisplayAlerts = False
        If candidateOwned Then
            Set out = MMF銘柄_シート("差分取込候補")
            If Not out Is Nothing Then out.Delete
        End If
        activeBefore.Activate
        Application.Calculation = oldCalculation
        Application.AutomationSecurity = oldSecurity
        Application.DisplayAlerts = oldAlerts
        Application.EnableEvents = oldEvents
        On Error GoTo 0
    End If
    Err.Raise savedNumber, , savedMessage & "／試験ブックを保存せず閉じてください。"
End Function

' Reopen the original only in protected view and independently verify the saved scoped copy.
Private Sub MMF銘柄_限定保存後再照合(ByVal ix As Worksheet, ByVal checked As Long)
    Dim scopeWs As Worksheet, review As Worksheet, source As Workbook, view As ProtectedViewWindow, balance As Worksheet
    Dim picked As Object, verified As Object, prior As New Collection, trades As New Collection, openings As New Collection, scope As New Collection
    Dim results As Collection, item As Variant, fields(0 To 22) As Variant, a As Variant, file As Variant
    Dim startDay As Double, endDay As Double, sourceStart As Double, sourceEnd As Double, qty As Double, state As Variant
    Dim r As Long, c As Long, hit As Long, sr As Long, code As String, ws As Worksheet, msg As String
    On Error GoTo Failed
    Set scopeWs = MMF銘柄_シート("原本取込範囲"): Set review = MMF銘柄_シート(REVIEW_SHEET)
    If scopeWs Is Nothing Or review Is Nothing Then Err.Raise vbObjectError + 985, , "保存済み範囲・履歴がありません。"
    If Not scopeWs.ProtectContents Or Not review.ProtectContents Then Err.Raise vbObjectError + 985, , "範囲・履歴の保護が不正です。"
    Call MMF銘柄_値入力を確認(scopeWs.Range("M1:O2"))
    If CStr(scopeWs.Range("O1").Value2) <> "対象限定" Or CStr(scopeWs.Range("O2").Value2) <> "はい" Then Err.Raise vbObjectError + 985, , "保存済み範囲が不正です。"
    startDay = MMF銘柄_差分日(scopeWs.Range("M2").Value2): endDay = MMF銘柄_差分日(scopeWs.Range("N2").Value2)
    Set picked = CreateObject("Scripting.Dictionary"): Set verified = CreateObject("Scripting.Dictionary")
    For r = 5 To scopeWs.Cells(scopeWs.Rows.Count, "A").End(xlUp).Row
        Call MMF銘柄_値入力を確認(scopeWs.Cells(r, 1).Resize(1, 9))
        If CStr(scopeWs.Cells(r, 8).Value2) = "取込対象" Then
            code = MMF銘柄_範囲コード(CStr(scopeWs.Cells(r, 1).Value2), CStr(scopeWs.Cells(r, 5).Value2))
            picked.Add code, CStr(scopeWs.Cells(r, 2).Value2)
        End If
    Next r
    If picked.Count = 0 Or picked.Count <> ix.Cells(ix.Rows.Count, "A").End(xlUp).Row - FIRST_INDEX + 1 Then Err.Raise vbObjectError + 985, , "登録銘柄と保存範囲が不一致です。"
    For r = 5 To review.Cells(review.Rows.Count, "A").End(xlUp).Row
        Call MMF銘柄_値入力を確認(review.Cells(r, 1).Resize(1, 23))
        a = review.Cells(r, 1).Resize(1, 23).Value2
        For c = 0 To 22
            fields(c) = a(1, c + 1)
        Next c
        prior.Add fields
    Next r
    If prior.Count <> checked Then Err.Raise vbObjectError + 985, , "保存済み履歴の件数が不一致です。"
    file = Application.GetOpenFilename("Excel ブック (*.xlsm;*.xlsx),*.xlsm;*.xlsx", , "期間延長に使用した同一原本")
    If VarType(file) = vbBoolean Then Err.Raise vbObjectError + 985, , "再照合を中止しました。"
    Application.AutomationSecurity = 3
    Set view = MMF原本_保護ビューで開く(CStr(file)): Set source = view.Workbook
    If source.Date1904 Then Err.Raise vbObjectError + 985, , "1904日付方式は未対応です。"
    Set balance = source.Worksheets("残高照合")
    If Not MMF銘柄_全銘柄残高形式(balance) Then Err.Raise vbObjectError + 985, , "全銘柄形式の原本が必要です。"
    Call MMF銘柄_全銘柄原本解析(source, balance, trades, openings, scope, sourceStart)
    sourceEnd = MMF銘柄_全銘柄期間日(source.Worksheets("銘柄一覧").Cells(5, 8).Value2, "期末数量")
    If sourceStart > startDay Or sourceEnd <> endDay Then Err.Raise vbObjectError + 985, , "再照合原本の収録期間が異なります。"
    Set results = MMF銘柄_限定比較行(trades, prior, picked, startDay, endDay)
    For Each item In results
        If item(2) <> 0 Or item(3) <> 0 Or item(4) <> 0 Then Err.Raise vbObjectError + 985, , "再照合で追加・欠落・変更を検出しました。"
    Next item
    If Not MMF銘柄_限定比較順一致(trades, prior, picked, startDay, endDay) Then Err.Raise vbObjectError + 985, , "再照合で取引順が不一致です。"
    For Each item In scope
        code = MMF銘柄_範囲行キー(item, True)
        If picked.Exists(code) Then
            If CStr(item(7)) <> "取込対象" Or MMF銘柄_選択キー(item(1)) <> CStr(picked(code)) Then Err.Raise vbObjectError + 985, , "原本の対象銘柄が不一致です。"
            sr = MMF銘柄_限定範囲行(scopeWs, code): hit = MMF銘柄_範囲行検索(ix, code)
            If sr = 0 Or hit = 0 Then Err.Raise vbObjectError + 985, , "保存済み銘柄がありません。"
            If Abs(MMF銘柄_数値(scopeWs.Cells(sr, 7).Value2) - CDbl(item(6))) > 0.000001 Then Err.Raise vbObjectError + 985, , "保存済み原本期末数量が不一致です。"
            qty = 0#
            For c = 4 To 5
                Set ws = MMF銘柄_シート(CStr(ix.Cells(hit, c).Value2))
                If ws Is Nothing Then Err.Raise vbObjectError + 985, , "登録口座がありません。"
                state = MMF銘柄_差分試算残高(ws, Application.Max(11, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row))
                qty = qty + CDbl(state(0))
            Next c
            If Abs(qty - CDbl(item(6))) > 0.000001 Then Err.Raise vbObjectError + 985, , "再計算後の原本期末数量が不一致です。"
            verified.Add code, True
        End If
    Next item
    If verified.Count <> picked.Count Then Err.Raise vbObjectError + 985, , "再照合対象銘柄が不足しています。"
    Set balance = Nothing: Set source = Nothing
    Call MMF原本_保護ビューを閉じる(view)
    Exit Sub
Failed:
    msg = Err.Description
    On Error Resume Next
    Set balance = Nothing: Set source = Nothing
    Call MMF原本_保護ビューを閉じる(view)
    On Error GoTo 0
    Err.Raise vbObjectError + 985, , msg
End Sub

Private Sub MMF銘柄_再取込計算エラー(ByVal values As Variant)
    Dim r As Long, c As Long
    For r = 1 To UBound(values, 1)
        For c = 1 To UBound(values, 2)
            If IsError(values(r, c)) Then Err.Raise vbObjectError + 985, , "台帳の計算結果にExcelエラーがあります。"
        Next c
    Next r
End Sub


' CI専用。顧客ファイルを受け取らず、専用の空のコピー内で架空データだけを作成する。
Private Sub MMF銘柄_合成口座別原本試験()
    Dim wb As Workbook, raw As Worksheet, bal As Worksheet, review As Worksheet, opening As Worksheet, ix As Worksheet
    Dim fs As Object, filePath As String, i As Long, r As Long, c As Long, beginQty As Double
    Dim gen As Worksheet, spec As Worksheet, summary As Worksheet, ws As Worksheet, prefix As String
    Dim ccy As String, code As String, qty As Double, priorEvents As Boolean, priorAlerts As Boolean
    Dim errorNo As Long, errorText As String, fixtureCreated As Boolean, stageStarted As Boolean
    On Error GoTo Failed
    priorEvents = Application.EnableEvents: priorAlerts = Application.DisplayAlerts
    If MMF銘柄_原本口座候補("") <> "一般口座" Or _
        MMF銘柄_原本口座候補("利金・分配金等からの振替") <> "一般口座" Or _
        MMF銘柄_原本口座候補("一般口座（特定対象記載なし）") <> "一般口座" Or _
        MMF銘柄_原本口座候補("特定対象／利金・分配金等からの振替") <> "特定口座" Or _
        MMF銘柄_原本口座候補("備考：特定口座") <> "特定口座" Then Err.Raise vbObjectError + 986, , "原本口座判定規則が不一致です。"
    Set fs = CreateObject("Scripting.FileSystemObject")
    filePath = fs.BuildPath(ThisWorkbook.Path, "synthetic-three-account.xlsx")
    If fs.FileExists(filePath) Then Err.Raise vbObjectError + 986, , "合成試験の既存ファイルを上書きしません。"
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set bal = wb.Worksheets(1): bal.Name = "残高照合"
    bal.Range("A5:L5").Value = Array("基準日", "銘柄／口座", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    For i = 1 To 3
        ccy = Choose(i, "USD", "AUD", "EUR")
        code = "Synthetic" & i
        Set raw = wb.Worksheets.Add(Before:=bal): raw.Name = code
        raw.Range("A1").Value2 = code
        raw.Range("A2").Value2 = "synthetic｜" & ccy & "｜fixture"
        raw.Range("A5:L5").Value = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
        raw.Range("A6:L6").Value = Array(CDbl(DateSerial(2025, 1, 10)), "買付", 100#, 1#, Empty, 100#, 15000#, CDbl(DateSerial(2025, 1, 10)), "fixture", Choose(i, "一般口座（特定対象記載なし）", "", "利金・分配金等からの振替"), "fixture.pdf", "1")
        raw.Range("A7:L7").Value = Array(CDbl(DateSerial(2025, 2, 10)), "再投資", 50#, 1#, Empty, 50#, 7500#, CDbl(DateSerial(2025, 2, 10)), "fixture", "特定対象／利金・分配金等からの振替", "fixture.pdf", "2")
        For c = 1 To 3
            r = 6 + (i - 1) * 3 + c - 1
            qty = Choose(c, 150#, 100#, 50#)
            beginQty = Choose(c, 30#, 10#, 20#)
            bal.Range("A" & r & ":L" & r).Value = Array(CDbl(DateSerial(2025, 3, 31)), code & "／" & Choose(c, "全体", "一般口座", "特定口座"), ccy, qty + beginQty, beginQty, qty, 0#, Empty, Empty, Empty, "fixture.pdf", "3")
            bal.Cells(r, 8).Formula = "=F" & r & "-G" & r
            bal.Cells(r, 9).Formula = "=D" & r & "-E" & r & "-H" & r
            bal.Cells(r, 10).Formula = "=IF(I" & r & "=0,""一致"",""要確認"")"
        Next c
    Next i
    wb.SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbook
    fixtureCreated = True
    wb.Close False: Set wb = Nothing
    mSmokeMode = True: mSmokeSource = filePath
    stageStarted = True
    Call MMF銘柄_取込実行(False)
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    Set ix = MMF銘柄_一覧取得()
    If review Is Nothing Or opening Is Nothing Or ix Is Nothing Then Err.Raise vbObjectError + 986, , "新形式の取込確認がありません。"
    If review.Cells(review.Rows.Count, "A").End(xlUp).Row <> 10 Then Err.Raise vbObjectError + 986, , "新形式の6取引が一致しません。"
    If opening.Cells(opening.Rows.Count, "A").End(xlUp).Row <> 10 Then Err.Raise vbObjectError + 986, , "3銘柄6口座が一致しません。"
    For r = 5 To 10 Step 2
        If review.Cells(r, 4).Value2 <> "一般口座" Or review.Cells(r + 1, 4).Value2 <> "特定口座" Then Err.Raise vbObjectError + 986, , "新形式の口座判定が不一致です。"
        If opening.Cells(r, 11).Value2 <> 10# Or opening.Cells(r + 1, 11).Value2 <> 20# Then Err.Raise vbObjectError + 986, , "新形式の開始数量が不一致です。"
        opening.Cells(r, 5).Resize(1, 4).Value = Array(10#, 10#, 1000#, "確認済")
        opening.Cells(r + 1, 5).Resize(1, 4).Value = Array(20#, 20#, 2000#, "確認済")
    Next r
    review.Cells(5, 4).Value2 = "特定口座"
    Call MMF銘柄_合成口座変更拒否(review)
    review.Cells(5, 4).Value2 = "一般口座"
    Call MMF銘柄_原本口座変更検査(review, 10)
    review.Range("P5:P10").Value2 = "確認済"
    Call MMF銘柄_取込実行(True)
    If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row <> 7 Then Err.Raise vbObjectError + 986, , "3銘柄の一覧が一致しません。"
    For i = 1 To 3
        prefix = "S" & Format$(i, "0000") & "_"
        Set gen = MMF銘柄_シート(prefix & "一般口座")
        Set spec = MMF銘柄_シート(prefix & "特定口座")
        Set summary = MMF銘柄_シート(prefix & "口座別まとめ")
        If gen Is Nothing Or spec Is Nothing Or summary Is Nothing Then Err.Raise vbObjectError + 986, , "3銘柄9シートが不足しています。"
        Call MMF銘柄_差分まとめ数値(gen.Range("T12").Value2, 110#)
        Call MMF銘柄_差分まとめ数値(gen.Range("U12").Value2, 110#)
        Call MMF銘柄_差分まとめ数値(gen.Range("V12").Value2, 16000#)
        Call MMF銘柄_差分まとめ数値(spec.Range("T12").Value2, 70#)
        Call MMF銘柄_差分まとめ数値(spec.Range("U12").Value2, 70#)
        Call MMF銘柄_差分まとめ数値(spec.Range("V12").Value2, 9500#)
        Call MMF銘柄_差分まとめ行照合(gen, spec, summary)
    Next i
    GoTo CleanUp
Failed:
    errorNo = Err.Number: errorText = Err.Description
CleanUp:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If stageStarted Then
        Set review = MMF銘柄_シート(REVIEW_SHEET)
        Set opening = MMF銘柄_シート(OPENING_SHEET)
        Set ix = MMF銘柄_一覧取得()
        Application.DisplayAlerts = False
        If Not ix Is Nothing Then
            ix.Activate
            For i = 1 To 3
                prefix = "S" & Format$(i, "0000") & "_"
                For c = 1 To 3
                    Set ws = MMF銘柄_シート(prefix & Choose(c, "一般口座", "特定口座", "口座別まとめ"))
                    If Not ws Is Nothing Then ws.Delete
                Next c
            Next i
            ix.Range("A5:F7").Hyperlinks.Delete
            ix.Range("A5:F7").ClearContents
            ix.Range("D3").ClearContents
        End If
        If Not review Is Nothing Then review.Delete
        If Not opening Is Nothing Then opening.Delete
        Call MMF銘柄_確認待ち表示解除
    End If
    If fixtureCreated Then Kill filePath
    mSmokeMode = False: mSmokeSource = ""
    Application.EnableEvents = priorEvents: Application.DisplayAlerts = priorAlerts
    On Error GoTo 0
    If errorNo <> 0 Then Err.Raise errorNo, , errorText
End Sub

Private Sub MMF銘柄_合成口座変更拒否(ByVal review As Worksheet)
    Dim rejected As Boolean
    On Error Resume Next
    Call MMF銘柄_原本口座変更検査(review, 10)
    rejected = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
    If Not rejected Then Err.Raise vbObjectError + 986, , "原本と異なる口座変更を拒否できません。"
End Sub

Public Function MMFDeltaSyntheticExportSelfTest() As String
    Dim ix As Worksheet, review As Worksheet, opening As Worksheet, candidate As Worksheet
    Dim fs As Object, initialPath As String, updatedPath As String, formulaPath As String, outputPath As String
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, errorNo As Long, errorText As String
    On Error GoTo Failed
    If mSmokeDiagnostic Then mSmokeStage = "isolation"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set fs = CreateObject("Scripting.FileSystemObject")
    If mBusy Or mSmokeMode Or ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 986, , "隔離された合成試験ブックが必要です。"
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then Err.Raise vbObjectError + 986, , "CI専用の一時コピーではありません。"
    If Not MMF銘柄_シート(REVIEW_SHEET) Is Nothing Or Not MMF銘柄_シート(OPENING_SHEET) Is Nothing Then Err.Raise vbObjectError + 986, , "既存の取込データを変更しません。"
    Set ix = MMF銘柄_一覧取得()
    If Not ix Is Nothing Then
        If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then Err.Raise vbObjectError + 986, , "既存銘柄を変更しません。"
    End If
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False
    ' CIはWorkbook_Openを実行しないので必要な初期設定を明示する。
    If mSmokeDiagnostic Then mSmokeStage = "startup"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF取引区分_起動時設定
    Call MMF数量判定_起動時設定
    Call MMF為替_起動時設定
    Call MMF銘柄_起動時設定
    If mSmokeDiagnostic Then mSmokeStage = "native_three_accounts"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_合成口座別原本試験
    initialPath = fs.BuildPath(ThisWorkbook.Path, "synthetic-initial.xlsx")
    updatedPath = fs.BuildPath(ThisWorkbook.Path, "synthetic-updated.xlsx")
    If mSmokeDiagnostic Then mSmokeStage = "fixture_initial"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_合成原本(initialPath, False)
    If mSmokeDiagnostic Then mSmokeStage = "fixture_updated"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_合成原本(updatedPath, True)
    formulaPath = fs.BuildPath(ThisWorkbook.Path, "synthetic-formula.xlsx")
    Call MMF銘柄_合成原本(formulaPath, False, "trade")
    mSmokeMode = True: mSmokeSource = formulaPath
    If mSmokeDiagnostic Then mSmokeStage = "reject_original_formula"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_合成入力数式拒否(False)
    mSmokeSource = fs.BuildPath(ThisWorkbook.Path, "synthetic-balance-formula.xlsx")
    Call MMF銘柄_合成原本(mSmokeSource, False, "balance")
    If mSmokeDiagnostic Then mSmokeStage = "reject_original_balance_formula"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_合成入力数式拒否(False)
    mSmokeSource = initialPath
    If mSmokeDiagnostic Then mSmokeStage = "native_import"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_取込実行(False)
    If mSmokeDiagnostic Then mSmokeStage = "review_input"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    If review Is Nothing Or opening Is Nothing Then Err.Raise vbObjectError + 986, , "合成取込確認がありません。"
    review.Range("D5").Value2 = "一般口座"
    review.Range("D6").Value2 = "特定口座"
    review.Range("D7").Value2 = "一般口座"
    review.Range("P5:P7").Value2 = "確認済"
    opening.Range("E5:G6").Value2 = 0#
    opening.Range("H5:H6").Value2 = "確認済"
    If mSmokeDiagnostic Then mSmokeStage = "reject_review_formula"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    review.Range("K5").Formula = "=10000+10000"
    Call MMF銘柄_合成入力数式拒否(True)
    review.Range("K5").Value2 = 20000#
    If mSmokeDiagnostic Then mSmokeStage = "reject_opening_formula"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    opening.Range("E5").Formula = "=0"
    Call MMF銘柄_合成入力数式拒否(True)
    opening.Range("E5").Value2 = 0#
    If mSmokeDiagnostic Then mSmokeStage = "confirmed_calculation"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_取込実行(True)
    If mSmokeDiagnostic Then mSmokeStage = "initial_history_check"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If MMF銘柄_差分既存照合() <> 3 Then Err.Raise vbObjectError + 986, , "初回合成取込が不一致です。"
    Call MMF銘柄_合成売却前照合
    mSmokeSource = formulaPath
    If mSmokeDiagnostic Then mSmokeStage = "reject_delta_formula"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_合成入力数式拒否(False, True)
    If mSmokeDiagnostic Then mSmokeStage = "delta_candidate"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    mSmokeSource = updatedPath
    Call MMF銘柄_差分候補
    If mSmokeDiagnostic Then mSmokeStage = "delta_confirmation"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set candidate = MMF銘柄_シート("差分取込候補")
    If candidate Is Nothing Then Err.Raise vbObjectError + 986, , "追加候補がありません。"
    If candidate.Cells(8, 1).Value2 <> "追加候補・未確認" Then Err.Raise vbObjectError + 986, , "売却候補の判定が不一致です。"
    candidate.Range("S8").Value2 = "一般口座"
    candidate.Range("W8").Value2 = "確認済"
    If mSmokeDiagnostic Then mSmokeStage = "rollback"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If MMFDeltaRollbackSelfTest() <> "PASS" Then Err.Raise vbObjectError + 986, , "合成差分の中断復元試験が不合格です。"
    If mSmokeDiagnostic Then mSmokeStage = "delta_export"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_差分試算本体(True, 0, outputPath, True)
    If mSmokeDiagnostic Then mSmokeStage = "export_readback"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If Not fs.FileExists(outputPath) Then Err.Raise vbObjectError + 986, , "反映試験ファイルがありません。"
    If MMF銘柄_差分既存照合() <> 3 Then Err.Raise vbObjectError + 986, , "元の台帳が変化しました。"
    Call MMF銘柄_合成売却前照合
    MMFDeltaSyntheticExportSelfTest = outputPath
    mSmokeMode = False: mSmokeSource = ""
    Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    Exit Function
Failed:
    errorNo = Err.Number: errorText = Err.Description
    mSmokeMode = False: mSmokeSource = ""
    If captured Then
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    Err.Raise errorNo, , errorText
End Function

Private Sub MMF銘柄_合成入力数式拒否(ByVal reviewed As Boolean, Optional ByVal difference As Boolean = False)
    Dim detail As String, sheetCount As Long, windowCount As Long
    sheetCount = ThisWorkbook.Worksheets.Count
    windowCount = Application.ProtectedViewWindows.Count
    On Error Resume Next
    If difference Then
        Call MMF銘柄_差分候補
    Else
        Call MMF銘柄_取込実行(reviewed)
    End If
    detail = Err.Description
    Err.Clear
    On Error GoTo 0
    If InStr(1, detail, FORMULA_INPUT_MESSAGE, vbBinaryCompare) = 0 Or _
       ThisWorkbook.Worksheets.Count <> sheetCount Or Application.ProtectedViewWindows.Count <> windowCount Then
        Err.Raise vbObjectError + 986, , "合成入力の数式拒否・状態保全が不合格です。"
    End If
End Sub

Private Sub MMF銘柄_合成原本(ByVal filePath As String, ByVal updated As Boolean, Optional ByVal formulaInput As String = "")
    Dim wb As Workbook, raw As Worksheet, bal As Worksheet, fs As Object
    Dim errorNo As Long, errorText As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FileExists(filePath) Then Err.Raise vbObjectError + 986, , "合成原本を上書きしません。"
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set raw = wb.Worksheets(1): raw.Name = "SyntheticUSD"
    raw.Range("A1").Value2 = "Synthetic USD only"
    raw.Range("A2").Value2 = "synthetic｜USD｜fixture"
    raw.Range("A5:L5").Value = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    raw.Range("A6:L6").Value = Array(CDbl(DateSerial(2025, 1, 10)), "買付", 100#, 2#, Empty, 200#, 20000#, CDbl(DateSerial(2025, 1, 10)), "fixture", "synthetic", "fixture.pdf", "1")
    raw.Range("A7:L7").Value = Array(CDbl(DateSerial(2025, 2, 10)), "買付", 50#, 3#, Empty, 150#, 18000#, CDbl(DateSerial(2025, 2, 10)), "fixture", "synthetic", "fixture.pdf", "2")
    raw.Range("A8:L8").Value = Array(CDbl(DateSerial(2025, 3, 10)), "買付", 100#, 4#, Empty, 400#, 40000#, CDbl(DateSerial(2025, 3, 10)), "fixture", "synthetic", "fixture.pdf", "3")
    Set bal = wb.Worksheets.Add(After:=raw): bal.Name = "残高照合"
    bal.Range("A5:L5").Value = Array("基準日", "銘柄", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    bal.Range("A6:L6").Value = Array(CDbl(DateSerial(2025, 3, 31)), raw.Name, "USD", 250#, 0#, 250#, 0#, 250#, 0#, "一致", "fixture.pdf", "4")
    If updated Then
        raw.Range("A9:L9").Value = Array(CDbl(DateSerial(2025, 4, 10)), "売付", Empty, Empty, 40#, 160#, 24000#, CDbl(DateSerial(2025, 4, 10)), "fixture", "synthetic", "fixture.pdf", "4")
        bal.Range("A7:L7").Value = Array(CDbl(DateSerial(2025, 6, 30)), raw.Name, "USD", 210#, 250#, 0#, 40#, -40#, 0#, "一致", "fixture.pdf", "6")
        bal.Range("A8:L8").Value = Array(CDbl(DateSerial(2025, 9, 30)), raw.Name, "USD", 210#, 210#, 0#, 0#, 0#, 0#, "一致", "fixture.pdf", "7")
        bal.Range("A9:L9").Value = Array(CDbl(DateSerial(2025, 12, 31)), raw.Name, "USD", 210#, 210#, 0#, 0#, 0#, 0#, "一致", "fixture.pdf", "8")
    End If
    If formulaInput = "trade" Then raw.Range("G6").Formula = "=10000+10000"
    If formulaInput = "balance" Then bal.Range("D6").Formula = "=250"
    wb.SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    Exit Sub
Failed:
    errorNo = Err.Number: errorText = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise errorNo, , errorText
End Sub

' 実際の反映試験ファイルを再読込した後、独立期待値と再取込を検証する。
Public Function MMFDeltaSyntheticReimportSelfTest() As String
    Dim fs As Object, folder As String, gen As Worksheet, spec As Worksheet, out As Worksheet, result As String
    Dim errorNo As Long, errorText As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.GetParentFolderName(ThisWorkbook.Path)
    If Not fs.GetFileName(folder) Like "mmf-excel-*" Or Not ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 986, , "隔離合成試験の読取専用複製が必要です。"
    mSmokeSource = fs.BuildPath(folder, "synthetic-updated.xlsx")
    If Not fs.FileExists(mSmokeSource) Then Err.Raise vbObjectError + 986, , "合成原本がありません。"
    mSmokeMode = True
    result = MMFDeltaReimportSelfTest()
    If result <> "PASS" Then Err.Raise vbObjectError + 986, , "再取込試験が不合格です。"
    Set gen = MMF銘柄_シート("S0001_一般口座")
    Set spec = MMF銘柄_シート("S0001_特定口座")
    Set out = MMF銘柄_シート("S0001_口座別まとめ")
    If gen Is Nothing Or spec Is Nothing Or out Is Nothing Then Err.Raise vbObjectError + 986, , "合成口座がありません。"
    ' 台帳・印刷列の対応：P=円貨売付額、R=円貨売却取得費、S=円貨譲渡損益。
    Call MMF銘柄_合成売却前照合
    Call MMF銘柄_差分まとめ数値(gen.Range("P14").Value2, 24000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("R14").Value2, 12000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("S14").Value2, 12000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("T14").Value2, 160#)
    Call MMF銘柄_差分まとめ数値(gen.Range("U14").Value2, 480#)
    Call MMF銘柄_差分まとめ数値(gen.Range("V14").Value2, 48000#)
    Call MMF銘柄_差分まとめ数値(spec.Range("T12").Value2, 50#)
    Call MMF銘柄_差分まとめ数値(spec.Range("V12").Value2, 18000#)
    Dim last As Long
    last = out.Cells(out.Rows.Count, "A").End(xlUp).Row
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "F").Value2, 300#)
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 210#)
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 66000#)
    mSmokeMode = False: mSmokeSource = ""
    MMFDeltaSyntheticReimportSelfTest = "PASS"
    Exit Function
Failed:
    errorNo = Err.Number: errorText = Err.Description
    mSmokeMode = False: mSmokeSource = ""
    Err.Raise errorNo, , errorText
End Function


Public Function MMFGeneralEquityLedgerSmoke() As String
    Dim ix As Worksheet, gen As Worksheet, history As Collection, detail As Collection, opening As Variant, rec As Variant
    Dim code As String, label As String, ccy As String, original As String, rejected As Long, confirmedYen As Variant
    Dim receiptDates As Object
    On Error GoTo Failed
    If Not ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Exit Function
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Function
    code = MMF銘柄_文字(ix.Cells(FIRST_INDEX, 1).Value2)
    If code <> "SyntheticUSD|USD" Then Exit Function
    Set history = MMF移管_商品別取得費履歴(code, label, ccy, opening)
    Set detail = MMF商品別取得費明細(history, opening)
    If detail.Count <> 3 Or ccy <> "USD" Then Exit Function
    rec = detail(3)
    If rec(4) <> 300# Or rec(5) <> 12000# Or rec(6) <> 12000# Then Exit Function
    If rec(7) <> 160# Or rec(8) <> 48000# Then Exit Function
    Set gen = MMF銘柄_シート("S0001_一般口座")
    original = gen.Range("P14").Formula
    gen.Range("P14").Formula = "=150000"
    On Error Resume Next
    Set history = MMF移管_商品別取得費履歴(code, label, ccy, opening)
    rejected = Err.Number
    On Error GoTo Failed
    gen.Range("P14").Formula = original
    gen.Calculate
    If rejected <> vbObjectError + 610 Then Exit Function
    confirmedYen = gen.Range("G14").Value2
    gen.Range("G14").Value2 = 150000#
    gen.Calculate
    On Error Resume Next
    Set history = MMF移管_商品別取得費履歴(code, label, ccy, opening)
    rejected = Err.Number
    On Error GoTo Failed
    gen.Range("G14").Value2 = confirmedYen
    gen.Calculate
    If rejected <> vbObjectError + 974 Then Exit Function
    Set receiptDates = MMF銘柄_受渡日証跡(code, "一般口座")
    If receiptDates.Count <> 3 Then Exit Function
    If receiptDates("14") <> CDbl(DateSerial(2025, 4, 10)) Then Exit Function
    Set history = MMF移管_商品別取得費履歴(code, label, ccy, opening)
    Set detail = MMF商品別取得費明細(history, opening, "株式", "一般口座", receiptDates)
    rec = detail(3)
    If rec(10) <> CDbl(DateSerial(2025, 4, 10)) Then Exit Function
    MMFGeneralEquityLedgerSmoke = "PASS"
    Exit Function
Failed:
    MMFGeneralEquityLedgerSmoke = "FAIL"
End Function

' 初回買付時点・複製出力後の元台帳・再取込後の過年度明細で同じ期待値を使う。
Private Sub MMF銘柄_合成売却前照合()
    Dim gen As Worksheet, spec As Worksheet
    Set gen = MMF銘柄_シート("S0001_一般口座")
    Set spec = MMF銘柄_シート("S0001_特定口座")
    If gen Is Nothing Or spec Is Nothing Then Err.Raise vbObjectError + 986, , "合成口座がありません。"
    Call MMF銘柄_差分まとめ数値(gen.Range("T12").Value2, 100#)
    Call MMF銘柄_差分まとめ数値(gen.Range("U12").Value2, 200#)
    Call MMF銘柄_差分まとめ数値(gen.Range("V12").Value2, 20000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("T13").Value2, 200#)
    Call MMF銘柄_差分まとめ数値(gen.Range("U13").Value2, 600#)
    Call MMF銘柄_差分まとめ数値(gen.Range("V13").Value2, 60000#)
    Call MMF銘柄_差分まとめ数値(spec.Range("T12").Value2, 50#)
    Call MMF銘柄_差分まとめ数値(spec.Range("U12").Value2, 150#)
    Call MMF銘柄_差分まとめ数値(spec.Range("V12").Value2, 18000#)
End Sub


' 期首基準が曖昧な期間限定資料は認めない。対象年の第1四半期からの残高証跡を要求。
Public Sub MMF銘柄_移管翌年原本照合(ByVal source As Workbook, ByVal code As String, _
                                        ByVal scopeYear As Long, ByVal expected As Double, ByVal rows As Collection)
    Dim balance As Worksheet, headers As Variant, pos As Long, last As Long, item As Variant
    Dim sheetName As String, ccy As String, data() As Variant, row As Long, baseQty As Double, closing As Double
    Dim sourceRow As Long, discrepancy As Variant
    pos = InStrRev(code, "|")
    If pos <= 1 Or Len(code) - pos <> 3 Then Err.Raise vbObjectError + 972, , "翌年原本の銘柄と通貨を特定できません。"
    Set balance = source.Worksheets("残高照合")
    headers = Array("基準日", "銘柄", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", _
                    "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    If Not MMF銘柄_原本見出し(balance, headers) Then Err.Raise vbObjectError + 972, , "翌年原本の残高照合の列構成が異なります。"
    last = balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
    Call MMF銘柄_値入力を確認(balance.Range("A5:L" & last))
    sheetName = Left$(code, pos - 1): ccy = Right$(code, 3)
    Call MMF銘柄_翌年原本期間確認(balance, sheetName, ccy, scopeYear, expected)
    For sourceRow = 6 To last
        If MMF銘柄_文字(balance.Cells(sourceRow, 2).Value2) = sheetName And MMF銘柄_文字(balance.Cells(sourceRow, 3).Value2) = ccy Then
            discrepancy = balance.Cells(sourceRow, 9).Value2
            If IsEmpty(discrepancy) Or Not IsNumeric(discrepancy) Then GoTo InvalidBalance
            If CDbl(discrepancy) <> 0# Or MMF銘柄_文字(balance.Cells(sourceRow, 10).Value2) <> "一致" Then GoTo InvalidBalance
            If MMF銘柄_文字(balance.Cells(sourceRow, 11).Value2) = "" Or _
               MMF銘柄_文字(balance.Cells(sourceRow, 12).Value2) = "" Then GoTo InvalidBalance
        End If
    Next sourceRow
    If rows.Count = 0 Then
        baseQty = MMF銘柄_無取引原本残高(balance, sheetName, ccy, closing)
    Else
        ReDim data(1 To rows.Count, 1 To 5)
        For Each item In rows
            row = row + 1
            data(row, 1) = item(0)
            If CStr(item(2)) = "買付" Then data(row, 3) = item(4) Else data(row, 5) = item(4)
        Next item
        baseQty = MMF銘柄_原本期首(balance, sheetName, ccy, data)
        item = MMF銘柄_差分原本末(balance, sheetName, ccy)
    End If
    If Abs(baseQty - expected) > 0.000001 Then Err.Raise vbObjectError + 987, , "翌年原本の明細から照合した期首数量が繰越と一致しません。"
    Exit Sub
InvalidBalance:
    Err.Raise vbObjectError + 972, , "翌年原本の残高判定・差額・出典を確認してください。照合表の行：" & sourceRow
End Sub

Private Sub MMF銘柄_翌年原本期間確認(ByVal balance As Worksheet, ByVal sheetName As String, ByVal ccy As String, ByVal scopeYear As Long, ByVal expected As Double)
    Dim r As Long, hits As Long, dayNo As Double
    For r = 6 To balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
        If MMF銘柄_文字(balance.Cells(r, 2).Value2) = MMF銘柄_原本残高名(balance, sheetName) And MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then
            dayNo = MMF銘柄_差分日(balance.Cells(r, 1).Value2)
            If Year(CDate(dayNo)) <> scopeYear Then Err.Raise vbObjectError + 987, , "翌年以外の残高基準日が混在しています。"
            If hits = 0 Then
                If dayNo > CDbl(DateSerial(scopeYear, 3, 31)) Then Err.Raise vbObjectError + 987, , "第1四半期の残高証跡がありません。"
                If MMF銘柄_文字(balance.Cells(r, 5).Value2) = "" Then Err.Raise vbObjectError + 987, , "翌年の原本期首数量が明示されていません。"
                If Abs(MMF銘柄_数値(balance.Cells(r, 5).Value2) - expected) > 0.000001 Then Err.Raise vbObjectError + 987, , "翌年原本の期首数量が不一致です。"
            End If
            hits = hits + 1
        End If
    Next r
    If hits = 0 Then Err.Raise vbObjectError + 987, , "翌年の残高証跡がありません。"
End Sub

' 期間外明細を欠落ゼロ扱いできるのは、明示確認された翌年限定候補のみ。
Private Function MMF銘柄_翌年範囲確認(ByVal candidate As Worksheet, ByVal cutoff As Double, ByVal priorCount As Long) As Long
    Dim c As Long, scopeYear As Double, mode As String, review As Worksheet
    If Application.CountA(candidate.Range("AG1:AG3")) = 0 Then Exit Function
    For c = 1 To 3
        If candidate.Cells(c, "AG").HasFormula Or Not candidate.Cells(c, "AG").Locked Then Err.Raise vbObjectError + 987, , "期間指定の保護が不正です。"
    Next c
    mode = CStr(candidate.Range("AG1").Value2)
    scopeYear = MMF銘柄_数値(candidate.Range("AG2").Value2)
    If mode = "翌年限定 v1" Then
        If scopeYear <> Year(CDate(cutoff)) + 1 Or scopeYear > 9999 Then Err.Raise vbObjectError + 987, , "既存取引に対する翌年指定が不一致です。"
    ElseIf mode = "年内限定 v1" Then
        If scopeYear <> Year(CDate(cutoff)) Then Err.Raise vbObjectError + 987, , "既存取引に対する対象年が不一致です。"
        Set review = MMF銘柄_シート(REVIEW_SHEET)
        priorCount = MMF銘柄_年以前件数(review, CLng(scopeYear))
    Else
        Err.Raise vbObjectError + 987, , "期間指定が不明です。"
    End If
    If MMF銘柄_数値(candidate.Range("AG3").Value2) <> priorCount Then Err.Raise vbObjectError + 987, , "期間外として保全する件数が不一致です。"
    MMF銘柄_翌年範囲確認 = CLng(scopeYear)
End Function


Private Function MMF銘柄_年以前件数(ByVal review As Worksheet, ByVal scopeYear As Long) As Long
    Dim r As Long
    For r = 5 To review.Cells(review.Rows.Count, "A").End(xlUp).Row
        If Year(CDate(MMF銘柄_差分日(review.Cells(r, 5).Value2))) < scopeYear Then MMF銘柄_年以前件数 = MMF銘柄_年以前件数 + 1
    Next r
End Function

' 年初数量は最終残高ではなく、対象年開始前の口座別残高から求める。
Private Function MMF銘柄_年初数量(ByVal ws As Worksheet, ByVal scopeYear As Long) As Double
    Dim r As Long, firstDay As Double, state As Variant
    firstDay = CDbl(DateSerial(scopeYear, 1, 1))
    If MMF銘柄_無取引基準日(ws) >= firstDay Then Err.Raise vbObjectError + 987, , "年初以前の無取引基準日を確認できません。"
    MMF銘柄_年初数量 = MMF銘柄_数値(ws.Range("B4").Value2)
    For r = 12 To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If Application.CountA(ws.Cells(r, 1).Resize(1, 10)) > 0 Then
            If MMF銘柄_差分日(ws.Cells(r, 1).Value2) >= firstDay Then Exit For
            state = MMF銘柄_差分試算残高(ws, r)
            MMF銘柄_年初数量 = CDbl(state(0))
        End If
    Next r
End Function

' 同年の再取込も、原本の年初・期末数量・銘柄集合・日付を検査する。
Private Sub MMF銘柄_年内再取込残高(ByVal ix As Worksheet, ByVal candidate As Worksheet, ByVal scopeYear As Long)
    Dim names As Object, currencies As Object, openingTotals As Object, closing As Object, dates As Object, evidence As Object
    Dim gen As Worksheet, spec As Worksheet, ws As Worksheet, r As Long, c As Long, last As Long, dayNo As Double
    Dim code As String, k As Variant, state As Variant, item As Variant, key As String
    Dim ledgers As Object, finalStates As Object
    Set ledgers = CreateObject("Scripting.Dictionary")
    Set finalStates = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    Set currencies = CreateObject("Scripting.Dictionary")
    Set openingTotals = CreateObject("Scripting.Dictionary")
    Set closing = CreateObject("Scripting.Dictionary")
    Set dates = CreateObject("Scripting.Dictionary")
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        names.Add code, MMF銘柄_文字(ix.Cells(r, 2).Value2)
        currencies.Add code, MMF銘柄_文字(ix.Cells(r, 3).Value2)
        Set gen = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 4).Value2))
        Set spec = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, 5).Value2))
        openingTotals.Add code, MMF銘柄_年初数量(gen, scopeYear) + MMF銘柄_年初数量(spec, scopeYear)
        closing.Add code, 0#
        dates.Add code, 0#
        For c = 4 To 5
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            last = Application.Max(11, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)
            state = MMF銘柄_差分試算残高(ws, last)
            key = code & Chr$(30) & IIf(c = 4, "一般口座", "特定口座")
            ledgers.Add key, ws
            finalStates.Add key, state
            closing(code) = CDbl(closing(code)) + CDbl(state(0))
            dayNo = MMF銘柄_無取引基準日(ws)
            If last > 11 Then dayNo = Application.Max(dayNo, MMF銘柄_差分日(ws.Cells(last, 1).Value2))
            dates(code) = Application.Max(CDbl(dates(code)), dayNo)
        Next c
    Next r
    Set evidence = MMF銘柄_差分証跡読込(candidate, names, currencies, openingTotals)
    Call MMF銘柄_差分口座別照合(candidate, ledgers, finalStates, scopeYear, False)
    Call MMF銘柄_差分口座別照合(candidate, ledgers, finalStates, scopeYear, True)
    For Each k In names.Keys
        item = evidence(k)
        If CDbl(item(0)) < CDbl(dates(k)) Or Abs(CDbl(item(1)) - CDbl(closing(k))) > 0.000001 Then Err.Raise vbObjectError + 987, , "年内再取込の期末残高証跡が不一致です。"
    Next k
End Sub


' 自動試験限定の連続反映。通常の反映試験ファイルは再反映禁止のまま。
Private Sub MMF銘柄_合成連続隔離確認()
    Dim fs As Object, marker As Worksheet
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 988, , "書込可能な単独合成コピーが必要です。"
    If Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then Err.Raise vbObjectError + 988, , "CI一時フォルダではありません。"
    If ThisWorkbook.Name <> "smoke-next.xlsm" And ThisWorkbook.Name <> "smoke-current.xlsm" Then Err.Raise vbObjectError + 988, , "CI専用連続試験名ではありません。"
    Set marker = MMF銘柄_シート("反映試験・申告不可")
    If marker Is Nothing Then Err.Raise vbObjectError + 988, , "試験警告がありません。"
    If Not marker.ProtectContents Or CStr(marker.Range("A1").Value2) <> "検証専用：申告資料・正式台帳として使用禁止" Then Err.Raise vbObjectError + 988, , "試験警告が不正です。"
End Sub

Private Sub MMF銘柄_合成年内原本(ByVal filePath As String, ByVal updated As Boolean, Optional ByVal accountLayout As Boolean = False)
    Dim wb As Workbook, raw As Worksheet, bal As Worksheet, fs As Object
    Dim errorNo As Long, errorText As String, r As Long, i As Long, baseQty As Double, buy As Double, sell As Double
    Dim dayNo As Double, acct As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FileExists(filePath) Then Err.Raise vbObjectError + 988, , "合成原本を上書きしません。"
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set raw = wb.Worksheets(1): raw.Name = "SyntheticUSD"
    raw.Range("A1").Value2 = "Synthetic USD only"
    raw.Range("A2").Value2 = "synthetic｜USD｜fixture"
    raw.Range("A5:L5").Value = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    raw.Range("A6:L6").Value = Array(CDbl(DateSerial(2026, 1, 10)), "売付", Empty, Empty, 20#, 80#, 10000#, CDbl(DateSerial(2026, 1, 10)), "fixture", "synthetic", "fixture2026.pdf", "1")
    Set bal = wb.Worksheets.Add(After:=raw): bal.Name = "残高照合"
    bal.Range("A5:L5").Value = Array("基準日", "銘柄", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    bal.Range("A6:L6").Value = Array(CDbl(DateSerial(2026, 3, 31)), raw.Name, "USD", 190#, 210#, 0#, 20#, -20#, 0#, "一致", "fixture2026.pdf", "2")
    If updated Then
        raw.Range("A7:L7").Value = Array(CDbl(DateSerial(2026, 4, 10)), "買付", 60#, 4#, Empty, 240#, 24000#, CDbl(DateSerial(2026, 4, 10)), "fixture", "synthetic", "fixture2026.pdf", "3")
        bal.Range("A7:L7").Value = Array(CDbl(DateSerial(2026, 6, 30)), raw.Name, "USD", 250#, 190#, 60#, 0#, 60#, 0#, "一致", "fixture2026.pdf", "4")
    End If
    If accountLayout Then
        raw.Range("A1").Value2 = "Synthetic｜USD　only"
        raw.Range("J6").Value2 = "一般口座（特定対象記載なし）"
        If updated Then raw.Range("J7").Value2 = "一般口座（特定対象記載なし）"
        bal.Range("B5").Value2 = "銘柄／口座"
        bal.Range("A6:L11").ClearContents
        For i = 1 To IIf(updated, 2, 1)
            dayNo = CDbl(DateSerial(2026, i * 3 + 1, 0))
            For r = 1 To 3
                acct = Choose(r, "全体", "一般口座", "特定口座")
                If i = 1 Then
                    baseQty = Choose(r, 210#, 160#, 50#)
                    buy = 0#: sell = Choose(r, 20#, 20#, 0#)
                Else
                    baseQty = Choose(r, 190#, 140#, 50#)
                    buy = Choose(r, 60#, 60#, 0#): sell = 0#
                End If
                With bal.Cells(5 + (i - 1) * 3 + r, 1)
                    .Resize(1, 12).Value = Array(dayNo, raw.Name & "／" & acct, "USD", baseQty + buy - sell, baseQty, buy, sell, Empty, Empty, Empty, "fixture2026.pdf", "2")
                    .Offset(0, 7).Formula = "=F" & .Row & "-G" & .Row
                    .Offset(0, 8).Formula = "=D" & .Row & "-E" & .Row & "-H" & .Row
                    .Offset(0, 9).Formula = "=IF(I" & .Row & "=0,""一致"",""要確認"")"
                End With
            Next r
        Next i
    End If
    wb.SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    Exit Sub
Failed:
    errorNo = Err.Number: errorText = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise errorNo, , errorText
End Sub

' 前年・年初・年内追加の独立期待値。行14までの過年度簿価も再照合。
Private Sub MMF銘柄_合成連続期待値(ByVal count As Long)
    Dim gen As Worksheet, spec As Worksheet, out As Worksheet, last As Long
    Set gen = MMF銘柄_シート("S0001_一般口座")
    Set spec = MMF銘柄_シート("S0001_特定口座")
    Set out = MMF銘柄_シート("S0001_口座別まとめ")
    If gen Is Nothing Or spec Is Nothing Or out Is Nothing Then Err.Raise vbObjectError + 988, , "合成登録がありません。"
    Call MMF銘柄_合成売却前照合
    Call MMF銘柄_差分まとめ数値(gen.Range("R14").Value2, 12000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("S14").Value2, 12000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("T14").Value2, 160#)
    Call MMF銘柄_差分まとめ数値(gen.Range("V14").Value2, 48000#)
    last = out.Cells(out.Rows.Count, "A").End(xlUp).Row
    If count >= 5 Then
        Call MMF銘柄_差分まとめ数値(gen.Range("P15").Value2, 10000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("R15").Value2, 6000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("S15").Value2, 4000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("T15").Value2, 140#)
        Call MMF銘柄_差分まとめ数値(gen.Range("U15").Value2, 420#)
        Call MMF銘柄_差分まとめ数値(gen.Range("V15").Value2, 42000#)
    End If
    Select Case count
        Case 4
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "F").Value2, 300#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 210#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 66000#)
        Case 5
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "F").Value2, 300#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 190#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 60000#)
        Case 6
            Call MMF銘柄_差分まとめ数値(gen.Range("T16").Value2, 200#)
            Call MMF銘柄_差分まとめ数値(gen.Range("U16").Value2, 660#)
            Call MMF銘柄_差分まとめ数値(gen.Range("V16").Value2, 66000#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "F").Value2, 330#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 250#)
            Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 84000#)
        Case Else
            Err.Raise vbObjectError + 988, , "合成期待件数が不正です。"
    End Select
End Sub

Public Function MMFDeltaGappedLedgerRejectionTest() As String
    Dim count As Long, rejected As Long, detail As String
    MMFDeltaGappedLedgerRejectionTest = "FAIL"
    On Error GoTo Finish
    Call MMF銘柄_合成連続隔離確認
    On Error Resume Next
    count = MMF銘柄_差分既存照合()
    rejected = Err.Number: detail = Err.Description
    On Error GoTo Finish
    If rejected = vbObjectError + 974 And InStr(1, detail, "!A13", vbBinaryCompare) > 0 Then
        MMFDeltaGappedLedgerRejectionTest = "PASS"
    End If
Finish:
End Function

Public Function MMFDeltaSyntheticYearExportSelfTest() As String
    Dim fs As Object, candidate As Worksheet, oldCount As Long, targetRow As Long, outputPath As String
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, errorNo As Long, errorText As String
    Dim gapProbe As Boolean
    On Error GoTo Failed
    If mBusy Or mSmokeMode Or mNextYearPreview Or mCurrentYearPreview Then Err.Raise vbObjectError + 988, , "別の試験が実行中です。"
    Call MMF銘柄_合成連続隔離確認
    Set fs = CreateObject("Scripting.FileSystemObject")
    gapProbe = (fs.GetFileName(ThisWorkbook.Path) = "mmf-excel-row-edits")
    If Not MMF銘柄_シート("差分取込候補") Is Nothing Then Err.Raise vbObjectError + 988, , "既存候補を変更しません。"
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Application.CalculateFullRebuild
    If Application.CalculationState <> xlDone Then Err.Raise vbObjectError + 988, , "計算が未完了です。"
    oldCount = MMF銘柄_差分既存照合()
    If ThisWorkbook.Name = "smoke-next.xlsm" Then
        If oldCount <> 4 Then Err.Raise vbObjectError + 988, , "前年の履歴件数が不正です。"
        mSmokeSource = fs.BuildPath(ThisWorkbook.Path, "synthetic-2026-q1.xlsx")
        Call MMF銘柄_合成年内原本(mSmokeSource, False, Not gapProbe)
        mNextYearPreview = True
        targetRow = 5
    Else
        If oldCount <> 5 Then Err.Raise vbObjectError + 988, , "年初の履歴件数が不正です。"
        mSmokeSource = fs.BuildPath(ThisWorkbook.Path, "synthetic-2026-q2.xlsx")
        Call MMF銘柄_合成年内原本(mSmokeSource, True, Not gapProbe)
        mCurrentYearPreview = True
        targetRow = 6
    End If
    If Not gapProbe Then Call MMF銘柄_合成連続期待値(oldCount)
    mSmokeMode = True: mSmokeChain = True
    Call MMF銘柄_差分候補
    mNextYearPreview = False: mCurrentYearPreview = False
    Set candidate = MMF銘柄_シート("差分取込候補")
    If candidate Is Nothing Then Err.Raise vbObjectError + 988, , "年限定候補がありません。"
    Call MMF銘柄_差分まとめ数値(candidate.Range("Y2").Value2, 0#)
    Call MMF銘柄_差分まとめ数値(candidate.Range("AG2").Value2, 2026#)
    Call MMF銘柄_差分まとめ数値(candidate.Range("AG3").Value2, 4#)
    If candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row <> targetRow Then Err.Raise vbObjectError + 988, , "年限定候補件数が不正です。"
    If CStr(candidate.Cells(targetRow, 1).Value2) <> "追加候補・未確認" Then Err.Raise vbObjectError + 988, , "追加候補の判定が不正です。"
    If oldCount = 5 Then
        If CStr(candidate.Cells(5, 1).Value2) <> "取込確認表一致候補" Then Err.Raise vbObjectError + 988, , "年内の既存明細を重複判定できません。"
    End If
    If gapProbe Then
        candidate.Cells(targetRow, 19).Value2 = "一般口座"
    Else
        If candidate.Cells(targetRow, 19).Value2 <> "一般口座" Or Not candidate.Cells(targetRow, 19).Locked Then _
            Err.Raise vbObjectError + 988, , "新形式の自動口座判定が不一致です。"
        If candidate.Range("BA1").Value2 <> "口座別原本証跡 v1" Then Err.Raise vbObjectError + 988, , "新形式の口座証跡がありません。"
        Call MMF銘柄_差分まとめ数値(candidate.Range("BA5").Value2, 160#)
        Call MMF銘柄_差分まとめ数値(candidate.Range("BB5").Value2, 50#)
        Call MMF銘柄_差分まとめ数値(candidate.Range("BC5").Value2, IIf(oldCount = 4, 140#, 200#))
        Call MMF銘柄_差分まとめ数値(candidate.Range("BD5").Value2, 50#)
    End If
    candidate.Cells(targetRow, 23).Value2 = "確認済"
    If MMFDeltaRollbackSelfTest() <> "PASS" Then Err.Raise vbObjectError + 988, , "年限定中断復元が不合格です。"
    Call MMF銘柄_差分試算本体(True, 0, outputPath, True)
    If Not fs.FileExists(outputPath) Then Err.Raise vbObjectError + 988, , "年限定反映試験ファイルがありません。"
    If MMF銘柄_差分既存照合() <> oldCount Then Err.Raise vbObjectError + 988, , "元の履歴が変化しました。"
    If Not gapProbe Then Call MMF銘柄_合成連続期待値(oldCount)
    MMFDeltaSyntheticYearExportSelfTest = outputPath
    mSmokeMode = False: mSmokeChain = False: mSmokeSource = ""
    Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    Exit Function
Failed:
    errorNo = Err.Number: errorText = Err.Description
    mSmokeMode = False: mSmokeChain = False: mSmokeSource = ""
    mNextYearPreview = False: mCurrentYearPreview = False
    If captured Then
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    Err.Raise errorNo, , errorText
End Function

Public Function MMFDeltaSyntheticYearReimportSelfTest(ByVal expectedCount As Long) As String
    Dim fs As Object, folder As String, result As String, errorNo As Long, errorText As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.GetParentFolderName(ThisWorkbook.Path)
    If mBusy Or mSmokeMode Or mCurrentYearPreview Or mNextYearPreview Then Err.Raise vbObjectError + 988, , "別の試験が実行中です。"
    If Not fs.GetFileName(folder) Like "mmf-excel-*" Or Not ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 988, , "隔離された読取専用試験複製が必要です。"
    Select Case expectedCount
        Case 5: mSmokeSource = fs.BuildPath(folder, "synthetic-2026-q1.xlsx")
        Case 6: mSmokeSource = fs.BuildPath(folder, "synthetic-2026-q2.xlsx")
        Case Else: Err.Raise vbObjectError + 988, , "再取込試験件数が不正です。"
    End Select
    If Not fs.FileExists(mSmokeSource) Then Err.Raise vbObjectError + 988, , "合成年限定原本がありません。"
    mSmokeMode = True: mCurrentYearPreview = True
    result = MMFDeltaReimportSelfTest()
    If result <> "PASS" Or MMF銘柄_差分既存照合() <> expectedCount Then Err.Raise vbObjectError + 988, , "合成年内再取込が不合格です。"
    If fs.GetFileName(folder) <> "mmf-excel-row-edits" Then Call MMF銘柄_合成連続期待値(expectedCount)
    mSmokeMode = False: mCurrentYearPreview = False: mSmokeSource = ""
    MMFDeltaSyntheticYearReimportSelfTest = "PASS"
    Exit Function
Failed:
    errorNo = Err.Number: errorText = Err.Description
    mSmokeMode = False: mCurrentYearPreview = False: mSmokeSource = ""
    Err.Raise errorNo, , errorText
End Function


' 同名・同一原本シート名の変更は新規購入と推測しない。
Private Function MMF銘柄_新規識別(ByVal ix As Worksheet, ByVal code As String, ByVal label As String, ByVal ccy As String) As String
    Dim r As Long, oldCode As String, oldLabel As String, a As Variant, b As Variant
    b = Split(code, "|")
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        oldCode = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        oldLabel = MMF銘柄_文字(ix.Cells(r, 2).Value2)
        If StrComp(oldCode, code, vbTextCompare) = 0 Then
            If oldCode = code And oldLabel = label And MMF銘柄_文字(ix.Cells(r, 3).Value2) = ccy Then
                MMF銘柄_新規識別 = "登録済"
            Else
                MMF銘柄_新規識別 = "銘柄識別要確認"
            End If
            Exit Function
        End If
        a = Split(oldCode, "|")
        If StrComp(oldLabel, label, vbTextCompare) = 0 Or StrComp(CStr(a(0)), CStr(b(0)), vbTextCompare) = 0 Then
            MMF銘柄_新規識別 = "銘柄識別要確認"
            Exit Function
        End If
    Next r
    MMF銘柄_新規識別 = "新規候補"
End Function

Private Function MMF銘柄_新規原本ゼロ(ByVal balance As Worksheet, ByVal sheetName As String, ByVal ccy As String) As Boolean
    Dim r As Long, v As Variant
    For r = 6 To balance.Cells(balance.Rows.Count, "A").End(xlUp).Row
        If MMF銘柄_文字(balance.Cells(r, 2).Value2) = MMF銘柄_原本残高名(balance, sheetName) And MMF銘柄_文字(balance.Cells(r, 3).Value2) = ccy Then
            v = balance.Cells(r, 5).Value2
            If MMF銘柄_文字(v) <> "" Then MMF銘柄_新規原本ゼロ = (MMF銘柄_数値(v) = 0#)
            Exit Function
        End If
    Next r
End Function

Public Sub MMF銘柄_新規差分試算()
    Dim result As String
    If mBusy Then Exit Sub
    If MsgBox("新規銘柄の両口座とも期首数量・取得費ゼロで、最初の買付から全資料が揃っていますか？既存台帳には反映しません。", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    On Error GoTo Failed
    result = MMF銘柄_新規差分試算本体()
    MsgBox result, vbInformation
    Exit Sub
Failed:
    MsgBox "新規銘柄試算中止：" & Err.Description, vbExclamation
End Sub

' 新規銘柄のみ独立試算。既存銘柄との一体反映・登録は行わない。
Public Sub MMF銘柄_新規差分複製試験()
    Dim picker As FileDialog, result As String, msg As String
    If mBusy Or mNewExportFolder <> "" Then Exit Sub
    If MsgBox("指定期間の全明細が揃い、新規銘柄の両口座の期首数量・取得費がゼロであることを確認済みですか？既存銘柄の末尾追加も一緒に検証します。申告不可の別ファイルだけを作成します。", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    On Error GoTo Failed
    Set picker = Application.FileDialog(msoFileDialogFolderPicker)
    picker.Title = "新規銘柄反映試験・固定ローカル保存先"
    If picker.Show <> -1 Then Exit Sub
    mNewExportFolder = picker.SelectedItems(1)
    mNewExportPath = ""
    result = MMF銘柄_新規差分試算本体()
    If mNewExportPath = "" Then Err.Raise vbObjectError + 990, , "反映試験の出力がありません。"
    msg = result & vbCrLf & mNewExportPath
Finish:
    mNewExportFolder = "": mNewExportPath = ""
    MsgBox msg, vbInformation
    Exit Sub
Failed:
    msg = "新規銘柄反映試験中止：" & Err.Description & vbCrLf & "作業中ファイル・バックアップは申告に使用しないでください。"
    Resume Finish
End Sub

Private Function MMF銘柄_新規差分試算本体() As String
    Dim ix As Worksheet, review As Worksheet, candidate As Worksheet, template As Worksheet
    Dim gen As Worksheet, spec As Worksheet, out As Worksheet, ws As Worksheet, report As Worksheet
    Dim roster As Object, contents As Object, seen As Object, newProof As Object, additions As Object
    Dim backupPath As String, historyCount As Long, openingWs As Worksheet, existingPlan As Object
    Dim created As New Collection, results As New Collection, genRows As Collection, specRows As Collection
    Dim sh As Object, activeBefore As Object, k As Variant, v As Variant, mode As Variant, data() As Variant
    Dim code As String, label As String, ccy As String, status As String, suffix As String, msg As String
    Dim r As Long, c As Long, n As Long, last As Long, checked As Long, cutoff As Double, scopeYear As Long, cellsTotal As Double
    Dim genState As Variant, specState As Variant, opening As Variant
    Dim oldEvents As Boolean, oldAlerts As Boolean, oldScreen As Boolean, oldCalc As XlCalculation, oldVisibility As XlSheetVisibility
    Dim captured As Boolean, cleanupFailed As Boolean
    On Error GoTo Failed
    Call MMF移管_通常処理停止
    If mBusy Or ThisWorkbook.ReadOnly Or ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Err.Raise vbObjectError + 989, , "試算可能なブックが必要です。"
    Set ix = MMF銘柄_一覧取得()
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set candidate = MMF銘柄_シート("差分取込候補")
    Set template = MMF銘柄_シート("MMF取引台帳")
    If ix Is Nothing Or review Is Nothing Or candidate Is Nothing Or template Is Nothing Then Err.Raise vbObjectError + 989, , "必要なシートがありません。"
    If mNewExportFolder = "" Then
        If Not MMF銘柄_シート("新規銘柄試算") Is Nothing Then Err.Raise vbObjectError + 989, , "既存試算結果を上書きしません。"
    End If
    If Not candidate.ProtectContents Or CStr(candidate.Range("AI1").Value2) <> "新規銘柄証跡 v1" Or CStr(candidate.Range("Y1").Value2) <> "差分原本残高証跡 v1" Then Err.Raise vbObjectError + 989, , "新形式の保護済候補が必要です。"
    If candidate.Range("Y2").HasFormula Or candidate.Range("AI2").HasFormula Or Not candidate.Range("Y2").Locked Or Not candidate.Range("AI2").Locked Then Err.Raise vbObjectError + 989, , "証跡の保護が不正です。"
    Call MMF銘柄_差分まとめ数値(candidate.Range("Y2").Value2, 0#)
    checked = MMF銘柄_差分既存照合()
    For r = 5 To review.Cells(review.Rows.Count, "A").End(xlUp).Row
        cutoff = Application.Max(cutoff, MMF銘柄_差分日(review.Cells(r, 5).Value2))
    Next r
    If mSmokeDiagnostic Then mSmokeStage = "mixed_trial_scope"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    scopeYear = MMF銘柄_翌年範囲確認(candidate, cutoff, checked)
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    Set newProof = CreateObject("Scripting.Dictionary"): newProof.CompareMode = vbTextCompare
    last = candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row
    If last < 5 Or last > 4 + MAX_SECURITIES Then Err.Raise vbObjectError + 989, , "証跡件数が不正です。"
    For r = 5 To last
        For c = 25 To 35
            If c <= 32 Or c = 35 Then
                If candidate.Cells(r, c).HasFormula Or Not candidate.Cells(r, c).Locked Or MMF銘柄_文字(candidate.Cells(r, c).Value2) = "" Then Err.Raise vbObjectError + 989, , "原本証跡が不正です。"
            End If
        Next c
        code = MMF銘柄_文字(candidate.Cells(r, 25).Value2)
        label = MMF銘柄_文字(candidate.Cells(r, 26).Value2)
        ccy = MMF銘柄_文字(candidate.Cells(r, 27).Value2)
        If seen.Exists(code) Then Err.Raise vbObjectError + 989, , "銘柄証跡が重複しています。"
        seen.Add code, True
        status = MMF銘柄_新規識別(ix, code, label, ccy)
        If status <> MMF銘柄_文字(candidate.Cells(r, "AI").Value2) Then Err.Raise vbObjectError + 989, , "銘柄識別または期首ゼロが未確認です。"
        If status = "新規候補" Then
            Call MMF銘柄_差分まとめ数値(candidate.Cells(r, 32).Value2, 0#)
            newProof.Add code, Array(label, ccy, MMF銘柄_差分日(candidate.Cells(r, 28).Value2), MMF銘柄_数値(candidate.Cells(r, 29).Value2))
        ElseIf status <> "登録済" Then
            Err.Raise vbObjectError + 989, , "銘柄識別が未確認です。"
        End If
    Next r
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        If Not seen.Exists(MMF銘柄_文字(ix.Cells(r, 1).Value2)) Then Err.Raise vbObjectError + 989, , "既存銘柄の証跡が不足しています。"
    Next r
    If newProof.Count = 0 Then Err.Raise vbObjectError + 989, , "新規銘柄がありません。"
    Call MMF銘柄_差分まとめ数値(candidate.Range("AI2").Value2, CDbl(newProof.Count))
    If mNewExportFolder <> "" Then
        If scopeYear <> 0 Then Call MMF銘柄_混在期間確認(candidate, scopeYear)
        If Not MMF銘柄_シート("反映試験・申告不可") Is Nothing Then
            If Not mSmokeMode Or Not mSmokeChain Then Err.Raise vbObjectError + 990, , "既存試験ブックの再反映は禁止です。"
            Call MMF銘柄_混在合成隔離確認
        End If
        If mSmokeDiagnostic Then mSmokeStage = "mixed_trial_existing_guard"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Call MMF銘柄_新規反映既存確認(ix, candidate, newProof, scopeYear)
        Set openingWs = MMF銘柄_シート(OPENING_SHEET)
        Set additions = CreateObject("Scripting.Dictionary")
        Set existingPlan = CreateObject("Scripting.Dictionary")
    End If
    Set roster = CreateObject("Scripting.Dictionary"): Set contents = CreateObject("Scripting.Dictionary")
    For Each sh In ThisWorkbook.Sheets
        If sh.Name Like "MMF_TMP_*" Then Err.Raise vbObjectError + 989, , "既存一時シートは削除しません。"
        roster.Add sh.Name, CLng(sh.Visible)
    Next sh
    For Each ws In ThisWorkbook.Worksheets
        Call MMF銘柄_差分保全記録(ws, contents, cellsTotal)
    Next ws
    Set activeBefore = ActiveSheet
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating: oldCalc = Application.Calculation: oldVisibility = template.Visible
    captured = True: mBusy = True
    Application.EnableEvents = False: Application.DisplayAlerts = False: Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    If mNewExportFolder <> "" Then Call MMF銘柄_差分バックアップ(mNewExportFolder, backupPath)
    template.Visible = xlSheetVisible
    opening = Array(0#, 0#, 0#)
    If mSmokeDiagnostic Then mSmokeStage = "mixed_trial_new"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For Each k In newProof.Keys
        code = CStr(k): v = newProof(k)
        n = n + 1: suffix = Format$(n, "0000")
        Set genRows = New Collection: Set specRows = New Collection
        Call MMF銘柄_新規明細(candidate, code, v, cutoff, scopeYear, genRows, specRows)
    If genRows.Count + specRows.Count = 0 Then Err.Raise vbObjectError + 989, , "新規銘柄の明細がありません。"
        If mNewExportFolder <> "" Then
            If genRows.Count > 0 Then additions.Add code & Chr$(30) & "一般口座", genRows
            If specRows.Count > 0 Then additions.Add code & Chr$(30) & "特定口座", specRows
        End If
        Call MMF銘柄_作成台帳(template, "MMF_TMP_G" & suffix, CStr(v(0)), CStr(v(1)), genRows, created, opening)
        Set gen = MMF銘柄_シート("MMF_TMP_G" & suffix)
        genState = MMF銘柄_新規口座残高(gen, genRows.Count)
        Call MMF銘柄_作成台帳(template, "MMF_TMP_S" & suffix, CStr(v(0)), CStr(v(1)), specRows, created, opening)
        Set spec = MMF銘柄_シート("MMF_TMP_S" & suffix)
        specState = MMF銘柄_新規口座残高(spec, specRows.Count)
        Call MMF銘柄_差分まとめ数値(CDbl(genState(0)) + CDbl(specState(0)), CDbl(v(3)))
        Set out = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        created.Add out: out.Name = "MMF_TMP_M" & suffix
        For Each mode In Array("年次", "月次", "明細")
            out.Range("K5").Value2 = CStr(mode)
            If Not MMF口座_まとめ更新(True, Nothing, gen, spec, out) Then Err.Raise vbObjectError + 989, , "新規まとめ表の試算に失敗しました。"
            Call MMF銘柄_差分まとめ行照合(gen, spec, out)
        Next mode
        If mNewExportFolder <> "" Then
            out.Range("K5").Value2 = "年次"
            If Not MMF口座_まとめ更新(True, Nothing, gen, spec, out) Then Err.Raise vbObjectError + 990, , "年次まとめの生成に失敗しました。"
            Call MMF銘柄_差分まとめ行照合(gen, spec, out)
        End If
        v = Array("'" & code, "'" & CStr(v(0)), CStr(v(1)), genState(0), genState(2), Empty, specState(0), specState(2), CDbl(genState(0)) + CDbl(specState(0)), CDbl(genState(2)) + CDbl(specState(2)))
        If CDbl(genState(0)) > 0# Then v(5) = CDbl(genState(2)) / CDbl(genState(0))
        results.Add v
    Next k
    If mNewExportFolder <> "" Then
        If mSmokeDiagnostic Then mSmokeStage = "mixed_trial_existing"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        Call MMF銘柄_混在既存試算(ix, candidate, template, cutoff, newProof.Count, additions, existingPlan, created, scopeYear)
        If mSmokeDiagnostic Then mSmokeStage = "mixed_trial_history"
        If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
        historyCount = MMF銘柄_差分履歴検証(review, candidate, additions, created)
        Call MMF銘柄_新規反映複製(ix, review, openingWs, newProof, historyCount, backupPath, oldVisibility, mNewExportPath, existingPlan)
    End If
    If mSmokeDiagnostic Then mSmokeStage = "mixed_trial_restore"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    activeBefore.Activate
    For Each ws In created
        If Not MMF銘柄_差分一時削除(ws) Then Err.Raise vbObjectError + 989, , "一時試算の削除に失敗しました。"
    Next ws
    template.Visible = oldVisibility
    Call MMF銘柄_差分保全照合(roster, contents)
    If mNewExportFolder <> "" Then
        MMF銘柄_新規差分試算本体 = "新規銘柄反映試験：別ファイルのみ作成。元台帳・履歴は未変更。正式登録は未実施。"
        GoTo Finish
    End If
    Set report = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    report.Name = "新規銘柄試算"
    report.Range("A1").Value2 = "新規銘柄のみ試算（未登録・申告資料不可）"
    report.Range("A2").Value2 = "既存銘柄との一体反映・正式登録は未実施。期首ゼロの新規銘柄のみ。"
    report.Range("A4:J4").Value = Array("銘柄コード", "銘柄名", "通貨", "一般数量", "一般取得費（円）", "一般取得単価（円）", "特定数量", "特定取得費（円）", "合計数量", "合計取得費（円）")
    ReDim data(1 To results.Count, 1 To 10)
    For r = 1 To results.Count
        v = results(r)
        For c = 1 To 10
            data(r, c) = v(c - 1)
        Next c
    Next r
    report.Range("A5").Resize(results.Count, 10).Value2 = data
    report.Columns("A:J").ColumnWidth = 22
    report.Columns("B").ColumnWidth = 45
    report.Range("A4:J4").Interior.Color = RGB(31, 70, 95)
    report.Range("A4:J4").Font.Color = vbWhite
    report.Range("F5:F" & 4 + results.Count).NumberFormat = "0.#########"
    report.Protect Password:="1234"
    report.Activate
    MMF銘柄_新規差分試算本体 = "新規銘柄試算：" & results.Count & "銘柄。既存台帳・履歴は未変更です。正式登録は未実施。"
    GoTo Finish
Failed:
    If mSmokeDiagnostic And mSmokeOriginalError = 0 Then mSmokeOriginalError = Err.Number
    msg = Err.Description
    On Error Resume Next
    If captured Then
        activeBefore.Activate
        If Not report Is Nothing Then report.Delete
        For Each ws In created
            If Not MMF銘柄_差分一時削除(ws) Then cleanupFailed = True
        Next ws
        template.Visible = oldVisibility
    End If
Finish:
    On Error Resume Next
    If captured Then
        Application.Calculation = oldCalc
        Application.DisplayAlerts = oldAlerts
        Application.ScreenUpdating = oldScreen
        Application.EnableEvents = oldEvents
        mBusy = False
    End If
    On Error GoTo 0
    If cleanupFailed Then msg = msg & "／一時シートの削除を確認してください。保存しないでください。"
    If msg <> "" Then Err.Raise vbObjectError + 989, , msg
End Function

Private Sub MMF銘柄_新規明細(ByVal candidate As Worksheet, ByVal code As String, ByVal proof As Variant, ByVal cutoff As Double, ByVal scopeYear As Long, ByVal genRows As Collection, ByVal specRows As Collection, Optional ByVal existing As Boolean = False)
    Dim r As Long, c As Long, last As Long, dayNo As Double, buy As Double, sell As Double, fx As Double, yen As Double, rate As Double, price As Double
    Dim acct As String, ccy As String, kind As String, fxType As String, note As String, item As Variant, prev As Variant, rows As Collection
    last = candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row
    If last < 5 Or last > 100004 Then Err.Raise vbObjectError + 989, , "候補件数が不正です。"
    For r = 5 To last
        If MMF銘柄_文字(candidate.Cells(r, 2).Value2) = code Then
            For c = 1 To 23
                If candidate.Cells(r, c).HasFormula Then Err.Raise vbObjectError + 989, , "候補に数式があります。"
                If c <= 18 And Not candidate.Cells(r, c).Locked Then Err.Raise vbObjectError + 989, , "原本欄の保護が不正です。"
            Next c
            ccy = MMF銘柄_文字(candidate.Cells(r, 4).Value2)
            If CStr(proof(0)) <> MMF銘柄_文字(candidate.Cells(r, 3).Value2) Or CStr(proof(1)) <> ccy Then Err.Raise vbObjectError + 989, , "銘柄情報が不一致です。"
            If existing And CStr(candidate.Cells(r, 1).Value2) = "取込確認表一致候補" Then GoTo NextRow
            If CStr(candidate.Cells(r, 1).Value2) <> "追加候補・未確認" Then Err.Raise vbObjectError + 989, , "新規銘柄の過去日付・重複候補は対象外です。"
            dayNo = MMF銘柄_差分日(candidate.Cells(r, 5).Value2)
            If dayNo <= cutoff Or dayNo > CDbl(proof(2)) Then Err.Raise vbObjectError + 989, , "新規取引日が対象期間外です。"
            If scopeYear > 0 Then
                If Year(CDate(dayNo)) <> scopeYear Or Year(CDate(proof(2))) <> scopeYear Then Err.Raise vbObjectError + 989, , "年限定の証跡日が不正です。"
            End If
            acct = MMF銘柄_文字(candidate.Cells(r, 19).Value2)
            fx = MMF銘柄_数値(candidate.Cells(r, 9).Value2): yen = MMF銘柄_数値(candidate.Cells(r, 20).Value2)
            fxType = MMF銘柄_文字(candidate.Cells(r, 21).Value2): rate = MMF銘柄_数値(candidate.Cells(r, 22).Value2)
            If MMF銘柄_差分入力状態(ccy, acct, fx, yen, fxType, rate, MMF銘柄_文字(candidate.Cells(r, 23).Value2)) <> "入力確認済候補" Then Err.Raise vbObjectError + 989, , "新規銘柄の確認入力が未完了です。"
            If acct = "一般口座" Then Set rows = genRows Else Set rows = specRows
            If rows.Count >= MAX_TRADES Then Err.Raise vbObjectError + 989, , "口座の明細上限超過です。"
            If rows.Count > 0 Then
                prev = rows(rows.Count)
                If dayNo < CDbl(prev(0)) Then Err.Raise vbObjectError + 989, , "日付順が不正です。"
            End If
            buy = MMF銘柄_数値(candidate.Cells(r, 7).Value2): sell = MMF銘柄_数値(candidate.Cells(r, 8).Value2): price = MMF銘柄_数値(candidate.Cells(r, 12).Value2)
            kind = MMF銘柄_文字(candidate.Cells(r, 6).Value2)
            Select Case kind
                Case "買", "買付", "再投資", "累投"
                    If buy <= 0# Or sell <> 0# Then Err.Raise vbObjectError + 989, , "買付数量が不正です。"
                Case "売", "売付", "売却"
                    If sell <= 0# Or buy <> 0# Or price <> 0# Then Err.Raise vbObjectError + 989, , "売付数量が不正です。"
                Case Else: Err.Raise vbObjectError + 989, , "特殊取引は対象外です。"
            End Select
            If ccy = "JPY" Then rate = 1#
            note = MMF銘柄_文字(candidate.Cells(r, 16).Value2) & "／出典：" & MMF銘柄_文字(candidate.Cells(r, 10).Value2) & " p." & MMF銘柄_文字(candidate.Cells(r, 11).Value2)
            item = Array(dayNo, kind, Empty, Empty, Empty, fx, Empty, Empty, Empty, "'" & note)
            If buy > 0# Then item(2) = buy
            If price > 0# Then item(3) = price
            If sell > 0# Then item(4) = sell
            If yen > 0# Then item(6) = yen
            If fxType <> "" Then item(7) = fxType
            If rate > 0# Then item(8) = rate
            rows.Add item
        End If

NextRow:
    Next r
End Sub

Private Function MMF銘柄_新規口座残高(ByVal ws As Worksheet, ByVal count As Long) As Variant
    Dim r As Long, qty As Double, state As Variant
    If ws Is Nothing Then Err.Raise vbObjectError + 989, , "新規口座試算シートがありません。"
    state = MMF銘柄_差分試算残高(ws, 11)
    For r = 12 To 11 + count
        qty = qty + MMF銘柄_数値(ws.Cells(r, "C").Value2) - MMF銘柄_数値(ws.Cells(r, "E").Value2)
        If qty < -0.000001 Then Err.Raise vbObjectError + 989, , "期首ゼロの口座で売付超過です。"
        state = MMF銘柄_差分試算残高(ws, r)
        Call MMF銘柄_差分まとめ数値(state(0), qty)
        Call MMF銘柄_再取込計算エラー(ws.Range("K" & r & ":Y" & r).Value2)
    Next r
    MMF銘柄_新規口座残高 = state
End Function


' 新規のみの反映を許す。既存銘柄の全取引・期首・期末を独立照合。
Private Sub MMF銘柄_新規反映既存確認(ByVal ix As Worksheet, ByVal candidate As Worksheet, ByVal newProof As Object, ByVal scopeYear As Long)
    Dim r As Long, c As Long, last As Long, indexLast As Long, matches As Long, code As String, status As String
    Dim rows As Object, ws As Worksheet, state As Variant, evidenceRow As Long, openingQty As Double, closeQty As Double, dayNo As Double
    Dim expectedMatches As Long, review As Worksheet
    Set rows = CreateObject("Scripting.Dictionary")
    last = candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row
    For r = 5 To last
        rows.Add MMF銘柄_文字(candidate.Cells(r, 25).Value2), r
    Next r
    last = candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        code = MMF銘柄_文字(candidate.Cells(r, 2).Value2)
        status = MMF銘柄_文字(candidate.Cells(r, 1).Value2)
        If Not rows.Exists(code) Then Err.Raise vbObjectError + 990, , "証跡のない銘柄があります。"
        If newProof.Exists(code) Then
            If status <> "追加候補・未確認" Then Err.Raise vbObjectError + 990, , "新規明細の判定が不正です。"
        Else
            Select Case status
                Case "取込確認表一致候補"
                    If Application.CountA(candidate.Range("S" & r & ":W" & r)) <> 0 Then Err.Raise vbObjectError + 990, , "既存明細の確認入力が不正です。"
                    matches = matches + 1
                Case "追加候補・未確認"
                    ' 後段の混在試算で末尾追加を検証する。
                Case Else
                    Err.Raise vbObjectError + 990, , "既存銘柄の訂正・重複候補は対象外です。"
            End Select
        End If
    Next r
    expectedMatches = MMF銘柄_差分既存照合()
    If scopeYear > 0 Then
        Set review = MMF銘柄_シート(REVIEW_SHEET)
        expectedMatches = expectedMatches - MMF銘柄_年以前件数(review, scopeYear)
    End If
    If matches <> expectedMatches Then Err.Raise vbObjectError + 990, , "既存明細の一致件数が不正です。"
    indexLast = ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
    If indexLast - 4 + newProof.Count > MAX_SECURITIES Then Err.Raise vbObjectError + 990, , "銘柄登録上限です。"
    For r = FIRST_INDEX To indexLast
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        evidenceRow = CLng(rows(code))
        openingQty = 0#: closeQty = 0#: dayNo = 0#
        For c = 4 To 5
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            openingQty = openingQty + MMF銘柄_混在原本期首(ws, scopeYear)
            last = Application.Max(11, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)
            state = MMF銘柄_差分試算残高(ws, last)
            closeQty = closeQty + CDbl(state(0))
            dayNo = Application.Max(dayNo, MMF銘柄_無取引基準日(ws))
            If last > 11 Then dayNo = Application.Max(dayNo, MMF銘柄_差分日(ws.Cells(last, 1).Value2))
        Next c
        Call MMF銘柄_差分まとめ数値(candidate.Cells(evidenceRow, 32).Value2, openingQty)
        ' 原本期末は既存追加後に混在試算で検証する。
        If MMF銘柄_差分日(candidate.Cells(evidenceRow, 28).Value2) < dayNo Then Err.Raise vbObjectError + 990, , "既存銘柄の原本基準日が不足しています。"
    Next r
End Sub

' 一時台帳を含むSaveCopyAsから、コピー内だけで登録を構成。マクロ無効で保存・再読込。
Private Sub MMF銘柄_新規反映複製(ByVal ix As Worksheet, ByVal review As Worksheet, ByVal openingWs As Worksheet, _
    ByVal newProof As Object, ByVal historyCount As Long, ByVal backupPath As String, ByVal oldVisibility As XlSheetVisibility, ByRef exportPath As String, ByVal existingPlan As Object, _
    Optional ByVal scoped As Worksheet = Nothing)
    Dim fs As Object, copyBook As Workbook, target As Worksheet, src As Worksheet, marker As Worksheet, sh As Worksheet
    Dim registry As Worksheet, history As Worksheet, opening As Worksheet, plan As Object, k As Variant, item As Variant, v As Variant
    Dim folder As String, partialPath As String, finalPath As String, prefix As String, suffix As String, name As String, addr As String
    Dim copyExcel As Excel.Application, ownedExcel As Boolean, msg As String
    Dim indexLast As Long, historyLast As Long, openingLast As Long, n As Long, c As Long, r As Long, idx As Long, opRow As Long
    On Error GoTo Failed
    If Application.EnableEvents Or Application.DisplayAlerts Or Application.Calculation <> xlCalculationManual Then Err.Raise vbObjectError + 990, , "複製出力の安全条件が未達です。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_preflight"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(backupPath) Then Err.Raise vbObjectError + 990, , "反映前バックアップがありません。"
    folder = fs.GetParentFolderName(backupPath)
    partialPath = fs.BuildPath(folder, "MMF_新規反映_作業中_申告不可.xlsm")
    finalPath = fs.BuildPath(folder, "MMF_反映試験_申告不可.xlsm")
    If fs.FileExists(partialPath) Or fs.FileExists(finalPath) Then Err.Raise vbObjectError + 990, , "既存試験ファイルを上書きしません。"
    indexLast = ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
    historyLast = review.Cells(review.Rows.Count, "A").End(xlUp).Row
    openingLast = openingWs.Cells(openingWs.Rows.Count, "A").End(xlUp).Row
    If historyCount < 1 Or openingLast <> 4 + 2 * (indexLast - 4) Then Err.Raise vbObjectError + 990, , "追記範囲が不正です。"
    If Not scoped Is Nothing Then
        Set marker = MMF銘柄_シート("反映試験・申告不可")
        If Not marker Is Nothing Then Call MMF銘柄_限定連続条件(marker, scoped)
        Set marker = Nothing
    End If
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_plan"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set plan = CreateObject("Scripting.Dictionary")
    n = 0
    For Each k In newProof.Keys
        n = n + 1: prefix = "S" & Format$(indexLast - 4 + n, "0000") & "_": suffix = Format$(n, "0000")
        For c = 1 To 3
            Select Case c
                Case 1: name = prefix & "一般口座": Set src = MMF銘柄_シート("MMF_TMP_G" & suffix)
                Case 2: name = prefix & "特定口座": Set src = MMF銘柄_シート("MMF_TMP_S" & suffix)
                Case 3: name = prefix & "口座別まとめ": Set src = MMF銘柄_シート("MMF_TMP_M" & suffix)
            End Select
            If src Is Nothing Or Not MMF銘柄_シート(name) Is Nothing Then Err.Raise vbObjectError + 990, , "新規シート名の衝突または試算不足です。"
            plan.Add name, Array(src.Name, src.UsedRange.Address)
        Next c
    Next k
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_save_as"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    ThisWorkbook.SaveCopyAs partialPath
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_new_instance"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyExcel = CreateObject("Excel.Application")
    If copyExcel Is Application Then Err.Raise vbObjectError + 990, , "元Excelの再利用は禁止です。"
    If copyExcel.Hwnd = Application.Hwnd Or copyExcel.Workbooks.Count <> 0 Then Err.Raise vbObjectError + 990, , "専用Excelを確保できません。"
    ownedExcel = True
    copyExcel.Visible = False
    copyExcel.DisplayAlerts = False
    copyExcel.EnableEvents = False
    copyExcel.AskToUpdateLinks = False
    copyExcel.AutomationSecurity = 3
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_open_write"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyBook = copyExcel.Workbooks.Open(Filename:=partialPath, UpdateLinks:=0, ReadOnly:=False)
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 990, , "元ブックへの書込は禁止です。"
    If copyBook.ReadOnly Or StrComp(copyBook.FullName, partialPath, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 990, , "書込先が不正です。"
    If Not (copyBook.Application Is copyExcel) Or copyBook.ProtectStructure Then Err.Raise vbObjectError + 990, , "試験複製の隔離・構造保護が不正です。"
    copyExcel.Calculation = xlCalculationManual
    copyExcel.CalculateBeforeSave = False
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_register"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set registry = copyBook.Worksheets(INDEX_NAME)
    Set history = copyBook.Worksheets(REVIEW_SHEET)
    Set opening = copyBook.Worksheets(OPENING_SHEET)
    If Not (registry.Parent Is copyBook) Or Not (history.Parent Is copyBook) Or Not (opening.Parent Is copyBook) Then Err.Raise vbObjectError + 990, , "登録先が不正です。"
    If registry.ProtectContents Then Err.Raise vbObjectError + 990, , "銘柄一覧が保護されています。"
    If copyExcel.CountA(registry.Range("A" & indexLast + 1 & ":F" & indexLast + newProof.Count)) <> 0 Then Err.Raise vbObjectError + 990, , "銘柄一覧の追記先が空欄ではありません。"
    If copyExcel.CountA(opening.Range("A" & openingLast + 1 & ":J" & openingLast + 2 * newProof.Count)) <> 0 Then Err.Raise vbObjectError + 990, , "期首追記先が空欄ではありません。"
    If copyExcel.CountA(history.Range("A" & historyLast + 1 & ":W" & historyLast + historyCount)) <> 0 Then Err.Raise vbObjectError + 990, , "履歴追記先が空欄ではありません。"
    opening.Unprotect Password:="1234"
    history.Unprotect Password:="1234"
    registry.Activate
    For Each k In plan.Keys
        item = plan(k)
        Set target = copyBook.Worksheets(CStr(item(0)))
        If Not (target.Parent Is copyBook) Then Err.Raise vbObjectError + 990, , "新規台帳の書込先が不正です。"
        target.Name = CStr(k)
        target.Visible = xlSheetHidden
    Next k
    n = 0
    For Each k In newProof.Keys
        n = n + 1: idx = indexLast + n: prefix = "S" & Format$(idx - 4, "0000") & "_"
        v = newProof(k)
        registry.Range("A" & idx & ":F" & idx).NumberFormat = "@"
        registry.Range("A" & idx & ":F" & idx).Value2 = Array("'" & CStr(k), "'" & CStr(v(0)), CStr(v(1)), prefix & "一般口座", prefix & "特定口座", prefix & "口座別まとめ")
        registry.Hyperlinks.Add Anchor:=registry.Cells(idx, 2), Address:="", SubAddress:="'" & INDEX_NAME & "'!A1"
        For c = 1 To 2
            opRow = openingLast + (n - 1) * 2 + c
            opening.Range("A" & opRow & ":I" & opRow).Value2 = Array("'" & CStr(k), "'" & CStr(v(0)), CStr(v(1)), IIf(c = 1, "一般口座", "特定口座"), 0#, 0#, 0#, "確認済", 0#)
        Next c
    Next k
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_existing"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_混在複製追記(copyBook, existingPlan)
    opening.Protect Password:="1234"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_history"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    addr = "A" & historyLast + 1 & ":W" & historyLast + historyCount
    Set target = copyBook.Worksheets("MMF_TMP_H0001")
    If Not (target.Parent Is copyBook) Then Err.Raise vbObjectError + 990, , "履歴の転記元が不正です。"
    target.Range(addr).Copy Destination:=history.Range(addr)
    If Not scoped Is Nothing Then history.Range("A3").Value2 = target.Range("A3").Value2
    If history.AutoFilterMode Then history.AutoFilterMode = False
    history.Range("A4:W" & historyLast + historyCount).AutoFilter
    history.Protect Password:="1234", AllowFiltering:=True
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_delete_history"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyExcel.CutCopyMode = False
    registry.Activate
    target.Delete
    Set target = Nothing
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_delete_candidate"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If scoped Is Nothing Then
        Set target = copyBook.Worksheets("差分取込候補")
        If Not (target.Parent Is copyBook) Then Err.Raise vbObjectError + 990, , "候補削除先が不正です。"
        target.Delete
        Set target = Nothing
    Else
        addr = "A1:O" & scoped.Cells(scoped.Rows.Count, "A").End(xlUp).Row
        Set target = copyBook.Worksheets("原本取込範囲")
        Set src = copyBook.Worksheets(scoped.Name)
        If Not target.ProtectContents Or Not src.ProtectContents Then Err.Raise vbObjectError + 990, , "範囲保護が不正です。"
        target.Unprotect Password:="1234"
        If target.AutoFilterMode Then target.AutoFilterMode = False
        src.Range(addr).Copy Destination:=target.Range(addr)
        target.Range("A4:I" & scoped.Cells(scoped.Rows.Count, "A").End(xlUp).Row).AutoFilter
        target.Protect Password:="1234", AllowFiltering:=True
        Call MMF銘柄_差分保全配列(src.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1)
        Set src = Nothing: Set target = Nothing
    End If
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_delete_temp"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For r = copyBook.Worksheets.Count To 1 Step -1
        Set target = copyBook.Worksheets(r)
        If Not (target.Parent Is copyBook) Then Err.Raise vbObjectError + 990, , "削除先が不正です。"
        If target.Name Like "MMF_TMP_*" Then target.Delete
        Set target = Nothing
    Next r
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_warning"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyBook.Worksheets("MMF取引台帳").Visible = oldVisibility
    If MMF銘柄_シート("反映試験・申告不可") Is Nothing Then
        Set marker = copyBook.Worksheets.Add(Before:=copyBook.Worksheets(1))
        marker.Name = "反映試験・申告不可"
    Else
        ' Only the validated scoped chain or the pre-existing isolated CI chain.
        If scoped Is Nothing Then
            If Not mSmokeMode Or Not mSmokeChain Then Err.Raise vbObjectError + 990, , "既存試験ブックの再反映は禁止です。"
        End If
        Set marker = copyBook.Worksheets("反映試験・申告不可")
        If Not (marker.Parent Is copyBook) Or Not marker.ProtectContents Then Err.Raise vbObjectError + 990, , "試験警告が不正です。"
        marker.Unprotect Password:="1234"
    End If
    marker.Range("A1").Value2 = "検証専用：申告資料・正式台帳として使用禁止"
    marker.Range("A2").Value2 = "新規銘柄の登録・履歴追加試験。実機再計算・再取込・印刷検証は未実施。"
    If Not scoped Is Nothing Then marker.Range("A3").Value2 = "限定取込期間延長 v1"
    marker.Columns("A").ColumnWidth = 100
    marker.Protect Password:="1234"
    marker.Activate
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_save"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set target = Nothing: Set registry = Nothing: Set opening = Nothing: Set history = Nothing: Set marker = Nothing: Set sh = Nothing
    copyBook.Save
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_close_write_identity"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 990, , "元ブックの終了は禁止です。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_close_write_owner"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If Not (copyBook.Application Is copyExcel) Then Err.Raise vbObjectError + 990, , "別Excelの終了は禁止です。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_close_write_release"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set target = Nothing: Set registry = Nothing: Set opening = Nothing: Set history = Nothing: Set marker = Nothing
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_close_write_call"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_保存済み書込Excel終了(copyBook, copyExcel)
    ownedExcel = False
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_close_write_return"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_new_read_instance"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyExcel = CreateObject("Excel.Application")
    If copyExcel Is Application Then Err.Raise vbObjectError + 990, , "元Excelの再利用は禁止です。"
    If copyExcel.Hwnd = Application.Hwnd Or copyExcel.Workbooks.Count <> 0 Then Err.Raise vbObjectError + 990, , "検証専用Excelを確保できません。"
    ownedExcel = True
    copyExcel.Visible = False
    copyExcel.DisplayAlerts = False
    copyExcel.EnableEvents = False
    copyExcel.AskToUpdateLinks = False
    copyExcel.AutomationSecurity = 3
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_open_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set copyBook = copyExcel.Workbooks.Open(Filename:=partialPath, UpdateLinks:=0, ReadOnly:=True)
    If Not copyBook.ReadOnly Or Not (copyBook.Application Is copyExcel) Then Err.Raise vbObjectError + 990, , "読取専用再読込に失敗しました。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_verify_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Set registry = copyBook.Worksheets(INDEX_NAME)
    Set opening = copyBook.Worksheets(OPENING_SHEET)
    Set history = copyBook.Worksheets(REVIEW_SHEET)
    If Not opening.ProtectContents Or Not history.ProtectContents Then Err.Raise vbObjectError + 990, , "確認表の保護が不足しています。"
    If registry.Cells(registry.Rows.Count, "A").End(xlUp).Row <> indexLast + newProof.Count Or opening.Cells(opening.Rows.Count, "A").End(xlUp).Row <> openingLast + 2 * newProof.Count Or history.Cells(history.Rows.Count, "A").End(xlUp).Row <> historyLast + historyCount Then Err.Raise vbObjectError + 990, , "登録・期首・履歴件数が不一致です。"
    Call MMF銘柄_差分保全配列(ix.Range("A5:F" & indexLast).Value2, registry.Range("A5:F" & indexLast).Value2)
    Call MMF銘柄_差分保全配列(openingWs.Range("A5:J" & openingLast).Value2, opening.Range("A5:J" & openingLast).Value2)
    Set src = MMF銘柄_シート("MMF_TMP_H0001")
    Call MMF銘柄_差分保全配列(src.Range("A5:W" & historyLast + historyCount).FormulaR1C1, history.Range("A5:W" & historyLast + historyCount).FormulaR1C1)
    If Not scoped Is Nothing Then Call MMF銘柄_差分セル照合(history.Range("A3"), src.Range("A3").Value2)
    For Each k In plan.Keys
        item = plan(k): addr = CStr(item(1))
        Set src = ThisWorkbook.Worksheets(CStr(item(0)))
        Set target = copyBook.Worksheets(CStr(k))
        Call MMF銘柄_差分保全配列(src.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1)
    Next k
    n = 0
    For Each k In newProof.Keys
        n = n + 1: idx = indexLast + n: prefix = "S" & Format$(idx - 4, "0000") & "_": v = newProof(k)
        Call MMF銘柄_差分セル照合(registry.Cells(idx, 1), CStr(k))
        Call MMF銘柄_差分セル照合(registry.Cells(idx, 2), CStr(v(0)))
        Call MMF銘柄_差分セル照合(registry.Cells(idx, 3), CStr(v(1)))
        For c = 1 To 3
            Select Case c
                Case 1: name = prefix & "一般口座"
                Case 2: name = prefix & "特定口座"
                Case 3: name = prefix & "口座別まとめ"
            End Select
            Call MMF銘柄_差分セル照合(registry.Cells(idx, c + 3), name)
        Next c
        For c = 1 To 2
            opRow = openingLast + (n - 1) * 2 + c
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 1), CStr(k))
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 2), CStr(v(0)))
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 3), CStr(v(1)))
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 4), IIf(c = 1, "一般口座", "特定口座"))
            For r = 5 To 7
                Call MMF銘柄_差分セル照合(opening.Cells(opRow, r), 0#)
            Next r
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 8), "確認済")
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 9), 0#)
            Call MMF銘柄_差分セル照合(opening.Cells(opRow, 10), Empty)
        Next c
    Next k
    For Each k In existingPlan.Keys
        item = existingPlan(k): addr = CStr(item(1))
        Set src = ThisWorkbook.Worksheets(CStr(item(0)))
        Set target = copyBook.Worksheets(CStr(k))
        Call MMF銘柄_差分保全配列(src.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1)
    Next k
    For Each sh In copyBook.Worksheets
        If sh.Name Like "MMF_TMP_*" Or sh.Name = "差分取込候補" Then Err.Raise vbObjectError + 990, , "一時シートが残っています。"
    Next sh
    Set marker = copyBook.Worksheets("反映試験・申告不可")
    If Not marker.ProtectContents Or CStr(marker.Range("A1").Value2) <> "検証専用：申告資料・正式台帳として使用禁止" Then Err.Raise vbObjectError + 990, , "試験警告が不正です。"
    If Not scoped Is Nothing Then
        Set target = copyBook.Worksheets("原本取込範囲")
        addr = "A1:O" & scoped.Cells(scoped.Rows.Count, "A").End(xlUp).Row
        If Not target.ProtectContents Or CStr(marker.Range("A3").Value2) <> "限定取込期間延長 v1" Then Err.Raise vbObjectError + 990, , "保存後の限定範囲証跡が不正です。"
        Call MMF銘柄_差分保全配列(scoped.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1)
    End If
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_close_read"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 990, , "元ブックの終了は禁止です。"
    If Not (copyBook.Application Is copyExcel) Then Err.Raise vbObjectError + 990, , "別Excelの終了は禁止です。"
    Set target = Nothing: Set registry = Nothing: Set opening = Nothing: Set history = Nothing: Set marker = Nothing: Set sh = Nothing
    copyBook.Close SaveChanges:=False
    Set copyBook = Nothing
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_shutdown"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    copyExcel.Quit
    ownedExcel = False
    Set copyExcel = Nothing
    If fs.FileExists(finalPath) Then Err.Raise vbObjectError + 990, , "既存ファイルを上書きしません。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_copy_publish"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    fs.MoveFile partialPath, finalPath
    exportPath = finalPath
    Exit Sub
Failed:
    If mSmokeDiagnostic Then mSmokeOriginalError = Err.Number
    msg = Err.Description
    On Error Resume Next
    Set target = Nothing: Set registry = Nothing: Set opening = Nothing: Set history = Nothing: Set marker = Nothing: Set sh = Nothing
    If ownedExcel Then
        If Not copyBook Is Nothing Then
            If Not (copyBook Is ThisWorkbook) And (copyBook.Application Is copyExcel) Then copyBook.Close SaveChanges:=False
        End If
        copyExcel.Quit
    End If
    Set copyBook = Nothing
    Set copyExcel = Nothing
    On Error GoTo 0
    Err.Raise vbObjectError + 990, , "新規銘柄複製の出力失敗：" & msg
End Sub


' 既存銘柄の末尾追加を独立全件再計算・追記コピーの双方で検証する。
Private Sub MMF銘柄_混在既存試算(ByVal ix As Worksheet, ByVal candidate As Worksheet, ByVal template As Worksheet, _
    ByVal cutoff As Double, ByVal offset As Long, ByVal additions As Object, ByVal plan As Object, ByVal created As Collection, Optional ByVal scopeYear As Long = 0)
    Dim ledgers As Object, appended As Object, ev As Object, genRows As Collection, specRows As Collection, rows As Collection, allRows As Collection
    Dim ws As Worksheet, rebuilt As Worksheet, trial As Worksheet, out As Worksheet
    Dim r As Long, c As Long, j As Long, n As Long, m As Long, oldLast As Long, newLast As Long, er As Long, count As Long
    Dim code As String, key As String, acct As String, suffix As String, name As String
    Dim proof As Variant, opening As Variant, item As Variant, state As Variant, k As Variant, oldResult As Variant
    Dim total As Double, openingQty As Double, bound As Double, lastDay As Double, addr As String
    Set ledgers = CreateObject("Scripting.Dictionary")
    Set appended = CreateObject("Scripting.Dictionary")
    Set ev = CreateObject("Scripting.Dictionary")
    For r = 5 To candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row
        ev.Add MMF銘柄_文字(candidate.Cells(r, 25).Value2), r
    Next r
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2): er = CLng(ev(code))
        proof = Array(candidate.Cells(er, 26).Value2, candidate.Cells(er, 27).Value2, MMF銘柄_差分日(candidate.Cells(er, 28).Value2), candidate.Cells(er, 29).Value2)
        Set genRows = New Collection: Set specRows = New Collection
        Call MMF銘柄_新規明細(candidate, code, proof, cutoff, scopeYear, genRows, specRows, True)
        total = 0#: openingQty = 0#
        For c = 4 To 5
            acct = IIf(c = 4, "一般口座", "特定口座"): key = code & Chr$(30) & acct
            Set ws = MMF銘柄_シート(MMF銘柄_文字(ix.Cells(r, c).Value2))
            ledgers.Add key, ws
            oldLast = 11
            For j = 1 To 10
                oldLast = Application.Max(oldLast, ws.Cells(ws.Rows.Count, j).End(xlUp).Row)
            Next j
            openingQty = openingQty + MMF銘柄_混在原本期首(ws, scopeYear)
            state = MMF銘柄_差分試算残高(ws, oldLast)
            If c = 4 Then Set rows = genRows Else Set rows = specRows
            If rows.Count > 0 Then
                bound = Application.Max(cutoff, MMF銘柄_無取引基準日(ws))
                item = rows(1)
                If CDbl(item(0)) <= bound Then Err.Raise vbObjectError + 991, , "既存残高基準日以前の追加は禁止です。"
                newLast = oldLast + rows.Count
                If newLast > 11 + MAX_TRADES Then Err.Raise vbObjectError + 991, , "口座明細上限です。"
                Set allRows = New Collection
                For j = 12 To oldLast
                    item = Array(ws.Cells(j, 1).Value2, ws.Cells(j, 2).Value2, ws.Cells(j, 3).Value2, ws.Cells(j, 4).Value2, ws.Cells(j, 5).Value2, ws.Cells(j, 6).Value2, ws.Cells(j, 7).Value2, ws.Cells(j, 8).Value2, ws.Cells(j, 9).Value2, ws.Cells(j, 10).Value2)
                    If Not IsEmpty(item(9)) Then item(9) = "'" & CStr(item(9))
                    allRows.Add item
                Next j
                For Each item In rows
                    allRows.Add item
                Next item
                n = n + 1: suffix = Format$(n, "0000")
                opening = Array(ws.Range("B4").Value2, ws.Range("D4").Value2, ws.Range("F4").Value2)
                Call MMF銘柄_作成台帳(template, "MMF_TMP_D" & suffix, CStr(proof(0)), CStr(proof(1)), allRows, created, opening)
                Set rebuilt = MMF銘柄_シート("MMF_TMP_D" & suffix)
                If rebuilt Is Nothing Then Err.Raise vbObjectError + 991, , "全件試算がありません。"
                If oldLast >= 12 Then
                    Call MMF銘柄_差分保全配列(ws.Range("K12:Y" & oldLast).Value2, rebuilt.Range("K12:Y" & oldLast).Value2)
                End If
                Call MMF銘柄_差分追記検証(ws, rebuilt, rows, oldLast, "MMF_TMP_A" & suffix, created)
                Set trial = MMF銘柄_シート("MMF_TMP_A" & suffix)
                If trial Is Nothing Then Err.Raise vbObjectError + 991, , "追記試算がありません。"
                state = MMF銘柄_差分試算残高(trial, newLast)
                additions.Add key, rows
                appended.Add key, trial
                plan.Add ws.Name, Array(trial.Name, "A" & oldLast + 1 & ":Y" & newLast, "ledger")
            End If
            total = total + CDbl(state(0))
        Next c
        Call MMF銘柄_差分まとめ数値(candidate.Cells(er, 32).Value2, openingQty)
        Call MMF銘柄_差分まとめ数値(candidate.Cells(er, 29).Value2, total)
    Next r
    If appended.Count = 0 Then Exit Sub
    count = MMF銘柄_差分まとめ検証(ix, ledgers, appended, created, offset)
    For r = FIRST_INDEX To ix.Cells(ix.Rows.Count, "A").End(xlUp).Row
        code = MMF銘柄_文字(ix.Cells(r, 1).Value2)
        If appended.Exists(code & Chr$(30) & "一般口座") Or appended.Exists(code & Chr$(30) & "特定口座") Then
            m = m + 1
            Set out = MMF銘柄_シート("MMF_TMP_M" & Format$(offset + m, "0000"))
            name = MMF銘柄_文字(ix.Cells(r, 6).Value2)
            If out Is Nothing Then Err.Raise vbObjectError + 991, , "既存まとめ試算がありません。"
            addr = "A1:K" & Application.Max(13, out.Cells(out.Rows.Count, "A").End(xlUp).Row)
            plan.Add name, Array(out.Name, addr, "summary")
        End If
    Next r
    If count <> m Then Err.Raise vbObjectError + 991, , "既存まとめ件数が不一致です。"
End Sub

' 既存シートは置換せず、追記範囲と再生成まとめだけを別ブックに転記する。
Private Sub MMF銘柄_混在複製追記(ByVal copyBook As Workbook, ByVal plan As Object)
    Dim k As Variant, item As Variant, target As Worksheet, src As Worksheet, addr As String, protected As Boolean
    If copyBook Is ThisWorkbook Then Err.Raise vbObjectError + 991, , "正式ブックへの書込は禁止です。"
    For Each k In plan.Keys
        item = plan(k): addr = CStr(item(1))
        Set target = copyBook.Worksheets(CStr(k))
        Set src = copyBook.Worksheets(CStr(item(0)))
        If Not (target.Parent Is copyBook) Or Not (src.Parent Is copyBook) Then Err.Raise vbObjectError + 991, , "転記先が不正です。"
        protected = target.ProtectContents
        If protected Then target.Unprotect Password:="1234"
        If CStr(item(2)) = "summary" Then
            target.UsedRange.UnMerge
            target.UsedRange.Clear
        ElseIf CStr(item(2)) <> "ledger" Then
            Err.Raise vbObjectError + 991, , "転記種類が不正です。"
        End If
        src.Range(addr).Copy Destination:=target.Range(addr)
        If CStr(item(2)) = "summary" Then
            target.PageSetup.PrintArea = src.PageSetup.PrintArea
            target.PageSetup.PrintTitleRows = src.PageSetup.PrintTitleRows
        End If
        If protected Then target.Protect Password:="1234"
        Call MMF銘柄_差分保全配列(src.Range(addr).FormulaR1C1, target.Range(addr).FormulaR1C1)
    Next k
End Sub


' 年限定原本は全証跡・全候補を対象年に限定し、過年度の欠落免除を拡張しない。
Private Sub MMF銘柄_混在期間確認(ByVal candidate As Worksheet, ByVal scopeYear As Long)
    Dim r As Long, last As Long, mode As String
    If scopeYear < 1900 Or scopeYear > 9999 Then Err.Raise vbObjectError + 992, , "対象年が不正です。"
    mode = CStr(candidate.Range("AG1").Value2)
    If mode <> "翌年限定 v1" And mode <> "年内限定 v1" Then Err.Raise vbObjectError + 992, , "年限定モードが不正です。"
    last = candidate.Cells(candidate.Rows.Count, "Y").End(xlUp).Row
    For r = 5 To last
        If Year(CDate(MMF銘柄_差分日(candidate.Cells(r, 28).Value2))) <> scopeYear Then Err.Raise vbObjectError + 992, , "原本残高証跡が対象年外です。"
    Next r
    last = candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row
    For r = 5 To last
        If candidate.Cells(r, 5).HasFormula Or Not candidate.Cells(r, 5).Locked Then Err.Raise vbObjectError + 992, , "原本日付の保護が不正です。"
        If Year(CDate(MMF銘柄_差分日(candidate.Cells(r, 5).Value2))) <> scopeYear Then Err.Raise vbObjectError + 992, , "候補取引が対象年外です。"
        If mode = "翌年限定 v1" And CStr(candidate.Cells(r, 1).Value2) = "取込確認表一致候補" Then Err.Raise vbObjectError + 992, , "翌年限定に既存取引が混在しています。"
    Next r
End Sub

' 原本の照合基準だけを変更する。台帳の期首簿価・全履歴は変更しない。
Private Function MMF銘柄_混在原本期首(ByVal ws As Worksheet, ByVal scopeYear As Long) As Double
    If scopeYear = 0 Then
        MMF銘柄_混在原本期首 = MMF銘柄_数値(ws.Range("B4").Value2)
    Else
        MMF銘柄_混在原本期首 = MMF銘柄_年初数量(ws, scopeYear)
    End If
End Function


' 混在CI専用の合成コピー。通常の反映試験ブックの再反映禁止は維持する。
Private Sub MMF銘柄_混在合成隔離確認()
    Dim fs As Object, marker As Worksheet, ix As Worksheet
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 993, , "単独の書込可能な合成コピーが必要です。"
    If Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then Err.Raise vbObjectError + 993, , "CI一時フォルダではありません。"
    If ThisWorkbook.Name <> "smoke-mixed-next.xlsm" And ThisWorkbook.Name <> "smoke-mixed-current.xlsm" Then Err.Raise vbObjectError + 993, , "混在CI専用ファイル名ではありません。"
    Set marker = MMF銘柄_シート("反映試験・申告不可")
    If marker Is Nothing Then Err.Raise vbObjectError + 993, , "申告不可警告がありません。"
    If Not marker.ProtectContents Or CStr(marker.Range("A1").Value2) <> "検証専用：申告資料・正式台帳として使用禁止" Then Err.Raise vbObjectError + 993, , "申告不可警告が不正です。"
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 993, , "合成銘柄一覧がありません。"
    If CStr(ix.Range("A5").Value2) <> "SyntheticUSD|USD" Then Err.Raise vbObjectError + 993, , "合成銘柄識別が不正です。"
    If ThisWorkbook.Name = "smoke-mixed-next.xlsm" Then
        If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row <> 5 Then Err.Raise vbObjectError + 993, , "前年合成銘柄数が不正です。"
    Else
        If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row <> 6 Or CStr(ix.Range("A6").Value2) <> "SyntheticAUD|AUD" Then Err.Raise vbObjectError + 993, , "年内合成銘柄数が不正です。"
    End If
End Sub

Private Sub MMF銘柄_混在合成原本(ByVal path As String, ByVal updated As Boolean)
    Dim wb As Workbook, raw As Worksheet, bal As Worksheet, savedNumber As Long, savedMessage As String
    On Error GoTo Failed
    ' 既存のUSD年限定原本を再利用し、独立したAUD・EURシートを追加する。
    Call MMF銘柄_合成年内原本(path, updated)
    Set wb = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False)
    If wb Is ThisWorkbook Or wb.ReadOnly Then Err.Raise vbObjectError + 993, , "合成原本の作成先が不正です。"
    Set bal = wb.Worksheets("残高照合")
    Set raw = wb.Worksheets.Add(Before:=bal): raw.Name = "SyntheticAUD"
    raw.Range("A1").Value2 = "Synthetic AUD only"
    raw.Range("A2").Value2 = "synthetic｜AUD｜fixture"
    raw.Range("A5:L5").Value = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    raw.Range("A6:L6").Value = Array(CDbl(DateSerial(2026, 1, 15)), "買付", 70#, 2#, Empty, 140#, 14000#, CDbl(DateSerial(2026, 1, 15)), "fixture", "synthetic", "aud2026.pdf", "1")
    raw.Range("A7:L7").Value = Array(CDbl(DateSerial(2026, 2, 10)), "買付", 30#, 3#, Empty, 90#, 9000#, CDbl(DateSerial(2026, 2, 10)), "fixture", "synthetic", "aud2026.pdf", "2")
    Dim r As Long
    r = bal.Cells(bal.Rows.Count, "A").End(xlUp).Row + 1
    bal.Range("A" & r & ":L" & r).Value = Array(CDbl(DateSerial(2026, 3, 31)), raw.Name, "AUD", 100#, 0#, 100#, 0#, 100#, 0#, "一致", "aud2026.pdf", "3")
    If updated Then
        raw.Range("A8:L8").Value = Array(CDbl(DateSerial(2026, 4, 20)), "売付", Empty, Empty, 20#, 60#, 6000#, CDbl(DateSerial(2026, 4, 20)), "fixture", "synthetic", "aud2026.pdf", "4")
        r = r + 1
        bal.Range("A" & r & ":L" & r).Value = Array(CDbl(DateSerial(2026, 6, 30)), raw.Name, "AUD", 80#, 100#, 0#, 20#, -20#, 0#, "一致", "aud2026.pdf", "5")
        Set raw = wb.Worksheets.Add(Before:=bal): raw.Name = "SyntheticEUR"
        raw.Range("A1").Value2 = "Synthetic EUR only"
        raw.Range("A2").Value2 = "synthetic｜EUR｜fixture"
        raw.Range("A5:L5").Value = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
        raw.Range("A6:L6").Value = Array(CDbl(DateSerial(2026, 4, 25)), "買付", 10#, 3#, Empty, 30#, 5000#, CDbl(DateSerial(2026, 4, 25)), "fixture", "synthetic", "eur2026.pdf", "1")
        r = r + 1
        bal.Range("A" & r & ":L" & r).Value = Array(CDbl(DateSerial(2026, 3, 31)), raw.Name, "EUR", 0#, 0#, 0#, 0#, 0#, 0#, "一致", "eur2026.pdf", "2")
        r = r + 1
        bal.Range("A" & r & ":L" & r).Value = Array(CDbl(DateSerial(2026, 6, 30)), raw.Name, "EUR", 10#, 0#, 10#, 0#, 10#, 0#, "一致", "eur2026.pdf", "3")
    End If
    wb.Save
    wb.Close SaveChanges:=False
    Exit Sub
Failed:
    savedNumber = Err.Number: savedMessage = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then
        If Not (wb Is ThisWorkbook) Then wb.Close SaveChanges:=False
    End If
    On Error GoTo 0
    Err.Raise savedNumber, , savedMessage
End Sub

Private Sub MMF銘柄_混在合成期待値(ByVal expectedCount As Long)
    Dim ix As Worksheet, gen As Worksheet, spec As Worksheet, out As Worksheet, last As Long
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 993, , "合成銘柄一覧がありません。"
    If expectedCount = 4 Then
        Call MMF銘柄_合成連続期待値(4)
        Exit Sub
    End If
    If expectedCount <> 7 And expectedCount <> 10 Then Err.Raise vbObjectError + 993, , "合成件数が不正です。"
    If CStr(ix.Range("A6").Value2) <> "SyntheticAUD|AUD" Then Err.Raise vbObjectError + 993, , "豪ドル銘柄が未登録です。"
    If expectedCount = 7 Then
        Call MMF銘柄_合成連続期待値(5)
    Else
        Call MMF銘柄_合成連続期待値(6)
    End If
    Set gen = MMF銘柄_シート("S0002_一般口座")
    Set spec = MMF銘柄_シート("S0002_特定口座")
    Set out = MMF銘柄_シート("S0002_口座別まとめ")
    If gen Is Nothing Or spec Is Nothing Or out Is Nothing Then Err.Raise vbObjectError + 993, , "豪ドル口座がありません。"
    Call MMF銘柄_差分まとめ数値(gen.Range("T12").Value2, 70#)
    Call MMF銘柄_差分まとめ数値(gen.Range("U12").Value2, 140#)
    Call MMF銘柄_差分まとめ数値(gen.Range("V12").Value2, 14000#)
    Call MMF銘柄_差分まとめ数値(spec.Range("T12").Value2, 30#)
    Call MMF銘柄_差分まとめ数値(spec.Range("U12").Value2, 90#)
    Call MMF銘柄_差分まとめ数値(spec.Range("V12").Value2, 9000#)
    last = out.Cells(out.Rows.Count, "A").End(xlUp).Row
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "F").Value2, 200#)
    If expectedCount = 7 Then
        Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 100#)
        Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 23000#)
    Else
        Call MMF銘柄_差分まとめ数値(gen.Range("P13").Value2, 6000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("R13").Value2, 4000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("S13").Value2, 2000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("T13").Value2, 50#)
        Call MMF銘柄_差分まとめ数値(gen.Range("U13").Value2, 100#)
        Call MMF銘柄_差分まとめ数値(gen.Range("V13").Value2, 10000#)
        Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 80#)
        Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 19000#)
        If CStr(ix.Range("A7").Value2) <> "SyntheticEUR|EUR" Then Err.Raise vbObjectError + 993, , "ユーロ銘柄が未登録です。"
        Set gen = MMF銘柄_シート("S0003_一般口座")
        Set spec = MMF銘柄_シート("S0003_特定口座")
        Set out = MMF銘柄_シート("S0003_口座別まとめ")
        If gen Is Nothing Or spec Is Nothing Or out Is Nothing Then Err.Raise vbObjectError + 993, , "ユーロ口座がありません。"
        Call MMF銘柄_差分まとめ数値(spec.Range("T12").Value2, 10#)
        Call MMF銘柄_差分まとめ数値(spec.Range("V12").Value2, 5000#)
        last = out.Cells(out.Rows.Count, "A").End(xlUp).Row
        If Len(CStr(out.Cells(last, "F").Value2)) <> 0 Then Err.Raise vbObjectError + 993, , "一般口座ゼロ時の取得単価は空欄です。"
        Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, 10#)
        Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, 5000#)
    End If
End Sub

' Isolated regression of the scoped copy/registration engine with parsed-shape
' synthetic collections. The raw all-security parser is tested separately.
Private Sub MMF銘柄_限定合成隔離(ByVal stepNo As Long, ByVal readOnlyMode As Boolean)
    Dim fs As Object, ix As Worksheet, root As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    If mBusy Or Application.Workbooks.Count <> 1 Or ThisWorkbook.ReadOnly <> readOnlyMode Then Err.Raise vbObjectError + 993, , "限定合成試験の隔離条件が不正です。"
    If stepNo < 1 Or stepNo > 2 Then Err.Raise vbObjectError + 993, , "限定合成段階が不正です。"
    If ThisWorkbook.Name = "smoke-scoped-base.xlsm" And stepNo = 1 And Not readOnlyMode Then
        root = ThisWorkbook.Path
    ElseIf ThisWorkbook.Name = "MMF_反映試験_申告不可.xlsm" Then
        root = fs.GetParentFolderName(ThisWorkbook.Path)
    Else
        Err.Raise vbObjectError + 993, , "限定合成ファイル名が不正です。"
    End If
    If Not fs.GetFileName(root) Like "mmf-excel-*" Then Err.Raise vbObjectError + 993, , "限定合成フォルダが不正です。"
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 993, , "合成一覧がありません。"
    If CStr(ix.Range("A5").Value2) <> "SyntheticUSD|USD" Then Err.Raise vbObjectError + 993, , "合成銘柄が不正です。"
    If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row > 6 Then Err.Raise vbObjectError + 993, , "合成銘柄数が不正です。"
    If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row = 6 And CStr(ix.Range("A6").Value2) <> "SyntheticAUD|AUD" Then Err.Raise vbObjectError + 993, , "合成銘柄が不正です。"
End Sub

Private Sub MMF銘柄_限定合成期待値(ByVal stepNo As Long)
    Dim ix As Worksheet, scopeWs As Worksheet, gen As Worksheet, spec As Worksheet, out As Worksheet
    Dim picked As Object, last As Long, marker As Worksheet, review As Worksheet
    Set ix = MMF銘柄_一覧取得(): Set scopeWs = MMF銘柄_シート("原本取込範囲")
    Set marker = MMF銘柄_シート("反映試験・申告不可"): Set review = MMF銘柄_シート(REVIEW_SHEET)
    If scopeWs Is Nothing Or marker Is Nothing Or review Is Nothing Then Err.Raise vbObjectError + 993, , "限定合成証跡がありません。"
    If Not marker.ProtectContents Or CStr(marker.Range("A3").Value2) <> "限定取込期間延長 v1" Then Err.Raise vbObjectError + 993, , "限定合成警告が不正です。"
    Set picked = CreateObject("Scripting.Dictionary")
    picked.Add "SyntheticUSD|USD", CStr(ix.Range("B5").Value2)
    picked.Add "SyntheticAUD|AUD", "Synthetic AUD only"
    Call MMF銘柄_限定連続台帳確認(ix, scopeWs, picked)
    If MMF銘柄_差分既存照合() <> 4 + 2 * stepNo Then Err.Raise vbObjectError + 993, , "限定合成履歴件数が不正です。"
    Call MMF銘柄_合成連続期待値(IIf(stepNo = 1, 5, 6))
    Set gen = MMF銘柄_シート("S0002_一般口座"): Set spec = MMF銘柄_シート("S0002_特定口座")
    Set out = MMF銘柄_シート("S0002_口座別まとめ")
    If gen Is Nothing Or spec Is Nothing Or out Is Nothing Then Err.Raise vbObjectError + 993, , "限定合成新規口座がありません。"
    Call MMF銘柄_差分まとめ数値(gen.Range("V12").Value2, 14000#)
    Call MMF銘柄_差分まとめ数値(gen.Range("L12").Value2, 100#)
    If Not IsEmpty(gen.Range("G12").Value2) Then Err.Raise vbObjectError + 993, , "外貨決済の円貨入力が空欄ではありません。"
    last = out.Cells(out.Rows.Count, "A").End(xlUp).Row
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "F").Value2, 200#)
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "G").Value2, IIf(stepNo = 1, 70#, 50#))
    Call MMF銘柄_差分まとめ数値(out.Cells(last, "H").Value2, IIf(stepNo = 1, 14000#, 10000#))
    If stepNo = 2 Then
        Call MMF銘柄_差分まとめ数値(gen.Range("R13").Value2, 4000#)
        Call MMF銘柄_差分まとめ数値(gen.Range("S13").Value2, 2000#)
    End If
    Call MMF銘柄_差分まとめ数値(scopeWs.Range("N2").Value2, CDbl(DateSerial(2025 + stepNo, 3, 31)))
    Call MMF銘柄_差分セル照合(review.Range("A3"), MMF銘柄_限定履歴表示(CDbl(DateSerial(2025, 1, 1)), CDbl(DateSerial(2025 + stepNo, 3, 31)), 2, 4 + 2 * stepNo))
    Call MMF銘柄_差分セル照合(scopeWs.Range("A2"), "範囲記録 2銘柄／課税口座登録 2銘柄。対象外行は旧原本の記録。")
End Sub

Private Sub MMF銘柄_非表示末尾複製自己試験()
    Dim src As Worksheet, tail As Worksheet, clone As Worksheet, sh As Worksheet, anchor As Worksheet
    Dim before As Object, oldActive As Worksheet, prior As Worksheet, originalCount As Long, n As Long
    Dim oldAlerts As Boolean, savedError As Long, savedMessage As String, stage As String, failStage As String
    Dim oldVisibility As XlSheetVisibility, captured As Boolean, cleanupFailed As Boolean, key As Variant
    oldAlerts = Application.DisplayAlerts
    Set before = CreateObject("Scripting.Dictionary")
    before.CompareMode = vbTextCompare
    For Each sh In ThisWorkbook.Worksheets
        before.Add sh.Name, sh
        If sh.Visible = xlSheetVisible Then Set oldActive = sh
    Next sh
    originalCount = before.Count
    On Error GoTo Failed
    stage = "setup"
    If oldActive Is Nothing Then Err.Raise vbObjectError + 977
    Application.DisplayAlerts = False
    ' Add after a visible final sheet. Do not Move sheets: moving across hidden
    ' tabs is not a reliable way to construct an actual hidden-tail fixture.
    Set anchor = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    oldVisibility = anchor.Visible: captured = True
    If oldVisibility <> xlSheetVisible Then anchor.Visible = xlSheetVisible
    Set src = ThisWorkbook.Worksheets.Add(After:=anchor)
    src.Range("B3").Value2 = "synthetic source"
    src.Range("F3").Value2 = "AUD"
    src.Range("B4").Value2 = 70#
    Set tail = ThisWorkbook.Worksheets.Add(After:=src)
    tail.Range("B3").Value2 = "synthetic sentinel"
    tail.Range("F3").Value2 = "USD"
    tail.Range("B4").Value2 = 190#
    stage = "layout"
    If ThisWorkbook.Worksheets.Count <> originalCount + 2 Then Err.Raise vbObjectError + 977
    If Not (ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count) Is tail) Then Err.Raise vbObjectError + 977
    oldActive.Activate
    anchor.Visible = oldVisibility
    src.Visible = xlSheetHidden
    tail.Visible = xlSheetVeryHidden
    stage = "copy"
    Set clone = MMF銘柄_複製新規特定(src)
    stage = "content"
    If clone Is src Or clone Is tail Then Err.Raise vbObjectError + 977, , "非表示末尾複製の識別に失敗しました。"
    If clone.Range("B3").Value2 <> "synthetic source" Or clone.Range("F3").Value2 <> "AUD" Or clone.Range("B4").Value2 <> 70# Then _
        Err.Raise vbObjectError + 977, , "非表示末尾複製の内容が不一致です。"
    stage = "isolation"
    clone.Visible = xlSheetVisible
    clone.Range("B4").Value2 = 50#
    If src.Range("B4").Value2 <> 70# Or tail.Range("B4").Value2 <> 190# Or tail.Visible <> xlSheetVeryHidden Or src.Visible <> xlSheetHidden Then _
        Err.Raise vbObjectError + 977, , "非表示末尾の既存シートが変化しました。"
    GoTo Finish
Failed:
    savedError = Err.Number: savedMessage = Err.Description
    failStage = stage
    If stage = "copy" And Left$(mScopedAppendStage, 4) = "copy" Then failStage = mScopedAppendStage
Finish:
    On Error Resume Next
    If Not oldActive Is Nothing Then oldActive.Activate
    ' Re-enumerate live sheets; never depend on pre-Move or stale COM
    ' references, and never delete a sheet present in the original roster.
    For n = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set sh = ThisWorkbook.Worksheets(n)
        If Not before.Exists(sh.Name) Then
            Err.Clear
            sh.Visible = xlSheetVisible
            If Err.Number <> 0 Then cleanupFailed = True
            Err.Clear
            sh.Delete
            If Err.Number <> 0 Then cleanupFailed = True
        End If
    Next n
    If captured Then
        Err.Clear
        anchor.Visible = oldVisibility
        If Err.Number <> 0 Or anchor.Visible <> oldVisibility Then cleanupFailed = True
    End If
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If ThisWorkbook.Worksheets.Count <> originalCount Then cleanupFailed = True
    For Each sh In ThisWorkbook.Worksheets
        If Not before.Exists(sh.Name) Then
            cleanupFailed = True
        Else
            Set prior = before(sh.Name)
            If Not (prior Is sh) Then cleanupFailed = True
        End If
    Next sh
    If cleanupFailed Then
        mScopedAppendStage = "cleanup" & failStage
        Err.Raise vbObjectError + 977, , "非表示末尾試験の復元に失敗しました。"
    End If
    If savedError <> 0 Then
        mScopedAppendStage = failStage
        Err.Raise savedError, , savedMessage
    End If
End Sub

Public Function MMFHiddenCopySyntheticSelfTest() As String
    Dim fs As Object, oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    If ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then GoTo Failed
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False
    mScopedAppendStage = "entry"
    Call MMF銘柄_非表示末尾複製自己試験
    MMFHiddenCopySyntheticSelfTest = "PASS"
    GoTo Finish
Failed:
    MMFHiddenCopySyntheticSelfTest = "FAIL_" & mScopedAppendStage & "_" & CStr(Err.Number)
Finish:
    mScopedAppendStage = ""
    If captured Then Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
End Function

Public Function MMFDeltaSyntheticScopedExportSelfTest(ByVal stepNo As Long) As String
    Dim fs As Object, ix As Worksheet, review As Worksheet, scopeWs As Worksheet, marker As Worksheet
    Dim picked As Object, allPicked As Object, newProof As Object, trades As New Collection, prior As New Collection
    Dim openings As New Collection, scope As New Collection, history As Collection, results As Collection, compared As Collection
    Dim a As Variant, fields(0 To 22) As Variant, item As Variant, r As Long, c As Long, count As Long, oldCount As Long
    Dim label As String, root As String, outputPath As String, stage As String
    Dim startDay As Double, endDay As Double, sourceEnd As Double, d As Double
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, rejected As Boolean
    On Error GoTo Failed
    stage = "guard"
    Call MMF銘柄_限定合成隔離(stepNo, False)
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set ix = MMF銘柄_一覧取得(): Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set marker = MMF銘柄_シート("反映試験・申告不可")
    If marker Is Nothing Or review Is Nothing Then Err.Raise vbObjectError + 993, , "合成基準がありません。"
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False
    stage = "hiddentailcopy"
    Call MMF銘柄_非表示末尾複製自己試験
    stage = "guard"
    Application.CalculateFullRebuild
    oldCount = MMF銘柄_差分既存照合()
    label = CStr(ix.Range("B5").Value2)
    startDay = CDbl(DateSerial(2025, 1, 1)): endDay = CDbl(DateSerial(2024 + stepNo, IIf(stepNo = 1, 12, 3), IIf(stepNo = 1, 31, 31)))
    sourceEnd = CDbl(DateSerial(2025 + stepNo, 3, 31))
    Set picked = CreateObject("Scripting.Dictionary"): picked.Add "SyntheticUSD|USD", label
    Set allPicked = CreateObject("Scripting.Dictionary"): allPicked.Add "SyntheticUSD|USD", label: allPicked.Add "SyntheticAUD|AUD", "Synthetic AUD only"
    Set newProof = CreateObject("Scripting.Dictionary")
    stage = "baseline"
    If stepNo = 1 Then
        If oldCount <> 4 Or Not MMF銘柄_シート("原本取込範囲") Is Nothing Then Err.Raise vbObjectError + 993, , "限定初回合成基準が不正です。"
        Call MMF銘柄_合成連続期待値(4)
        root = ThisWorkbook.Path
        marker.Delete
        Set scopeWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        scopeWs.Name = "原本取込範囲"
        scopeWs.Range("A1").Value2 = "全銘柄原本の取込範囲（残高照合済み・取得費未確定）"
        scopeWs.Range("A4:I4").Value2 = Array("銘柄コード", "銘柄名", "原本シート", "原本取引数", "通貨", "原本期首総数量", "原本期末総数量", "取込状態", "理由・確認事項")
        scopeWs.Range("A5:I5").Value2 = Array("SyntheticUSD", label, "SyntheticUSD", 4, "USD", 0#, 210#, "取込対象", "fixture")
        scopeWs.Range("M1:O1").Value2 = Array("選択開始日", "選択終了日", "対象限定")
        scopeWs.Range("M2:O2").Value2 = Array(startDay, endDay, "はい")
        scopeWs.Protect Password:="1234", AllowFiltering:=True
        newProof.Add "SyntheticAUD|AUD", Array("Synthetic AUD only", "AUD", 70#, 1&)
    Else
        root = fs.GetParentFolderName(ThisWorkbook.Path)
        Call MMF銘柄_限定連続条件(marker)
        Call MMF銘柄_限定合成期待値(1)
        Set scopeWs = MMF銘柄_シート("原本取込範囲")
        picked.Add "SyntheticAUD|AUD", "Synthetic AUD only"
    End If
    For r = 5 To review.Cells(review.Rows.Count, "A").End(xlUp).Row
        a = review.Cells(r, 1).Resize(1, 23).Value2
        For c = 0 To 22
            fields(c) = a(1, c + 1)
        Next c
        prior.Add fields: trades.Add fields
    Next r
    stage = "fixture"
    d = CDbl(DateSerial(2025 + stepNo, 1, 10))
    If stepNo = 1 Then
        trades.Add Array("SyntheticUSD|USD", label, "USD", "一般口座", d, "売", Empty, Empty, 20#, 80#, 10000#, Empty, Empty, "fixture", Empty, Empty, "SyntheticUSD", 10, "scoped.pdf", "1", "一般口座（参考）", d, "fixture")
        trades.Add Array("SyntheticAUD|AUD", "Synthetic AUD only", "AUD", "一般口座", d, "買", 70#, 2#, Empty, 140#, Empty, Empty, 100#, "fixture", Empty, Empty, "SyntheticAUD", 6, "scoped.pdf", "2", "一般口座（参考）", d, "fixture")
    Else
        trades.Add Array("SyntheticUSD|USD", label, "USD", "一般口座", d, "買", 60#, 4#, Empty, 240#, 24000#, Empty, Empty, "fixture", Empty, Empty, "SyntheticUSD", 11, "scoped.pdf", "3", "一般口座（参考）", d, "fixture")
        trades.Add Array("SyntheticAUD|AUD", "Synthetic AUD only", "AUD", "一般口座", d, "売", Empty, Empty, 20#, 60#, Empty, Empty, 100#, "fixture", Empty, Empty, "SyntheticAUD", 7, "scoped.pdf", "4", "一般口座（参考）", d, "fixture")
    End If
    openings.Add Array("SyntheticUSD|USD", label, "USD", "一般口座", Empty, Empty, Empty, Empty, 0#)
    openings.Add Array("SyntheticAUD|AUD", "Synthetic AUD only", "AUD", "一般口座", Empty, Empty, Empty, Empty, 0#)
    scope.Add Array("SyntheticUSD", label, "SyntheticUSD", 4 + stepNo, "USD", 0#, IIf(stepNo = 1, 190#, 250#), "取込対象", "fixture")
    scope.Add Array("SyntheticAUD", "Synthetic AUD only", "SyntheticAUD", stepNo, "AUD", 0#, IIf(stepNo = 1, 70#, 50#), "取込対象", "fixture")
    Set compared = MMF銘柄_限定比較行(trades, prior, picked, startDay, endDay)
    For Each item In compared
        If item(2) <> 0 Or item(3) <> 0 Then Err.Raise vbObjectError + 993, , "合成既存比較が不一致です。"
    Next item
    If Not MMF銘柄_限定比較順一致(trades, prior, picked, startDay, endDay) Then Err.Raise vbObjectError + 993, , "合成既存順序が不一致です。"
    Set history = MMF銘柄_限定履歴候補(trades, allPicked, endDay)
    If history.Count <> 2 Then Err.Raise vbObjectError + 993, , "合成追加件数が不正です。"
    stage = "export"
    mScopedTrialStage = ""
    mScopedAppendStage = ""
    Set results = MMF銘柄_限定追加試算(trades, openings, scope, picked, startDay, endDay, history, sourceEnd, root, outputPath, newProof)
    mScopedTrialStage = "postexport"
    If Not fs.FileExists(outputPath) Or MMF銘柄_差分既存照合() <> oldCount Then Err.Raise vbObjectError + 993, , "合成保存または元履歴が不正です。"
    For Each item In results
        count = count + CLng(item(3))
    Next item
    If count <> 2 Then Err.Raise vbObjectError + 993, , "合成試算件数が不正です。"
    stage = "duplicate"
    On Error Resume Next
    Set history = MMF銘柄_限定履歴候補(trades, allPicked, sourceEnd)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then Err.Raise vbObjectError + 993, , "同一期間の再追加が拒否されません。"
    MMFDeltaSyntheticScopedExportSelfTest = outputPath
    GoTo Finish
Failed:
    If stage = "hiddentailcopy" And mScopedAppendStage <> "" Then stage = stage & mScopedAppendStage
    If stage = "export" And mScopedTrialStage <> "" Then stage = stage & mScopedTrialStage
    If Left$(stage, 6) = "export" And mScopedTrialStage = "append" Then stage = "exportappend" & mScopedAppendStage
    MMFDeltaSyntheticScopedExportSelfTest = "FAIL_" & stage & "_" & CStr(Err.Number)
Finish:
    mScopedTrialStage = ""
    mScopedAppendStage = ""
    If captured Then
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
End Function

Public Function MMFDeltaSyntheticScopedReadSelfTest(ByVal stepNo As Long) As String
    On Error GoTo Failed
    Call MMF銘柄_限定合成隔離(stepNo, True)
    Call MMF銘柄_限定合成期待値(stepNo)
    MMFDeltaSyntheticScopedReadSelfTest = "PASS"
    Exit Function
Failed:
    MMFDeltaSyntheticScopedReadSelfTest = "FAIL_" & CStr(Err.Number)
End Function

Public Function MMFDeltaSyntheticMixedExportSelfTest() As String
    Dim fs As Object, candidate As Worksheet, oldCount As Long, expectedMatches As Long, added As Long, matched As Long, r As Long
    Dim oldEvents As Boolean, oldAlerts As Boolean, captured As Boolean, savedNumber As Long, savedMessage As String
    Dim code As String, result As String, updated As Boolean
    On Error GoTo Failed
    If mBusy Or mSmokeMode Or mSmokeChain Or mNextYearPreview Or mCurrentYearPreview Or mNewExportFolder <> "" Then Err.Raise vbObjectError + 993, , "別試験が実行中です。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_entry"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_混在合成隔離確認
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not MMF銘柄_シート("差分取込候補") Is Nothing Then Err.Raise vbObjectError + 993, , "既存候補を変更しません。"
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts: captured = True
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Application.CalculateFullRebuild
    If Application.CalculationState <> xlDone Then Err.Raise vbObjectError + 993, , "再計算が未完了です。"
    If mSmokeDiagnostic Then mSmokeStage = "mixed_old_history"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    oldCount = MMF銘柄_差分既存照合()
    updated = (ThisWorkbook.Name = "smoke-mixed-current.xlsm")
    If updated Then
        If oldCount <> 7 Then Err.Raise vbObjectError + 993, , "年内の合成履歴件数が不正です。"
        mSmokeSource = fs.BuildPath(ThisWorkbook.Path, "synthetic-mixed-q2.xlsx")
        expectedMatches = 3
    Else
        If oldCount <> 4 Then Err.Raise vbObjectError + 993, , "前年の合成履歴件数が不正です。"
        mSmokeSource = fs.BuildPath(ThisWorkbook.Path, "synthetic-mixed-q1.xlsx")
        expectedMatches = 0
    End If
    Call MMF銘柄_混在合成期待値(oldCount)
    If mSmokeDiagnostic Then mSmokeStage = "mixed_fixture"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_混在合成原本(mSmokeSource, updated)
    mSmokeMode = True: mSmokeChain = True
    If updated Then mCurrentYearPreview = True Else mNextYearPreview = True
    If mSmokeDiagnostic Then mSmokeStage = "mixed_candidate"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    Call MMF銘柄_差分候補
    mCurrentYearPreview = False: mNextYearPreview = False
    Set candidate = MMF銘柄_シート("差分取込候補")
    If candidate Is Nothing Then Err.Raise vbObjectError + 993, , "混在候補がありません。"
    Call MMF銘柄_差分まとめ数値(candidate.Range("Y2").Value2, 0#)
    Call MMF銘柄_差分まとめ数値(candidate.Range("AG2").Value2, 2026#)
    Call MMF銘柄_差分まとめ数値(candidate.Range("AG3").Value2, 4#)
    Call MMF銘柄_差分まとめ数値(candidate.Range("AI2").Value2, 1#)
    If mSmokeDiagnostic Then mSmokeStage = "mixed_confirm"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    For r = 5 To candidate.Cells(candidate.Rows.Count, "A").End(xlUp).Row
        Select Case CStr(candidate.Cells(r, 1).Value2)
            Case "取込確認表一致候補": matched = matched + 1
            Case "追加候補・未確認"
                added = added + 1
                code = CStr(candidate.Cells(r, 2).Value2)
                Select Case code
                    Case "SyntheticUSD|USD": candidate.Cells(r, 19).Value2 = "一般口座"
                    Case "SyntheticAUD|AUD"
                        If CStr(candidate.Cells(r, 11).Value2) = "2" Then candidate.Cells(r, 19).Value2 = "特定口座" Else candidate.Cells(r, 19).Value2 = "一般口座"
                    Case "SyntheticEUR|EUR": candidate.Cells(r, 19).Value2 = "特定口座"
                    Case Else: Err.Raise vbObjectError + 993, , "未定義合成銘柄です。"
                End Select
                candidate.Cells(r, 23).Value2 = "確認済"
            Case Else: Err.Raise vbObjectError + 993, , "混在候補判定が不正です。"
        End Select
    Next r
    If added <> 3 Or matched <> expectedMatches Then Err.Raise vbObjectError + 993, , "混在候補件数が不正です。"
    mNewExportFolder = ThisWorkbook.Path: mNewExportPath = ""
    If mSmokeDiagnostic Then mSmokeStage = "mixed_trial"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    result = MMF銘柄_新規差分試算本体()
    If mSmokeDiagnostic Then mSmokeStage = "mixed_export_readback"
    If mSmokeDiagnostic Then MMFDeltaWriteCheckpoint
    If Not fs.FileExists(mNewExportPath) Then Err.Raise vbObjectError + 993, , "混在反映試験ファイルがありません。"
    If MMF銘柄_差分既存照合() <> oldCount Then Err.Raise vbObjectError + 993, , "元の履歴が変化しました。"
    Call MMF銘柄_混在合成期待値(oldCount)
    MMFDeltaSyntheticMixedExportSelfTest = mNewExportPath
    GoTo Finish
Failed:
    savedNumber = Err.Number: savedMessage = Err.Description
Finish:
    mNewExportFolder = "": mNewExportPath = ""
    mSmokeMode = False: mSmokeChain = False: mSmokeSource = ""
    mCurrentYearPreview = False: mNextYearPreview = False
    If captured Then
        Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    End If
    If savedNumber <> 0 Then Err.Raise savedNumber, , savedMessage
End Function

' Synthetic mixed export only: fixed diagnostic markers, never raw errors or client data.
Public Function MMFDeltaSyntheticMixedExportDiagnostic() As String
    Dim path As String, n As Long, original As Long
    If mSmokeDiagnostic Then Err.Raise vbObjectError + 993, , "別の診断が実行中です。"
    On Error GoTo Failed
    mSmokeDiagnostic = True: mSmokeStage = "mixed_entry": mSmokeOriginalError = 0
    MMFDeltaWriteCheckpoint
    path = MMFDeltaSyntheticMixedExportSelfTest()
    mSmokeDiagnostic = False: mSmokeStage = "": mSmokeOriginalError = 0
    MMFDeltaSyntheticMixedExportDiagnostic = path
    Exit Function
Failed:
    n = Err.Number: original = mSmokeOriginalError
    MMFDeltaSyntheticMixedExportDiagnostic = "MMF_DELTA_FAILURE=" & mSmokeStage & "; VBA_ERROR=" & CStr(n) & "; ORIGINAL_ERROR=" & CStr(original) & "; REASON=mixed_export"
    mSmokeDiagnostic = False: mSmokeStage = "": mSmokeOriginalError = 0
End Function

Public Function MMFDeltaSyntheticMixedReimportSelfTest(ByVal expectedCount As Long) As String
    Dim fs As Object, folder As String, result As String, savedNumber As Long, savedMessage As String
    On Error GoTo Failed
    If mBusy Or mSmokeMode Or mSmokeChain Or mCurrentYearPreview Or mNextYearPreview Then Err.Raise vbObjectError + 993, , "別試験が実行中です。"
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = fs.GetParentFolderName(ThisWorkbook.Path)
    If Not fs.GetFileName(folder) Like "mmf-excel-*" Or Not ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then Err.Raise vbObjectError + 993, , "隔離された読取専用試験ファイルが必要です。"
    Select Case expectedCount
        Case 7: mSmokeSource = fs.BuildPath(folder, "synthetic-mixed-q1.xlsx")
        Case 10: mSmokeSource = fs.BuildPath(folder, "synthetic-mixed-q2.xlsx")
        Case Else: Err.Raise vbObjectError + 993, , "混在再取込件数が不正です。"
    End Select
    If Not fs.FileExists(mSmokeSource) Then Err.Raise vbObjectError + 993, , "合成混在原本がありません。"
    mSmokeMode = True: mCurrentYearPreview = True
    result = MMFDeltaReimportSelfTest()
    If result <> "PASS" Or MMF銘柄_差分既存照合() <> expectedCount Then Err.Raise vbObjectError + 993, , "混在再取込が不合格です。"
    Call MMF銘柄_混在合成期待値(expectedCount)
    MMFDeltaSyntheticMixedReimportSelfTest = "PASS"
    GoTo Finish
Failed:
    savedNumber = Err.Number: savedMessage = Err.Description
Finish:
    mSmokeMode = False: mSmokeSource = "": mCurrentYearPreview = False
    If savedNumber <> 0 Then Err.Raise savedNumber, , savedMessage
End Function

' 移管試算用の読取照合。通常台帳・確認履歴は変更しない。
Public Sub MMF銘柄_移管開始照合()
    Dim count As Long
    If mBusy Then Err.Raise vbObjectError + 994, , "他の取込処理が実行中です。"
    count = MMF銘柄_差分既存照合()
End Sub


' 診断は合成試験専用。顧客データ・パス・COM生メッセージを返さない。
Public Function MMFDeltaSyntheticExportDiagnostic() As String
    Dim path As String, n As Long, original As Long, reason As String, description As String
    If mSmokeDiagnostic Then Err.Raise vbObjectError + 986, , "別の診断が実行中です。"
    On Error GoTo Failed
    mSmokeDiagnostic = True: mSmokeStage = "entry": mSmokeOriginalError = 0
    MMFDeltaWriteCheckpoint
    path = MMFDeltaSyntheticExportSelfTest()
    mSmokeDiagnostic = False: mSmokeStage = "": mSmokeOriginalError = 0
    MMFDeltaSyntheticExportDiagnostic = path
    Exit Function
Failed:
    n = Err.Number: description = Err.Description: original = mSmokeOriginalError
    reason = "unclassified"
    Select Case True
        Case InStr(description, "VBAUpdater反映後") > 0 Or InStr(description, "計算式ひな形を更新") > 0
            reason = "template_formula_stale"
        Case InStr(description, "まとめ表の作成に失敗") > 0
            reason = "summary_creation"
        Case InStr(description, "過去計算結果が再現") > 0
            reason = "historical_recalculation"
        Case InStr(description, "既存一時シート") > 0
            reason = "temporary_sheet_collision"
        Case InStr(description, "確認入力") > 0 Or InStr(description, "金額の確認") > 0
            reason = "confirmation_required"
        Case InStr(description, "期首") > 0
            reason = "opening_balance"
        Case InStr(description, "原本期末数量") > 0
            reason = "source_closing_quantity"
        Case InStr(description, "見出し") > 0 Or InStr(description, "列構成") > 0
            reason = "source_schema"
        Case InStr(description, "中断地点") > 0 Or InStr(description, "中断復元") > 0
            reason = "rollback_failed"
        Case InStr(description, "保護") > 0
            reason = "protection"
    End Select
    MMFDeltaSyntheticExportDiagnostic = "MMF_DELTA_FAILURE=" & mSmokeStage & "; VBA_ERROR=" & CStr(n) & "; ORIGINAL_ERROR=" & CStr(original) & "; REASON=" & reason
    mSmokeDiagnostic = False: mSmokeStage = "": mSmokeOriginalError = 0
End Function

' Diagnostic only: append a fixed token to a pre-created synthetic test sidecar.
Private Sub MMFDeltaWriteCheckpoint()
    Dim fs As Object, tracePath As String, f As Integer, opened As Boolean
    On Error GoTo Finish
    If Not mSmokeDiagnostic Then Exit Sub
    If ThisWorkbook.Name <> "smoke.xlsm" And ThisWorkbook.Name <> "smoke-mixed-next.xlsm" And ThisWorkbook.Name <> "smoke-mixed-current.xlsm" Then Exit Sub
    If ThisWorkbook.ReadOnly Then Exit Sub
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then Exit Sub
    tracePath = fs.BuildPath(ThisWorkbook.Path, "mmf-delta-trace.txt")
    If Not fs.FileExists(tracePath) Then Exit Sub
    If mSmokeStage = "" Or mSmokeStage Like "*[!a-z_]*" Then Exit Sub
    f = FreeFile
    Open tracePath For Append As #f
    opened = True
    Print #f, "MMF_DELTA_CHECKPOINT=" & mSmokeStage
Finish:
    On Error Resume Next
    If opened Then Close #f
End Sub

' A non-mutating probe distinguishes macro lookup from execution failure.
Public Function MMFDeltaProbe() As String
    MMFDeltaProbe = "PASS"
End Function


' Synthetic structural fixture: no customer content. Cross-quarter settlement, JPY, NISA and formula rejection.
Public Function MMF銘柄_全銘柄形式自己試験() As String
    Dim wb As Workbook, ix As Worksheet, un As Worksheet, ev As Worksheet, bal As Worksheet, raw As Worksheet
    Dim t As Collection, o As Collection, sc As Collection, item As Variant, headers As Variant, i As Long, rejected As Boolean
    Dim stage As String, d0 As Double, d1 As Double, d2 As Double, dt As Double, receipt As Double, coveredFrom As Double
    Dim nr As New Collection, nd As Collection, nt As Object, ns As Object
    Dim br As New Collection
    On Error GoTo Failed
    stage = "fixture"
    d0 = CDbl(DateSerial(2024, 3, 29)): d1 = CDbl(DateSerial(2024, 6, 28)): d2 = CDbl(DateSerial(2024, 9, 30))
    dt = CDbl(DateSerial(2024, 6, 28)): receipt = CDbl(DateSerial(2024, 7, 2))
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ix = wb.Worksheets(1): ix.Name = "銘柄一覧"
    Set un = wb.Worksheets.Add(After:=ix): un.Name = "取引一覧（統合）"
    Set ev = wb.Worksheets.Add(After:=un): ev.Name = "残高明細"
    Set bal = wb.Worksheets.Add(After:=ev): bal.Name = "残高照合"
    headers = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    ix.Range("A5:I5").Value = Array("銘柄コード", "銘柄名（最終確認名）", "台帳シート名", "取引件数", "配当・分配・利金", "その他記録", "期首数量（2024/3/29）", "期末数量（2024/9/30）", "状況")
    un.Range("A5:L5").Value = headers
    un.Range("M5:P5").Value = Array("銘柄コード", "銘柄名", "口座区分", "通貨")
    ev.Range("A5:I5").Value = Array("基準日", "銘柄コード", "銘柄名", "保有数量", "原本数量", "原本銘柄名", "原本記載（参考）", "出典PDF", "PDF頁")
    bal.Range("A5:J5").Value = Array("基準日", "銘柄コード", "銘柄名", "前期残高", "増減数量", "原本期末残高", "差異", "判定", "前期出典", "当期出典")
    For i = 1 To 2
        Set raw = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)): raw.Name = "Fixture" & i
        raw.Range("A1").Value2 = raw.Name: raw.Range("A2").Value2 = "T" & i & "｜2024/04/01～2024/09/30｜fixture"
        raw.Range("A5:L5").Value = headers
        raw.Range("A6:L6").Value = Array(dt, "買", 10#, 100#, Empty, Empty, 1000#, receipt, "お支払金額", IIf(i = 1, "一般口座", "NISA（成長）"), "fixture.pdf", 1)
        ix.Cells(i + 5, 1).Resize(1, 9).Value = Array("T" & i, raw.Name, raw.Name, 1, 0, 0, 0, 10, "取引あり")
        un.Cells(i + 5, 1).Resize(1, 12).Value2 = raw.Range("A6:L6").Value2
        un.Cells(i + 5, 13).Resize(1, 4).Value = Array("T" & i, raw.Name, IIf(i = 1, "一般口座", "NISA（成長）"), "JPY")
        ev.Cells(i + 5, 1).Resize(1, 9).Value = Array(d2, "T" & i, raw.Name, 10, "10", raw.Name, "fixture", "fixture.pdf", 1)
        bal.Cells(2 * i + 4, 1).Resize(1, 6).Value = Array(d1, "T" & i, raw.Name, 0, 0, 0)
        bal.Cells(2 * i + 5, 1).Resize(1, 6).Value = Array(d2, "T" & i, raw.Name, 0, 10, 10)
    Next i
    Set raw = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)): raw.Name = "分配金・配当・利金（参考）"
    raw.Range("A5:L5").Value = headers
    raw.Range("A6:L6").Value = un.Range("A6:L6").Value2
    Set raw = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)): raw.Name = "資金移動・その他（参考）"
    raw.Range("A5:L5").Value = headers
    raw.Range("A6:L6").Value = un.Range("A6:L6").Value2
    For i = 6 To 9
        bal.Cells(i, 7).Formula = "=D" & i & "+E" & i & "-F" & i
        bal.Cells(i, 8).Formula = "=IF(G" & i & "=0,""一致"",""要確認"")"
    Next i
    stage = "valid"
    Set t = New Collection: Set o = New Collection: Set sc = New Collection
    Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc, coveredFrom)
    If coveredFrom <> CDbl(DateSerial(2024, 4, 1)) Then GoTo Failed
    If t.Count <> 1 Or o.Count <> 2 Or sc.Count <> 2 Then GoTo Failed
    item = t(1)
    If item(9) <> 1000# Or item(10) <> 1000# Or item(4) <> dt Or item(21) <> receipt Then GoTo Failed
    item = sc(2)
    If item(7) <> "未取込" Then GoTo Failed
    stage = "nisa_reference"
    Set t = New Collection: Set o = New Collection: Set sc = New Collection
    Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc, coveredFrom, nr)
    If nr.Count <> 1 Or t.Count <> 1 Or o.Count <> 2 Then GoTo Failed
    item = sc(2): If item(7) <> "NISA参考候補" Then GoTo Failed
    Set ns = CreateObject("Scripting.Dictionary"): ns.Add "T2|JPY", True
    Call MMF銘柄_NISA範囲(nr, ns, dt + 1#, d2, nd, nt)
    If nd.Count <> 0 Or nt.Count <> 1 Then GoTo Failed
    item = nt("T2|JPY")
    If item(3) <> 10# Or item(4) <> 1000# Or item(5) <> 0# Then GoTo Failed
    Call MMF銘柄_NISA範囲(nr, ns, dt, dt, nd, nt)
    If nd.Count <> 1 Then GoTo Failed
    item = nt("T2|JPY")
    If item(3) <> 0# Or item(5) <> 10# Or item(6) <> 1000# Then GoTo Failed
    stage = "bad_formula"
    bal.Cells(6, 7).Formula = "=0"
    Set t = New Collection: Set o = New Collection: Set sc = New Collection
    On Error Resume Next
    Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "bad_union"
    bal.Cells(6, 7).Formula = "=D6+E6-F6"
    un.Cells(6, 7).Value2 = 1001#
    Set t = New Collection: Set o = New Collection: Set sc = New Collection
    On Error Resume Next
    Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "bad_coverage"
    un.Cells(6, 7).Value2 = 1000#
    wb.Worksheets("Fixture2").Range("A2").Value2 = "T2｜2024/04/02～2024/09/30｜fixture"
    Set t = New Collection: Set o = New Collection: Set sc = New Collection
    On Error Resume Next
    Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "foreign_bond_native_buy"
    wb.Worksheets("Fixture2").Range("A2").Value2 = "T2｜2024/04/01～2024/09/30｜fixture"
    Set raw = wb.Worksheets("Fixture1")
    raw.Range("A6:L6").Value = Array(dt, "買", 10#, 100#, Empty, 10#, Empty, receipt, "お支払金額", _
                                    "一般口座／数量は千単位を実額に換算；単価は原本表示（額面100単位当り）", "fixture.pdf", 1)
    un.Range("A6:L6").Value2 = raw.Range("A6:L6").Value2
    un.Cells(6, 16).Value2 = "USD"
    Set t = New Collection: Set o = New Collection: Set sc = New Collection
    Call MMF銘柄_全銘柄原本解析(wb, bal, t, o, sc, coveredFrom, , , , br)
    If t.Count <> 0 Or o.Count <> 0 Or br.Count <> 1 Or sc.Count <> 2 Then GoTo Failed
    item = br(1)
    If MMF銘柄_選択キー(item(0)) <> "T1|USD" Or item(5) <> "買" Or item(6) <> 10# Or item(7) <> 10# Then GoTo Failed
    If Not IsEmpty(item(8)) Or item(16) <> dt Then GoTo Failed
    wb.Close SaveChanges:=False
    MMF銘柄_全銘柄形式自己試験 = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    MMF銘柄_全銘柄形式自己試験 = "FAIL_" & stage
End Function


Public Function MMF銘柄_対象選択自己試験() As String
    Dim t As New Collection, o As New Collection, picked As Object, item As Variant, i As Long, a As Double, b As Double, c As Double
    Dim stage As String, rejected As Boolean, holding As Variant, holdCode As String
    Dim wb As Workbook, ws As Worksheet
    On Error GoTo Failed
    a = CDbl(DateSerial(2024, 1, 1)): b = CDbl(DateSerial(2024, 2, 1)): c = CDbl(DateSerial(2024, 3, 1))
    Set picked = CreateObject("Scripting.Dictionary"): picked.Add "A|JPY", True
    For i = 1 To 2
        o.Add Array("'A|JPY", "'A", "JPY", IIf(i = 1, "一般口座", "特定口座"), Empty, Empty, Empty, Empty, 100#, Empty, IIf(i = 1, 100#, 0#))
        o.Add Array("'B|JPY", "'B", "JPY", IIf(i = 1, "一般口座", "特定口座"), Empty, Empty, Empty, Empty, 20#, Empty, Empty)
    Next i
    t.Add Array("'A|JPY", "'A", "JPY", "一般口座", a, "買", 30#, Empty, Empty)
    t.Add Array("'A|JPY", "'A", "JPY", "一般口座", b, "売", Empty, Empty, 5#)
    t.Add Array("'A|JPY", "'A", "JPY", "一般口座", c, "買", 10#, Empty, Empty)
    t.Add Array("'B|JPY", "'B", "JPY", "一般口座", b, "売", Empty, Empty, 10#)
    stage = "inclusive"
    Call MMF銘柄_対象絞込(t, o, picked, b, b, a, c)
    If t.Count <> 1 Or o.Count <> 2 Then GoTo Failed
    item = t(1): If item(4) <> b Or item(8) <> 5# Then GoTo Failed
    item = o(1): If item(8) <> 130# Or item(10) <> 130# Then GoTo Failed
    If Not IsEmpty(item(4)) Or Not IsEmpty(item(5)) Or Not IsEmpty(item(6)) Then GoTo Failed
    item = o(2): If item(8) <> 130# Or item(10) <> 0# Then GoTo Failed
    stage = "empty_period"
    Call MMF銘柄_対象絞込(t, o, picked, c, c, b, c)
    If t.Count <> 0 Or o.Count <> 2 Then GoTo Failed
    item = o(1): If item(8) <> 125# Or item(9) <> c Or item(10) <> 125# Then GoTo Failed
    stage = "invalid_range"
    On Error Resume Next
    Call MMF銘柄_対象絞込(t, o, picked, a, c, b, c)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "unknown_security"
    picked.Add "C|JPY", True
    On Error Resume Next
    Call MMF銘柄_対象絞込(t, o, picked, c, c, b, c)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "holding_only"
    Set t = New Collection: Set o = New Collection: Set picked = CreateObject("Scripting.Dictionary")
    holding = Array("'H", "'Holding", "'H", 0, "", 15#, 15#, "未取込", "'無取引：取引通貨の明示確認が必要")
    If Not MMF銘柄_無取引選択可能(holding) Then GoTo Failed
    holdCode = MMF銘柄_無取引選択追加(holding, "JPY", c, o)
    If holdCode <> "H|JPY" Or o.Count <> 2 Then GoTo Failed
    picked.Add holdCode, True
    Call MMF銘柄_対象絞込(t, o, picked, b, b, a, c)
    If t.Count <> 0 Or o.Count <> 2 Then GoTo Failed
    For Each item In o
        If item(8) <> 15# Or item(9) <> b Or Not IsEmpty(item(10)) Then GoTo Failed
        For i = 4 To 7
            If Not IsEmpty(item(i)) Then GoTo Failed
        Next i
    Next item
    stage = "holding_invalid"
    holding(6) = 16#
    If MMF銘柄_無取引選択可能(holding) Then GoTo Failed
    holding(6) = 15#
    On Error Resume Next
    holdCode = MMF銘柄_無取引選択追加(holding, "円", c, o)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Or o.Count <> 2 Then GoTo Failed
    stage = "scope_navigation"
    If MMF銘柄_範囲参照先("取込対象") <> INDEX_NAME Then GoTo Failed
    If MMF銘柄_範囲参照先("NISA参考取込") <> "NISA取引（参考）" Then GoTo Failed
    If MMF銘柄_範囲参照先("分割併合試算") <> "株式分割併合（試算）" Then GoTo Failed
    If MMF銘柄_範囲参照先("売買分割混在試算") <> "売買分割混在（試算）" Then GoTo Failed
    If MMF銘柄_範囲参照先("債券募集償還試算") <> "債券募集償還（試算）" Then GoTo Failed
    If MMF銘柄_範囲参照先("未取込") <> "" Or MMF銘柄_範囲参照先("対象外（選択）") <> "" Then GoTo Failed
    If MMF銘柄_範囲コード("'1234", "JPY") <> "1234|JPY" Then GoTo Failed
    If MMF銘柄_範囲コード("1234|JPY", "JPY") <> "1234|JPY" Then GoTo Failed
    Set wb = Application.Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    ws.Range("A5").Value2 = "A|JPY": ws.Range("A6").Value2 = "B|JPY"
    ws.Range("H5").Value2 = "取込対象": ws.Range("H6").Value2 = "債券募集償還試算"
    Call MMF銘柄_管理画面設定(ws)
    If ws.Range("J5").Value2 <> "期首確認 → 口座別台帳" Or ws.Range("J6").Value2 <> "債券募集償還（試算）" Then GoTo Failed
    If MMF銘柄_範囲行検索(ws, "B|JPY") <> 6 Or MMF銘柄_範囲行検索(ws, "B|USD") <> 0 Then GoTo Failed
    If InStr(ws.Shapes("MMF_ScopeOpen").OnAction, "MMF銘柄_管理行を開く") = 0 Then GoTo Failed
    stage = "scoped_delta_counts"
    Dim oldRows As New Collection, newRows As New Collection, compared As Collection
    Dim tx As Variant
    Set picked = CreateObject("Scripting.Dictionary"): picked.Add "A|JPY", True
    tx = Array("A|JPY", "A", "JPY", "一般口座", b, "買", 10#, 1#, Empty, 10#, 10#, Empty, Empty, "", Empty, Empty, "A", 6, "synthetic.pdf", "1", "一般口座（参考）", b, "お支払金額")
    oldRows.Add tx: oldRows.Add tx
    newRows.Add tx
    tx(4) = c: tx(21) = c: newRows.Add tx
    tx(0) = "B|JPY": newRows.Add tx
    Set compared = MMF銘柄_限定比較行(newRows, oldRows, picked, b, b)
    item = compared(1)
    If item(1) <> 1 Or item(2) <> 1 Or item(3) <> 0 Or item(4) <> 1 Then GoTo Failed
    tx(0) = "A|JPY": tx(4) = b: tx(21) = b: newRows.Add tx: newRows.Add tx
    Set compared = MMF銘柄_限定比較行(newRows, oldRows, picked, b, b)
    item = compared(1)
    If item(1) <> 2 Or item(2) <> 0 Or item(3) <> 1 Or item(4) <> 1 Then GoTo Failed
    stage = "scoped_delta_order"
    Set oldRows = New Collection: Set newRows = New Collection
    tx(0) = "A|JPY": tx(4) = b: tx(21) = b: tx(6) = 10#
    oldRows.Add tx
    tx(6) = 20#: oldRows.Add tx: newRows.Add tx
    tx(6) = 10#: newRows.Add tx
    Set compared = MMF銘柄_限定比較行(newRows, oldRows, picked, b, b)
    item = compared(1)
    If item(1) <> 2 Or item(2) <> 0 Or item(3) <> 0 Then GoTo Failed
    If MMF銘柄_限定比較順一致(newRows, oldRows, picked, b, b) Then GoTo Failed
    Set newRows = New Collection
    newRows.Add tx
    tx(0) = "B|JPY": newRows.Add tx
    tx(0) = "A|JPY": tx(6) = 20#: newRows.Add tx
    tx(4) = c: tx(21) = c: newRows.Add tx
    If Not MMF銘柄_限定比較順一致(newRows, oldRows, picked, b, b) Then GoTo Failed
    Set newRows = New Collection
    tx(4) = b: tx(21) = b: tx(6) = 10#: newRows.Add tx
    If MMF銘柄_限定比較順一致(newRows, oldRows, picked, b, b) Then GoTo Failed
    stage = "scoped_delta_input"
    tx(0) = "A|JPY": tx(2) = "JPY"
    item = MMF銘柄_限定追加入力(tx)
    If item(2) <> 10# Or item(6) <> 10# Or item(8) <> 1# Then GoTo Failed
    tx(2) = "USD": tx(10) = Empty
    item = MMF銘柄_限定追加入力(tx)
    If Not IsEmpty(item(6)) Or item(7) <> "TTS" Or Not IsEmpty(item(8)) Then GoTo Failed
    tx(5) = "累投"
    item = MMF銘柄_限定追加入力(tx)
    If item(7) <> "TTS" Then GoTo Failed
    tx(5) = "売": tx(6) = Empty: tx(7) = Empty: tx(8) = 10#
    item = MMF銘柄_限定追加入力(tx)
    If item(7) <> "TTB" Or item(4) <> 10# Then GoTo Failed
    tx(12) = 145.5
    item = MMF銘柄_限定追加入力(tx)
    If item(8) <> 145.5 Or Not IsEmpty(item(7)) Or Not IsEmpty(item(6)) Then GoTo Failed
    tx(5) = "買": tx(6) = 10#: tx(7) = 1#: tx(8) = Empty
    tx(10) = 1500#
    item = MMF銘柄_限定追加入力(tx)
    If item(6) <> 1500# Or Not IsEmpty(item(8)) Or Not IsEmpty(item(7)) Then GoTo Failed
    tx(12) = Empty
    stage = "scoped_delta_history"
    tx(0) = "A|USD": tx(2) = "USD": tx(3) = "一般口座": tx(4) = c: tx(21) = c
    tx(10) = 1500#: tx(13) = "'=literal": tx(16) = "'synthetic": tx(17) = 6
    item = MMF銘柄_限定履歴行(tx)
    If item(0) <> "A|USD" Or item(10) <> 1500# Or item(15) <> "確認済" Or item(13) <> "=literal" Then GoTo Failed
    If item(16) <> "synthetic" Or item(17) <> 6 Or item(21) <> c Then GoTo Failed
    tx(21) = b
    On Error Resume Next
    item = MMF銘柄_限定履歴行(tx)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    tx(21) = c: tx(20) = "特定口座（参考）"
    On Error Resume Next
    item = MMF銘柄_限定履歴行(tx)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "scoped_delta_fx_override"
    tx(20) = "一般口座（参考）": tx(10) = Empty
    item = MMF銘柄_限定履歴行(tx)
    item = MMF銘柄_限定指定変更(item, 145.5)
    Dim scopedInput As Variant
    scopedInput = MMF銘柄_限定履歴入力(item)
    If scopedInput(8) <> 145.5 Or Not IsEmpty(scopedInput(6)) Or Not IsEmpty(scopedInput(7)) Then GoTo Failed
    If scopedInput(9) <> "'=literal" Then GoTo Failed
    item = MMF銘柄_限定指定変更(item, 0#)
    scopedInput = MMF銘柄_限定履歴入力(item)
    If scopedInput(7) <> "TTS" Or Not IsEmpty(scopedInput(8)) Then GoTo Failed
    tx(10) = 1500#
    item = MMF銘柄_限定履歴行(tx)
    On Error Resume Next
    item = MMF銘柄_限定指定変更(item, 145.5)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "scoped_delta_reimport"
    Dim evidenceRows As Collection, sourceRows As New Collection, savedRows As New Collection
    Set picked = CreateObject("Scripting.Dictionary"): picked.Add "A|USD", True
    tx(20) = "一般口座（参考）": tx(4) = b: tx(21) = b
    sourceRows.Add tx
    savedRows.Add MMF銘柄_限定履歴行(tx)
    tx(4) = c: tx(21) = c
    sourceRows.Add tx
    Set evidenceRows = MMF銘柄_限定履歴候補(sourceRows, picked, b)
    If evidenceRows.Count <> 1 Then GoTo Failed
    savedRows.Add evidenceRows(1)
    Set compared = MMF銘柄_限定比較行(sourceRows, savedRows, picked, b, c)
    item = compared(1)
    If item(1) <> 2 Or item(2) <> 0 Or item(3) <> 0 Or item(4) <> 0 Then GoTo Failed
    If Not MMF銘柄_限定比較順一致(sourceRows, savedRows, picked, b, c) Then GoTo Failed
    On Error Resume Next
    Set evidenceRows = MMF銘柄_限定履歴候補(sourceRows, picked, c)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "scoped_native_scope_key"
    ws.Cells.Clear
    ws.Range("A5").Value2 = "A": ws.Range("E5").Value2 = "USD"
    ws.Range("A6").Value2 = "A": ws.Range("E6").Value2 = "JPY"
    If MMF銘柄_限定範囲行(ws, "A|USD") <> 5 Or MMF銘柄_限定範囲行(ws, "A|JPY") <> 6 Then GoTo Failed
    If MMF銘柄_限定範囲行(ws, "A|AUD") <> 0 Then GoTo Failed
    ws.Range("A7").Value2 = "A|USD": ws.Range("E7").Value2 = "USD"
    On Error Resume Next
    i = MMF銘柄_限定範囲行(ws, "A|USD")
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "scoped_new_security_policy"
    If MMF銘柄_限定新規状態("新規候補", False, "取込対象", 0#, 0, 1, True) <> "期首ゼロ新規候補・未登録" Then GoTo Failed
    If MMF銘柄_限定新規状態("新規候補", True, "取込対象", 0#, 0, 1, True) <> "従前対象外・選択と期首確認が必要" Then GoTo Failed
    If MMF銘柄_限定新規状態("新規候補", False, "取込対象", 1#, 0, 1, True) <> "過去保有・取得費確認が必要" Then GoTo Failed
    If MMF銘柄_限定新規状態("新規候補", False, "取込対象", 0#, 1, 1, True) <> "過去保有・取得費確認が必要" Then GoTo Failed
    If MMF銘柄_限定新規状態("新規候補", False, "取込対象", 0#, 0, 1, False) <> "取引・口座・数量要確認" Then GoTo Failed
    If MMF銘柄_限定新規状態("銘柄識別要確認", False, "取込対象", 0#, 0, 1, True) <> "銘柄識別要確認" Then GoTo Failed
    stage = "scoped_mixed_history"
    Dim mixPicked As Object, mixSource As New Collection, mixHistory As Collection
    Set mixPicked = CreateObject("Scripting.Dictionary"): mixPicked.Add "A|USD", True: mixPicked.Add "NEW|USD", True
    tx(0) = "A|USD": tx(4) = c: tx(21) = c
    mixSource.Add tx
    tx(0) = "NEW|USD": tx(1) = "New": tx(10) = Empty
    mixSource.Add tx
    Set mixHistory = MMF銘柄_限定履歴候補(mixSource, mixPicked, b)
    If mixHistory.Count <> 2 Then GoTo Failed
    item = mixHistory(2)
    If item(0) <> "NEW|USD" Or Not IsEmpty(item(10)) Or item(11) <> "TTS" Then GoTo Failed
    stage = "scope_general_unit_snapshot"
    ws.Cells.Clear
    ws.Range("K8").Value2 = "更新済み"
    ws.Range("F5").Value2 = "一般口座" & vbLf & "取得単価（円）"
    ws.Range("A6:H6").Value2 = Array(c, Empty, "残高", 100#, 3#, 1000# / 3#, 103#, 999999#)
    item = MMF銘柄_一覧参考残高(ws)
    If item(0) <> c Or item(1) <> 3# Or Abs(CDbl(item(2)) - 1000# / 3#) > 0.000000001 Then GoTo Failed
    ws.Range("K8").Value2 = "未更新"
    item = MMF銘柄_一覧参考残高(ws)
    If Not IsEmpty(item(2)) Then GoTo Failed
    ws.Range("K8").Value2 = "更新済み"
    ws.Range("E6").Value2 = 0#: ws.Range("F6").ClearContents
    item = MMF銘柄_一覧参考残高(ws)
    If item(1) <> 0# Or Not IsEmpty(item(2)) Then GoTo Failed
    ws.Range("F6").Formula = "=1"
    item = MMF銘柄_一覧参考残高(ws)
    If Not IsEmpty(item(1)) Then GoTo Failed
    wb.Close False: Set wb = Nothing
    MMF銘柄_対象選択自己試験 = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    MMF銘柄_対象選択自己試験 = "FAIL_" & stage
End Function


Public Function MMF銘柄_分割併合自己試験() As String
    Dim rows As New Collection, detail As Collection, item As Variant, result As Variant
    Dim d1 As Double, d2 As Double, note As String, stage As String, rejected As Boolean
    Dim wb As Workbook, ws As Worksheet, summaries As New Collection, events As New Collection
    On Error GoTo Failed
    d1 = CDbl(DateSerial(2024, 4, 1)): d2 = CDbl(DateSerial(2024, 10, 1))
    note = "一般口座／株式併合・株式分割／数量異動（売買ではない）／約定日記載なし"
    stage = "recognition"
    If Not MMF銘柄_分割行候補("一般口座", "JPY", "お引出し", note, 0#, 100#, 0#, 0#, Empty, Empty) Then GoTo Failed
    If MMF銘柄_分割行候補("一般口座", "JPY", "お引出し", note, 0#, 100#, 0#, 1#, Empty, Empty) Then GoTo Failed
    If MMF銘柄_分割行候補("一般口座", "JPY", "お引出し", "他社移管／数量異動（売買ではない）／約定日記載なし", 0#, 100#, 0#, 0#, Empty, Empty) Then GoTo Failed
    rows.Add Array("X|JPY", "X", "一般口座", d1, "お引出し", -100#, "X", 6, "fixture", "1", note, 120#, 50#)
    rows.Add Array("X|JPY", "X", "一般口座", d1, "お預り", 10#, "X", 7, "fixture", "1", note, 120#, 50#)
    rows.Add Array("X|JPY", "X", "特定口座", d2, "お預り", 20#, "X", 8, "fixture", "2", note, 120#, 50#)
    stage = "same_day_net"
    result = MMF銘柄_分割併合試算(rows, 100#, 100000#, 20#, 30000#, d1, d2, True, detail)
    If detail.Count <> 2 Or result(0) <> 100# Or result(1) <> 20# Or result(2) <> 10# Or result(3) <> 40# Then GoTo Failed
    If result(4) <> 100000# Or result(5) <> 30000# Then GoTo Failed
    item = detail(1): If item(2) <> 100# Or item(3) <> -90# Or item(4) <> 10# Or item(5) <> 100000# Or item(6) <> 10000# Or item(7) <> 2 Then GoTo Failed
    item = detail(2): If item(5) <> 30000# Or item(6) <> 750# Then GoTo Failed
    stage = "period"
    result = MMF銘柄_分割併合試算(rows, 100#, 100000#, 20#, 30000#, d2, d2, True, detail)
    If detail.Count <> 1 Or result(0) <> 10# Or result(1) <> 20# Or result(2) <> 10# Or result(3) <> 40# Then GoTo Failed
    stage = "unconfirmed"
    On Error Resume Next
    result = MMF銘柄_分割併合試算(rows, 100#, 100000#, 20#, 30000#, d1, d2, False, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "bad_account_allocation"
    On Error Resume Next
    result = MMF銘柄_分割併合試算(rows, 90#, 100000#, 30#, 30000#, d1, d2, True, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "report"
    result = MMF銘柄_分割併合試算(rows, 100#, 100000#, 20#, 30000#, d1, d2, True, detail)
    summaries.Add Array("X|JPY", "X", "一般口座", 100#, result(0), result(2), result(4), 10000#)
    summaries.Add Array("X|JPY", "X", "特定口座", 20#, result(1), result(3), result(5), 750#)
    For Each item In detail
        events.Add Array("X|JPY", item(0), item(1), item(2), item(3), item(4), item(5), item(6), item(7))
    Next item
    Set wb = Application.Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    Call MMF銘柄_分割試算表(ws, summaries, events, rows, d1, d1, d2)
    If ws.Name <> "株式分割併合（試算）" Or Not ws.ProtectContents Then GoTo Failed
    If ws.Cells(5, 7).Value2 <> 100000# Or ws.Cells(6, 8).Value2 <> 750# Then GoTo Failed
    If ws.Cells(10, 5).Value2 <> -90# Or ws.Cells(10, 9).Value2 <> 2 Then GoTo Failed
    If ws.Cells(15, 6).Value2 <> -100# Then GoTo Failed
    wb.Close False: Set wb = Nothing
    MMF銘柄_分割併合自己試験 = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    MMF銘柄_分割併合自己試験 = "FAIL_" & stage
End Function


Public Function MMF銘柄_売買分割混在自己試験() As String
    Dim rows As New Collection, detail As Collection, v As Variant, item As Variant
    Dim d1 As Double, d2 As Double, d3 As Double, stage As String, rejected As Boolean
    Dim wb As Workbook, ws As Worksheet, sums As New Collection, events As New Collection
    On Error GoTo Failed
    d1 = CDbl(DateSerial(2024, 4, 5)): d2 = CDbl(DateSerial(2024, 5, 1)): d3 = CDbl(DateSerial(2024, 6, 7))
    rows.Add Array("X|JPY", "X", "一般口座", d1, "買付", 10#, "X", 6, "fixture", "1", "", 10#, 30#, 10000#, d1 - 2#)
    rows.Add Array("X|JPY", "X", "一般口座", d2, "お預り", 20#, "X", 7, "fixture", "1", "", 10#, 30#, 0#, Empty)
    rows.Add Array("X|JPY", "X", "一般口座", d3, "売付", -10#, "X", 8, "fixture", "2", "", 10#, 30#, 8000#, d3 - 2#)
    stage = "mixed_cost"
    v = MMF銘柄_売買分割混在試算(rows, 10#, 10000#, 0#, 0#, d1, d3, True, detail)
    If detail.Count <> 3 Or v(0) <> 10# Or v(2) <> 10000# Or v(4) <> 30# Or v(6) <> 15000# Then GoTo Failed
    item = detail(2)
    If item(5) <> 40# Or item(9) <> 20000# Or Not IsEmpty(item(7)) Then GoTo Failed
    item = detail(3)
    If item(7) <> 5000# Or item(8) <> 3000# Or item(9) <> 15000# Then GoTo Failed
    stage = "mixed_period"
    v = MMF銘柄_売買分割混在試算(rows, 10#, 10000#, 0#, 0#, d2, d2, True, detail)
    If detail.Count <> 1 Or v(0) <> 20# Or v(2) <> 20000# Or v(4) <> 40# Or v(6) <> 20000# Then GoTo Failed
    stage = "mixed_report"
    v = MMF銘柄_売買分割混在試算(rows, 10#, 10000#, 0#, 0#, d1, d3, True, detail)
    sums.Add Array("X|JPY", "X", "一般口座", 10#, 10000#, v(0), v(2), v(4), v(6))
    For Each item In detail
        events.Add Array("X|JPY", item(0), item(1), item(2), item(3), item(4), item(5), item(6), item(7), item(8), item(9), item(10))
    Next item
    Set wb = Application.Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    Call MMF銘柄_混在試算表(ws, sums, events, rows, d1, d1, d3)
    If ws.Name <> "売買分割混在（試算）" Or Not ws.ProtectContents Then GoTo Failed
    If ws.Cells(5, 9).Value2 <> 15000# Or ws.Cells(11, 9).Value2 <> 5000# Or ws.Cells(11, 10).Value2 <> 3000# Then GoTo Failed
    If ws.Cells(5, 10).Value2 <> 500# Or ws.Cells(5, 11).Value2 <> 500# Then GoTo Failed
    item = MMF銘柄_混在終了単価(3#, 1000#, True)
    If Abs(CDbl(item(0)) - 1000# / 3#) > 0.000000001 Or item(1) <> 334# Then GoTo Failed
    item = MMF銘柄_混在終了単価(3#, 1000#, False)
    If Not IsEmpty(item(1)) Then GoTo Failed
    item = MMF銘柄_混在終了単価(0#, 0#, True)
    If Not IsEmpty(item(0)) Or Not IsEmpty(item(1)) Then GoTo Failed
    If ws.Cells(15, 14).Value2 <> 10000# Or ws.Cells(15, 15).Value2 <> d1 - 2# Then GoTo Failed
    wb.Close False: Set wb = Nothing
    stage = "mixed_excel_integer_bound"
    On Error Resume Next
    v = MMF銘柄_売買分割混在試算(rows, 10#, MAX_TRIAL_EXCEL_INTEGER + 1#, 0#, 0#, d1, d3, True, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "mixed_entitlement"
    item = rows(3): rows.Remove 3: item(14) = d2: rows.Add item
    On Error Resume Next
    v = MMF銘柄_売買分割混在試算(rows, 10#, 10000#, 0#, 0#, d1, d3, True, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "mixed_unconfirmed"
    On Error Resume Next
    v = MMF銘柄_売買分割混在試算(rows, 10#, 10000#, 0#, 0#, d1, d3, False, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    MMF銘柄_売買分割混在自己試験 = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    MMF銘柄_売買分割混在自己試験 = "FAIL_" & stage
End Function


Public Function MMF銘柄_債券全額償還自己試験() As String
    Dim rows As New Collection, detail As Collection, confirmedAmounts As Object, item As Variant, v As Variant
    Dim d1 As Double, d2 As Double, stage As String, rejected As Boolean, note As String
    Dim wb As Workbook, ws As Worksheet, sums As New Collection, events As New Collection, evidenceRows As New Collection
    On Error GoTo Failed
    d1 = CDbl(DateSerial(2024, 4, 5)): d2 = CDbl(DateSerial(2024, 10, 1))
    note = "数量は千単位を実額に換算；単価は原本表示（額面100単位当り）"
    stage = "recognition"
    If Not MMF銘柄_債券行候補("一般口座", "JPY", "募集", note, "お支払金額", 10000#, 0#, 0#, 9800#, d1) Then GoTo Failed
    If Not MMF銘柄_債券行候補("一般口座", "AUD", "償還", note, "お受取金額", 0#, 1000#, 1000#, 0#, Empty) Then GoTo Failed
    If MMF銘柄_債券行候補("一般口座", "JPY", "償還", note, "利金", 0#, 10000#, 0#, 10000#, Empty) Then GoTo Failed
    rows.Add Array("B|JPY", "Bond", "一般口座", "JPY", d1, "募集", 10000#, Empty, 9800#, "B", 6, note, 0#, 0#)
    rows.Add Array("B|JPY", "Bond", "一般口座", "JPY", d2, "償還", -10000#, Empty, 10000#, "B", 7, note, 0#, 0#)
    Set confirmedAmounts = CreateObject("Scripting.Dictionary"): confirmedAmounts.Add "B|6", 9800#: confirmedAmounts.Add "B|7", 10000#
    stage = "subscription_and_redemption"
    v = MMF銘柄_債券全額償還試算(rows, confirmedAmounts, 0#, 0#, 0#, 0#, d1, d2, True, detail)
    If detail.Count <> 2 Or v(4) <> 0# Or v(6) <> 0# Then GoTo Failed
    item = detail(1): If item(5) <> 10000# Or item(9) <> 9800# Or Not IsEmpty(item(7)) Then GoTo Failed
    item = detail(2): If item(7) <> 9800# Or item(8) <> 200# Or item(9) <> 0# Then GoTo Failed
    stage = "bond_report"
    sums.Add Array("B|JPY", "Bond", "一般口座", "JPY", 0#, 0#, v(0), v(2), v(4), v(6))
    sums.Add Array("B|JPY", "Bond", "特定口座", "JPY", 0#, 0#, v(1), v(3), v(5), v(7))
    For Each item In detail
        events.Add Array("B|JPY", item(0), item(1), item(2), item(3), item(4), item(5), item(6), item(7), item(8), item(9), item(10))
    Next item
    evidenceRows.Add Array("B|JPY", "Bond", "一般口座", "JPY", d1, "募集", 10000#, Empty, 9800#, "B", 6, note, 0#, 0#, "fixture", "1", d1, "お支払金額", 9800#)
    evidenceRows.Add Array("B|JPY", "Bond", "一般口座", "JPY", d2, "償還", -10000#, Empty, 10000#, "B", 7, note, 0#, 0#, "fixture", "2", Empty, "お受取金額", 10000#)
    Set wb = Application.Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    Call MMF銘柄_債券試算表(ws, sums, events, evidenceRows, d1, d1, d2)
    If ws.Name <> "債券募集償還（試算）" Or Not ws.ProtectContents Then GoTo Failed
    If ws.Cells(5, 10).Value2 <> 0# Or ws.Cells(11, 9).Value2 <> 9800# Or ws.Cells(11, 10).Value2 <> 200# Then GoTo Failed
    If ws.Cells(15, 19).Value2 <> 9800# Or ws.Cells(16, 19).Value2 <> 10000# Then GoTo Failed
    wb.Close False: Set wb = Nothing
    stage = "period_carry"
    v = MMF銘柄_債券全額償還試算(rows, confirmedAmounts, 0#, 0#, 0#, 0#, d2, d2, True, detail)
    If detail.Count <> 1 Or v(0) <> 10000# Or v(2) <> 9800# Or v(4) <> 0# Then GoTo Failed
    stage = "foreign_opening"
    Set rows = New Collection: Set confirmedAmounts = CreateObject("Scripting.Dictionary")
    rows.Add Array("B|AUD", "Bond", "一般口座", "AUD", d2, "償還", -1000#, 1000#, Empty, "B", 6, note, 1000#, 0#)
    confirmedAmounts.Add "B|6", 95000#
    v = MMF銘柄_債券全額償還試算(rows, confirmedAmounts, 1000#, 87000#, 0#, 0#, d1, d2, True, detail)
    item = detail(1): If item(7) <> 87000# Or item(8) <> 8000# Or v(4) <> 0# Then GoTo Failed
    stage = "foreign_bond_purchase"
    If Not MMF銘柄_債券行候補("特定口座", "USD", "買", note, "お支払金額", 1000#, 0#, 980#, 0#, d1) Then GoTo Failed
    If MMF銘柄_債券行候補("特定口座", "USD", "買", "投資信託", "お支払金額", 1000#, 0#, 980#, 0#, d1) Then GoTo Failed
    If MMF銘柄_債券行候補("特定口座", "USD", "買", note, "お受取金額", 1000#, 0#, 980#, 0#, d1) Then GoTo Failed
    Set rows = New Collection: Set confirmedAmounts = CreateObject("Scripting.Dictionary")
    rows.Add Array("B|USD", "Bond", "特定口座", "USD", d1, "買", 1000#, 980#, Empty, "B", 6, note, 0#, 1000#)
    confirmedAmounts.Add "B|6", 147000#
    v = MMF銘柄_債券全額償還試算(rows, confirmedAmounts, 0#, 0#, 0#, 0#, d1, d2, True, detail)
    item = detail(1)
    If v(4) <> 0# Or v(5) <> 1000# Or v(7) <> 147000# Or item(9) <> 147000# Or Not IsEmpty(item(8)) Then GoTo Failed
    stage = "partial_rejected"
    Set rows = New Collection: Set confirmedAmounts = CreateObject("Scripting.Dictionary")
    rows.Add Array("B|AUD", "Bond", "一般口座", "AUD", d2, "償還", -500#, 500#, Empty, "B", 6, note, 1000#, 500#)
    confirmedAmounts.Add "B|6", 47500#
    On Error Resume Next
    v = MMF銘柄_債券全額償還試算(rows, confirmedAmounts, 1000#, 87000#, 0#, 0#, d1, d2, True, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    stage = "missing_amount"
    confirmedAmounts.RemoveAll
    On Error Resume Next
    v = MMF銘柄_債券全額償還試算(rows, confirmedAmounts, 1000#, 87000#, 0#, 0#, d1, d2, True, detail)
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    If Not rejected Then GoTo Failed
    MMF銘柄_債券全額償還自己試験 = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    MMF銘柄_債券全額償還自己試験 = "FAIL_" & stage
End Function
