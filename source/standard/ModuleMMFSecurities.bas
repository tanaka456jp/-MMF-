Attribute VB_Name = "ModuleMMFSecurities"
Option Explicit

' 連携元の実ファイルに依存しない明示的な取込契約。
' 既存MMFの台帳・数式・印刷を再利用し、銘柄ごとの独立シートを生成する。
Private Const INDEX_NAME As String = "銘柄一覧"
Private Const INDEX_TITLE As String = "有価証券取得費・銘柄一覧"
Private Const EXCHANGE_SHEET As String = "取得費連携"
Private Const FIRST_INDEX As Long = 5
Private Const MAX_SECURITIES As Long = 200
Private Const MAX_TRADES As Long = 5000
Private mBusy As Boolean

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
    On Error Resume Next
    Set btn = ix.Shapes("MMF_SecuritiesImport")
    On Error GoTo Failed
    If btn Is Nothing Then Set btn = ix.Shapes.AddShape(msoShapeRoundedRectangle, ix.Range("A2").Left, ix.Range("A2").Top, ix.Range("A2:B2").Width, 27)
    btn.Name = "MMF_SecuritiesImport"
    btn.TextFrame.Characters.Text = "有価証券取引台帳を取込"
    btn.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!MMF銘柄_一括取込"
    ix.Activate
    Exit Sub
Failed:
    MsgBox "銘柄一覧の準備ができませんでした：" & Err.Description, vbExclamation
End Sub

Public Sub MMF銘柄_一覧表示()
    Dim ix As Worksheet
    Set ix = MMF銘柄_一覧取得()
    If Not ix Is Nothing Then ix.Activate
End Sub

Public Sub MMF銘柄_リンク処理(ByVal Sh As Object, ByVal Target As Hyperlink)
    Dim ix As Worksheet, r As Long, c As Long, ws As Worksheet, chosen As Worksheet, printView As Worksheet
    On Error GoTo Failed
    If mBusy Then Exit Sub
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Exit Sub
    If Not (Sh Is ix) Then Exit Sub
    If Target.Range.Column <> 2 Then Exit Sub
    r = Target.Range.Row
    If r < FIRST_INDEX Or r > ix.Cells(ix.Rows.Count, "A").End(xlUp).Row Then Exit Sub
    ' 3枚が存在することを先に確認し、別銘柄を混在させない。
    For c = 4 To 6
        Set ws = MMF銘柄_シート(CStr(ix.Cells(r, c).Value2))
        If ws Is Nothing Then Err.Raise vbObjectError + 962, , "銘柄の構成シートが不足しています。"
    Next c
    ix.Activate
    For Each ws In ThisWorkbook.Worksheets
        If MMF銘柄_登録行(ws) > 0 Then ws.Visible = xlSheetHidden
    Next ws
    For c = 4 To 6
        Set ws = MMF銘柄_シート(CStr(ix.Cells(r, c).Value2))
        ws.Visible = xlSheetVisible
        If c = 5 Then Set chosen = ws
    Next c
    Set printView = MMF銘柄_シート("A4縦印刷")
    If Not printView Is Nothing Then printView.Visible = xlSheetHidden
    chosen.Activate
    Call MMF印刷_ボタン設置
    Call MMF操作_ボタン設置
    Exit Sub
Failed:
    MsgBox "銘柄の表示を中止しました：" & Err.Description, vbExclamation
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

Private Sub MMF銘柄_作成台帳(ByVal template As Worksheet, ByVal sheetName As String, _
                              ByVal label As String, ByVal ccy As String, _
                              ByVal rows As Collection, ByVal created As Collection)
    Dim ws As Worksheet, r As Long, c As Long, data() As Variant, item As Variant
    Dim lastRow As Long, col As Long, start As Variant
    template.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set ws = ActiveSheet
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
    ws.Range("B4").Value2 = 0
    ws.Range("D4").Value2 = 0
    ws.Range("F4").Value2 = 0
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
        If MMF銘柄_文字(ws.Cells(r, "K").Value2) <> "OK" Then
            Err.Raise vbObjectError + 965, , sheetName & "!" & r & "：" & MMF銘柄_文字(ws.Cells(r, "K").Value2)
        End If
    Next r
End Sub

Public Sub MMF銘柄_一括取込()
    Dim ix As Worksheet, source As Workbook, src As Worksheet, template As Worksheet, openBook As Workbook
    Dim file As Variant, headers As Variant, a As Variant, item As Variant, keys As Variant
    Dim groups As Object, names As Object, currencies As Object, lastDates As Object
    Dim created As New Collection, rows As Collection, ws As Worksheet, gen As Worksheet, spec As Worksheet
    Dim r As Long, c As Long, lastRow As Long, n As Long, ixRow As Long, tradeCount As Long, writtenLast As Long
    Dim code As String, label As String, ccy As String, acct As String, kind As String, key As String
    Dim prefix As String, errorText As String, fxType As String, buy As Double, sell As Double, dt As Double
    Dim fxAmount As Double, yenAmount As Double, rate As Double, unitPrice As Double
    Dim oldEvents As Boolean, oldScreen As Boolean, oldAlerts As Boolean, oldSecurity As Long
    Dim oldVisibility As XlSheetVisibility, captured As Boolean, templateCaptured As Boolean, success As Boolean

    If mBusy Then Exit Sub
    On Error GoTo Failed
    Set ix = MMF銘柄_一覧取得()
    If ix Is Nothing Then Err.Raise vbObjectError + 966, , "銘柄一覧がありません。"
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then
        Err.Raise vbObjectError + 966, , "取込済みです。既存計算を上書きしません。再取込は空の別ブックで行ってください。"
    End If
    If ThisWorkbook.ProtectStructure Or ThisWorkbook.Date1904 Then Err.Raise vbObjectError + 966, , "構成保護または1904日付システムは未対応です。"
    file = Application.GetOpenFilename("Excel マクロ有効ブック (*.xlsm),*.xlsm", , "有価証券取引台帳.xlsmを選択")
    If VarType(file) = vbBoolean Then Exit Sub
    For Each openBook In Application.Workbooks
        If StrComp(openBook.FullName, CStr(file), vbTextCompare) = 0 Then
            Err.Raise vbObjectError + 966, , "取込元を閉じてから実行してください。"
        End If
    Next openBook
    mBusy = True
    oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts: oldSecurity = Application.AutomationSecurity
    captured = True
    Application.EnableEvents = False: Application.ScreenUpdating = False
    Application.AutomationSecurity = 3
    Set source = Application.Workbooks.Open(Filename:=CStr(file), UpdateLinks:=0, ReadOnly:=True)
    If source.Date1904 Then Err.Raise vbObjectError + 966, , "1904日付システムの元台帳は未対応です。"
    On Error Resume Next
    Set src = source.Worksheets(EXCHANGE_SHEET)
    On Error GoTo Failed
    If src Is Nothing Then Err.Raise vbObjectError + 966, , "取得費連携シートがありません。元台帳の形式を確認してください。"
    headers = Array("銘柄コード", "銘柄名", "通貨", "口座区分", "約定日", "取引区分", "買付数量", "買付単価", _
                    "売付数量", "外貨約定額", "円貨約定額", "為替区分", "指定レート", "備考", "期首ゼロ確認", "金額確認")
    For c = 1 To 16
        If MMF銘柄_文字(src.Cells(1, c).Value2) <> headers(c - 1) Then
            Err.Raise vbObjectError + 966, , "取得費連携の見出しが異なります：" & headers(c - 1)
        End If
    Next c
    lastRow = 1
    For c = 1 To 16
        lastRow = Application.Max(lastRow, src.Cells(src.Rows.Count, c).End(xlUp).Row)
    Next c
    If lastRow < 2 Or lastRow > 100001 Then Err.Raise vbObjectError + 966, , "明細が空または上限超過です。"
    a = src.Range("A2:P" & lastRow).Value2
    Set groups = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    Set currencies = CreateObject("Scripting.Dictionary")
    Set lastDates = CreateObject("Scripting.Dictionary")
    ' 全件の構造・分類を検証するまで対象ブックのデータを書き換えない。
    For r = 1 To UBound(a, 1)
        code = MMF銘柄_文字(a(r, 1)): label = MMF銘柄_文字(a(r, 2))
        ccy = UCase$(MMF銘柄_文字(a(r, 3))): acct = MMF銘柄_文字(a(r, 4))
        If code = "" Or label = "" Or Not ccy Like "[A-Z][A-Z][A-Z]" Then Err.Raise vbObjectError + 966, , "銘柄コード・名称・通貨が必要です。"
        If acct <> "一般口座" And acct <> "特定口座" Then Err.Raise vbObjectError + 966, , "未対応または不明な口座：" & acct
        If MMF銘柄_文字(a(r, 15)) <> "確認済" Or MMF銘柄_文字(a(r, 16)) <> "確認済" Then
            Err.Raise vbObjectError + 966, , "期首残高ゼロと費用反映後金額の確認が必要です。"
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
    source.Close SaveChanges:=False
    Set source = Nothing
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
            Call MMF銘柄_作成台帳(template, prefix & acct, CStr(names(code)), CStr(currencies(code)), rows, created)
        Next c
        Set gen = MMF銘柄_シート(prefix & "一般口座")
        Set spec = MMF銘柄_シート(prefix & "特定口座")
        Set ws = ThisWorkbook.Worksheets.Add(After:=spec)
        created.Add ws
        ws.Name = prefix & "口座別まとめ"
        If Not MMF口座_まとめ更新(False, gen) Then Err.Raise vbObjectError + 966, , "まとめ表の作成に失敗：" & code
        ix.Hyperlinks.Add Anchor:=ix.Cells(ixRow, 2), Address:="", SubAddress:="'" & INDEX_NAME & "'!A1"
        ix.Activate
        gen.Visible = xlSheetHidden
        spec.Visible = xlSheetHidden
        ws.Visible = xlSheetHidden
    Next n
    success = True
CleanExit:
    On Error Resume Next
    If Not source Is Nothing Then source.Close SaveChanges:=False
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
    If success Then
        MsgBox CStr(names.Count) & "銘柄・" & tradeCount & "件を取り込みました。銘柄名をクリックしてください。", vbInformation
    ElseIf errorText <> "" Then
        MsgBox "一括取込を中止しました。元台帳は変更しません。" & vbCrLf & errorText, vbExclamation
    End If
    Exit Sub
Failed:
    errorText = Err.Description
    If r > 0 Then errorText = "連携表の行 " & r + 1 & "：" & errorText
    Resume CleanExit
End Sub
