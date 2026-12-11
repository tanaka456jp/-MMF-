VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Sub DownloadMurcFX_MultiYear_Final()
    Dim yearInput As String
    On Error GoTo Failed
    yearInput = InputBox("取得する西暦（例：2025 または 2024,2025）")
    If Trim$(yearInput) = "" Then Exit Sub
    Call MMF為替_指定年取得(yearInput)
    MsgBox "前年＋当年の取得完了（既存為替データは保持）", vbInformation
    Exit Sub
Failed:
    MsgBox "為替データ取得を中止しました：" & Err.Description, vbExclamation
End Sub

Private Sub Workbook_Open()

    '■■ キー割当
    Application.OnKey "{F7}", "F7_行削除"
    Application.OnKey "{F8}", "F8_行追加"
    
    '■■ スペースキー
    Call SetSpaceKey

    '■■ MMF取引台帳の取引区分B列の選択制限を解除
    Call MMF取引区分_起動時設定
    ' 入力内容ではなく数量に基づく取得費判定へ切替
    Call MMF数量判定_起動時設定

    ' 為替データを通貨コード・約定日で検索（見出しの全角・半角差を吸収）
    Call MMF為替_起動時設定

    ' 一般口座・特定口座シートを初回だけ作成（既存取引の所属は確認）
    Call MMF口座_起動時設定

    ' F7・F8やExcel標準の行削除で破損した計算式を必要時だけ修復
    Call MMF台帳_起動時点検

    ' 各口座のA4印刷ボタンを設置・更新
    Call MMF印刷_ボタン設置
    Call MMF操作_ボタン設置
    Call MMF銘柄_起動時設定
    Call MMF銘柄_操作メニュー表示

End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)

    '■■ キー解除
    Application.OnKey "{F7}"
    Application.OnKey "{F8}"
    
    '■■ スペースキー解除
    Call ResetSpaceKey

End Sub


' A4印刷専用シートだけ印刷直前に再集計する。
' 通常の出納帳・台帳や別ブックの印刷には介入しない。
Private Sub Workbook_BeforePrint(Cancel As Boolean)
    On Error GoTo PrintFailed
    Call MMF移管_通常処理停止

    If Not (ActiveWorkbook Is Me) Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    If ActiveSheet.Name = "口座別まとめ" Or MMF銘柄_まとめ対象(ActiveSheet) Then
        If Not MMF口座_まとめ更新(False) Then Cancel = True
        Exit Sub
    End If
    If MMF銘柄_口座種別(ActiveSheet) <> "" Then
        If MMF移管_未対応行(ActiveSheet) > 0 Then
            Cancel = True
            MsgBox "未対応の特殊取引が記載されているため、印刷を中止しました。", vbExclamation
        End If
        Exit Sub
    End If
    If ActiveSheet.Name <> "A4縦印刷" Then Exit Sub

    If Not MMF印刷_印刷直前更新() Then Cancel = True
    Exit Sub

PrintFailed:
    Cancel = True
    MsgBox "A4縦印刷シートの更新中に問題が発生したため、印刷を中止しました。" & _
           vbCrLf & Err.Description, vbExclamation
End Sub


' Excelの標準「行全体を削除」で数式列まで動いた場合に修復する。
' 取引入力A:Jだけの変更では発火しても何もしない。
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error GoTo ChangeFailed
    Call MMF台帳_構造変更時修復(Sh, Target)
    If TypeName(Sh) <> "Worksheet" Then Exit Sub
    If MMF銘柄_口座種別(Sh) <> "" Then
        If Not Application.Intersect(Target, Sh.Range("B3:F4,A12:Y" & Sh.Rows.Count)) Is Nothing Then
            Call MMF口座_まとめ未更新("台帳変更：" & Sh.Name, Sh)
        End If
        Exit Sub
    End If
    If MMF銘柄_まとめ対象(Sh) Then
        If Not Application.Intersect(Target, Sh.Range("K5")) Is Nothing Then
            Call MMF口座_まとめ未更新("集計設定変更", Sh)
        End If
        Exit Sub
    End If
    Select Case Sh.Name
        Case "一般口座", "特定口座"
            If Not Application.Intersect(Target, Sh.Range("B3:F4,A12:Y" & Sh.Rows.Count)) Is Nothing Then
                Call MMF口座_まとめ未更新("台帳変更：" & Sh.Name, Sh)
            End If
        Case "為替データ"
            Call MMF銘柄_為替変更
            Call MMF口座_まとめ未更新("為替データ変更", Me.Worksheets("MMF取引台帳"))
        Case "口座別まとめ"
            If Not Application.Intersect(Target, Sh.Range("K2,K5")) Is Nothing Then
                Call MMF口座_まとめ未更新("集計設定変更", Sh)
            End If
    End Select
    Exit Sub

ChangeFailed:
    MsgBox "MMFの行変更時の数式確認に失敗しました。" & vbCrLf & _
           "台帳上部の「計算式修復」ボタンを押してください。" & vbCrLf & _
           Err.Description, vbExclamation, "外貨建MMF"
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Dim activeWs As Worksheet
    If TypeName(Sh) <> "Worksheet" Then Exit Sub
    Set activeWs = Sh
    Call MMF移管_統合まとめ表示時照合(activeWs)
End Sub

Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
    Call MMF銘柄_リンク処理(Sh, Target)
End Sub
