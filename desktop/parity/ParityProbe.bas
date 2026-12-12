Option Explicit
Public Function ParityRows(ByVal id As String) As String
    Dim history As New Collection, dates As Object, details As Collection, opening As Variant, zero As Variant
    Dim profile As String, account As String, q As Long, d As Long, day As Double, row As Long
    Dim rec As Variant, i As Long, j As Long, value As String, output As String
    Set dates = CreateObject("Scripting.Dictionary")
    zero = Array(0#, 0#, 0#)
    opening = zero
    day = CDbl(DateSerial(2025, 1, 6))
    account = "一般口座": profile = "株式": q = 1: d = 0: row = 12
    Select Case id
        Case "nomura_shares"
            opening = Array(100#, 1000#, 1000#): account = "特定口座": profile = "上場株式・野村特定口座"
        Case "nomura_mmf"
            opening = Array(300#, 3#, 400#): account = "特定口座": profile = "外貨建MMF・野村特定口座": q = 100: d = 2
        Case "sbi_mmf"
            account = "特定口座": profile = "外貨建MMF・SBI特定口座": d = 4
        Case "general_mmf"
            profile = "外貨建MMF・一般口座": q = 100: d = 2
        Case "fund"
            profile = "投資信託・1万口": q = 10000
        Case "shares"
        Case Else
            Err.Raise 5
    End Select
    If account = "一般口座" Then
        history.Add Array(day, 0#, "期首残高（初回取引前）", "", zero, opening)
    Else
        history.Add Array(day, 0#, "期首残高（初回取引前）", "", opening, zero)
    End If
    Select Case id
        Case "shares"
            AddTrade history, dates, account, day, row, "既存買付", 7000, 5700000
            AddTrade history, dates, account, day + 1, row, "既存売付", 3000, 2700000
            AddTrade history, dates, account, day + 2, row, "既存買付", 5000, 4350000
            AddTrade history, dates, account, day + 3, row, "既存売付", 6000, 5700000
            AddTrade history, dates, account, day + 4, row, "既存売付", 3000, 2000000
        Case "fund"
            AddTrade history, dates, account, day, row, "既存買付", 10003, 10000
            AddTrade history, dates, account, day + 1, row, "既存売付", 3, 4
        Case "general_mmf"
            AddTrade history, dates, account, day, row, "既存買付", 300, 400
            AddTrade history, dates, account, day + 1, row, "既存売付", 100, 150
        Case "nomura_shares"
            AddTrade history, dates, account, day, row, "既存売付", 50, 1200
            AddTrade history, dates, account, day, row, "既存買付", 100, 3000
        Case "nomura_mmf"
            AddTrade history, dates, account, day, row, "既存買付", 200, 331
            AddTrade history, dates, account, day, row, "既存売付", 100, 150
        Case "sbi_mmf"
            AddTrade history, dates, account, day, row, "既存買付", 9999, 15000
            AddTrade history, dates, account, day + 1, row, "既存売付", 5000, 7600
            AddTrade history, dates, account, day + 2, row, "既存売付", 4999, 8000
    End Select
    Set details = MMF商品別取得費明細(history, opening, profile, account, dates, q, d)
    For Each rec In details
        i = i + 1
        value = id & "|" & CStr(i)
        For j = 3 To 8
            If IsEmpty(rec(j)) Then
                value = value & "|-"
            Else
                value = value & "|" & Replace(CStr(rec(j)), Application.International(xlDecimalSeparator), ".")
            End If
        Next j
        If Len(output) > 0 Then output = output & vbLf
        output = output & value
    Next rec
    ParityRows = output
End Function
Private Sub AddTrade(ByVal h As Collection, ByVal dates As Object, ByVal account As String, ByVal day As Double, ByRef row As Long, ByVal action As String, ByVal qty As Double, ByVal yen As Double)
    h.Add Array(day, row, action, account, Empty, Empty, Empty, Empty, Empty, qty, yen, yen, "synthetic", "")
    dates.Add CStr(row), day + 2
    row = row + 1
End Sub
