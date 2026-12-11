# Private originals are local-only. CI can generate its own non-client fixture.
[CmdletBinding(DefaultParameterSetName='Private')]
param(
    [Parameter(Mandatory=$true,ParameterSetName='Private')][string]$LedgerPath,
    [Parameter(Mandatory=$true,ParameterSetName='Synthetic')][switch]$Synthetic
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $Synthetic -and ($env:GITHUB_ACTIONS -eq 'true' -or $env:CI -eq 'true')) { throw 'Private originals are local-only; never run inside CI' }
$root = Split-Path -Parent $PSScriptRoot
$sourcePath = $null
$sourceHash = $null
if (-not $Synthetic) {
    $sourcePath = [IO.Path]::GetFullPath($LedgerPath)
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf) -or [IO.Path]::GetExtension($sourcePath) -ne '.xlsx') { throw 'Select a local xlsx ledger' }
    if ($sourcePath.StartsWith(([IO.Path]::GetFullPath($root).TrimEnd('\') + '\'), [StringComparison]::OrdinalIgnoreCase)) { throw 'Keep the original outside the repository' }
    $sourceHash = (Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash
}
$project = Get-Content -LiteralPath (Join-Path $root 'project.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$template = Join-Path (Join-Path $root $project.target.directory) $project.target.file
if (-not (Test-Path -LiteralPath $template -PathType Leaf)) { throw 'Versioned template missing' }
$hash = (Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash
$work = Join-Path ([IO.Path]::GetTempPath()) ('mmf-excel-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $work
$copy = Join-Path $work 'smoke.xlsm'
$excel = $null
$book = $null
$sourceFixture = $null
$allSchema = $false
$stage = 'copy'
try {
    Copy-Item -LiteralPath $template -Destination $copy
    $stage = 'Excel COM startup'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    # Only this dedicated Excel instance, and only the checked-out template copy.
    # Do not change Trust Center, registry, or organization security policy.
    $excel.AutomationSecurity = 1
    $stage = 'open template copy'
    $book = $excel.Workbooks.Open($copy, 0, $false)
    $excel.AutomationSecurity = 3
    if ($book.ReadOnly) { throw 'Working copy unexpectedly read-only' }
    $stage = 'VBProject access'
    $vb = $book.VBProject
    if ($vb.Protection -ne 0) { throw 'VBA project locked' }
    foreach ($entry in $project.components) {
        $stage = 'synchronize ' + $entry.name
        $source = Join-Path (Join-Path $root $project.source.root) $entry.file
        $lines = [IO.File]::ReadAllLines($source, [Text.Encoding]::UTF8)
        $nameLine = -1
        for ($i=0; $i -lt $lines.Length; $i++) {
            if ($lines[$i] -match '^Attribute VB_Name\s*=') { $nameLine = $i; break }
        }
        if ($nameLine -lt 0) { throw 'Missing exported VBA name attribute' }
        $body = (($lines | Select-Object -Skip ($nameLine+1) | Where-Object { $_ -notmatch '^\s*Attribute\s+' }) -join [Environment]::NewLine)
        $component = $null
        foreach ($candidate in $vb.VBComponents) {
            if ($candidate.Name -eq $entry.name) { $component = $candidate; break }
        }
        $expectedType = switch ($entry.type) {
            'standard' { 1 }
            'document' { 100 }
            'userform' { 3 }
            default { throw 'Unsupported component type' }
        }
        if ($null -eq $component) {
            if ($entry.type -ne 'standard') { throw 'Template document/form missing; refusing to recreate designer' }
            $component = $vb.VBComponents.Add(1)
            $component.Name = $entry.name
        }
        if ($component.Type -ne $expectedType) { throw 'Component type mismatch' }
        $code = $component.CodeModule
        if ($code.CountOfLines -gt 0) { $code.DeleteLines(1, $code.CountOfLines) }
        if ($body.Trim().Length -gt 0) { $code.AddFromString($body) }
    }
    $stage = 'add transient acceptance entry point'
    $component = $vb.VBComponents.Item('ModuleMMFSecurities')
    $component.CodeModule.AddFromString(@'

Public Function MMFLocalSyntheticFixture(ByVal path As String) As String
    Dim fs As Object, wb As Workbook, raw As Worksheet, bal As Worksheet
    Dim i As Long, j As Long, c As Long, r As Long, ccy As String, code As String
    Dim prior As Double, buys As Double, sells As Double
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    If path <> fs.BuildPath(ThisWorkbook.Path, "synthetic-private.xlsx") Or fs.FileExists(path) Then GoTo Failed
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set bal = wb.Worksheets(1): bal.Name = "残高照合"
    bal.Range("A5:L5").Value = Array("基準日", "銘柄／口座", "通貨", "期末数量（原本）", "前期末数量", "当期買付数量", "当期売付数量", "当期増減（口）", "差額（口）", "判定", "出典PDF", "PDF頁")
    r = 5
    For i = 1 To 2
        ccy = Choose(i, "USD", "AUD"): code = "SyntheticPrivate" & i
        Set raw = wb.Worksheets.Add(Before:=bal): raw.Name = code
        raw.Range("A1").Value2 = code
        raw.Range("A2").Value2 = "synthetic｜" & ccy & "｜fixture"
        raw.Range("A5:L5").Value = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
        raw.Range("A6:L6").Value = Array(CDbl(DateSerial(2024, 12, 30)), "買付", 100#, 1#, Empty, 100#, Empty, CDbl(DateSerial(2024, 12, 30)), "fixture", "一般口座（特定対象記載なし）", "fixture.pdf", "1")
        raw.Range("A7:L7").Value = Array(CDbl(DateSerial(2025, 12, 30)), "売付", Empty, Empty, 10#, 9.5, Empty, CDbl(DateSerial(2025, 12, 30)), "fixture", "特定口座", "fixture.pdf", "2")
        For j = 1 To 2
            For c = 1 To 3
                r = r + 1
                prior = Choose(c, 30#, 10#, 20#)
                buys = 0#: sells = 0#
                If j = 1 And c <> 3 Then buys = 100#
                If j = 2 And c <> 3 Then prior = prior + 100#
                If j = 2 And c <> 2 Then sells = 10#
                bal.Range("A" & r & ":L" & r).Value = Array(CDbl(DateSerial(2023 + j, 12, 31)), code & "／" & Choose(c, "全体", "一般口座", "特定口座"), ccy, prior + buys - sells, prior, buys, sells, Empty, Empty, Empty, "fixture.pdf", "3")
                bal.Cells(r, 8).Formula = "=F" & r & "-G" & r
                bal.Cells(r, 9).Formula = "=D" & r & "-E" & r & "-H" & r
                bal.Cells(r, 10).Formula = "=IF(I" & r & "=0,""一致"",""要確認"")"
            Next c
        Next j
    Next i
    wb.SaveAs Filename:=path, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    MMFLocalSyntheticFixture = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
End Function


' This is a transient, local-only acceptance path. It deliberately does NOT
' approve partial imports or invoke the interactive selection UI.
Public Function MMFLocalAllSecurityAcceptance(ByVal path As String, Optional ByVal synthetic As Boolean = False) As String
    Dim fs As Object, pv As ProtectedViewWindow, src As Workbook, bal As Worksheet, idx As Worksheet, raw As Worksheet
    Dim trades As New Collection, openings As New Collection, scope As New Collection
    Dim selected As Object, scoped As Object, expected As Object, seen As Object
    Dim item As Variant, sc As Variant, key As String, code As String, sheetName As String, stage As String
    Dim r As Long, rawRow As Long, n As Long, supportedRows As Long, totalRows As Long, c As Long
    Dim coverageStart As Double, coverageEnd As Double, amount As Double, originalKind As String
    On Error GoTo Failed
    stage = "all_guard"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If mBusy Or mSmokeMode Or ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then GoTo Failed
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    If Application.EnableEvents Or Application.DisplayAlerts Or Application.AutomationSecurity <> 3 Then GoTo Failed
    stage = "all_open"
    Set pv = MMF原本_保護ビューで開く(path)
    Set src = pv.Workbook
    Set bal = src.Worksheets("残高照合")
    If Not MMF銘柄_全銘柄残高形式(bal) Then
        Set bal = Nothing: Set src = Nothing
        Call MMF原本_保護ビューを閉じる(pv)
        MMFLocalAllSecurityAcceptance = "NOT_ALL_SECURITY"
        Exit Function
    End If
    If src.Date1904 Then GoTo Failed
    stage = "all_parse"
    Call MMF銘柄_全銘柄原本解析(src, bal, trades, openings, scope, coverageStart)
    Set idx = src.Worksheets("銘柄一覧")
    coverageEnd = MMF銘柄_全銘柄期間日(idx.Cells(5, 8).Value2, "期末数量")
    If coverageStart > coverageEnd Then GoTo Failed
    stage = "all_scope"
    Set scoped = CreateObject("Scripting.Dictionary"): Set selected = CreateObject("Scripting.Dictionary")
    Set expected = CreateObject("Scripting.Dictionary"): Set seen = CreateObject("Scripting.Dictionary")
    For Each sc In scope
        code = MMF銘柄_選択キー(sc(0))
        If scoped.Exists(code) Then GoTo Failed
        scoped.Add code, sc
    Next sc
    For r = 6 To idx.Cells(idx.Rows.Count, 1).End(xlUp).Row
        code = CStr(idx.Cells(r, 1).Value2)
        If Not scoped.Exists(code) Then GoTo Failed
        sc = scoped(code)
        sheetName = CStr(idx.Cells(r, 3).Value2)
        If MMF銘柄_選択キー(sc(2)) <> sheetName Then GoTo Failed
        Set raw = src.Worksheets(sheetName)
        n = MMF銘柄_全銘柄最終行(raw, 12) - 5
        If n <> CLng(idx.Cells(r, 4).Value2) Or n <> CLng(sc(3)) Then GoTo Failed
        If CDbl(sc(5)) <> CDbl(idx.Cells(r, 7).Value2) Or CDbl(sc(6)) <> CDbl(idx.Cells(r, 8).Value2) Then GoTo Failed
        totalRows = totalRows + n
        Select Case CStr(sc(7))
            Case "取込対象"
                selected.Add code & "|" & CStr(sc(4)), True
                supportedRows = supportedRows + n
                For rawRow = 6 To n + 5
                    expected.Add sheetName & "|" & CStr(rawRow), code & "|" & CStr(sc(4))
                Next rawRow
            Case "未取込"
                If Len(MMF銘柄_選択キー(sc(8))) = 0 Then GoTo Failed
            Case Else: GoTo Failed
        End Select
    Next r
    If scope.Count <> r - 6 Or supportedRows <> trades.Count Or openings.Count <> 2 * selected.Count Then GoTo Failed
    If totalRows <> MMF銘柄_全銘柄最終行(src.Worksheets("取引一覧（統合）"), 16) - 5 Then GoTo Failed
    stage = "all_rows"
    For Each item In trades
        sheetName = MMF銘柄_選択キー(item(16)): rawRow = CLng(item(17))
        key = sheetName & "|" & CStr(rawRow)
        If seen.Exists(key) Or Not expected.Exists(key) Then GoTo Failed
        seen.Add key, True
        If MMF銘柄_選択キー(item(0)) <> CStr(expected(key)) Then GoTo Failed
        Set raw = src.Worksheets(sheetName)
        If CStr(item(4)) <> CStr(raw.Cells(rawRow, 1).Value2) Or CStr(item(21)) <> CStr(raw.Cells(rawRow, 8).Value2) Then GoTo Failed
        originalKind = CStr(raw.Cells(rawRow, 2).Value2)
        If originalKind = "自動買付" Then originalKind = "買付"
        If originalKind = "自動解約" Then originalKind = "売付"
        If CStr(item(5)) <> originalKind Then GoTo Failed
        For c = 3 To 5
            If CStr(item(c + 3)) <> CStr(raw.Cells(rawRow, c).Value2) Then GoTo Failed
        Next c
        amount = MMF銘柄_数値(raw.Cells(rawRow, 6).Value2)
        If CStr(item(2)) = "JPY" Then amount = MMF銘柄_数値(raw.Cells(rawRow, 7).Value2)
        If CDbl(item(9)) <> amount Or CStr(item(10)) <> CStr(raw.Cells(rawRow, 7).Value2) Then GoTo Failed
        If CStr(item(3)) <> MMF銘柄_原本口座候補(CStr(raw.Cells(rawRow, 10).Value2)) Then GoTo Failed
    Next item
    If seen.Count <> expected.Count Then GoTo Failed
    stage = "all_selection"
    If selected.Count > 0 Then
        Call MMF銘柄_対象絞込(trades, openings, selected, coverageStart, coverageEnd, coverageStart, coverageEnd)
        If trades.Count <> supportedRows Or openings.Count <> 2 * selected.Count Then GoTo Failed
    End If
    For Each item In openings
        For c = 4 To 7
            If Not IsEmpty(item(c)) Then GoTo Failed
        Next c
    Next item
    If synthetic Then
        If scope.Count <> 2 Or totalRows <> 2 Or supportedRows <> 1 Or selected.Count <> 1 Then GoTo Failed
        If coverageStart <> CDbl(DateSerial(2024, 4, 1)) Then GoTo Failed
    End If
    If Not MMF銘柄_シート(REVIEW_SHEET) Is Nothing Or Not MMF銘柄_シート(OPENING_SHEET) Is Nothing Then GoTo Failed
    Set raw = Nothing: Set idx = Nothing: Set bal = Nothing: Set src = Nothing
    Call MMF原本_保護ビューを閉じる(pv)
    MMFLocalAllSecurityAcceptance = "PASS_ALL_SECURITY_SCHEMA"
    Exit Function
Failed:
    On Error Resume Next
    If Not pv Is Nothing Then pv.Close
    MMFLocalAllSecurityAcceptance = "FAIL_" & stage
End Function

Public Function MMFLocalAllSecurityFixture(ByVal path As String) As String
    Dim fs As Object, wb As Workbook, idx As Worksheet, un As Worksheet, ev As Worksheet, bal As Worksheet, raw As Worksheet
    Dim headers As Variant, code As String, acct As String, i As Long, d1 As Double, d2 As Double, dt As Double, receipt As Double
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    If path <> fs.BuildPath(ThisWorkbook.Path, "synthetic-all-security.xlsx") Or fs.FileExists(path) Then GoTo Failed
    d1 = CDbl(DateSerial(2024, 6, 28)): d2 = CDbl(DateSerial(2024, 9, 30))
    dt = d1: receipt = CDbl(DateSerial(2024, 7, 2))
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set idx = wb.Worksheets(1): idx.Name = "銘柄一覧"
    Set un = wb.Worksheets.Add(After:=idx): un.Name = "取引一覧（統合）"
    Set ev = wb.Worksheets.Add(After:=un): ev.Name = "残高明細"
    Set bal = wb.Worksheets.Add(After:=ev): bal.Name = "残高照合"
    headers = Array("約定日", "取引区分", "買付数量", "買付単価", "売付数量", "外貨約定額", "円貨約定額", "受渡日", "原本の金額欄", "備考", "出典PDF", "PDF頁")
    idx.Range("A5:I5").Value = Array("銘柄コード", "銘柄名（最終確認名）", "台帳シート名", "取引件数", "配当・分配・利金", "その他記録", "期首数量（2024/3/29）", "期末数量（2024/9/30）", "状況")
    un.Range("A5:L5").Value = headers
    un.Range("M5:P5").Value = Array("銘柄コード", "銘柄名", "口座区分", "通貨")
    ev.Range("A5:I5").Value = Array("基準日", "銘柄コード", "銘柄名", "保有数量", "原本数量", "原本銘柄名", "原本記載（参考）", "出典PDF", "PDF頁")
    bal.Range("A5:J5").Value = Array("基準日", "銘柄コード", "銘柄名", "前期残高", "増減数量", "原本期末残高", "差異", "判定", "前期出典", "当期出典")
    For i = 1 To 2
        code = "SYN" & CStr(i): acct = IIf(i = 1, "一般口座", "NISA（成長）")
        Set raw = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)): raw.Name = code
        raw.Range("A1").Value2 = code: raw.Range("A2").Value2 = code & "｜2024/04/01～2024/09/30｜fixture"
        raw.Range("A5:L5").Value = headers
        raw.Range("A6:L6").Value = Array(dt, "自動買付", 10#, 100#, Empty, Empty, 1000#, receipt, "fixture", acct, "fixture.pdf", 1)
        idx.Cells(i + 5, 1).Resize(1, 9).Value = Array(code, code, code, 1, 0, 0, 0, 10, "取引あり")
        un.Cells(i + 5, 1).Resize(1, 12).Value2 = raw.Range("A6:L6").Value2
        un.Cells(i + 5, 13).Resize(1, 4).Value = Array(code, code, acct, "JPY")
        ev.Cells(i + 5, 1).Resize(1, 9).Value = Array(d2, code, code, 10, "10", code, "fixture", "fixture.pdf", 1)
        bal.Cells(2 * i + 4, 1).Resize(1, 10).Value = Array(d1, code, code, 0, 0, 0, 0, "一致", "fixture.pdf", "fixture.pdf")
        bal.Cells(2 * i + 5, 1).Resize(1, 10).Value = Array(d2, code, code, 0, 10, 10, 0, "一致", "fixture.pdf", "fixture.pdf")
    Next i
    wb.SaveAs Filename:=path, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    MMFLocalAllSecurityFixture = "PASS"
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
End Function

Public Function MMFLocalPrivateAcceptance(ByVal path As String, Optional ByVal synthetic As Boolean = False) As String
    Dim fs As Object, review As Worksheet, opening As Worksheet, ix As Worksheet
    Dim pv As ProtectedViewWindow, src As Workbook, raw As Worksheet, rawRow As Long, r As Long, last As Long
    Dim v As Variant, acct As String, note As String, ccy As String, fxType As String, k As String
    Dim seen As Object, refs As Object, c As Long, expectedCol As Long, countRaw As Long, stage As String
    Dim sourceName As String, rate As Variant, d As Long, map As Variant
    On Error GoTo Failed
    stage = "guard"
    Set fs = CreateObject("Scripting.FileSystemObject")
    If mBusy Or mSmokeMode Or ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then GoTo Failed
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    If Application.EnableEvents Or Application.DisplayAlerts Or Application.AutomationSecurity <> 3 Then GoTo Failed
    If Not MMF銘柄_シート(REVIEW_SHEET) Is Nothing Or Not MMF銘柄_シート(OPENING_SHEET) Is Nothing Then GoTo Failed
    stage = "startup"
    Call MMF取引区分_起動時設定
    Call MMF数量判定_起動時設定
    Call MMF為替_起動時設定
    Call MMF銘柄_起動時設定
    stage = "import"
    mSmokeMode = True: mSmokeSource = path
    Call MMF銘柄_取込実行(False)
    mSmokeMode = False: mSmokeSource = ""
    Set review = MMF銘柄_シート(REVIEW_SHEET)
    Set opening = MMF銘柄_シート(OPENING_SHEET)
    Set ix = MMF銘柄_一覧取得()
    If review Is Nothing Or opening Is Nothing Or ix Is Nothing Then GoTo Failed
    stage = "source_comparison"
    Set pv = MMF原本_保護ビューで開く(path)
    Set src = pv.Workbook
    Set seen = CreateObject("Scripting.Dictionary")
    Set refs = CreateObject("Scripting.Dictionary")
    last = review.Cells(review.Rows.Count, 1).End(xlUp).Row
    If last < 5 Then GoTo Failed
    map = Array(1, 2, 3, 4, 5, 6, 7)
    For r = 5 To last
        sourceName = CStr(review.Cells(r, 17).Value2)
        rawRow = CLng(review.Cells(r, 18).Value2)
        If rawRow < 6 Then GoTo Failed
        k = sourceName & "|" & CStr(rawRow)
        If seen.Exists(k) Then GoTo Failed
        seen.Add k, True
        Set raw = src.Worksheets(sourceName)
        If CStr(raw.Cells(5, 1).Value2) <> "約定日" Then GoTo Failed
        For c = 0 To 6
            If CStr(review.Cells(r, 5 + c).Value2) <> CStr(raw.Cells(rawRow, map(c)).Value2) Then GoTo Failed
        Next c
        If CStr(review.Cells(r, 22).Value2) <> CStr(raw.Cells(rawRow, 8).Value2) Then GoTo Failed
        note = CStr(raw.Cells(rawRow, 10).Value2)
        acct = "一般口座"
        If Not (note Like "一般口座*" Or InStr(note, "特定対象記載なし") > 0) Then
            If InStr(note, "特定") > 0 Then acct = "特定口座"
        End If
        If CStr(review.Cells(r, 4).Value2) <> acct Then GoTo Failed
        ccy = Split(CStr(raw.Range("A2").Value2), "｜")(1)
        If Trim$(ccy) <> CStr(review.Cells(r, 3).Value2) Then GoTo Failed
        If ccy <> "JPY" And Val(CStr(raw.Cells(rawRow, 7).Value2)) = 0# Then
            fxType = "TTS"
            If Val(CStr(raw.Cells(rawRow, 5).Value2)) > 0# Then fxType = "TTB"
            If CStr(review.Cells(r, 12).Value2) <> fxType Then GoTo Failed
            k = ccy & "|" & CStr(raw.Cells(rawRow, 1).Value2) & "|" & fxType
            refs(k) = r
        End If
    Next r
    For Each raw In src.Worksheets
        Select Case raw.Name
            Case "取引一覧（統合）", "分配金（参考）", "残高照合", "資料収録状況", "原本検証", "集計・注記"
            Case Else
                If Not raw.Name Like "今回追加（*）" And CStr(raw.Cells(5, 1).Value2) = "約定日" Then
                    For rawRow = 6 To raw.Cells(raw.Rows.Count, 1).End(xlUp).Row
                        If Not seen.Exists(raw.Name & "|" & CStr(rawRow)) Then GoTo Failed
                        countRaw = countRaw + 1
                    Next rawRow
                End If
        End Select
    Next raw
    If countRaw <> last - 4 Then GoTo Failed
    Set raw = Nothing: Set src = Nothing
    Call MMF原本_保護ビューを閉じる(pv)
    stage = "fx_acquisition"
    Call MMF為替_必要年取得(review)
    stage = "fx_comparison"
    For Each v In refs.Keys
        r = CLng(refs(v))
        rate = MMF為替_取得(review.Cells(r, 5).Value2, review.Cells(r, 12).Value2, review.Cells(r, 3).Value2)
        If IsError(rate) Then GoTo Failed
        If Not IsNumeric(rate) Then GoTo Failed
        If CDbl(rate) <= 0# Then GoTo Failed
    Next v
    If synthetic Then
        stage = "synthetic_expected"
        If countRaw <> 4 Or refs.Count <> 4 Then GoTo Failed
        If opening.Cells(opening.Rows.Count, 1).End(xlUp).Row <> 8 Then GoTo Failed
        If Abs(CDbl(MMF為替_取得(CDbl(DateSerial(2024, 12, 30)), "TTS", "USD")) - 159.18) > 0.00000001 Then GoTo Failed
        If Abs(CDbl(MMF為替_取得(CDbl(DateSerial(2024, 12, 30)), "TTS", "AUD")) - 100.5) > 0.00000001 Then GoTo Failed
        If Abs(CDbl(MMF為替_取得(CDbl(DateSerial(2025, 12, 30)), "TTB", "USD")) - 155.56) > 0.00000001 Then GoTo Failed
        If Abs(CDbl(MMF為替_取得(CDbl(DateSerial(2025, 12, 30)), "TTB", "AUD")) - 102.82) > 0.00000001 Then GoTo Failed
    End If
    stage = "no_unconfirmed_cost"
    For r = 5 To opening.Cells(opening.Rows.Count, 1).End(xlUp).Row
        For c = 5 To 7
            If Not IsEmpty(opening.Cells(r, c).Value2) Then GoTo Failed
        Next c
    Next r
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then GoTo Failed
    MMFLocalPrivateAcceptance = "PASS"
    Exit Function
Failed:
    mSmokeMode = False: mSmokeSource = ""
    On Error Resume Next
    If Not pv Is Nothing Then pv.Close
    MMFLocalPrivateAcceptance = "FAIL_" & stage
End Function

' The legacy fixture deliberately has nonzero, different account openings
' and no JPY trade amounts. Never confirm private data automatically.
Public Function MMFLocalSyntheticCostAcceptance(ByVal path As String, ByVal synthetic As Boolean) As String
    Dim fs As Object, review As Worksheet, opening As Worksheet, ix As Worksheet
    Dim gen As Worksheet, spec As Worksheet, summary As Worksheet
    Dim r As Long, i As Long, last As Long, ccy As String, code As String
    Dim expectedBuyRate As Double, expectedSellRate As Double, expectedCost As Double, stage As String
    On Error GoTo Failed
    stage = "guard"
    If Not synthetic Then GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If ThisWorkbook.Name <> "smoke.xlsm" Or Not fs.GetFileName(ThisWorkbook.Path) Like "mmf-excel-*" Then GoTo Failed
    If path <> fs.BuildPath(ThisWorkbook.Path, "synthetic-private.xlsx") Then GoTo Failed
    If mBusy Or mSmokeMode Or ThisWorkbook.ReadOnly Or Application.Workbooks.Count <> 1 Then GoTo Failed
    If Application.EnableEvents Or Application.DisplayAlerts Or Application.AutomationSecurity <> 3 Then GoTo Failed
    Set review = MMF銘柄_シート(REVIEW_SHEET): Set opening = MMF銘柄_シート(OPENING_SHEET): Set ix = MMF銘柄_一覧取得()
    If review Is Nothing Or opening Is Nothing Or ix Is Nothing Then GoTo Failed
    stage = "fixture"
    If review.Cells(review.Rows.Count, 1).End(xlUp).Row <> 8 Or opening.Cells(opening.Rows.Count, 1).End(xlUp).Row <> 8 Then GoTo Failed
    If Application.CountA(ix.Range("A5:F" & FIRST_INDEX + MAX_SECURITIES - 1)) > 0 Then GoTo Failed
    For r = 5 To 8
        ccy = CStr(opening.Cells(r, 3).Value2)
        code = CStr(opening.Cells(r, 2).Value2)
        If ccy <> "USD" And ccy <> "AUD" Then GoTo Failed
        If code <> "SyntheticPrivate1" And code <> "SyntheticPrivate2" Then GoTo Failed
        If Application.CountA(opening.Cells(r, 5).Resize(1, 3)) <> 0 Then GoTo Failed
        If CDbl(opening.Cells(r, 9).Value2) <> 30# Then GoTo Failed
        Select Case CStr(opening.Cells(r, 4).Value2)
            Case "一般口座"
                If CDbl(opening.Cells(r, 11).Value2) <> 10# Then GoTo Failed
                opening.Cells(r, 5).Resize(1, 4).Value = Array(10#, 10#, 1000#, "確認済")
            Case "特定口座"
                If CDbl(opening.Cells(r, 11).Value2) <> 20# Then GoTo Failed
                opening.Cells(r, 5).Resize(1, 4).Value = Array(20#, 20#, 2000#, "確認済")
            Case Else: GoTo Failed
        End Select
    Next r
    stage = "calculate"
    review.Range("P5:P8").Value2 = "確認済"
    mSmokeMode = True
    Call MMF銘柄_取込実行(True)
    mSmokeMode = False
    stage = "registry"
    If ix.Cells(ix.Rows.Count, "A").End(xlUp).Row <> 6 Then GoTo Failed
    For i = 5 To 6
        ccy = CStr(ix.Cells(i, 3).Value2)
        Select Case ccy
            Case "USD": expectedBuyRate = 159.18: expectedSellRate = 155.56
            Case "AUD": expectedBuyRate = 100.5: expectedSellRate = 102.82
            Case Else: GoTo Failed
        End Select
        expectedCost = 1000# + 100# * expectedBuyRate
        Set gen = MMF銘柄_シート(CStr(ix.Cells(i, 4).Value2))
        Set spec = MMF銘柄_シート(CStr(ix.Cells(i, 5).Value2))
        Set summary = MMF銘柄_シート(CStr(ix.Cells(i, 6).Value2))
        If gen Is Nothing Or spec Is Nothing Or summary Is Nothing Then GoTo Failed
        stage = "ledger"
        If gen.Range("K12").Value2 <> "OK" Or spec.Range("K12").Value2 <> "OK" Then GoTo Failed
        If Not IsEmpty(gen.Range("G12").Value2) Or Not IsEmpty(spec.Range("G12").Value2) Then GoTo Failed
        Call MMF銘柄_差分まとめ数値(gen.Range("L12").Value2, expectedBuyRate)
        Call MMF銘柄_差分まとめ数値(spec.Range("L12").Value2, expectedSellRate)
        Call MMF銘柄_差分まとめ数値(gen.Range("T12").Value2, 110#)
        Call MMF銘柄_差分まとめ数値(gen.Range("U12").Value2, 110#)
        Call MMF銘柄_差分まとめ数値(gen.Range("V12").Value2, expectedCost)
        Call MMF銘柄_差分まとめ数値(spec.Range("T12").Value2, 10#)
        Call MMF銘柄_差分まとめ数値(spec.Range("U12").Value2, 10#)
        Call MMF銘柄_差分まとめ数値(spec.Range("V12").Value2, 1000#)
        Call MMF銘柄_差分まとめ数値(spec.Range("R12").Value2, 1000#)
        stage = "summary"
        Call MMF銘柄_差分まとめ行照合(gen, spec, summary)
        last = summary.Cells(summary.Rows.Count, "A").End(xlUp).Row
        Call MMF銘柄_差分まとめ数値(summary.Cells(last, "F").Value2, expectedCost / 110#)
        Call MMF銘柄_差分まとめ数値(summary.Cells(last, "G").Value2, 120#)
        Call MMF銘柄_差分まとめ数値(summary.Cells(last, "H").Value2, expectedCost + 1000#)
    Next i
    MMFLocalSyntheticCostAcceptance = "PASS"
    Exit Function
Failed:
    mSmokeMode = False
    MMFLocalSyntheticCostAcceptance = "FAIL_" & stage
End Function

'@)
    $stage = 'VBE compile'
    $excel.VBE.ActiveVBProject = $vb
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compile -or -not $compile.Enabled) { throw 'Compile command unavailable; cannot establish compilation' }
    $compile.Execute()
    if ($compile.Enabled) { throw 'Compile did not complete' }
    Write-Output 'VBA_COMPILE=PASS'
    if ($Synthetic) {
        $stage = 'all-security native schema synthetic'
        $schemaResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMF銘柄_全銘柄形式自己試験")
        if ($schemaResult -cne 'PASS') { throw ('All-security schema fixture: ' + $schemaResult) }
        Write-Output 'MMF_ALL_SECURITY_NATIVE_SCHEMA=PASS'
        $stage = 'native scope selection synthetic'
        $scopeResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMF銘柄_対象選択自己試験")
        if ($scopeResult -cne 'PASS') { throw ('Native scope selection fixture: ' + $scopeResult) }
        Write-Output 'MMF_NATIVE_SCOPE_SELECTION=PASS'
        $stage = 'split and consolidation core synthetic'
        $splitResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMF銘柄_分割併合自己試験")
        if ($splitResult -cne 'PASS') { throw ('Corporate action core: ' + $splitResult) }
        Write-Output 'MMF_CORPORATE_ACTION_CORE=PASS'
        $mixedResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMF銘柄_売買分割混在自己試験")
        if ($mixedResult -cne 'PASS') { throw ('Mixed corporate action core: ' + $mixedResult) }
        Write-Output 'MMF_MIXED_CORPORATE_ACTION_CORE=PASS'
        $bondResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMF銘柄_債券全額償還自己試験")
        if ($bondResult -cne 'PASS') { throw ('Bond redemption core: ' + $bondResult) }
        Write-Output 'MMF_BOND_REDEMPTION_CORE=PASS'
        $stage = 'synthetic all-security protected-view fixture'
        $allFixture = Join-Path $work 'synthetic-all-security.xlsx'
        if ([string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMFLocalAllSecurityFixture", $allFixture) -cne 'PASS') { throw 'All-security fixture creation failed' }
        $allHash = (Get-FileHash -LiteralPath $allFixture -Algorithm SHA256).Hash
        $allResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMFLocalAllSecurityAcceptance", $allFixture, $true)
        if ($allResult -cne 'PASS_ALL_SECURITY_SCHEMA') { throw ('All-security acceptance failed: ' + $allResult) }
        if ((Get-FileHash -LiteralPath $allFixture -Algorithm SHA256).Hash -ne $allHash) { throw 'Synthetic all-security source changed' }
        Write-Output 'MMF_SYNTHETIC_ALL_SECURITY_PRIVATE_SCHEMA=PASS'
        $stage = 'synthetic fixture'
        $sourcePath = Join-Path $work 'synthetic-private.xlsx'
        if ([string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMFLocalSyntheticFixture", $sourcePath) -cne 'PASS') { throw 'Fixture creation failed' }
        $sourceHash = (Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash
    }
    $stage = 'local schema detection'
    $allResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMFLocalAllSecurityAcceptance", $sourcePath, $false)
    if ($allResult -ceq 'PASS_ALL_SECURITY_SCHEMA') {
        if ($Synthetic) { throw 'Legacy fixture unexpectedly identified as all-security' }
        $allSchema = $true
    } elseif ($allResult -ceq 'NOT_ALL_SECURITY') {
        $stage = 'local import and FX acceptance'
        $result = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMFLocalPrivateAcceptance", $sourcePath, [bool]$Synthetic)
        if ($result -cne 'PASS') {
            if ($result -cmatch '^FAIL_(guard|startup|import|source_comparison|fx_acquisition|fx_comparison|synthetic_expected|no_unconfirmed_cost)$') { $stage = $result }
            throw 'Private acceptance not passed'
        }
        if ($Synthetic) {
            $stage = 'synthetic private-shaped cost acceptance'
            $costResult = [string]$excel.Run("'" + $book.Name + "'!ModuleMMFSecurities.MMFLocalSyntheticCostAcceptance", $sourcePath, $true)
            if ($costResult -cne 'PASS') {
                if ($costResult -cmatch '^FAIL_(guard|fixture|calculate|registry|ledger|summary)$') { $stage += ': ' + $costResult }
                throw 'Synthetic cost acceptance not passed'
            }
            Write-Output 'MMF_SYNTHETIC_PRIVATE_COST=PASS'
        }
    } else {
        if ($allResult -cmatch '^FAIL_all_(guard|open|parse|scope|rows|selection)$') { $stage = $allResult }
        throw 'Private all-security schema acceptance not passed'
    }
} catch {
    throw ('Private acceptance failed at stage: ' + $stage + '; HRESULT: ' + $_.Exception.HResult)
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    try {
        if ((Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash -ne $hash) { throw 'Original template hash changed' }
        if ($null -ne $sourceHash -and (Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash -ne $sourceHash) { throw 'Original ledger hash changed' }
    } finally {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop
    }
}
if ($Synthetic) { Write-Output 'MMF_SYNTHETIC_PRIVATE_IMPORT_FX=PASS' }
elseif ($allSchema) {
    Write-Output 'MMF_PRIVATE_ALL_SECURITY_SCHEMA=PASS'
    Write-Output 'MMF_PRIVATE_IMPORT_FX=NOT_RUN'
    Write-Output 'MMF_PRIVATE_COST_CALCULATION=NOT_RUN'
}
else {
    Write-Output 'MMF_PRIVATE_IMPORT_FX=PASS'
    Write-Output 'MMF_PRIVATE_COST_CALCULATION=NOT_RUN'
}
