# Dedicated interactive Windows Excel test account only.
# Read-only readiness diagnostics. No registration, registry writes, security changes or client files.
param()
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null
$stage = 'Windows interactive session'
$ready = $false
try {
    if ($env:OS -ne 'Windows_NT') { throw 'Windows required' }
    $session = [Diagnostics.Process]::GetCurrentProcess().SessionId
    if ($session -eq 0 -or -not [Environment]::UserInteractive) { throw 'Interactive desktop required; service session not supported' }
    Write-Output 'WINDOWS_INTERACTIVE=PASS'
    $stage = 'Excel COM startup'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    Write-Output ('EXCEL_VERSION=' + [string]$excel.Version)
    $stage = 'Excel blank workbook'
    $book = $excel.Workbooks.Add()
    if ($book.ReadOnly) { throw 'Blank workbook unexpectedly read-only' }
    Write-Output 'EXCEL_BLANK_WORKBOOK=PASS'
    $stage = 'VBProject access'
    $vb = $book.VBProject
    if ($vb.Protection -ne 0) { throw 'VBA project locked' }
    $stage = 'VBComponents access'
    $count = $vb.VBComponents.Count
    if ($count -lt 1) { throw 'VBA project inaccessible' }
    Write-Output 'VBPROJECT_ACCESS=PASS'
    $stage = 'VBE compile command access'
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compile) { throw 'VBE compile command unavailable' }
    Write-Output 'VBE_COMPILE_COMMAND=AVAILABLE'
    $ready = $true
} catch {
    # Do not expose account, machine name, paths or raw COM exception text.
    Write-Output ('MMF_EXCEL_PREFLIGHT=BLOCKED; STAGE=' + $stage + '; HRESULT=' + $_.Exception.HResult)
    throw ('Excel readiness blocked at ' + $stage)
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
}
if (-not $ready) { throw 'Readiness not established' }
Write-Output 'MMF_EXCEL_PREFLIGHT=PASS'
# This only confirms access. It does not establish compilation or runtime correctness.
