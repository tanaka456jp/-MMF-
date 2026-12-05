# Windows desktop Excel only. Run in an isolated, interactive test account.
# Uses the versioned template only; never accepts a client workbook path.
param()
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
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
    $stage = 'VBE compile'
    $excel.VBE.ActiveVBProject = $vb
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compile -or -not $compile.Enabled) { throw 'Compile command unavailable; cannot establish compilation' }
    $compile.Execute()
    if ($compile.Enabled) { throw 'Compile did not complete' }
    Write-Output 'VBA_COMPILE=PASS'
    $stage = 'synthetic transfer chronology'
    # Invoke the source-exported self-test; no ledger or personal data used.
    $transfer = $project.components | Where-Object { $_.name -eq 'ModuleMMFTransfer' }
    $transferText = [IO.File]::ReadAllText((Join-Path (Join-Path $root $project.source.root) $transfer.file), [Text.Encoding]::UTF8)
    $match = [regex]::Match($transferText, '(?m)^Public Function (MMF[^\r\n(]+)\(\) As String\s*$')
    if (-not $match.Success) { throw 'Synthetic self-test entry point missing' }
    $macro = "'" + $book.Name + "'!ModuleMMFTransfer." + $match.Groups[1].Value
    if ([string]$excel.Run($macro) -cne 'PASS') { throw 'Synthetic chronology self-test failed' }
    Write-Output 'TRANSFER_CHRONOLOGY=PASS'
    $stage = 'build macro-enabled source fixture outside VBA execution'
    Write-Output 'TRANSFER_XLSM_FIXTURE=START'
    $fixturePath = Join-Path $work 'synthetic-append.xlsm'
    $fixtureData = Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $root 'tests/fixtures/mmf-native-append.json') | ConvertFrom-Json
    $stage = 'create macro-enabled source fixture workbook'
    $sourceFixture = $excel.Workbooks.Add(-4167) # xlWBATWorksheet
    $stage = 'write macro-enabled source fixture cells'
    $sourceFixture.Date1904 = $false
    $fixtureSheet = $sourceFixture.Worksheets.Item(1)
    $fixtureSheet.Name = 'SYNTH'
    $fixtureSheet.Range('A2').Value2 = [string]$fixtureData.metadata
    for ($r = 0; $r -lt $fixtureData.rows.Count; $r++) {
        $fixtureRow = $fixtureData.rows[$r]
        for ($c = 0; $c -lt $fixtureRow.Count; $c++) {
            $value = $fixtureRow[$c]
            if ($null -eq $value) { continue }
            if ($value -isnot [string]) { $value = [double]$value }
            $fixtureCell = $fixtureSheet.Cells.Item(5 + $r, 1 + $c)
            [void]$fixtureCell.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $fixtureCell, @($value))
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fixtureCell)
        }
    }
    $stage = 'insert synthetic Workbook_Open into source fixture'
    $fixtureCode = $sourceFixture.VBProject.VBComponents.Item($sourceFixture.CodeName).CodeModule
    $fixtureCode.AddFromString("Private Sub Workbook_Open()`r`n    Worksheets(1).Range(""G7"").Value2 = 9999`r`nEnd Sub")
    if (-not $sourceFixture.HasVBProject) { throw 'Synthetic xlsm missing its VBA project' }
    $stage = 'save macro-enabled source fixture'
    $sourceFixture.SaveAs($fixturePath, 52) # xlOpenXMLWorkbookMacroEnabled
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($fixtureCode)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($fixtureSheet)
    $stage = 'close macro-enabled source fixture'
    $sourceFixture.Close($false)
    $sourceFixture = $null
    $fixtureHash = (Get-FileHash -LiteralPath $fixturePath -Algorithm SHA256).Hash
    Write-Output 'TRANSFER_XLSM_FIXTURE=PASS'
    $stage = 'macro-enabled source import'
    $macroEnabledImport = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMacroEnabledImportTest"
    if ([string]$excel.Run($macroEnabledImport, $fixturePath) -cne 'PASS') { throw 'Macro-enabled import self-test failed' }
    if ((Get-FileHash -LiteralPath $fixturePath -Algorithm SHA256).Hash -ne $fixtureHash) { throw 'Read-only xlsm fixture changed' }
    Write-Output 'TRANSFER_XLSM_IMPORT=PASS'
    $stage = 'synthetic general account summary'
    $summaryMacro = "'" + $book.Name + "'!ModuleMMFAccounts.MMFSummarySelfTest"
    if ([string]$excel.Run($summaryMacro) -cne 'PASS') { throw 'Summary self-test failed' }
    Write-Output 'GENERAL_SUMMARY=PASS'
    $stage = 'domestic whole-share tax example'
    $domesticTaxMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFDomesticShareDisposal"
    $firstDisposal = $excel.Run($domesticTaxMacro, 7000.0, 5700000.0, 3000.0, 2700000.0)
    if ($firstDisposal.Count -ne 4 -or $firstDisposal[0] -ne 815 -or $firstDisposal[1] -ne 2445000 -or
        $firstDisposal[2] -ne 3260000 -or $firstDisposal[3] -ne 255000) {
        throw 'No.1466 first disposal basis or carry differs from the reference'
    }
    $secondDisposal = $excel.Run($domesticTaxMacro, 9000.0, ($firstDisposal[2] + 4350000.0), 6000.0, 5700000.0)
    if ($secondDisposal.Count -ne 4 -or $secondDisposal[0] -ne 846 -or $secondDisposal[1] -ne 5076000 -or
        $secondDisposal[2] -ne 2538000 -or $secondDisposal[3] -ne 624000) {
        throw 'No.1466 following year basis, balance or profit differs from the reference'
    }
    $liquidation = $excel.Run($domesticTaxMacro, 3000.0, $secondDisposal[2], 3000.0, 2000000.0)
    if ($liquidation.Count -ne 4 -or $liquidation[1] -ne 2538000 -or $liquidation[2] -ne 0 -or $liquidation[3] -ne -538000) {
        throw 'Domestic full disposal failed to clear the validated balance'
    }
    Write-Output 'DOMESTIC_TAX_REFERENCE=PASS'
    $stage = 'synthetic delta probe before save'
    $probeMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaProbe"
    if ([string]$excel.Run($probeMacro) -cne 'PASS') { throw 'Delta module probe failed before save' }
    Write-Output 'MMF_DELTA_PROBE_BEFORE_SAVE=PASS'
    $stage = 'save/reopen working copy'
    $book.Save()
    $book.Close($false)
    $book = $null
    $stage = 'normal startup and menu bindings'
    $startupCopy = Join-Path $work 'startup-menu.xlsm'
    Copy-Item -LiteralPath $copy -Destination $startupCopy
    $excel.EnableEvents = $true
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($startupCopy, 0, $false)
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    $activeMenu = $book.ActiveSheet
    if ($activeMenu.Shapes.Count -ne 8) { throw 'Startup menu did not open with its eight actions' }
    foreach ($action in @('Import','Index','Review','Opening','Check','Carry','Current','Next')) {
        $menuButton = $activeMenu.Shapes.Item('MMF_Start' + $action)
        $link = [string]$menuButton.OnAction
        if (-not $link.StartsWith(("'" + $book.Name + "'!"), [StringComparison]::Ordinal)) {
            throw 'Startup menu action is not bound to this workbook'
        }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($menuButton)
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($activeMenu)
    $book.Close($false)
    $book = $null
    Write-Output 'NORMAL_STARTUP_MENU=PASS'
    $stage = 'save/reopen working copy'
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($copy, 0, $false)
    $excel.AutomationSecurity = 3
    if ([string]$excel.Run($macro) -cne 'PASS') { throw 'Reopened workbook self-test failed' }
    if ([string]$excel.Run($summaryMacro) -cne 'PASS') { throw 'Reopened summary self-test failed' }
    Write-Output 'SAVE_REOPEN=PASS'
    $stage = 'synthetic delta probe after reopen'
    $probeMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaProbe"
    if ([string]$excel.Run($probeMacro) -cne 'PASS') { throw 'Delta module probe failed after reopen' }
    Write-Output 'MMF_DELTA_PROBE_AFTER_REOPEN=PASS'
    $stage = 'synthetic native import and delta export: prepare checkpoint'
    $trace = Join-Path $work 'mmf-delta-trace.txt'
    [IO.File]::WriteAllText($trace, '')
    $stage = 'synthetic native import and delta export: invoke diagnostic macro'
    $exportMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticExportDiagnostic"
    try {
        $staged = [string]$excel.Run($exportMacro)
    } catch {
        # Keep the outer error fail-closed; read only fixed tokens, never raw messages.
        $failure = $_
        $checkpoint = 'none'
        try {
            foreach ($line in [IO.File]::ReadAllLines($trace)) {
                if ($line -cmatch '^MMF_DELTA_CHECKPOINT=([a-z_]+)$') { $checkpoint = $Matches[1] }
            }
        } catch { $checkpoint = 'unreadable' }
        $stage += ': checkpoint ' + $checkpoint
        Write-Output ('MMF_DELTA_LAST_CHECKPOINT=' + $checkpoint)
        $ex = $failure.Exception
        for ($depth = 0; $null -ne $ex -and $depth -lt 8; $depth++) {
            Write-Output ('MMF_DELTA_EXCEPTION_HRESULT=' + $ex.HResult)
            $stage += ': HRESULT ' + $ex.HResult
            $ex = $ex.InnerException
        }
        throw $failure
    }
    $stage = 'synthetic native import and delta export: classify return'
    if ($staged -cmatch '^MMF_DELTA_FAILURE=[a-z_]+; VBA_ERROR=-?[0-9]+; ORIGINAL_ERROR=-?[0-9]+; REASON=[a-z_]+$') {
        # Carry only the validated, fixed-format marker through the outer sanitized error.
        # A recovery wrapper may filter the success/output stream on failure.
        $stage = $staged
        Write-Output $staged
        throw 'Synthetic native import or delta export failed'
    }
    if ($staged.StartsWith('MMF_DELTA_FAILURE=')) { throw 'Malformed synthetic diagnostic marker' }
    if ([string]::IsNullOrWhiteSpace($staged)) { throw 'Empty synthetic diagnostic return' }
    $stage = 'synthetic native import and delta export: normalize output path'
    $fullStaged = [IO.Path]::GetFullPath($staged)
    $stage = 'synthetic native import and delta export: verify isolated path'
    if (-not $fullStaged.StartsWith($work + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Staged file outside isolated directory' }
    $stage = 'synthetic native import and delta export: verify staged file'
    if (-not (Test-Path -LiteralPath $fullStaged -PathType Leaf)) { throw 'Staged file missing' }
    $stage = 'synthetic native import and delta export: hash staged file'
    $stageHash = (Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash
    Write-Output 'DELTA_EXPORT=PASS'
    $book.Close($false)
    $book = $null
    $stage = 'synthetic staging read-only reopen and same-source reimport'
    # This file was generated by the checked-out source in the isolated directory.
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($fullStaged, 0, $true)
    $excel.AutomationSecurity = 3
    if (-not $book.ReadOnly) { throw 'Staged copy must be read-only' }
    $reimportMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticReimportSelfTest"
    if ([string]$excel.Run($reimportMacro) -cne 'PASS') { throw 'Synthetic delta reimport failed' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Staged file hash changed' }
    Write-Output 'DELTA_REIMPORT=PASS'
    $mixedBase = $fullStaged
    $mixedBaseHash = $stageHash
    # Preserve each staging file; only a separate, named synthetic working copy is writable.
    foreach ($step in @(@{ Name = 'next'; Count = 5 }, @{ Name = 'current'; Count = 6 })) {
        $stage = 'synthetic year export ' + $step.Name
        $previousStaged = $fullStaged
        $previousHash = (Get-FileHash -LiteralPath $previousStaged -Algorithm SHA256).Hash
        $yearCopy = Join-Path $work ('smoke-' + $step.Name + '.xlsm')
        if (Test-Path -LiteralPath $yearCopy) { throw 'Year copy already exists' }
        Copy-Item -LiteralPath $previousStaged -Destination $yearCopy
        $yearCopyHash = (Get-FileHash -LiteralPath $yearCopy -Algorithm SHA256).Hash
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($yearCopy, 0, $false)
        $excel.AutomationSecurity = 3
        if ($book.ReadOnly) { throw 'Synthetic year copy unexpectedly read-only' }
        $yearMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticYearExportSelfTest"
        $fullStaged = [IO.Path]::GetFullPath([string]$excel.Run($yearMacro))
        if (-not $fullStaged.StartsWith($work + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Year output outside isolated directory' }
        if ($fullStaged -eq $previousStaged -or -not (Test-Path -LiteralPath $fullStaged -PathType Leaf)) { throw 'New staged year output missing' }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $yearCopy -Algorithm SHA256).Hash -ne $yearCopyHash) { throw 'Year working copy hash changed' }
        $stageHash = (Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash
        $stage = 'synthetic year read-only reimport ' + $step.Name
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($fullStaged, 0, $true)
        $excel.AutomationSecurity = 3
        if (-not $book.ReadOnly) { throw 'Year staged copy must be read-only' }
        $yearReimport = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticYearReimportSelfTest"
        if ([string]$excel.Run($yearReimport, [int]$step.Count) -cne 'PASS') { throw 'Synthetic year reimport failed' }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Year staged file hash changed' }
        if ((Get-FileHash -LiteralPath $previousStaged -Algorithm SHA256).Hash -ne $previousHash) { throw 'Previous staged file hash changed' }
        Write-Output ('DELTA_YEAR_' + $step.Name.ToUpperInvariant() + '=PASS')
    }
    # Separate mixed-currency branch from the verified 2025-only staged file.
    $fullStaged = $mixedBase
    foreach ($step in @(@{ Name = 'next'; Count = 7 }, @{ Name = 'current'; Count = 10 })) {
        $stage = 'synthetic mixed export ' + $step.Name
        $previousStaged = $fullStaged
        $previousHash = (Get-FileHash -LiteralPath $previousStaged -Algorithm SHA256).Hash
        $mixedCopy = Join-Path $work ('smoke-mixed-' + $step.Name + '.xlsm')
        if (Test-Path -LiteralPath $mixedCopy) { throw 'Mixed copy already exists' }
        Copy-Item -LiteralPath $previousStaged -Destination $mixedCopy
        $mixedCopyHash = (Get-FileHash -LiteralPath $mixedCopy -Algorithm SHA256).Hash
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($mixedCopy, 0, $false)
        $excel.AutomationSecurity = 3
        if ($book.ReadOnly) { throw 'Mixed working copy unexpectedly read-only' }
        [IO.File]::WriteAllText($trace, '')
        $mixedMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticMixedExportDiagnostic"
        $stage = 'synthetic mixed invoke ' + $step.Name
        try {
            $mixedStaged = [string]$excel.Run($mixedMacro)
        } catch {
            $failure = $_
            $checkpoint = 'none'
            try {
                foreach ($line in [IO.File]::ReadAllLines($trace)) {
                    if ($line -cmatch '^MMF_DELTA_CHECKPOINT=([a-z_]+)$') { $checkpoint = $Matches[1] }
                }
            } catch { $checkpoint = 'unreadable' }
            $stage += ': checkpoint ' + $checkpoint
            Write-Output ('MMF_MIXED_LAST_CHECKPOINT=' + $checkpoint)
            $ex = $failure.Exception
            for ($depth = 0; $null -ne $ex -and $depth -lt 8; $depth++) {
                $stage += ': HRESULT ' + $ex.HResult
                $ex = $ex.InnerException
            }
            throw $failure
        }
        $stage = 'synthetic mixed classify ' + $step.Name
        if ($mixedStaged -cmatch '^MMF_DELTA_FAILURE=[a-z_]+; VBA_ERROR=-?[0-9]+; ORIGINAL_ERROR=-?[0-9]+; REASON=[a-z_]+$') {
            $stage = $mixedStaged
            Write-Output $mixedStaged
            throw 'Synthetic mixed export failed'
        }
        if ($mixedStaged.StartsWith('MMF_DELTA_FAILURE=') -or [string]::IsNullOrWhiteSpace($mixedStaged)) { throw 'Invalid mixed diagnostic return' }
        $stage = 'synthetic mixed verify output ' + $step.Name
        $fullStaged = [IO.Path]::GetFullPath($mixedStaged)
        if (-not $fullStaged.StartsWith($work + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Mixed output outside isolated directory' }
        if ($fullStaged -eq $previousStaged -or -not (Test-Path -LiteralPath $fullStaged -PathType Leaf)) { throw 'New mixed output missing' }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $mixedCopy -Algorithm SHA256).Hash -ne $mixedCopyHash) { throw 'Mixed working copy hash changed' }
        $stageHash = (Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash
        $stage = 'synthetic mixed read-only reimport ' + $step.Name
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($fullStaged, 0, $true)
        $excel.AutomationSecurity = 3
        if (-not $book.ReadOnly) { throw 'Mixed staged copy must be read-only' }
        $mixedReimport = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticMixedReimportSelfTest"
        if ([string]$excel.Run($mixedReimport, [int]$step.Count) -cne 'PASS') { throw 'Synthetic mixed reimport failed' }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Mixed staged file hash changed' }
        if ((Get-FileHash -LiteralPath $previousStaged -Algorithm SHA256).Hash -ne $previousHash) { throw 'Previous mixed staged file hash changed' }
        Write-Output ('DELTA_MIXED_' + $step.Name.ToUpperInvariant() + '=PASS')
    }
    if ((Get-FileHash -LiteralPath $mixedBase -Algorithm SHA256).Hash -ne $mixedBaseHash) { throw 'Mixed base file hash changed' }
} catch {
    # Never log worksheet contents, paths from client data, or raw COM messages.
    throw ('MMF Excel smoke failed at stage: ' + $stage + '; HRESULT: ' + $_.Exception.HResult)
} finally {
    if ($null -ne $sourceFixture) { try { $sourceFixture.Close($false) } catch {} }
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    if ((Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash -ne $hash) { throw 'Original template hash changed' }
}
Write-Output 'MMF_EXCEL_SMOKE=PASS'
