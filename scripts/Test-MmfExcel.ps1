# Windows desktop Excel only. Run in an isolated, interactive test account.
# Uses the versioned template only; never accepts a client workbook path.
param([switch]$FxOnly)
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
    if ($FxOnly) {
        # Verify the byte-for-byte copy before opening or compiling it.
        $stage = 'FX initial template hash'
        Write-Output 'FX_STAGE=INITIAL_HASH'
        $compiledHash = (Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash
        if ($compiledHash -ne $hash) { throw 'FX initial working copy hash differs from template' }
    }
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
    if ($FxOnly) {
        # The initial versioned-template copy is already isolated. Do not save
        # or reopen it merely to run the FX test; discard all changes on close.
        $stage = 'FX verify isolated working copy'
        Write-Output 'FX_STAGE=ISOLATION'
        $stage = 'FX isolation writable'
        Write-Output 'FX_STAGE=ISOLATION_WRITABLE'
        if ($book.ReadOnly) { throw 'FX working copy is read-only' }
        $stage = 'FX isolation exact file identity'
        Write-Output 'FX_STAGE=ISOLATION_PATH'
        # Windows may expose the same temporary file via an 8.3 path in
        # GetTempPath and a long path in Excel.FullName. Canonicalize both
        # existing paths with the Windows API; do not rely on names or hashes
        # alone, or allow a workbook outside the exact working-copy path.
        Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class MmfFxPathIdentity {
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true, ExactSpelling=true)]
    private static extern uint GetLongPathNameW(string path, StringBuilder output, uint size);
    public static string Canonical(string path) {
        string full = System.IO.Path.GetFullPath(path);
        var buffer = new StringBuilder(32768);
        uint length = GetLongPathNameW(full, buffer, (uint)buffer.Capacity);
        if (length == 0 || length >= (uint)buffer.Capacity)
            throw new InvalidOperationException("Cannot canonicalize existing test path");
        return buffer.ToString();
    }
}
'@
        $expectedPath = [MmfFxPathIdentity]::Canonical([string]$copy)
        $actualPath = [MmfFxPathIdentity]::Canonical([string]$book.FullName)
        if (-not [string]::Equals($expectedPath, $actualPath, [StringComparison]::OrdinalIgnoreCase)) { throw 'FX test workbook path differs from working copy' }
        # Compilation may modify the disposable working file. Its provenance
        # was verified before Excel opened it; the original template hash is
        # checked again in finally. Never require the live open file to hash
        # identically to the pre-compilation template.
        # Count workbooks inside native VBA, not PowerShell collection adaptation.
        # The guarded self-test performs fixture writes, policy checks, public
        # acquisition, six rate comparisons and cache reuse checks.
        $stage = 'FX invoke annual acquisition VBA'
        Write-Output 'FX_STAGE=INVOKE_NATIVE_ACCEPTANCE'
        $fxMacro = "'" + $book.Name + "'!ModuleMMFFX.MMFAutoFXPublicSelfTest"
        $fxResult = [string]$excel.Run($fxMacro)
        if ($fxResult -cne 'PASS') {
            if ($fxResult -cmatch '^FX_FAILURE=[a-z_]+; (VBA_ERROR=-?[0-9]+|COUNT=[0-9]+)(; FX_YEAR=[0-9]{4})?(; FX_SOURCE=(wrong_year|duplicate_date|descending_date|rate_error|appendix_mismatch),[0-9]+,[0-9]+,[0-9]{4})?(; FX_DETAIL=[0-9,WBAHLEX/]{1,400})?(; FX_REFERENCE=[1-6])?(; FX_LAYOUT=[0-9]+,[0-9]+,[0-9]+:[.ESBMUACNX/]{1,323})?$') {
                $stage = $fxResult
                Write-Output $fxResult
            }
            throw 'Native public FX acceptance failed'
        }
        $stage = 'FX discard unsaved working copy'
        Write-Output 'FX_STAGE=DISCARD'
        $book.Close($false)
        $book = $null
        # The disposable compiled copy may have changed during compilation.
        # The versioned template is never opened and must remain byte-identical.
        if ((Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash -ne $hash) { throw 'Compiled synthetic base hash changed' }
        Write-Output 'AUTO_FX_PUBLIC_REFERENCE=PASS'
    
        return
    }
    $stage = 'synthetic transfer chronology'
    # Invoke the source-exported self-test; no ledger or personal data used.
    $transfer = $project.components | Where-Object { $_.name -eq 'ModuleMMFTransfer' }
    $transferText = [IO.File]::ReadAllText((Join-Path (Join-Path $root $project.source.root) $transfer.file), [Text.Encoding]::UTF8)
    $match = [regex]::Match($transferText, '(?m)^Public Function (MMF[^\r\n(]+)\(\) As String\s*$')
    if (-not $match.Success) { throw 'Synthetic self-test entry point missing' }
    $macro = "'" + $book.Name + "'!ModuleMMFTransfer." + $match.Groups[1].Value
    $transferResult = [string]$excel.Run($macro)
    if ($transferResult -cne 'PASS') {
        # Fixed labels and error numbers only. Never emit COM descriptions or worksheet data.
        if ($transferResult -cmatch '^FAIL\|(arithmetic|summary|history|append|boundary|save|carry|projection|chain|integratedsummary|readback|copyroute|liquidation|accountseparation|reject)\|-?[0-9]+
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
    $stage = 'create a synthetic workbook with an empty Excel 4.0 sheet'
    $legacyMacroPath = Join-Path $work 'empty-xl4.xlsm'
    $sourceFixture = $excel.Workbooks.Add(-4167)
    $emptyMacroSheet = $sourceFixture.Sheets.Add([Type]::Missing, [Type]::Missing, 1, 3) # xlExcel4MacroSheet
    if ($sourceFixture.Excel4MacroSheets.Count -ne 1) { throw 'Synthetic Excel 4.0 sheet was not created' }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($emptyMacroSheet)
    $sourceFixture.SaveAs($legacyMacroPath, 52)
    $sourceFixture.Close($false)
    $sourceFixture = $null
    $legacyMacroHash = (Get-FileHash -LiteralPath $legacyMacroPath -Algorithm SHA256).Hash
    $stage = 'macro-enabled source import'
    $macroEnabledImport = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMacroEnabledImportTest"
    if ([string]$excel.Run($macroEnabledImport, $fixturePath, $legacyMacroPath) -cne 'PASS') { throw 'Macro-enabled import self-test failed' }
    if ((Get-FileHash -LiteralPath $fixturePath -Algorithm SHA256).Hash -ne $fixtureHash) { throw 'Read-only xlsm fixture changed' }
    Write-Output 'TRANSFER_XLSM_IMPORT=PASS'
    if ((Get-FileHash -LiteralPath $legacyMacroPath -Algorithm SHA256).Hash -ne $legacyMacroHash) {
        throw 'The Excel 4.0 source fixture changed'
    }
    Write-Output 'TRANSFER_EXCEL4_REJECTED=PASS'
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
    $stage = 'general equity tax replay including transfer'
    $generalEquityMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFGeneralEquityTaxSelfTest"
    if ([string]$excel.Run($generalEquityMacro) -cne 'PASS') {
        throw 'General equity tax replay differs from the independent reference'
    }
    Write-Output 'GENERAL_EQUITY_TAX_REPLAY=PASS'
    $stage = 'fund and foreign MMF denomination profiles'
    $fundMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFFundTaxProfileSelfTest"
    if ([string]$excel.Run($fundMacro) -cne 'PASS') {
        throw 'Fund denominational profile differs from the independent reference'
    }
    Write-Output 'FUND_DENOMINATION_PROFILES=PASS'
    $stage = 'receipt-date year boundary and missing chronology evidence'
    $datesMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFReceiptYearProfileSelfTest"
    if ([string]$excel.Run($datesMacro) -cne 'PASS') {
        throw 'Receipt-date year grouping differs from the reference'
    }
    Write-Output 'RECEIPT_DATE_TAX_YEAR=PASS'
    $stage = 'Nomura listed-stock same-day buy priority'
    $orderMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFNomuraListedSharesSelfTest"
    if ([string]$excel.Run($orderMacro) -cne 'PASS') {
        throw 'Same-day listed-stock ordering differs from the reference'
    }
    Write-Output 'NOMURA_LISTED_STOCK_SAME_DAY=PASS'
    $stage = 'Nomura public bond fund same-day sell priority and configured denomination'
    $nomuraFundMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFNomuraFundProfileSelfTest"
    if ([string]$excel.Run($nomuraFundMacro) -cne 'PASS') {
        throw 'Nomura fund choice differs from the independent reference'
    }
    Write-Output 'NOMURA_FUND_CONFIGURED_ROUNDING=PASS'
    $stage = 'Nomura fund A4 annual layout preserves the applied rule'
    $nomuraPrintMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFNomuraFundPrintLayoutSelfTest"
    if ([string]$excel.Run($nomuraPrintMacro) -cne 'PASS') { throw 'Nomura fund annual print layout failed' }
    Write-Output 'NOMURA_FUND_ANNUAL_PRINT_LAYOUT=PASS'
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
    if ($activeMenu.Shapes.Count -lt 9) { throw 'Startup menu actions are missing' }
    foreach ($action in @('Import','Index','Opening','Check','Advanced')) {
        if ([int]$activeMenu.Shapes.Item('MMF_Start' + $action).Visible -ne -1) { throw 'Normal startup action is hidden' }
    }
    foreach ($action in @('Review','Carry','Current','Next')) {
        if ([int]$activeMenu.Shapes.Item('MMF_Start' + $action).Visible -ne 0) { throw 'Advanced startup action is visible by default' }
    }
    $excel.Run(([string]$activeMenu.Shapes.Item('MMF_StartAdvanced').OnAction)) | Out-Null
    foreach ($action in @('Review','Carry','Current','Next')) {
        if ([int]$activeMenu.Shapes.Item('MMF_Start' + $action).Visible -ne -1) { throw 'Advanced startup action did not expand' }
    }
    $excel.Run(([string]$activeMenu.Shapes.Item('MMF_StartAdvanced').OnAction)) | Out-Null
    if ([int]$activeMenu.Shapes.Item('MMF_StartCurrent').Visible -ne 0) { throw 'Advanced startup action did not collapse' }
    foreach ($action in @('Import','Index','Review','Opening','Check','Carry','Current','Next','Advanced')) {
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
    Write-Output 'NATIVE_INPUT_FORMULA_REJECTION=PASS'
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
    $stage = 'general equity tax from saved ledger'
    $generalEquityLedgerMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFGeneralEquityLedgerSmoke"
    if ([string]$excel.Run($generalEquityLedgerMacro) -cne 'PASS') { throw 'Tax replay did not read actual saved ledger amounts' }
    Write-Output 'GENERAL_EQUITY_SAVED_LEDGER=PASS'
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Staged file hash changed' }
    Write-Output 'DELTA_REIMPORT=PASS'
    $stage = 'integrated workflow from registered synthetic ledger'
    $integrationWork = Join-Path $work 'transfer-workflow'
    $null = New-Item -ItemType Directory -Path $integrationWork
    $integrationBase = Join-Path $integrationWork 'mmf-integrated-workflow.xlsm'
    Copy-Item -LiteralPath $fullStaged -Destination $integrationBase
    $baseHash = (Get-FileHash -LiteralPath $integrationBase -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($integrationBase, 0, $false)
    $excel.AutomationSecurity = 3
    $build = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferIntegratedWorkflowBuild"
    $verified = [string]$excel.Run($build)
    if ([string]::IsNullOrEmpty($verified) -or $verified.StartsWith('FAIL|')) { throw 'Integrated synthetic workflow failed to save' }
    $verified = [IO.Path]::GetFullPath($verified)
    if (-not $verified.StartsWith($integrationWork + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Integrated synthetic workbook outside the isolated folder'
    }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $integrationBase -Algorithm SHA256).Hash -ne $baseHash) { throw 'Integrated workflow changed its source' }
    $stage = 'reopen integrated workbook and dispatch ordinary account summary'
    $verifiedHash = (Get-FileHash -LiteralPath $verified -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($verified, 0, $true)
    $excel.AutomationSecurity = 3
    $reopen = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferIntegratedWorkflowReadback"
    if ([string]$excel.Run($reopen) -cne 'PASS') { throw 'Integrated saved-ledger route failed readback or pending-tail validation' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $verified -Algorithm SHA256).Hash -ne $verifiedHash) { throw 'Integrated readback changed the file' }
    Write-Output 'INTEGRATED_REGISTERED_LEDGER_WORKFLOW=PASS'
    $stage = 'multi-security transfer scope saves an unrelated verified ledger'
    $scopeBase = Join-Path $integrationWork 'mmf-multi-scope.xlsm'
    Copy-Item -LiteralPath $verified -Destination $scopeBase
    $scopeBaseHash = (Get-FileHash -LiteralPath $scopeBase -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($scopeBase, 0, $false)
    $excel.AutomationSecurity = 3
    $scopeBuild = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMultiScopeBuild"
    $scopeVerified = [string]$excel.Run($scopeBuild)
    if ($scopeVerified.StartsWith('FAIL|') -or $scopeVerified.Length -eq 0) { throw 'Multi-security scope failed to save' }
    $scopeVerified = [IO.Path]::GetFullPath($scopeVerified)
    if (-not $scopeVerified.StartsWith($integrationWork + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Multi-security scope outside the isolated folder'
    }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $scopeBase -Algorithm SHA256).Hash -ne $scopeBaseHash) { throw 'Multi-security save changed its source' }
    $stage = 'verify, switch and reopen both security scopes'
    $scopeHash = (Get-FileHash -LiteralPath $scopeVerified -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($scopeVerified, 0, $true)
    $excel.AutomationSecurity = 3
    $scopeReadback = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMultiScopeReadback"
    if ([string]$excel.Run($scopeReadback) -cne 'PASS') { throw 'Multi-security scope readback failed' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $scopeVerified -Algorithm SHA256).Hash -ne $scopeHash) { throw 'Multi-security validation changed the saved file' }
    Write-Output 'MULTIPLE_TRANSFER_SCOPES=PASS'
    $stage = 'ledger row edits: open writable synthetic copy'
    $rowWork = Join-Path $work 'mmf-excel-row-edits'
    $null = New-Item -ItemType Directory -Path $rowWork
    $rowCopy = Join-Path $rowWork 'smoke-next.xlsm'
    Copy-Item -LiteralPath $fullStaged -Destination $rowCopy
    $excel.EnableEvents = $true
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($rowCopy, 0, $false)
    $excel.AutomationSecurity = 3
    if ($book.ReadOnly) { throw 'Synthetic row edit copy unexpectedly read-only' }
    # Use the registered sheet names written by the synthetic import.
    $rowIndex = $null
    foreach ($sheet in $book.Worksheets) {
        if ([string]$sheet.Range('D5').Value2 -like 'S0001_*' -and [string]$sheet.Range('E5').Value2 -like 'S0001_*') {
            $rowIndex = $sheet
            break
        }
    }
    if ($null -eq $rowIndex) { throw 'Registered synthetic ledger index missing' }
    $ledger = $book.Worksheets.Item([string]$rowIndex.Range('D5').Value2)
    $specificLedger = $book.Worksheets.Item([string]$rowIndex.Range('E5').Value2)
    $ledgerName = $ledger.Name
    $ledger.Unprotect('1234')
    $stage = 'ledger row edits: middle and leading blank rows'
    [void]$ledger.Rows.Item(13).Insert(-4121) # xlShiftDown
    [void]$ledger.Rows.Item(12).Insert(-4121)
    $ledger.Calculate()
    if (-not $ledger.Range('K12').HasFormula -or [string]$ledger.Range('K12').Value2 -ne '' -or
        [string]$ledger.Range('K14').Value2 -ne '' -or $ledger.Range('T13').Value2 -ne 100 -or
        $ledger.Range('T15').Value2 -ne 200 -or $ledger.Range('V15').Value2 -ne 60000 -or
        $ledger.Range('R16').Value2 -ne 12000 -or $ledger.Range('V16').Value2 -ne 48000 -or
        $specificLedger.Range('T12').Value2 -ne 50 -or $specificLedger.Range('V12').Value2 -ne 18000) {
        throw 'Leading or middle blank row changed the verified balances'
    }
    $stage = 'ledger row edits: date order across a gap'
    $dateCell = $ledger.Range('A15')
    $originalDate = [double]$dateCell.Value2
    $earlierDate = [double]$ledger.Range('A13').Value2 - 1.0
    [void]$dateCell.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $dateCell, @($earlierDate))
    $ledger.Calculate()
    if ([string]$ledger.Range('K15').Value2 -eq 'OK' -or [string]$ledger.Range('V16').Value2 -ne '') {
        throw 'A backdated transaction crossed a blank row without blocking the balance'
    }
    [void]$dateCell.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $dateCell, @($originalDate))
    $stage = 'ledger row edits: invalid input followed by blank rows'
    $ledger.Range('B12').Value2 = 'synthetic-invalid-date'
    [void]$ledger.Rows.Item(13).Insert(-4121)
    $ledger.Calculate()
    if ([string]$ledger.Range('K12').Value2 -eq 'OK' -or [string]$ledger.Range('K13').Value2 -ne '' -or
        [string]$ledger.Range('K14').Value2 -eq 'OK' -or [string]$ledger.Range('V17').Value2 -ne '') {
        throw 'An invalid row crossed a blank row without blocking the balance'
    }
    $stage = 'ledger row edits: native deletion and recalculation'
    $ledger.Range('B12').ClearContents()
    [void]$ledger.Rows.Item(13).Delete(-4162) # xlShiftUp
    [void]$ledger.Rows.Item(12).Delete(-4162)
    $ledger.Calculate()
    if ($ledger.Range('T15').Value2 -ne 160 -or $ledger.Range('V15').Value2 -ne 48000 -or
        $ledger.Range('S15').Value2 -ne 12000) { throw 'Native deletion changed the verified balances' }
    $stage = 'ledger row edits: missing prior balance formula across a gap'
    $excel.EnableEvents = $false
    $balanceCell = $ledger.Range('V12')
    $balanceFormula = [string]$balanceCell.Formula
    $balanceCell.ClearContents()
    $ledger.Calculate()
    if ([string]$ledger.Range('V13').Value2 -ne '' -or [string]$ledger.Range('K14').Value2 -eq 'OK') {
        throw 'A missing prior balance formula was converted to a numeric zero'
    }
    $balanceCell.Formula = $balanceFormula
    $stage = 'ledger row edits: simulate older registered ledger and save'
    $oldFormula = ([string]$ledger.Range('K13').Formula).Replace(
        'IF(COUNT(T12:V12)<>3,', 'IF(K12<>"OK",').Replace(
        'A13<IF(COUNTA(A12:J12)=0,MAX($A$12:A12),A12)', 'A13<A12')
    if ($oldFormula -notlike '*IF(K12<>"OK",*') { throw 'Legacy formula fixture was not written' }
    $ledger.Range('K13').Formula = $oldFormula
    $book.Save()
    foreach ($comRef in @($dateCell, $balanceCell, $specificLedger, $rowIndex, $ledger)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($comRef)
    }
    $book.Close($false)
    $book = $null
    $stage = 'ledger row edits: hash the saved source before reopening'
    $rowCopyHash = (Get-FileHash -LiteralPath $rowCopy -Algorithm SHA256).Hash
    $stage = 'ledger row edits: reopen with normal registered-ledger repair'
    $excel.EnableEvents = $true
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($rowCopy, 0, $false)
    $excel.AutomationSecurity = 3
    $ledger = $book.Worksheets.Item($ledgerName)
    $ledger.Calculate()
    if ([string]$ledger.Range('K13').Formula -notlike '*IF(COUNT(T12:V12)<>3,*' -or
        [string]$ledger.Range('A13').Value2 -ne '' -or $ledger.Range('T14').Value2 -ne 200 -or
        $ledger.Range('V14').Value2 -ne 60000 -or $ledger.Range('V15').Value2 -ne 48000 -or
        $ledger.Range('S15').Value2 -ne 12000) { throw 'Normal reopen did not restore a legacy ledger with a gap' }
    Write-Output 'LEDGER_ROW_EDITS=PASS'
    $stage = 'ledger row edits: prepare protected append probe'
    $excel.EnableEvents = $false
    $yearMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticYearExportSelfTest"
    $stage = 'ledger row edits: reject a populated gap before any append'
    Write-Output 'LEDGER_GAP_REJECTION=START'
    $rejectGap = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaGappedLedgerRejectionTest"
    $gapCell = $ledger.Range('J13')
    $gapCase = 0
    foreach ($content in @('synthetic note', '=""')) {
        $gapCase++
        Write-Output ('LEDGER_GAP_CASE=' + $gapCase + ':BEGIN')
        $gapCell.Formula = $content
        $ledger.Calculate()
        Write-Output ('LEDGER_GAP_CASE=' + $gapCase + ':INVOKE')
        $caseResult = [string]$excel.Run($rejectGap)
        Write-Output ('LEDGER_GAP_CASE=' + $gapCase + ':RETURN')
        if ($caseResult -cne 'PASS' -or
            (Test-Path -LiteralPath (Join-Path $rowWork 'synthetic-2026-q1.xlsx'))) {
            throw 'A nonempty input row was skipped as an empty gap'
        }
        $gapCell.ClearContents()
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($gapCell)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ledger)
    $stage = 'ledger row edits: append the following year with a preserved gap'
    Write-Output 'LEDGER_GAP_REJECTION=PASS'
    Write-Output 'LEDGER_GAP_APPEND=BEGIN'
    $rowOutput = [IO.Path]::GetFullPath([string]$excel.Run($yearMacro))
    Write-Output 'LEDGER_GAP_APPEND=RETURN'
    if (-not $rowOutput.StartsWith($rowWork + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase) -or
        $rowOutput -eq $rowCopy -or -not (Test-Path -LiteralPath $rowOutput -PathType Leaf)) { throw 'Gapped append output is missing' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $rowCopy -Algorithm SHA256).Hash -ne $rowCopyHash) { throw 'Gapped source copy hash changed' }
    $stage = 'ledger row edits: read and reconcile appended copy'
    Write-Output 'LEDGER_GAP_EXPORT=PASS'
    $rowOutputHash = (Get-FileHash -LiteralPath $rowOutput -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($rowOutput, 0, $true)
    $excel.AutomationSecurity = 3
    $ledger = $book.Worksheets.Item($ledgerName)
    $ledger.Calculate()
    if ($excel.WorksheetFunction.CountA($ledger.Range('A13:J13')) -ne 0 -or $ledger.Range('V14').Value2 -ne 60000 -or
        $ledger.Range('V15').Value2 -ne 48000 -or $ledger.Range('R16').Value2 -ne 6000 -or
        $ledger.Range('S16').Value2 -ne 4000 -or $ledger.Range('T16').Value2 -ne 140 -or
        $ledger.Range('V16').Value2 -ne 42000) { throw 'Next-year append changed the gap, basis or gain' }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ledger)
    $stage = 'ledger row edits: reimport the same source after gapped append'
    $rowReimport = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticYearReimportSelfTest"
    if (-not $book.ReadOnly -or [string]$excel.Run($rowReimport, [int]5) -cne 'PASS') {
        throw 'Same-source reimport did not preserve the gapped ledger'
    }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $rowOutput -Algorithm SHA256).Hash -ne $rowOutputHash -or
        (Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Staged file hash changed' }
    Write-Output 'LEDGER_GAPPED_APPEND=PASS'
    $mixedBase = $fullStaged
    $mixedBaseHash = $stageHash
    # Preserve each staging file; only a separate, named synthetic working copy is writable.
    foreach ($step in @(@{ Name = 'next'; Count = 5 }, @{ Name = 'current'; Count = 6 })) {
        Write-Output ('DELTA_YEAR_' + $step.Name.ToUpperInvariant() + '=START')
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
        Write-Output ('DELTA_MIXED_' + $step.Name.ToUpperInvariant() + '=START')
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

    # Scoped full-history chain: parsed-shape fixture, actual copy, reopen, second copy.
    # The original staging files remain byte-identical on disk.
    $scopedInput = Join-Path $work 'smoke-scoped-base.xlsm'
    if (Test-Path -LiteralPath $scopedInput) { throw 'Scoped base already exists' }
    Copy-Item -LiteralPath $mixedBase -Destination $scopedInput
    $scopedBaseHash = (Get-FileHash -LiteralPath $scopedInput -Algorithm SHA256).Hash
    foreach ($stepNo in @(1, 2)) {
        Write-Output ('DELTA_SCOPED_' + $stepNo + '=START')
        $stage = 'synthetic scoped export ' + $stepNo
        $scopedInputHash = (Get-FileHash -LiteralPath $scopedInput -Algorithm SHA256).Hash
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($scopedInput, 0, $false)
        $excel.AutomationSecurity = 3
        if ($book.ReadOnly) { throw 'Scoped working copy unexpectedly read-only' }
        $macro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticScopedExportSelfTest"
        $result = [string]$excel.Run($macro, [int]$stepNo)
        if ($result -cmatch '^FAIL_[a-z]+_-?[0-9]+$') {
            $stage = 'scoped ' + $result
            throw 'Scoped export regression failed'
        }
        if ([string]::IsNullOrWhiteSpace($result) -or $result.StartsWith('FAIL_')) { throw 'Invalid scoped export result' }
        $scopedOutput = [IO.Path]::GetFullPath($result)
        if (-not $scopedOutput.StartsWith($work + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Scoped output outside isolated directory' }
        if ($scopedOutput -eq $scopedInput -or -not (Test-Path -LiteralPath $scopedOutput -PathType Leaf)) { throw 'Scoped output missing' }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $scopedInput -Algorithm SHA256).Hash -ne $scopedInputHash) { throw 'Scoped input hash changed' }
        $scopedOutputHash = (Get-FileHash -LiteralPath $scopedOutput -Algorithm SHA256).Hash
        $stage = 'synthetic scoped read-only verification ' + $stepNo
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($scopedOutput, 0, $true)
        $excel.AutomationSecurity = 3
        if (-not $book.ReadOnly) { throw 'Scoped staged copy must be read-only' }
        $macro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticScopedReadSelfTest"
        $result = [string]$excel.Run($macro, [int]$stepNo)
        if ($result -cne 'PASS') {
            if ($result -cmatch '^FAIL_-?[0-9]+$') { $stage += ': ' + $result }
            throw 'Scoped read-only verification failed'
        }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $scopedOutput -Algorithm SHA256).Hash -ne $scopedOutputHash) { throw 'Scoped output hash changed' }
        $scopedInput = $scopedOutput
        Write-Output ('DELTA_SCOPED_' + $stepNo + '=PASS')
    }
    if ((Get-FileHash -LiteralPath (Join-Path $work 'smoke-scoped-base.xlsm') -Algorithm SHA256).Hash -ne $scopedBaseHash) { throw 'Scoped original base hash changed' }
    if ((Get-FileHash -LiteralPath $mixedBase -Algorithm SHA256).Hash -ne $mixedBaseHash) { throw 'Mixed base file hash changed after scoped chain' }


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
) {
            $stage = 'synthetic transfer chronology: ' + $transferResult
        }
        throw 'Synthetic chronology self-test failed'
    }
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
    $stage = 'create a synthetic workbook with an empty Excel 4.0 sheet'
    $legacyMacroPath = Join-Path $work 'empty-xl4.xlsm'
    $sourceFixture = $excel.Workbooks.Add(-4167)
    $emptyMacroSheet = $sourceFixture.Sheets.Add([Type]::Missing, [Type]::Missing, 1, 3) # xlExcel4MacroSheet
    if ($sourceFixture.Excel4MacroSheets.Count -ne 1) { throw 'Synthetic Excel 4.0 sheet was not created' }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($emptyMacroSheet)
    $sourceFixture.SaveAs($legacyMacroPath, 52)
    $sourceFixture.Close($false)
    $sourceFixture = $null
    $legacyMacroHash = (Get-FileHash -LiteralPath $legacyMacroPath -Algorithm SHA256).Hash
    $stage = 'macro-enabled source import'
    $macroEnabledImport = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMacroEnabledImportTest"
    if ([string]$excel.Run($macroEnabledImport, $fixturePath, $legacyMacroPath) -cne 'PASS') { throw 'Macro-enabled import self-test failed' }
    if ((Get-FileHash -LiteralPath $fixturePath -Algorithm SHA256).Hash -ne $fixtureHash) { throw 'Read-only xlsm fixture changed' }
    Write-Output 'TRANSFER_XLSM_IMPORT=PASS'
    if ((Get-FileHash -LiteralPath $legacyMacroPath -Algorithm SHA256).Hash -ne $legacyMacroHash) {
        throw 'The Excel 4.0 source fixture changed'
    }
    Write-Output 'TRANSFER_EXCEL4_REJECTED=PASS'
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
    $stage = 'general equity tax replay including transfer'
    $generalEquityMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFGeneralEquityTaxSelfTest"
    if ([string]$excel.Run($generalEquityMacro) -cne 'PASS') {
        throw 'General equity tax replay differs from the independent reference'
    }
    Write-Output 'GENERAL_EQUITY_TAX_REPLAY=PASS'
    $stage = 'fund and foreign MMF denomination profiles'
    $fundMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFFundTaxProfileSelfTest"
    if ([string]$excel.Run($fundMacro) -cne 'PASS') {
        throw 'Fund denominational profile differs from the independent reference'
    }
    Write-Output 'FUND_DENOMINATION_PROFILES=PASS'
    $stage = 'receipt-date year boundary and missing chronology evidence'
    $datesMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFReceiptYearProfileSelfTest"
    if ([string]$excel.Run($datesMacro) -cne 'PASS') {
        throw 'Receipt-date year grouping differs from the reference'
    }
    Write-Output 'RECEIPT_DATE_TAX_YEAR=PASS'
    $stage = 'Nomura listed-stock same-day buy priority'
    $orderMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFNomuraListedSharesSelfTest"
    if ([string]$excel.Run($orderMacro) -cne 'PASS') {
        throw 'Same-day listed-stock ordering differs from the reference'
    }
    Write-Output 'NOMURA_LISTED_STOCK_SAME_DAY=PASS'
    $stage = 'Nomura public bond fund same-day sell priority and configured denomination'
    $nomuraFundMacro = "'" + $book.Name + "'!ModuleMMFCalc.MMFNomuraFundProfileSelfTest"
    if ([string]$excel.Run($nomuraFundMacro) -cne 'PASS') {
        throw 'Nomura fund choice differs from the independent reference'
    }
    Write-Output 'NOMURA_FUND_CONFIGURED_ROUNDING=PASS'
    $stage = 'Nomura fund A4 annual layout preserves the applied rule'
    $nomuraPrintMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFNomuraFundPrintLayoutSelfTest"
    if ([string]$excel.Run($nomuraPrintMacro) -cne 'PASS') { throw 'Nomura fund annual print layout failed' }
    Write-Output 'NOMURA_FUND_ANNUAL_PRINT_LAYOUT=PASS'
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
    if ($activeMenu.Shapes.Count -lt 9) { throw 'Startup menu actions are missing' }
    foreach ($action in @('Import','Index','Opening','Check','Advanced')) {
        if ([int]$activeMenu.Shapes.Item('MMF_Start' + $action).Visible -ne -1) { throw 'Normal startup action is hidden' }
    }
    foreach ($action in @('Review','Carry','Current','Next')) {
        if ([int]$activeMenu.Shapes.Item('MMF_Start' + $action).Visible -ne 0) { throw 'Advanced startup action is visible by default' }
    }
    $excel.Run(([string]$activeMenu.Shapes.Item('MMF_StartAdvanced').OnAction)) | Out-Null
    foreach ($action in @('Review','Carry','Current','Next')) {
        if ([int]$activeMenu.Shapes.Item('MMF_Start' + $action).Visible -ne -1) { throw 'Advanced startup action did not expand' }
    }
    $excel.Run(([string]$activeMenu.Shapes.Item('MMF_StartAdvanced').OnAction)) | Out-Null
    if ([int]$activeMenu.Shapes.Item('MMF_StartCurrent').Visible -ne 0) { throw 'Advanced startup action did not collapse' }
    foreach ($action in @('Import','Index','Review','Opening','Check','Carry','Current','Next','Advanced')) {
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
    Write-Output 'NATIVE_INPUT_FORMULA_REJECTION=PASS'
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
    $stage = 'general equity tax from saved ledger'
    $generalEquityLedgerMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFGeneralEquityLedgerSmoke"
    if ([string]$excel.Run($generalEquityLedgerMacro) -cne 'PASS') { throw 'Tax replay did not read actual saved ledger amounts' }
    Write-Output 'GENERAL_EQUITY_SAVED_LEDGER=PASS'
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Staged file hash changed' }
    Write-Output 'DELTA_REIMPORT=PASS'
    $stage = 'integrated workflow from registered synthetic ledger'
    $integrationWork = Join-Path $work 'transfer-workflow'
    $null = New-Item -ItemType Directory -Path $integrationWork
    $integrationBase = Join-Path $integrationWork 'mmf-integrated-workflow.xlsm'
    Copy-Item -LiteralPath $fullStaged -Destination $integrationBase
    $baseHash = (Get-FileHash -LiteralPath $integrationBase -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($integrationBase, 0, $false)
    $excel.AutomationSecurity = 3
    $build = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferIntegratedWorkflowBuild"
    $verified = [string]$excel.Run($build)
    if ([string]::IsNullOrEmpty($verified) -or $verified.StartsWith('FAIL|')) { throw 'Integrated synthetic workflow failed to save' }
    $verified = [IO.Path]::GetFullPath($verified)
    if (-not $verified.StartsWith($integrationWork + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Integrated synthetic workbook outside the isolated folder'
    }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $integrationBase -Algorithm SHA256).Hash -ne $baseHash) { throw 'Integrated workflow changed its source' }
    $stage = 'reopen integrated workbook and dispatch ordinary account summary'
    $verifiedHash = (Get-FileHash -LiteralPath $verified -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($verified, 0, $true)
    $excel.AutomationSecurity = 3
    $reopen = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferIntegratedWorkflowReadback"
    if ([string]$excel.Run($reopen) -cne 'PASS') { throw 'Integrated saved-ledger route failed readback or pending-tail validation' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $verified -Algorithm SHA256).Hash -ne $verifiedHash) { throw 'Integrated readback changed the file' }
    Write-Output 'INTEGRATED_REGISTERED_LEDGER_WORKFLOW=PASS'
    $stage = 'multi-security transfer scope saves an unrelated verified ledger'
    $scopeBase = Join-Path $integrationWork 'mmf-multi-scope.xlsm'
    Copy-Item -LiteralPath $verified -Destination $scopeBase
    $scopeBaseHash = (Get-FileHash -LiteralPath $scopeBase -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($scopeBase, 0, $false)
    $excel.AutomationSecurity = 3
    $scopeBuild = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMultiScopeBuild"
    $scopeVerified = [string]$excel.Run($scopeBuild)
    if ($scopeVerified.StartsWith('FAIL|') -or $scopeVerified.Length -eq 0) { throw 'Multi-security scope failed to save' }
    $scopeVerified = [IO.Path]::GetFullPath($scopeVerified)
    if (-not $scopeVerified.StartsWith($integrationWork + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Multi-security scope outside the isolated folder'
    }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $scopeBase -Algorithm SHA256).Hash -ne $scopeBaseHash) { throw 'Multi-security save changed its source' }
    $stage = 'verify, switch and reopen both security scopes'
    $scopeHash = (Get-FileHash -LiteralPath $scopeVerified -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($scopeVerified, 0, $true)
    $excel.AutomationSecurity = 3
    $scopeReadback = "'" + $book.Name + "'!ModuleMMFTransfer.MMFTransferMultiScopeReadback"
    if ([string]$excel.Run($scopeReadback) -cne 'PASS') { throw 'Multi-security scope readback failed' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $scopeVerified -Algorithm SHA256).Hash -ne $scopeHash) { throw 'Multi-security validation changed the saved file' }
    Write-Output 'MULTIPLE_TRANSFER_SCOPES=PASS'
    $stage = 'ledger row edits: open writable synthetic copy'
    $rowWork = Join-Path $work 'mmf-excel-row-edits'
    $null = New-Item -ItemType Directory -Path $rowWork
    $rowCopy = Join-Path $rowWork 'smoke-next.xlsm'
    Copy-Item -LiteralPath $fullStaged -Destination $rowCopy
    $excel.EnableEvents = $true
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($rowCopy, 0, $false)
    $excel.AutomationSecurity = 3
    if ($book.ReadOnly) { throw 'Synthetic row edit copy unexpectedly read-only' }
    # Use the registered sheet names written by the synthetic import.
    $rowIndex = $null
    foreach ($sheet in $book.Worksheets) {
        if ([string]$sheet.Range('D5').Value2 -like 'S0001_*' -and [string]$sheet.Range('E5').Value2 -like 'S0001_*') {
            $rowIndex = $sheet
            break
        }
    }
    if ($null -eq $rowIndex) { throw 'Registered synthetic ledger index missing' }
    $ledger = $book.Worksheets.Item([string]$rowIndex.Range('D5').Value2)
    $specificLedger = $book.Worksheets.Item([string]$rowIndex.Range('E5').Value2)
    $ledgerName = $ledger.Name
    $ledger.Unprotect('1234')
    $stage = 'ledger row edits: middle and leading blank rows'
    [void]$ledger.Rows.Item(13).Insert(-4121) # xlShiftDown
    [void]$ledger.Rows.Item(12).Insert(-4121)
    $ledger.Calculate()
    if (-not $ledger.Range('K12').HasFormula -or [string]$ledger.Range('K12').Value2 -ne '' -or
        [string]$ledger.Range('K14').Value2 -ne '' -or $ledger.Range('T13').Value2 -ne 100 -or
        $ledger.Range('T15').Value2 -ne 200 -or $ledger.Range('V15').Value2 -ne 60000 -or
        $ledger.Range('R16').Value2 -ne 12000 -or $ledger.Range('V16').Value2 -ne 48000 -or
        $specificLedger.Range('T12').Value2 -ne 50 -or $specificLedger.Range('V12').Value2 -ne 18000) {
        throw 'Leading or middle blank row changed the verified balances'
    }
    $stage = 'ledger row edits: date order across a gap'
    $dateCell = $ledger.Range('A15')
    $originalDate = [double]$dateCell.Value2
    $earlierDate = [double]$ledger.Range('A13').Value2 - 1.0
    [void]$dateCell.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $dateCell, @($earlierDate))
    $ledger.Calculate()
    if ([string]$ledger.Range('K15').Value2 -eq 'OK' -or [string]$ledger.Range('V16').Value2 -ne '') {
        throw 'A backdated transaction crossed a blank row without blocking the balance'
    }
    [void]$dateCell.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $dateCell, @($originalDate))
    $stage = 'ledger row edits: invalid input followed by blank rows'
    $ledger.Range('B12').Value2 = 'synthetic-invalid-date'
    [void]$ledger.Rows.Item(13).Insert(-4121)
    $ledger.Calculate()
    if ([string]$ledger.Range('K12').Value2 -eq 'OK' -or [string]$ledger.Range('K13').Value2 -ne '' -or
        [string]$ledger.Range('K14').Value2 -eq 'OK' -or [string]$ledger.Range('V17').Value2 -ne '') {
        throw 'An invalid row crossed a blank row without blocking the balance'
    }
    $stage = 'ledger row edits: native deletion and recalculation'
    $ledger.Range('B12').ClearContents()
    [void]$ledger.Rows.Item(13).Delete(-4162) # xlShiftUp
    [void]$ledger.Rows.Item(12).Delete(-4162)
    $ledger.Calculate()
    if ($ledger.Range('T15').Value2 -ne 160 -or $ledger.Range('V15').Value2 -ne 48000 -or
        $ledger.Range('S15').Value2 -ne 12000) { throw 'Native deletion changed the verified balances' }
    $stage = 'ledger row edits: missing prior balance formula across a gap'
    $excel.EnableEvents = $false
    $balanceCell = $ledger.Range('V12')
    $balanceFormula = [string]$balanceCell.Formula
    $balanceCell.ClearContents()
    $ledger.Calculate()
    if ([string]$ledger.Range('V13').Value2 -ne '' -or [string]$ledger.Range('K14').Value2 -eq 'OK') {
        throw 'A missing prior balance formula was converted to a numeric zero'
    }
    $balanceCell.Formula = $balanceFormula
    $stage = 'ledger row edits: simulate older registered ledger and save'
    $oldFormula = ([string]$ledger.Range('K13').Formula).Replace(
        'IF(COUNT(T12:V12)<>3,', 'IF(K12<>"OK",').Replace(
        'A13<IF(COUNTA(A12:J12)=0,MAX($A$12:A12),A12)', 'A13<A12')
    if ($oldFormula -notlike '*IF(K12<>"OK",*') { throw 'Legacy formula fixture was not written' }
    $ledger.Range('K13').Formula = $oldFormula
    $book.Save()
    foreach ($comRef in @($dateCell, $balanceCell, $specificLedger, $rowIndex, $ledger)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($comRef)
    }
    $book.Close($false)
    $book = $null
    $stage = 'ledger row edits: hash the saved source before reopening'
    $rowCopyHash = (Get-FileHash -LiteralPath $rowCopy -Algorithm SHA256).Hash
    $stage = 'ledger row edits: reopen with normal registered-ledger repair'
    $excel.EnableEvents = $true
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($rowCopy, 0, $false)
    $excel.AutomationSecurity = 3
    $ledger = $book.Worksheets.Item($ledgerName)
    $ledger.Calculate()
    if ([string]$ledger.Range('K13').Formula -notlike '*IF(COUNT(T12:V12)<>3,*' -or
        [string]$ledger.Range('A13').Value2 -ne '' -or $ledger.Range('T14').Value2 -ne 200 -or
        $ledger.Range('V14').Value2 -ne 60000 -or $ledger.Range('V15').Value2 -ne 48000 -or
        $ledger.Range('S15').Value2 -ne 12000) { throw 'Normal reopen did not restore a legacy ledger with a gap' }
    Write-Output 'LEDGER_ROW_EDITS=PASS'
    $stage = 'ledger row edits: prepare protected append probe'
    $excel.EnableEvents = $false
    $yearMacro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticYearExportSelfTest"
    $stage = 'ledger row edits: reject a populated gap before any append'
    Write-Output 'LEDGER_GAP_REJECTION=START'
    $rejectGap = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaGappedLedgerRejectionTest"
    $gapCell = $ledger.Range('J13')
    $gapCase = 0
    foreach ($content in @('synthetic note', '=""')) {
        $gapCase++
        Write-Output ('LEDGER_GAP_CASE=' + $gapCase + ':BEGIN')
        $gapCell.Formula = $content
        $ledger.Calculate()
        Write-Output ('LEDGER_GAP_CASE=' + $gapCase + ':INVOKE')
        $caseResult = [string]$excel.Run($rejectGap)
        Write-Output ('LEDGER_GAP_CASE=' + $gapCase + ':RETURN')
        if ($caseResult -cne 'PASS' -or
            (Test-Path -LiteralPath (Join-Path $rowWork 'synthetic-2026-q1.xlsx'))) {
            throw 'A nonempty input row was skipped as an empty gap'
        }
        $gapCell.ClearContents()
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($gapCell)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ledger)
    $stage = 'ledger row edits: append the following year with a preserved gap'
    Write-Output 'LEDGER_GAP_REJECTION=PASS'
    Write-Output 'LEDGER_GAP_APPEND=BEGIN'
    $rowOutput = [IO.Path]::GetFullPath([string]$excel.Run($yearMacro))
    Write-Output 'LEDGER_GAP_APPEND=RETURN'
    if (-not $rowOutput.StartsWith($rowWork + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase) -or
        $rowOutput -eq $rowCopy -or -not (Test-Path -LiteralPath $rowOutput -PathType Leaf)) { throw 'Gapped append output is missing' }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $rowCopy -Algorithm SHA256).Hash -ne $rowCopyHash) { throw 'Gapped source copy hash changed' }
    $stage = 'ledger row edits: read and reconcile appended copy'
    Write-Output 'LEDGER_GAP_EXPORT=PASS'
    $rowOutputHash = (Get-FileHash -LiteralPath $rowOutput -Algorithm SHA256).Hash
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($rowOutput, 0, $true)
    $excel.AutomationSecurity = 3
    $ledger = $book.Worksheets.Item($ledgerName)
    $ledger.Calculate()
    if ($excel.WorksheetFunction.CountA($ledger.Range('A13:J13')) -ne 0 -or $ledger.Range('V14').Value2 -ne 60000 -or
        $ledger.Range('V15').Value2 -ne 48000 -or $ledger.Range('R16').Value2 -ne 6000 -or
        $ledger.Range('S16').Value2 -ne 4000 -or $ledger.Range('T16').Value2 -ne 140 -or
        $ledger.Range('V16').Value2 -ne 42000) { throw 'Next-year append changed the gap, basis or gain' }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ledger)
    $stage = 'ledger row edits: reimport the same source after gapped append'
    $rowReimport = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticYearReimportSelfTest"
    if (-not $book.ReadOnly -or [string]$excel.Run($rowReimport, [int]5) -cne 'PASS') {
        throw 'Same-source reimport did not preserve the gapped ledger'
    }
    $book.Close($false)
    $book = $null
    if ((Get-FileHash -LiteralPath $rowOutput -Algorithm SHA256).Hash -ne $rowOutputHash -or
        (Get-FileHash -LiteralPath $fullStaged -Algorithm SHA256).Hash -ne $stageHash) { throw 'Staged file hash changed' }
    Write-Output 'LEDGER_GAPPED_APPEND=PASS'
    $mixedBase = $fullStaged
    $mixedBaseHash = $stageHash
    # Preserve each staging file; only a separate, named synthetic working copy is writable.
    foreach ($step in @(@{ Name = 'next'; Count = 5 }, @{ Name = 'current'; Count = 6 })) {
        Write-Output ('DELTA_YEAR_' + $step.Name.ToUpperInvariant() + '=START')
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
        Write-Output ('DELTA_MIXED_' + $step.Name.ToUpperInvariant() + '=START')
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

    # Scoped full-history chain: parsed-shape fixture, actual copy, reopen, second copy.
    # The original staging files remain byte-identical on disk.
    $scopedInput = Join-Path $work 'smoke-scoped-base.xlsm'
    if (Test-Path -LiteralPath $scopedInput) { throw 'Scoped base already exists' }
    Copy-Item -LiteralPath $mixedBase -Destination $scopedInput
    $scopedBaseHash = (Get-FileHash -LiteralPath $scopedInput -Algorithm SHA256).Hash
    foreach ($stepNo in @(1, 2)) {
        Write-Output ('DELTA_SCOPED_' + $stepNo + '=START')
        $stage = 'synthetic scoped export ' + $stepNo
        $scopedInputHash = (Get-FileHash -LiteralPath $scopedInput -Algorithm SHA256).Hash
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($scopedInput, 0, $false)
        $excel.AutomationSecurity = 3
        if ($book.ReadOnly) { throw 'Scoped working copy unexpectedly read-only' }
        $macro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticScopedExportSelfTest"
        $result = [string]$excel.Run($macro, [int]$stepNo)
        if ($result -cmatch '^FAIL_[a-z]+_-?[0-9]+$') {
            $stage = 'scoped ' + $result
            throw 'Scoped export regression failed'
        }
        if ([string]::IsNullOrWhiteSpace($result) -or $result.StartsWith('FAIL_')) { throw 'Invalid scoped export result' }
        $scopedOutput = [IO.Path]::GetFullPath($result)
        if (-not $scopedOutput.StartsWith($work + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Scoped output outside isolated directory' }
        if ($scopedOutput -eq $scopedInput -or -not (Test-Path -LiteralPath $scopedOutput -PathType Leaf)) { throw 'Scoped output missing' }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $scopedInput -Algorithm SHA256).Hash -ne $scopedInputHash) { throw 'Scoped input hash changed' }
        $scopedOutputHash = (Get-FileHash -LiteralPath $scopedOutput -Algorithm SHA256).Hash
        $stage = 'synthetic scoped read-only verification ' + $stepNo
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($scopedOutput, 0, $true)
        $excel.AutomationSecurity = 3
        if (-not $book.ReadOnly) { throw 'Scoped staged copy must be read-only' }
        $macro = "'" + $book.Name + "'!ModuleMMFSecurities.MMFDeltaSyntheticScopedReadSelfTest"
        $result = [string]$excel.Run($macro, [int]$stepNo)
        if ($result -cne 'PASS') {
            if ($result -cmatch '^FAIL_-?[0-9]+$') { $stage += ': ' + $result }
            throw 'Scoped read-only verification failed'
        }
        $book.Close($false)
        $book = $null
        if ((Get-FileHash -LiteralPath $scopedOutput -Algorithm SHA256).Hash -ne $scopedOutputHash) { throw 'Scoped output hash changed' }
        $scopedInput = $scopedOutput
        Write-Output ('DELTA_SCOPED_' + $stepNo + '=PASS')
    }
    if ((Get-FileHash -LiteralPath (Join-Path $work 'smoke-scoped-base.xlsm') -Algorithm SHA256).Hash -ne $scopedBaseHash) { throw 'Scoped original base hash changed' }
    if ((Get-FileHash -LiteralPath $mixedBase -Algorithm SHA256).Hash -ne $mixedBaseHash) { throw 'Mixed base file hash changed after scoped chain' }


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
