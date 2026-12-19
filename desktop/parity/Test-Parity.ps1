# Windows desktop Excel only. Run in an isolated, interactive test account.
# Uses the versioned template only; never accepts a client workbook path.
param([Parameter(Mandatory=$true)][string]$BaselineRoot,[Parameter(Mandatory=$true)][string]$ExpectedFile)
$FxOnly=$false
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath $BaselineRoot).Path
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

    $stage = 'inject synthetic comparison wrapper'
    $probe=$vb.VBComponents.Add(1)
    $probe.Name='ParityProbe'
    $probe.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ParityProbe.bas'),[Text.Encoding]::UTF8))
    $stage = 'VBE compile'
    $excel.VBE.ActiveVBProject=$vb
    $compile=$excel.VBE.CommandBars.FindControl(1,578)
    if ($null -eq $compile -or -not $compile.Enabled) { throw 'Compile command unavailable' }
    $compile.Execute()
    if ($compile.Enabled) { throw 'Compile did not complete' }
    $expected=@(Get-Content -LiteralPath $ExpectedFile -Encoding UTF8 | Where-Object { $_ -ne '' })
    if ($expected.Count -ne 20) { throw 'CSharp fixture row count invalid' }
    $actual=@()
    foreach ($id in @('shares','fund','general_mmf','nomura_shares','nomura_mmf','sbi_mmf')) {
        $stage='VBA case '+$id
        $actual+=@(([string]$excel.Run(("'" + $book.Name + "'!ParityProbe.ParityRows"),$id)) -split "`n")
    }
    $culture=[Globalization.CultureInfo]::InvariantCulture
    foreach ($line in $expected | Where-Object { $_.StartsWith('fx|') }) {
        $stage='Excel ROUND'
        $p=$line.Split('|')
        $amount=[double]::Parse($p[1],$culture); $rate=[double]::Parse($p[2],$culture)
        $rounded=$excel.WorksheetFunction.Round($amount*$rate,0)
        $actual+=('fx|'+$p[1]+'|'+$p[2]+'|'+$rounded.ToString($culture))
    }
    if ($actual.Count -ne $expected.Count) { throw 'VBA comparison count differs' }
    for ($i=0;$i -lt $actual.Count;$i++) {
        $stage='compare synthetic row '+($i+1)
        $left=$expected[$i].Split('|');$right=$actual[$i].Split('|')
        if ($left.Count -ne $right.Count -or $left[0] -cne $right[0]) { throw 'Shape mismatch' }
        for ($j=1;$j -lt $left.Count;$j++) {
            if ($left[$j] -eq '-' -or $right[$j] -eq '-') {
                if ($left[$j] -cne $right[$j]) { throw 'Missing value mismatch' }
            } elseif ([decimal]::Parse($left[$j],[Globalization.NumberStyles]::Float,$culture) -ne [decimal]::Parse($right[$j],[Globalization.NumberStyles]::Float,$culture)) {
                throw ('Value mismatch: '+$left[0]+' column '+$j)
            }
        }
        Write-Output ('PARITY_ROW_'+($i+1)+'=PASS')
    }
} catch {
    throw ('MMF VBA parity failed at stage: '+$stage+'; '+$_.Exception.Message)
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null=[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    if ((Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash -ne $hash) { throw 'Original template hash changed' }
}
Write-Output 'MMF_VBA_CSHARP_PARITY=PASS'
