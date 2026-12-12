# Build a candidate only from the versioned blank template and checked-out sources.
param([Parameter(Mandatory=$true)][string]$OutputDirectory)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
# VBE can normalize identifier capitalization. Preserve string literals,
# comments, bracket expressions and internal whitespace verbatim.
function Get-VbaComparableBody([string]$Body, [switch]$FoldIdentifiers) {
    $normalized = $Body.Replace("`r`n", "`n").Replace("`r", "`n")
    $lines = @($normalized.Split([char]10) | ForEach-Object { $_.TrimEnd([char[]]@(' ', "`t")) })
    $first = 0
    $last = $lines.Count - 1
    while ($first -le $last -and $lines[$first] -ceq '') { $first++ }
    while ($last -ge $first -and $lines[$last] -ceq '') { $last-- }
    if ($last -lt $first) { return '' }
    $result = New-Object System.Collections.Generic.List[string]
    for ($i = $first; $i -le $last; $i++) {
        $line = $lines[$i]
        if (-not $FoldIdentifiers) { $result.Add($line); continue }
        $out = New-Object System.Text.StringBuilder
        $quoted = $false
        $bracketed = $false
        for ($j = 0; $j -lt $line.Length; $j++) {
            $ch = $line[$j]
            if (-not $quoted -and -not $bracketed -and $ch -eq [char]39) {
                $null = $out.Append($line.Substring($j))
                break
            }
            if ($ch -eq [char]34 -and -not $bracketed) {
                $quoted = -not $quoted
            } elseif (-not $quoted -and $ch -eq '[') {
                $bracketed = $true
            } elseif (-not $quoted -and $ch -eq ']') {
                $bracketed = $false
            } elseif (-not $quoted -and -not $bracketed -and [int]$ch -ge 65 -and [int]$ch -le 90) {
                $ch = [char]([int]$ch + 32)
            }
            $null = $out.Append($ch)
        }
        $result.Add($out.ToString())
    }
    return [string]::Join("`n", $result.ToArray())
}
function Assert-VbaSourceMatch([string]$Actual, [string]$Expected, [string]$Name) {
    $a = Get-VbaComparableBody $Actual
    $b = Get-VbaComparableBody $Expected
    if ([string]::Equals($a, $b, [StringComparison]::Ordinal)) { return }
    $af = Get-VbaComparableBody $Actual -FoldIdentifiers
    $bf = Get-VbaComparableBody $Expected -FoldIdentifiers
    if ([string]::Equals($af, $bf, [StringComparison]::Ordinal)) {
        Write-Output ('VBA_IDENTIFIER_CASE_NORMALIZED=' + $Name)
        return
    }
    $al = $af.Split([char]10)
    $bl = $bf.Split([char]10)
    $line = 0
    while ($line -lt [Math]::Min($al.Length, $bl.Length) -and [string]::Equals($al[$line], $bl[$line], [StringComparison]::Ordinal)) { $line++ }
    # Only component name and structural difference; never emit code lines.
    Write-Output ('VBA_BODY_MISMATCH=' + $Name + '; LINE=' + ($line + 1) + '; ACTUAL_LINES=' + $al.Length + '; EXPECTED_LINES=' + $bl.Length)
    if ($line -lt $al.Length -and $line -lt $bl.Length) {
        $col = 0
        while ($col -lt [Math]::Min($al[$line].Length, $bl[$line].Length) -and $al[$line][$col] -ceq $bl[$line][$col]) { $col++ }
        $ac = 'END'
        $bc = 'END'
        if ($col -lt $al[$line].Length) { $ac = ('U+{0:X4}' -f [int]$al[$line][$col]) }
        if ($col -lt $bl[$line].Length) { $bc = ('U+{0:X4}' -f [int]$bl[$line][$col]) }
        Write-Output ('VBA_FIRST_CHAR_DIFF=' + $Name + '; COLUMN=' + ($col + 1) + '; ACTUAL=' + $ac + '; EXPECTED=' + $bc)
    }
    throw 'VBA source body mismatch'
}
function Get-ComponentBody($Component) {
    $module = $Component.CodeModule
    if ($module.CountOfLines -eq 0) { return '' }
    return [string]$module.Lines(1, $module.CountOfLines)
}
# Exercise the comparison itself before touching a workbook.
Assert-VbaSourceMatch 'Dim FOO As Long' 'dim foo as long' 'synthetic-case'
Assert-VbaSourceMatch "`r`nDim foo As Long  `r`n" 'Dim foo As Long' 'synthetic-edges'
foreach ($pair in @(@('x = "ABC"', 'x = "abc"'), @('x = 1', 'x = 2'), @('x = [ABC]', 'x = [abc]'), @('x = 1 ''ABC', 'x = 1 ''abc'))) {
    $a = Get-VbaComparableBody $pair[0] -FoldIdentifiers
    $b = Get-VbaComparableBody $pair[1] -FoldIdentifiers
    if ([string]::Equals($a, $b, [StringComparison]::Ordinal)) { throw 'VBA comparison self-test accepted a changed literal or expression' }
}
Write-Output 'MMF_CANDIDATE_COMPARE_SELFTEST=PASS'
$root = Split-Path -Parent $PSScriptRoot
$destination = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $destination) { throw 'Candidate destination already exists' }
$revision = [string](& git -C $root rev-parse HEAD)
if ($LASTEXITCODE -ne 0 -or $revision -cnotmatch '^[0-9a-f]{40}$') { throw 'Cannot identify source revision' }
if ($env:GITHUB_ACTIONS -eq 'true' -and $revision -cne $env:GITHUB_SHA) { throw 'Candidate revision differs from workflow SHA' }
$changes = @(& git -C $root status --porcelain --untracked-files=no)
if ($LASTEXITCODE -ne 0 -or $changes.Count -ne 0) { throw 'Candidate source must be a clean checkout' }
$project = Get-Content -LiteralPath (Join-Path $root 'project.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$template = Join-Path (Join-Path $root $project.target.directory) $project.target.file
if (-not (Test-Path -LiteralPath $template -PathType Leaf)) { throw 'Versioned template missing' }
$hash = (Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash
$work = Join-Path ([IO.Path]::GetTempPath()) ('mmf-excel-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $work
$copy = Join-Path $work 'smoke.xlsm'
$excel = $null
$book = $null
$expected = @{}
$compiled = @{}
$verified = $false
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
        $expected[$entry.name] = @{ Type = $expectedType; Body = $body.TrimEnd() }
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
    foreach ($entry in $project.components) {
        $stage = 'compare compiled source ' + $entry.name
        $component = $book.VBProject.VBComponents.Item($entry.name)
        if ([int]$component.Type -ne $expected[$entry.name].Type) { throw 'Compiled component type mismatch' }
        $actual = Get-ComponentBody $component
        Assert-VbaSourceMatch $actual $expected[$entry.name].Body $entry.name
        $compiled[$entry.name] = Get-VbaComparableBody $actual
    }
    Write-Output 'MMF_CANDIDATE_SOURCE_MATCH=PASS'
    $stage = 'verify unpopulated template'
    foreach ($sheet in $book.Worksheets) {
        $name = [string]$sheet.Name
        if ($name -match '^S[0-9]{4}_' -or $name -in @('取込確認','期首残高確認')) { throw 'Candidate must not contain imported securities' }
        if ($name -eq '銘柄一覧' -and [double]$excel.WorksheetFunction.CountA($sheet.Range('A5:I204')) -ne 0) { throw 'Candidate index is populated' }
    }
    $stage = 'save compiled candidate'
    $book.Save()
    $book.Close($false)
    $book = $null
    $stage = 'reopen candidate read-only with macros disabled'
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    $book = $excel.Workbooks.Open($copy, 0, $true)
    if (-not $book.ReadOnly -or -not $book.HasVBProject -or [int]$book.FileFormat -ne 52) { throw 'Unexpected reopened candidate format' }
    foreach ($entry in $project.components) {
        $stage = 'verify persisted component ' + $entry.name
        $component = $book.VBProject.VBComponents.Item($entry.name)
        $wanted = $expected[$entry.name]
        if ([int]$component.Type -ne $wanted.Type) { throw 'Persisted component type mismatch' }
        $actual = Get-ComponentBody $component
        Assert-VbaSourceMatch $actual $wanted.Body $entry.name
        # VBE may recase identifiers again when the project is loaded.
        # Compare with both checked-out source and the compiled snapshot;
        # the same literal-preserving comparison is mandatory for both.
        $stage = 'compare reopened with compiled snapshot ' + $entry.name
        Assert-VbaSourceMatch $actual $compiled[$entry.name] ($entry.name + ':save-reopen')
    }
    Write-Output 'MMF_CANDIDATE_COMPILED_SNAPSHOT_MATCH=PASS'
    # Reject any extra components not declared in project.json.
    if ([int]$book.VBProject.VBComponents.Count -ne $project.components.Count) { throw 'Unexpected component count' }
    $book.Close($false)
    $book = $null
    $verified = $true
} catch {
    throw ('Candidate build failed at stage: ' + $stage + '; HRESULT: ' + $_.Exception.HResult)
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    try {
        if ((Get-FileHash -LiteralPath $template -Algorithm SHA256).Hash -ne $hash) { throw 'Original template hash changed' }
        if ($verified) {
            $null = New-Item -ItemType Directory -Path $destination
            $candidate = Join-Path $destination $project.target.file
            Copy-Item -LiteralPath $copy -Destination $candidate
            $candidateHash = (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash
            if ($candidateHash -ne (Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash) { throw 'Candidate copy hash mismatch' }
            [ordered]@{ status = 'candidate-not-final'; commit = $revision; sha256 = $candidateHash; components = $project.components.Count; privateAcceptance = 'not-run'; updaterAcceptance = 'not-run' } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $destination 'candidate-manifest.json') -Encoding UTF8
        }
    } finally {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop
    }
}
if (-not $verified) { throw 'Candidate not verified' }
Write-Output 'MMF_CANDIDATE_PERSISTED_VBA=PASS'
