# End-to-end compatibility with pinned public VBAUpdater; synthetic blank template only.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$project = Get-Content -LiteralPath (Join-Path $root 'project.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$original = Join-Path (Join-Path $root $project.target.directory) $project.target.file
$originalHash = (Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash
$work = Join-Path ([IO.Path]::GetTempPath()) ('MMF_UPDATER_' + [guid]::NewGuid().ToString('N').Substring(0,12))
$null = New-Item -ItemType Directory -Path $work
$stage = 'prepare isolated test'
try {
    $testRoot = Join-Path $work 'test'
    $copyRoot = Join-Path $testRoot 'projects\MMF'
    $null = New-Item -ItemType Directory -Path $copyRoot -Force
    [ordered]@{schemaVersion='1.0';startedUtc=[DateTime]::UtcNow.ToString('o');deniedRoots=@($root)} | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $testRoot 'test-context.json') -Encoding UTF8
    Copy-Item -LiteralPath (Join-Path $root 'project.json') -Destination $copyRoot
    Copy-Item -LiteralPath (Join-Path $root $project.source.root) -Destination $copyRoot -Recurse
    $targetDir = Join-Path $copyRoot $project.target.directory
    $null = New-Item -ItemType Directory -Path $targetDir
    $target = Join-Path $targetDir $project.target.file
    Copy-Item -LiteralPath $original -Destination $target
    if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $originalHash) { throw 'Fixture copy mismatch' }
    $stage = 'download pinned public updater'
    $zip = Join-Path $work 'updater.zip'
    $url = 'https://github.com/tanaka456jp/VBAUpdater-Releases/releases/download/v4.18.8/VBAUpdater_Update_4.18.8.zip'
    Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $zip -TimeoutSec 90
    if ((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash -cne '3D58408BD1E361DBE77D966E05C308562794659B28D3273A6CE40940C9CDF42D') { throw 'Updater package hash mismatch' }
    Write-Output 'MMF_UPDATER_PACKAGE_HASH=PASS'
    $app = Join-Path $work 'updater'
    Expand-Archive -LiteralPath $zip -DestinationPath $app
    $launchers = @(Get-ChildItem -LiteralPath $app -Recurse -Filter 'vba.cmd' -File | Where-Object { Test-Path -LiteralPath (Join-Path $_.DirectoryName 'vba.ps1') -PathType Leaf })
    if ($launchers.Count -ne 1) { throw ('Unexpected updater launcher count: ' + $launchers.Count) }
    $cli = $launchers[0].FullName
    function Invoke-CheckedUpdater([string]$Command, [string[]]$Extra = @()) {
        $argsList = @($Command, '-ProjectRoot', $copyRoot, '-TestMode', '-TestRoot', $testRoot) + $Extra
        & $cli @argsList
        if ($LASTEXITCODE -ne 0) { throw ('Updater failed: ' + $Command + '; exit=' + $LASTEXITCODE) }
    }
    function Get-DiffResult {
        $items = @(Get-ChildItem -LiteralPath (Join-Path $testRoot 'logs') -Filter 'project_diff_*.json' -File | Sort-Object Name -Descending)
        if ($items.Count -eq 0) { throw 'Updater diff evidence missing' }
        return (Get-Content -LiteralPath $items[0].FullName -Raw -Encoding UTF8 | ConvertFrom-Json)
    }
    $stage = 'pre-update diff'
    Invoke-CheckedUpdater 'project-diff'
    $before = Get-DiffResult
    if ($before.target -ne $target -or $before.summary.components -ne $project.components.Count -or $before.summary.failed -ne 0 -or ($before.summary.changed + $before.summary.added) -lt 1) { throw 'Expected old template with real update differences' }
    $stage = 'update isolated fixture'
    Invoke-CheckedUpdater 'project-push'
    $stage = 'post-update diff'
    Invoke-CheckedUpdater 'project-diff'
    $after = Get-DiffResult
    if ($after.target -ne $target -or $after.timestamp -eq $before.timestamp -or $after.summary.components -ne $project.components.Count -or $after.summary.unchanged -ne $project.components.Count -or $after.summary.changed -ne 0 -or $after.summary.added -ne 0 -or $after.summary.failed -ne 0) { throw 'Updated component diff is not zero' }
    Write-Output 'MMF_UPDATER_ZERO_DIFF=PASS'
    $stage = 'verify original restore point'
    $points = @(Get-ChildItem -LiteralPath (Join-Path $testRoot 'backups\restore_points') -Recurse -Filter '*.json' -File | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 | ConvertFrom-Json } | Where-Object { $_.targetPath -eq $target -and $_.sha256 -eq $originalHash -and $_.operation -like 'project-push*' })
    if ($points.Count -lt 1) { throw 'Original restore point missing' }
    $point = $points | Sort-Object id | Select-Object -First 1
    if (-not ([IO.Path]::GetFullPath([string]$point.backupPath)).StartsWith($testRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Restore point outside test root' }
    if ((Get-FileHash -LiteralPath $point.backupPath -Algorithm SHA256).Hash -ne $originalHash) { throw 'Backup bytes mismatch' }
    Write-Output 'MMF_UPDATER_BACKUP_HASH=PASS'
    $stage = 'restore isolated fixture by explicit ID'
    Invoke-CheckedUpdater 'rollback' @('-RestorePoint',[string]$point.id,'-Apply')
    if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $originalHash) { throw 'Restored workbook bytes mismatch' }
    Write-Output 'MMF_UPDATER_ROLLBACK_HASH=PASS'
} catch {
    throw ('Updater acceptance failed at stage: ' + $stage + '; HRESULT: ' + $_.Exception.HResult)
} finally {
    try {
        if ((Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash -ne $originalHash) { throw 'Original template changed' }
    } finally {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
Write-Output 'MMF_UPDATER_ACCEPTANCE=PASS'
