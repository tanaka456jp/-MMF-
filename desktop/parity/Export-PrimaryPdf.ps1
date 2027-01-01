# Run only on the isolated mmf-excel runner, on the generated synthetic workbook.
param([Parameter(Mandatory=$true)][string]$FixtureDirectory,[Parameter(Mandatory=$true)][ValidateSet('primary-detail','primary-summary')][string]$Format)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
$folder=(Resolve-Path -LiteralPath $FixtureDirectory).Path
$source=Join-Path $folder ($Format+'.xlsx')
$target=Join-Path $folder ($Format+'.pdf')
if (!(Test-Path -LiteralPath $source -PathType Leaf) -or (Test-Path -LiteralPath $target)) { throw 'Synthetic fixture missing or output already exists' }
$hash=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
$excel=$null
$book=$null
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false
    $excel.DisplayAlerts=$false
    $excel.EnableEvents=$false
    $excel.AskToUpdateLinks=$false
    $excel.AutomationSecurity=3
    $book=$excel.Workbooks.Open($source,0,$true)
    if (!$book.ReadOnly -or $book.Worksheets.Count -lt 1 -or $book.Worksheets.Count -gt 500) { throw 'Synthetic workbook shape invalid' }
    $orientation=if ($Format -eq 'primary-summary') { 2 } else { 1 }
    foreach ($sheet in $book.Worksheets) {
        if (-not ([string]$sheet.Range('A2').Value2).Contains('SYNPRIMARY / 2024-01-01')) { throw 'Synthetic marker missing' }
        if ($sheet.PageSetup.PaperSize -ne 9 -or $sheet.PageSetup.Orientation -ne $orientation) { throw 'A4 primary orientation invalid' }
    }
    $book.ExportAsFixedFormat(0,$target,0,$true,$false)
    if (!(Test-Path -LiteralPath $target -PathType Leaf) -or (Get-Item -LiteralPath $target).Length -lt 1000) { throw 'PDF output missing' }
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null=[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    if ((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash -ne $hash) { throw 'Synthetic input changed' }
}
Write-Output 'MMF_PRIMARY_PDF_EXPORT=PASS'
