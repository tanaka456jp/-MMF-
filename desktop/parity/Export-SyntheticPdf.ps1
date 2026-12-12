# Run only on the isolated mmf-excel runner, on the generated synthetic workbook.
param([Parameter(Mandatory=$true)][string]$FixtureDirectory)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
$folder=(Resolve-Path -LiteralPath $FixtureDirectory).Path
$source=Join-Path $folder 'synthetic-print.xlsx'
$target=Join-Path $folder 'synthetic-print.pdf'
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
    if (!$book.ReadOnly -or $book.Worksheets.Count -ne 6) { throw 'Synthetic workbook shape invalid' }
    foreach ($sheet in $book.Worksheets) {
        if (![string]::Equals([string]$sheet.Range('A2').Value2,'顧客：SYNPRINT / 2025-01-06 ～ 2025-01-09',[StringComparison]::Ordinal)) { throw 'Synthetic marker missing' }
        if ($sheet.PageSetup.PaperSize -ne 9 -or $sheet.PageSetup.Orientation -ne 1) { throw 'A4 portrait settings invalid' }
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
Write-Output 'MMF_EXCEL_PDF_EXPORT=PASS'
