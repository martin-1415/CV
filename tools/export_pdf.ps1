<#
.SYNOPSIS
  Export a Word CV (.docx) to PDF next to it, using the locally installed Microsoft Word.

.DESCRIPTION
  Opens the document read-only, saves it as PDF (same folder and name, .pdf) and closes it without saving.
  If Word was already running, it is left running with the user's documents untouched; otherwise the Word
  instance started by this script is closed. Prints the page count Word reports.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File tools/export_pdf.ps1 "companies/2026_x_y/CV.docx"
#>
param([Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Path)

$wdExportFormatPDF = 17
$wdExportOptimizeForPrint = 0
$wdStatisticPages = 2
$wdDoNotSaveChanges = 0

$wasRunning = [bool](Get-Process WINWORD -ErrorAction SilentlyContinue)
$word = New-Object -ComObject Word.Application
$word.DisplayAlerts = 0
try {
    foreach ($p in $Path) {
        $full = (Resolve-Path -LiteralPath $p -ErrorAction Stop).Path
        $pdf = [System.IO.Path]::ChangeExtension($full, '.pdf')
        # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles)
        $doc = $word.Documents.Open($full, $false, $true, $false)
        try {
            $pages = $doc.ComputeStatistics($wdStatisticPages)
            $doc.ExportAsFixedFormat($pdf, $wdExportFormatPDF, $false, $wdExportOptimizeForPrint)
            Write-Output ("{0} -> {1} ({2} pages)" -f (Split-Path $full -Leaf), (Split-Path $pdf -Leaf), $pages)
        }
        finally {
            $doc.Close($wdDoNotSaveChanges)
        }
    }
}
finally {
    if (-not $wasRunning -and $word.Documents.Count -eq 0) { $word.Quit() }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
