<#
Opens the FYDP report in Microsoft Word, updates all fields (caption numbers, page numbers),
the table of contents and the lists of figures and tables, and saves the document.
Optionally exports a PDF.

Run from the project folder after report/build_fydp_report.py:
    powershell -ExecutionPolicy Bypass -File report/update_fields.ps1
    powershell -ExecutionPolicy Bypass -File report/update_fields.ps1 -Pdf report/FYDP_Report.pdf
#>
param(
    [string]$Path = (Join-Path $PSScriptRoot 'FYDP_Report.docx'),
    [string]$Pdf = ''
)
$ErrorActionPreference = 'Stop'
$full = (Resolve-Path $Path).Path
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($full, $false, $false, $false)
    [void]$doc.Fields.Update()
    for ($i = 0; $i -lt 2; $i++) {
        foreach ($t in $doc.TablesOfContents) { [void]$t.Update() }
        foreach ($t in $doc.TablesOfFigures) { [void]$t.Update() }
        $doc.Repaginate()
    }
    $doc.Save()
    if ($Pdf) {
        $pdfFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Pdf)
        $doc.ExportAsFixedFormat($pdfFull, 17)
    }
    Write-Output ("Pages: " + $doc.ComputeStatistics(2))
    $doc.Close([ref]0)
}
finally {
    $word.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
