param(
    [Parameter(Mandatory=$true)][string]$PptxPath,
    [Parameter(Mandatory=$true)][string]$PdfPath
)
$ErrorActionPreference = 'Stop'
$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    # ReadOnly = -1 (msoTrue), Untitled = 0 (msoFalse), WithWindow = 0 (hidden)
    $pres = $ppt.Presentations.Open($PptxPath, -1, 0, 0)
    # ppSaveAsPDF = 32
    $pres.SaveAs($PdfPath, 32)
    Write-Output "Exported PDF: $PdfPath (Slides: $($pres.Slides.Count))"
} finally {
    if ($pres) { try { $pres.Close() } catch {} }
    if ($ppt) { try { if ($ppt.Presentations.Count -eq 0) { $ppt.Quit() } } catch {} }
}
