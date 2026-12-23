param(
    [Parameter(Mandatory=$true)][string]$DocxPath,
    [string]$PdfPath = ""
)

$resolvedDocx = (Resolve-Path $DocxPath).Path
$word = $null
$doc = $null

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0 # wdAlertsNone
    $doc = $word.Documents.Open($resolvedDocx, $false, $false)
    Write-Output "Opened document. TablesOfContents: $($doc.TablesOfContents.Count), Fields: $($doc.Fields.Count)"

    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) {
        $toc.Update()
    }
    $doc.Fields.Update() | Out-Null
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) {
        $toc.UpdatePageNumbers()
    }
    $doc.Save()
    Write-Output "Updated TOC/Fields and saved: $resolvedDocx"

    if (-not [string]::IsNullOrWhiteSpace($PdfPath)) {
        $pdfDir = Split-Path -Parent $PdfPath
        if ($pdfDir -and -not (Test-Path $pdfDir)) {
            New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null
        }
        # wdExportFormatPDF = 17
        $doc.ExportAsFixedFormat($PdfPath, 17)
        Write-Output "Exported verification PDF: $PdfPath"
    }
} finally {
    if ($doc -ne $null) { $doc.Close($false) }
    if ($word -ne $null) { $word.Quit() }
}
