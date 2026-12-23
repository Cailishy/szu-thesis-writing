param(
    [Parameter(Mandatory=$true)][string]$UnzipDir,
    [Parameter(Mandatory=$true)][string]$OutDocx
)

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $UnzipDir)) {
    throw "Unzip directory not found: $UnzipDir"
}

$outDir = Split-Path -Parent $OutDocx
if ($outDir -and -not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
if (Test-Path $OutDocx) { Remove-Item -Force $OutDocx }

$zip = [System.IO.Compression.ZipFile]::Open($OutDocx, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    $baseUri = (Resolve-Path $UnzipDir).Path.TrimEnd('\') + '\'
    Get-ChildItem -Path $UnzipDir -Recurse -File | ForEach-Object {
        $rel = $_.FullName.Substring($baseUri.Length).Replace('\', '/')
        [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
            $zip,
            $_.FullName,
            $rel,
            [System.IO.Compression.CompressionLevel]::Optimal
        ) | Out-Null
    }
} finally {
    $zip.Dispose()
}

Write-Output "Packed: $OutDocx ($((Get-Item $OutDocx).Length) bytes)"
