param(
    [Parameter(Mandatory=$true)][string]$PptxPath
)
$ErrorActionPreference = 'Stop'
$pp = New-Object -ComObject PowerPoint.Application
$pres = $null
try {
    $pres = $pp.Presentations.Open($PptxPath, $true, $false, $false)
    Write-Output ("OPEN_OK SLIDES=" + $pres.Slides.Count)
    foreach ($s in $pres.Slides) {
        $seq = $s.TimeLine.MainSequence
        $cnt = $seq.Count
        $types = @{}
        $clicks = 0
        $autos = 0
        for ($i = 1; $i -le $cnt; $i++) {
            $eff = $seq.Item($i)
            $et = [string]$eff.EffectType
            if (-not $types.ContainsKey($et)) { $types[$et] = 0 }
            $types[$et]++
            $tt = $eff.Timing.TriggerType
            if ($tt -eq 1) { $clicks++ }
            elseif ($i -eq 1 -or $eff.Timing.TriggerDelayTime -gt 0) { $autos++ }
        }
        $typeStr = ($types.GetEnumerator() | ForEach-Object { "$($_.Key):$($_.Value)" }) -join ','
        Write-Output ("Slide {0,2}: effects={1,2} | clicks={2} | effectTypes=[{3}]" -f $s.SlideIndex, $cnt, $clicks, $typeStr)
    }
} finally {
    if ($pres) { try { $pres.Close() } catch {} }
    try { if ($pp.Presentations.Count -eq 0) { $pp.Quit() } } catch {}
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pp) | Out-Null
}
