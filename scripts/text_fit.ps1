param(
    [Parameter(Mandatory=$true)][string]$Source,
    [Parameter(Mandatory=$true)][string]$Report
)
$ErrorActionPreference = 'Stop'
$app = $null
$deck = $null
$opened = $false
$issues = [System.Collections.Generic.List[object]]::new()
function Test-TextShape($shape, $slideIndex, $cellName) {
    if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame2.HasText -ne -1) { return }
    $tf = $shape.TextFrame2
    $available = $shape.Height - $tf.MarginTop - $tf.MarginBottom
    $bound = $tf.TextRange.BoundHeight
    if ($bound -gt $available + 2.0) {
        $script:issues.Add([pscustomobject]@{
            slide = $slideIndex; shape_id = $shape.Id; cell = $cellName
            text = $tf.TextRange.Text; bound_pt = [math]::Round($bound, 2)
            available_pt = [math]::Round($available, 2)
        })
    }
}
try {
    $app = New-Object -ComObject PowerPoint.Application
    $deck = $app.Presentations.Open((Resolve-Path -LiteralPath $Source).Path, -1, 0, 0)
    $opened = $true
    foreach ($slide in $deck.Slides) {
        foreach ($shape in $slide.Shapes) {
            if ($shape.HasTable -eq -1) {
                for ($r = 1; $r -le $shape.Table.Rows.Count; $r++) {
                    for ($c = 1; $c -le $shape.Table.Columns.Count; $c++) {
                        Test-TextShape $shape.Table.Cell($r, $c).Shape $slide.SlideIndex "$r,$c"
                    }
                }
            } else { Test-TextShape $shape $slide.SlideIndex '' }
        }
    }
    $result = [pscustomobject]@{ slides = $deck.Slides.Count; overflow_candidates = @($issues.ToArray()); passed = ($issues.Count -eq 0) }
    $path = [System.IO.Path]::GetFullPath($Report)
    [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
    [System.IO.File]::WriteAllText($path, ($result | ConvertTo-Json -Depth 6), [System.Text.UTF8Encoding]::new($false))
    "Slides: $($deck.Slides.Count); overflow candidates: $($issues.Count); report: $path"
} finally {
    if ($opened -and $null -ne $deck) {
        try { $deck.Close() } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
    }
    if ($null -ne $app) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
