param(
    [Parameter(Mandatory=$true)][string]$Source,
    [Parameter(Mandatory=$true)][string]$Output,
    [int]$Width = 1600
)
$ErrorActionPreference = 'Stop'
$sourcePath = (Resolve-Path -LiteralPath $Source).Path
$outPath = [System.IO.Path]::GetFullPath($Output)
[System.IO.Directory]::CreateDirectory($outPath) | Out-Null
$app = $null
$deck = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    # Read-only, no window; never close other presentations or quit a user's app.
    $deck = $app.Presentations.Open($sourcePath, -1, 0, 0)
    $height = [int]($Width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
    foreach ($slide in $deck.Slides) {
        $dest = Join-Path $outPath ('slide-{0:D3}.png' -f $slide.SlideIndex)
        $slide.Export($dest, 'PNG', $Width, $height)
    }
    "Rendered $($deck.Slides.Count) slides to $outPath"
} finally {
    if ($null -ne $deck) { $deck.Close(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($deck) }
    if ($null -ne $app) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
