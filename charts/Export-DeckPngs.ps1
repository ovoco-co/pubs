<#
.SYNOPSIS
    Re-render the PNG of one-slide GFX decks at 300 dpi, white background, after a deck was edited outside
    PowerPoint (e.g. fix_bar_borders.py). Each PNG goes in the png folder beside the deck's ppt folder.

    usage: Export-DeckPngs.ps1 deck.pptx [deck.pptx ...]
#>
param([Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Decks)
$ErrorActionPreference = 'Stop'
$pp = New-Object -ComObject PowerPoint.Application
try {
    foreach ($d in $Decks) {
        $full = (Resolve-Path $d).Path
        $pngDir = Join-Path (Split-Path (Split-Path $full)) 'png'
        New-Item -ItemType Directory -Force $pngDir | Out-Null
        $p = $pp.Presentations.Open($full, $true, $false, $false)
        $w = $p.PageSetup.SlideWidth; $h = $p.PageSetup.SlideHeight
        $out = Join-Path $pngDir ([IO.Path]::GetFileNameWithoutExtension($full) + '.png')
        $p.Slides.Item(1).Export($out, 'PNG', [int]($w / 72 * 300), [int]($h / 72 * 300))
        $p.Close()
        Write-Host ("{0}  {1:N0} x {2:N0} pt" -f (Split-Path $out -Leaf), $w, $h)
    }
} finally {
    $pp.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null
}
