param(
    [string]$Deck = "deliverables\FashionLens_答辩.pptx",
    [string]$Video = "docs\assets\FashionLens_demo.mp4",
    [int]$SlideNumber = 8
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$deckPath = (Resolve-Path -LiteralPath (Join-Path $root $Deck)).Path
$videoPath = (Resolve-Path -LiteralPath (Join-Path $root $Video)).Path

$powerPoint = New-Object -ComObject PowerPoint.Application
try {
    $powerPoint.DisplayAlerts = 1
    $presentation = $powerPoint.Presentations.Open($deckPath, $false, $false, $false)
    $slide = $presentation.Slides.Item($SlideNumber)
    # Slide coordinates are points. The 720x405 px placeholder becomes 540x304 pt.
    $shape = $slide.Shapes.AddMediaObject2($videoPath, 0, -1, 48, 138, 540, 304)
    $shape.Name = "FashionLens real demo video"
    try {
        $shape.AnimationSettings.PlaySettings.PlayOnEntry = -1
        $shape.AnimationSettings.PlaySettings.LoopUntilStopped = 0
        $shape.AnimationSettings.PlaySettings.RewindMovie = -1
    }
    catch {
        Write-Warning "The video was embedded, but playback options could not be changed: $($_.Exception.Message)"
    }
    $presentation.Save()
    Write-Output "Embedded $videoPath on slide $SlideNumber as '$($shape.Name)'"
    $presentation.Close()
}
finally {
    $powerPoint.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($powerPoint) | Out-Null
}
