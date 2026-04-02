param(
  [Parameter(Mandatory = $true)]
  [string]$InputPath,

  [Parameter(Mandatory = $true)]
  [string]$OutputDir,

  [int]$Width = 1600,
  [int]$Height = 900
)

$resolvedInput = (Resolve-Path $InputPath).Path
if (-not (Test-Path $resolvedInput)) {
  throw "Input file not found: $InputPath"
}

if (-not (Test-Path $OutputDir)) {
  New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
}

$resolvedOutputDir = (Resolve-Path $OutputDir).Path
Get-ChildItem -Path $resolvedOutputDir -Filter "slide-*.png" -ErrorAction SilentlyContinue | Remove-Item -Force

$powerPoint = $null
$presentation = $null

try {
  $powerPoint = New-Object -ComObject PowerPoint.Application
  $presentation = $powerPoint.Presentations.Open($resolvedInput, $true, $false, $false)

  foreach ($slide in $presentation.Slides) {
    $index = "{0:d2}" -f $slide.SlideIndex
    $outputPath = Join-Path $resolvedOutputDir "slide-$index.png"
    $slide.Export($outputPath, "PNG", $Width, $Height)
  }
}
finally {
  if ($presentation -ne $null) {
    $presentation.Close()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation)
  }
  if ($powerPoint -ne $null) {
    $powerPoint.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerPoint)
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
