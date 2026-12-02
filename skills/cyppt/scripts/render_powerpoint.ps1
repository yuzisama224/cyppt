param([string]$Pptx, [string]$OutDir, [int]$Width = 1600, [string]$Only = "")
# Export slides to PNG through PowerPoint COM without touching presentations the user has open.
$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force $OutDir | Out-Null
$full = (Resolve-Path $Pptx).Path
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($full, $true, $false, $false)  # ReadOnly, Untitled=false, WithWindow=false
try {
  $sw = $pres.PageSetup.SlideWidth; $sh = $pres.PageSetup.SlideHeight
  $h = [int]($Width * $sh / $sw)
  if ($Only) { $sel = $Only.Split(",") | ForEach-Object { [int]$_ } } else { $sel = 1..$pres.Slides.Count }
  foreach ($i in $sel) {
    $p = Join-Path $OutDir ("s{0:D2}.png" -f $i)
    $pres.Slides.Item($i).Export($p, "PNG", $Width, $h)
  }
} finally {
  $pres.Close()
  if ($app.Presentations.Count -eq 0) { $app.Quit() }
}
