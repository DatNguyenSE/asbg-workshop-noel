# Xuất từng slide trong file PowerPoint ra PNG để kiểm tra bố cục.
$root = Split-Path $PSScriptRoot -Parent
$file = Join-Path $root "slides\ASBG-Workshop-Giang-sinh.pptx"
$out = Join-Path $root "slides\_shots\pptx"
New-Item -ItemType Directory -Force $out | Out-Null

$app = New-Object -ComObject PowerPoint.Application
try {
  $deck = $app.Presentations.Open($file, $true, $false, $false)
  foreach ($s in $deck.Slides) {
    $s.Export((Join-Path $out ("slide-{0:D2}.png" -f $s.SlideIndex)), "PNG", 1920, 1080)
  }
  $deck.Close()
} finally {
  $app.Quit()
}
"exported to $out"
