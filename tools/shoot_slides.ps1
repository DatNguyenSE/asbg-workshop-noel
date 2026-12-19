# Chụp ảnh từng slide bằng trình duyệt headless để kiểm tra bố cục.
param([int]$From = 1, [int]$To = 25)

$browsers = @(
  "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
  "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
  "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
  "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
)
$exe = $browsers | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $exe) { throw "Không tìm thấy Chrome hoặc Edge" }

$root = Split-Path $PSScriptRoot -Parent
$html = (Join-Path $root "slides\index.html") -replace '\\', '/'
$out = Join-Path $root "slides\_shots"
New-Item -ItemType Directory -Force $out | Out-Null

foreach ($n in $From..$To) {
  $png = Join-Path $out ("slide-{0:D2}.png" -f $n)
  & $exe --headless=new --disable-gpu --hide-scrollbars --force-prefers-reduced-motion `
    --window-size=1920,1080 --virtual-time-budget=3000 "--screenshot=$png" "file:///$html#$n" 2>$null | Out-Null
  Write-Output "slide $n -> $png"
}
