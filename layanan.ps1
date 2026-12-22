# Mematikan atau menyalakan ulang server ArthamarAI (dan 9Router bawaan paket, kalau dipakai).
# Dijalankan lewat Nyalakan-Ulang.cmd atau Matikan.cmd.
param([switch]$Matikan)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$app = $root
if (Test-Path (Join-Path $root "app\server.js")) { $app = Join-Path $root "app" }
$serverJs = Join-Path $app "server.js"
$cli9 = Join-Path $root "runtime\node_modules\9router"

# Hentikan hanya proses milik folder ini.
Get-CimInstance Win32_Process -Filter "Name='node.exe' OR Name='powershell.exe'" |
  Where-Object { $_.ProcessId -ne $PID -and $_.CommandLine -and (
    ($_.Name -eq "node.exe" -and $_.CommandLine.IndexOf($serverJs, [StringComparison]::OrdinalIgnoreCase) -ge 0) -or
    ($_.CommandLine.IndexOf($cli9 + "\", [StringComparison]::OrdinalIgnoreCase) -ge 0)) } |
  Sort-Object CreationDate |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Write-Host "Server dimatikan."
if ($Matikan) {
  Write-Host "Server akan menyala lagi saat Anda login ke Windows, atau jalankan Nyalakan-Ulang.cmd."
  return
}
Start-Sleep -Seconds 1

$startup = [Environment]::GetFolderPath("Startup")
$uji = Join-Path $root "uji-startup"
if (Test-Path $uji) { $startup = $uji }
$lnk = Join-Path $startup "ArthamarAI (server).lnk"
$lnk9 = Join-Path $startup "9Router (ArthamarAI).lnk"
if (Test-Path $lnk) { Start-Process -FilePath $lnk }
else {
  $node = Join-Path $root "runtime\node.exe"
  if (-not (Test-Path $node)) { $node = (Get-Command node.exe).Source }
  Start-Process -FilePath $node -ArgumentList "`"$(Join-Path $app 'latar.js')`" server" -WindowStyle Hidden
}
if (Test-Path $lnk9) { Start-Process -FilePath $lnk9 }

$port = 3210
if ($env:PORT) { $port = [int]$env:PORT }
$ok = $false
for ($i = 0; $i -lt 30 -and -not $ok; $i++) {
  Start-Sleep -Milliseconds 500
  $ok = [bool](Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue)
}
if ($ok) { Write-Host "Server ArthamarAI sudah menyala. Di panel Excel, klik Retry." -ForegroundColor Green }
else {
  Write-Host "Server belum menyala. Catatannya:" -ForegroundColor Yellow
  Get-Content (Join-Path $root "log\server.log") -ErrorAction SilentlyContinue
}
