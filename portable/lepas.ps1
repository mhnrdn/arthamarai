# Melepas ArthamarAI (paket portable). Dijalankan lewat Lepas.cmd di folder pemasangan.
$ErrorActionPreference = "Continue"
$AddinId = "989c12b6-d456-4268-82e7-e67ee4a35e8c"
$Target = $PSScriptRoot
$app = Join-Path $Target "app"

Write-Host "=== Melepas ArthamarAI ===" -ForegroundColor Green

# Hentikan server dari folder ini saja.
Get-CimInstance Win32_Process -Filter "Name='node.exe'" -ErrorAction SilentlyContinue |
  Where-Object { $_.ExecutablePath -and $_.ExecutablePath.StartsWith($Target, [StringComparison]::OrdinalIgnoreCase) } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Write-Host "- Server dihentikan."

$key = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
Remove-ItemProperty -Path $key -Name $AddinId -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{6B1E3F2A-7C4D-4E5F-9A8B-1C2D3E4F5A6B}" -Recurse -ErrorAction SilentlyContinue
if (Get-SmbShare -Name "ArthamarAICatalog" -ErrorAction SilentlyContinue) {
  Write-Host "- Menghapus folder bersama katalog. Windows akan meminta izin administrator; pilih YES." -ForegroundColor Yellow
  $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes("Remove-SmbShare -Name 'ArthamarAICatalog' -Force"))
  try { Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -EncodedCommand $enc" -Verb RunAs -Wait -WindowStyle Hidden } catch { }
}
Write-Host "- Add-in dilepas dari Excel."

Remove-Item (Join-Path ([Environment]::GetFolderPath("Startup")) "ArthamarAI (server).lnk") -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath("Startup")) "9Router (ArthamarAI).lnk") -ErrorAction SilentlyContinue
Write-Host "- Autostart ArthamarAI dan 9Router dihapus."

$rt = Join-Path $Target "runtime"
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
if ($userPath) {
  $parts = $userPath.Split(";") | Where-Object { $_ -and ($_.TrimEnd("\") -ne $rt) }
  [Environment]::SetEnvironmentVariable("Path", ($parts -join ";"), "User")
}
Write-Host "- Perintah 9router/node/npm dari paket dihapus dari PATH."
Write-Host "  (Data dan akun 9Router di %APPDATA%\9router tidak dihapus.)"

$thumbFile = Join-Path $app "ca-thumbprint.txt"
if (Test-Path $thumbFile) {
  $t = (Get-Content $thumbFile -Raw).Trim()
  if (Test-Path "Cert:\CurrentUser\Root\$t") {
    Write-Host "- Menghapus sertifikat. Windows mungkin bertanya; pilih YES." -ForegroundColor Yellow
    $store = New-Object System.Security.Cryptography.X509Certificates.X509Store ("Root", "CurrentUser")
    $store.Open("ReadWrite")
    $c = $store.Certificates | Where-Object { $_.Thumbprint -eq $t }
    if ($c) { try { $store.Remove($c) } catch {} }
    $store.Close()
  }
  Write-Host "- Sertifikat dihapus."
}

Write-Host ""
Write-Host "Folder $Target akan dihapus setelah jendela ini ditutup."
Start-Process -FilePath "$env:ComSpec" -ArgumentList "/c timeout /t 3 /nobreak >nul & rmdir /s /q `"$Target`"" -WindowStyle Hidden
Write-Host "Selesai. Tutup lalu buka lagi Excel." -ForegroundColor Green
