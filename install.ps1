# Pemasangan ArthamarAI (jalankan sekali, dari PowerShell biasa, bukan Administrator).
#   powershell -ExecutionPolicy Bypass -File .\install.ps1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$manifest = Join-Path $root "manifest.xml"
$addinId = "989c12b6-d456-4268-82e7-e67ee4a35e8c"

Write-Host ""
Write-Host "1/2  Memasang sertifikat HTTPS untuk localhost..." -ForegroundColor Cyan
Write-Host "     Windows akan menampilkan peringatan keamanan untuk memasang sertifikat."
Write-Host "     Pilih 'Yes' supaya Excel mempercayai https://localhost:3210."
npx --yes office-addin-dev-certs install
if ($LASTEXITCODE -ne 0) { throw "Gagal memasang sertifikat." }

Write-Host ""
Write-Host "2/2  Mendaftarkan add-in ke Excel (sideload)..." -ForegroundColor Cyan
reg.exe add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v $addinId /t REG_SZ /d "$manifest" /f | Out-Null
if ($LASTEXITCODE -ne 0) { throw "Gagal mendaftarkan manifest." }

Write-Host ""
Write-Host "Selesai." -ForegroundColor Green
Write-Host "Langkah berikutnya:"
Write-Host "  1. Jalankan start.cmd (biarkan jendelanya terbuka)."
Write-Host "  2. Tutup lalu buka lagi Excel."
Write-Host "  3. Di tab Home, klik tombol 'ArthamarAI'."
