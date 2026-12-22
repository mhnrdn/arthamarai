# Melepas ArthamarAI dari Excel.
#   powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
$addinId = "989c12b6-d456-4268-82e7-e67ee4a35e8c"
reg.exe delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v $addinId /f | Out-Null
Remove-Item (Join-Path ([Environment]::GetFolderPath("Startup")) "ArthamarAI (server).lnk") -ErrorAction SilentlyContinue
Write-Host "Add-in dilepas dari Excel. Buka ulang Excel."
Write-Host "Untuk menghapus sertifikat localhost juga, jalankan:  npx office-addin-dev-certs uninstall"
