# Menyalakan server ArthamarAI otomatis (di latar belakang, tanpa jendela) setiap masuk ke Windows.
# Pasang:  powershell -ExecutionPolicy Bypass -File .\autostart.ps1
# Hapus :  powershell -ExecutionPolicy Bypass -File .\autostart.ps1 -Hapus
param([switch]$Hapus)
$ErrorActionPreference = "Stop"
$lnkPath = Join-Path ([Environment]::GetFolderPath("Startup")) "ArthamarAI (server).lnk"

if ($Hapus) {
  Remove-Item $lnkPath -ErrorAction SilentlyContinue
  Write-Host "Autostart ArthamarAI dihapus."
  return
}

$node = (Get-Command node.exe -ErrorAction Stop).Source
$latar = Join-Path $PSScriptRoot "latar.js"

# latar.js menyalakan server di latar belakang lalu selesai, jadi jendelanya langsung tertutup.
$lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($lnkPath)
$lnk.TargetPath = $node
$lnk.Arguments = "`"$latar`" server"
$lnk.WorkingDirectory = $PSScriptRoot
$lnk.Description = "Server lokal add-in Excel ArthamarAI"
$lnk.WindowStyle = 7  # diperkecil di taskbar
$lnk.Save()
Write-Host "Autostart dipasang: $lnkPath"
