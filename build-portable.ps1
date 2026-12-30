# Membuat paket ZIP portable Dikon: Node.js lengkap (node + npm) dan 9Router ikut di dalamnya.
# Pemakaian:  powershell -ExecutionPolicy Bypass -File .\build-portable.ps1 [-Out <file.zip>] [-Node <node.exe>] [-Tanpa9Router]
param(
  [string]$Out = (Join-Path ([Environment]::GetFolderPath("MyDocuments")) "Dikon-Portable.zip"),
  [string]$Node = (Get-Command node -ErrorAction Stop).Source,
  [switch]$Tanpa9Router
)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$stage = Join-Path ([IO.Path]::GetTempPath()) ("asel-build-" + [guid]::NewGuid().ToString("N"))
$pkg = Join-Path $stage "Dikon"

New-Item -ItemType Directory -Force -Path (Join-Path $pkg "app"), (Join-Path $pkg "runtime") | Out-Null

# Aplikasi (tanpa file uji dan tanpa sertifikat dari komputer ini).
Copy-Item (Join-Path $root "server.js"), (Join-Path $root "latar.js"), (Join-Path $root "lokal.js"), (Join-Path $root "agenda.js"), (Join-Path $root "laporan.js"), (Join-Path $root "agen.js"), (Join-Path $root "mcp.js"), (Join-Path $root "aktif.js"), (Join-Path $root "cadangan.js"), (Join-Path $root "update.js"), (Join-Path $root "terap-update.js"), (Join-Path $root "version.json"), (Join-Path $root "kunci-publik.pem"), (Join-Path $root "manifest.xml") -Destination (Join-Path $pkg "app")
Copy-Item (Join-Path $root "public"), (Join-Path $root "skills") -Destination (Join-Path $pkg "app") -Recurse
Get-ChildItem (Join-Path $pkg "app\public") -Recurse -File | Where-Object { $_.Name -like "_*" } | Remove-Item

# Runtime Node.js + lisensinya.
Copy-Item $Node -Destination (Join-Path $pkg "runtime\node.exe")
$lic = Join-Path (Split-Path $Node) "LICENSE"
if (Test-Path $lic) { Copy-Item $lic -Destination (Join-Path $pkg "runtime\LICENSE-nodejs.txt") }

# npm (supaya perintah npm/npx bisa dipakai) dan 9Router, disalin dari instalasi Node.js di komputer ini.
# Data dan akun 9Router (di %APPDATA%\9router) TIDAK ikut; cache halaman juga dibuang.
$nodeDir = Split-Path $Node
$rt = Join-Path $pkg "runtime"
foreach ($f in @("npm.cmd", "npx.cmd")) { if (Test-Path (Join-Path $nodeDir $f)) { Copy-Item (Join-Path $nodeDir $f) $rt } }
robocopy (Join-Path $nodeDir "node_modules\npm") (Join-Path $rt "node_modules\npm") /E /NFL /NDL /NJH /NJS /NP | Out-Null
if ($LASTEXITCODE -ge 8) { throw "Gagal menyalin npm." }
if (-not $Tanpa9Router) {
  $src9 = Join-Path $nodeDir "node_modules\9router"
  if (-not (Test-Path (Join-Path $src9 "cli.js"))) { throw "9Router tidak ditemukan di $src9. Pasang dulu: npm i -g 9router" }
  robocopy $src9 (Join-Path $rt "node_modules\9router") /E /XD route-cache /NFL /NDL /NJH /NJS /NP | Out-Null
  if ($LASTEXITCODE -ge 8) { throw "Gagal menyalin 9Router." }
  Copy-Item (Join-Path $nodeDir "9router.cmd") $rt
  # Driver database 9Router (sql.js + better-sqlite3) supaya tidak perlu diunduh di komputer tujuan.
  # Hanya pustaka; folder mitm (sertifikat) dan data lain tidak ikut.
  $r9 = Join-Path $env:APPDATA "9router\runtime"
  if (Test-Path (Join-Path $r9 "node_modules\sql.js")) {
    $dst = Join-Path $rt "9router-runtime"
    robocopy (Join-Path $r9 "node_modules") (Join-Path $dst "node_modules") /E /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "Gagal menyalin runtime 9Router." }
    Copy-Item (Join-Path $r9 "package.json"), (Join-Path $r9 "package-lock.json") $dst -ErrorAction SilentlyContinue
  }
  $v = (Get-Content (Join-Path $src9 "package.json") -Raw | ConvertFrom-Json).version
  Write-Host "9Router $v ikut dikemas."
}

# Skrip pemasang.
Copy-Item (Join-Path $root "portable\*") -Destination $pkg
Copy-Item (Join-Path $root "layanan.ps1"), (Join-Path $root "pantau-excel.ps1"), (Join-Path $root "cetak-pdf.ps1"), (Join-Path $root "Nyalakan-Ulang.cmd"), (Join-Path $root "Matikan.cmd") -Destination $pkg

if (Test-Path $Out) { Remove-Item $Out -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($stage, $Out, [IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item $stage -Recurse -Force
$mb = [math]::Round((Get-Item $Out).Length / 1MB, 1)
Write-Host "Paket dibuat: $Out ($mb MB)"
