# Pemasang Dikon (paket portable, tanpa perlu Node.js/npm terpasang).
# Dijalankan lewat Pasang.cmd. -Uji: hanya untuk pengujian (tanpa sertifikat tepercaya, registry, dan autostart).
param(
  [string]$Target = (Join-Path $env:LOCALAPPDATA "Programs\ArthamarAI"),
  [switch]$Uji
)
$ErrorActionPreference = "Stop"
$AddinId = "989c12b6-d456-4268-82e7-e67ee4a35e8c"
$Port = 3210
$src = $PSScriptRoot

function Langkah($t) { Write-Host ""; Write-Host $t -ForegroundColor Cyan }

if (-not (Test-Path (Join-Path $src "runtime\node.exe"))) {
  throw "File paket tidak lengkap. Ekstrak dulu seluruh isi ZIP ke sebuah folder, lalu jalankan Pasang.cmd dari folder itu."
}

Write-Host "=== Memasang Dikon ===" -ForegroundColor Green
Write-Host "Lokasi: $Target"

# 0. Bersihkan instalasi lama bernama TeaMNur (nama sebelumnya), kalau ada.
$old = Join-Path $env:LOCALAPPDATA "Programs\TeaMNur"
if (-not $Uji -and (Test-Path $old)) {
  Langkah "0/6  Membersihkan instalasi lama (TeaMNur)..."
  Get-CimInstance Win32_Process -Filter "Name='node.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.ExecutablePath -and $_.ExecutablePath.StartsWith($old, [StringComparison]::OrdinalIgnoreCase) } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
  $su = [Environment]::GetFolderPath("Startup")
  Remove-Item (Join-Path $su "TeaMNur (server).lnk"), (Join-Path $su "9Router (TeaMNur).lnk") -ErrorAction SilentlyContinue
  $up = [Environment]::GetEnvironmentVariable("Path", "User")
  if ($up) {
    $oldRt = Join-Path $old "runtime"
    [Environment]::SetEnvironmentVariable("Path", (($up.Split(";") | Where-Object { $_ -and ($_.TrimEnd("\") -ne $oldRt) }) -join ";"), "User")
  }
  $oldThumb = Join-Path $old "app\ca-thumbprint.txt"
  if (Test-Path $oldThumb) {
    $t = (Get-Content $oldThumb -Raw).Trim()
    if (Test-Path "Cert:\CurrentUser\Root\$t") {
      Write-Host "     Menghapus sertifikat lama. Jika Windows bertanya, pilih YES." -ForegroundColor Yellow
      $st = New-Object System.Security.Cryptography.X509Certificates.X509Store ("Root", "CurrentUser")
      $st.Open("ReadWrite")
      $c = $st.Certificates | Where-Object { $_.Thumbprint -eq $t }
      if ($c) { try { $st.Remove($c) } catch {} }
      $st.Close()
    }
  }
  Start-Sleep -Milliseconds 800
  Remove-Item $old -Recurse -Force -ErrorAction SilentlyContinue
  Write-Host "     Selesai. (Folder bersama lama 'TeaMNurCatalog' dihapus pada langkah 3.)"
}

# 1. Hentikan server versi lama (kalau ada) lalu salin file.
Langkah "1/6  Menyalin file..."
Get-CimInstance Win32_Process -Filter "Name='node.exe'" -ErrorAction SilentlyContinue |
  Where-Object { $_.ExecutablePath -and $_.ExecutablePath.StartsWith($Target, [StringComparison]::OrdinalIgnoreCase) } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Milliseconds 500
New-Item -ItemType Directory -Force -Path $Target | Out-Null
foreach ($d in @("app", "runtime")) {
  Copy-Item -Path (Join-Path $src $d) -Destination $Target -Recurse -Force
}
foreach ($f in @("lepas.ps1", "Lepas.cmd", "layanan.ps1", "pantau-excel.ps1", "cetak-pdf.ps1", "Nyalakan-Ulang.cmd", "Matikan.cmd", "BACA-SAYA.txt")) {
  Copy-Item -Path (Join-Path $src $f) -Destination $Target -Force
}
# Peluncur .vbs dari versi lama tidak dipakai lagi (kadang salah dideteksi antivirus).
Remove-Item (Join-Path $Target "jalankan.vbs"), (Join-Path $Target "jalankan-9router.vbs") -ErrorAction SilentlyContinue
Get-ChildItem -Path $Target -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
$app = Join-Path $Target "app"

# 2. Sertifikat HTTPS untuk localhost.
#    Dibuat CA kecil + sertifikat localhost. Kunci privat CA langsung dibuang setelah menandatangani,
#    jadi CA ini tidak bisa dipakai untuk menandatangani apa pun lagi.
Langkah "2/6  Menyiapkan sertifikat HTTPS untuk localhost..."
$pfx = Join-Path $app "cert.pfx"
$caThumbFile = Join-Path $app "ca-thumbprint.txt"
if ((Test-Path $pfx) -and (Test-Path $caThumbFile)) {
  Write-Host "     Sertifikat sudah ada, dipakai ulang."
} else {
  Add-Type -AssemblyName System.Security
  $X = "System.Security.Cryptography.X509Certificates"
  $now = [DateTimeOffset]::Now

  $caKey = [System.Security.Cryptography.RSA]::Create(2048)
  $caReq = New-Object "$X.CertificateRequest" ("CN=ArthamarAI Localhost CA ($env:COMPUTERNAME)", $caKey,
    [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
  $caReq.CertificateExtensions.Add((New-Object "$X.X509BasicConstraintsExtension" ($true, $true, 0, $true)))
  $caReq.CertificateExtensions.Add((New-Object "$X.X509KeyUsageExtension" (
    [System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]"KeyCertSign, CrlSign", $true)))
  $caReq.CertificateExtensions.Add((New-Object "$X.X509SubjectKeyIdentifierExtension" ($caReq.PublicKey, $false)))
  $ca = $caReq.CreateSelfSigned($now.AddDays(-1), $now.AddYears(10))

  $leafKey = [System.Security.Cryptography.RSA]::Create(2048)
  $req = New-Object "$X.CertificateRequest" ("CN=localhost", $leafKey,
    [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
  $san = New-Object "$X.SubjectAlternativeNameBuilder"
  $san.AddDnsName("localhost")
  $san.AddIpAddress([System.Net.IPAddress]::Loopback)
  $san.AddIpAddress([System.Net.IPAddress]::IPv6Loopback)
  $req.CertificateExtensions.Add($san.Build())
  $req.CertificateExtensions.Add((New-Object "$X.X509BasicConstraintsExtension" ($false, $false, 0, $true)))
  $req.CertificateExtensions.Add((New-Object "$X.X509KeyUsageExtension" (
    [System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]"DigitalSignature, KeyEncipherment", $true)))
  $eku = New-Object System.Security.Cryptography.OidCollection
  [void]$eku.Add((New-Object System.Security.Cryptography.Oid "1.3.6.1.5.5.7.3.1"))
  $req.CertificateExtensions.Add((New-Object "$X.X509EnhancedKeyUsageExtension" ($eku, $false)))
  $serial = New-Object byte[] 16
  [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($serial)
  $serial[0] = $serial[0] -band 0x7F
  $leaf = $req.Create($ca, $now.AddDays(-1), $now.AddYears(5), $serial)
  $leafWithKey = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::CopyWithPrivateKey($leaf, $leafKey)

  $chars = [char[]]"ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789"
  $rb = New-Object byte[] 32
  [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($rb)
  $pass = -join ($rb | ForEach-Object { $chars[$_ % $chars.Length] })

  $col = New-Object "$X.X509Certificate2Collection"
  [void]$col.Add($leafWithKey)
  [void]$col.Add((New-Object "$X.X509Certificate2" (, $ca.RawData)))  # hanya bagian publik CA
  [IO.File]::WriteAllBytes($pfx, $col.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $pass))
  [IO.File]::WriteAllText((Join-Path $app "cert-pass.txt"), $pass)
  [IO.File]::WriteAllBytes((Join-Path $app "ca.cer"), $ca.RawData)
  [IO.File]::WriteAllText($caThumbFile, $ca.Thumbprint)
  $caKey.Dispose()  # kunci privat CA dibuang, tidak pernah disimpan
  Write-Host "     Sertifikat dibuat."
}

if (-not $Uji) {
  $caThumb = (Get-Content $caThumbFile -Raw).Trim()
  if (-not (Test-Path "Cert:\CurrentUser\Root\$caThumb")) {
    Write-Host "     Windows akan menampilkan 'Security Warning'. Pilih YES supaya Excel mempercayai add-in ini." -ForegroundColor Yellow
    $caPub = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 (, [IO.File]::ReadAllBytes((Join-Path $app "ca.cer")))
    $store = New-Object System.Security.Cryptography.X509Certificates.X509Store ("Root", "CurrentUser")
    $store.Open("ReadWrite")
    try { $store.Add($caPub) } catch { throw "Sertifikat tidak dipasang (pilihan 'No' di peringatan Windows?). Jalankan Pasang.cmd lagi dan pilih Yes." }
    finally { $store.Close() }
    if (-not (Test-Path "Cert:\CurrentUser\Root\$caThumb")) { throw "Sertifikat tidak dipasang. Jalankan Pasang.cmd lagi dan pilih Yes." }
  }
  Write-Host "     Sertifikat tepercaya." -ForegroundColor Green
}

# 3. Daftarkan add-in ke Excel.
#    Lewat katalog Shared Folder, supaya tombolnya tetap ada setiap kali Excel dibuka.
#    (Jalur "Developer Add-ins" lewat registry sering harus diaktifkan ulang setiap membuka Excel.)
Langkah "3/6  Mendaftarkan add-in ke Excel..."
$catalog = Join-Path $Target "catalog"
New-Item -ItemType Directory -Force -Path $catalog | Out-Null
Copy-Item (Join-Path $app "manifest.xml") -Destination $catalog -Force
$ShareName = "ArthamarAICatalog"
$CatalogId = "{6B1E3F2A-7C4D-4E5F-9A8B-1C2D3E4F5A6B}"
$viaCatalog = $false
if (-not $Uji) {
  $share = Get-SmbShare -Name $ShareName -ErrorAction SilentlyContinue
  if (-not $share -or $share.Path -ne $catalog) {
    Write-Host "     Windows akan meminta izin administrator (UAC) untuk membuat folder bersama katalog. Pilih YES." -ForegroundColor Yellow
    $me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    $cmd = "Remove-SmbShare -Name 'TeaMNurCatalog' -Force -ErrorAction SilentlyContinue; " +
           "Remove-SmbShare -Name '$ShareName' -Force -ErrorAction SilentlyContinue; " +
           "New-SmbShare -Name '$ShareName' -Path '$catalog' -ReadAccess '$me' -Description 'Katalog add-in Excel Dikon' | Out-Null"
    $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($cmd))
    try {
      Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -EncodedCommand $enc" -Verb RunAs -Wait -WindowStyle Hidden
    } catch { }
    $share = Get-SmbShare -Name $ShareName -ErrorAction SilentlyContinue
  }
  $unc = "\\$env:COMPUTERNAME\$ShareName"
  if ($share -and (Test-Path (Join-Path $unc "manifest.xml"))) {
    $ck = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$CatalogId"
    New-Item -Path $ck -Force | Out-Null
    New-ItemProperty -Path $ck -Name "Id" -Value $CatalogId -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $ck -Name "Url" -Value $unc -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $ck -Name "Flags" -Value 1 -PropertyType DWord -Force | Out-Null
    # Hapus pendaftaran Developer lama agar tidak muncul dobel.
    Remove-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer" -Name $AddinId -ErrorAction SilentlyContinue
    $viaCatalog = $true
    Write-Host "     Terdaftar lewat katalog Shared Folder ($unc)."
  } else {
    $key = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
    New-Item -Path $key -Force | Out-Null
    New-ItemProperty -Path $key -Name $AddinId -Value (Join-Path $app "manifest.xml") -PropertyType String -Force | Out-Null
    Write-Host "     Folder bersama tidak dibuat, jadi add-in didaftarkan sebagai Developer Add-in." -ForegroundColor Yellow
    Write-Host "     (Tombolnya mungkin perlu diaktifkan dari menu Add-ins setiap membuka Excel. Jalankan Pasang.cmd lagi dan pilih Yes untuk memperbaikinya.)"
  }
} else { Write-Host "     (dilewati: mode uji)" }

# 4. Autostart: shortcut ke node.exe + latar.js, yang menyalakan program di latar belakang lalu selesai.
Langkah "4/6  Mengatur server agar menyala otomatis..."
$rt = Join-Path $Target "runtime"
$nodeExe = Join-Path $rt "node.exe"
$Port9 = 20128
$startup = [Environment]::GetFolderPath("Startup")
if ($Uji) {
  # Mode uji: port lain, data 9Router terpisah, shortcut di folder uji (bukan folder Startup Windows).
  $Port = 3212; $Port9 = 20199
  $startup = Join-Path $Target "uji-startup"
  New-Item -ItemType Directory -Force -Path $startup, (Join-Path $Target "uji-data") | Out-Null
  $env:APPDATA = Join-Path $Target "uji-data"
  $env:PORT = "$Port"
}

function Buat-Autostart($nama, $argumen, $folder, $keterangan) {
  $file = Join-Path $startup "$nama.lnk"
  Remove-Item $file -ErrorAction SilentlyContinue
  $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($file)
  $lnk.TargetPath = $nodeExe
  $lnk.Arguments = $argumen
  $lnk.WorkingDirectory = $folder
  $lnk.Description = $keterangan
  $lnk.WindowStyle = 7  # diperkecil di taskbar
  $lnk.Save()
  return $file
}

$latar = Join-Path $app "latar.js"
$lnkServer = Buat-Autostart "ArthamarAI (server)" "`"$latar`" server" $app "Server lokal add-in Excel Dikon"
Write-Host "     Server Dikon menyala otomatis setiap masuk ke Windows."

# 5. Jalankan server sekarang lewat shortcut yang sama, lalu periksa.
Langkah "5/6  Menjalankan server..."
$serverOk = $false
$busy = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
if ($busy) {
  $p = Get-Process -Id ($busy | Select-Object -First 1).OwningProcess -ErrorAction SilentlyContinue
  Write-Host "     Port $Port sudah dipakai program lain ($($p.ProcessName)). Tutup program itu, lalu jalankan Pasang.cmd lagi." -ForegroundColor Yellow
} else {
  Start-Process -FilePath $lnkServer
  for ($i = 0; $i -lt 30 -and -not $serverOk; $i++) {
    Start-Sleep -Milliseconds 500
    if ($Uji) { $serverOk = [bool](Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue) }
    else { try { $r = Invoke-WebRequest -Uri "https://localhost:$Port/health" -UseBasicParsing -TimeoutSec 3; $serverOk = $r.StatusCode -eq 200 } catch {} }
  }
  if ($serverOk) { Write-Host "     Server berjalan di https://localhost:$Port" -ForegroundColor Green }
  else { Write-Host "     Server belum menjawab. Lihat catatan di $Target\log\server.log" -ForegroundColor Yellow }
}

# 6. 9Router (ikut dalam paket): autostart, perintah di CMD, dan dashboard.
Langkah "6/6  Memasang 9Router..."
$cli9 = Join-Path $rt "node_modules\9router\cli.js"
$has9 = Test-Path $cli9
$nine = $false
if (-not $has9) {
  Write-Host "     (paket ini tidak membawa 9Router)"
} else {
  if (-not $Uji) {
    # Perintah node, npm, npx, dan 9router bisa dipanggil dari CMD (PATH pengguna).
    $userPath = [Environment]::GetEnvironmentVariable("Path", "User")
    $parts = @(); if ($userPath) { $parts = @($userPath.Split(";") | Where-Object { $_ }) }
    if ($parts -notcontains $rt) {
      [Environment]::SetEnvironmentVariable("Path", (($parts + $rt) -join ";"), "User")
      Write-Host "     Perintah 9router, node, dan npm bisa dipakai di CMD baru."
    }
  }
  $env:Path = "$rt;$env:Path"
  # Driver database 9Router dari paket (kalau belum ada), supaya tidak perlu diunduh.
  $r9src = Join-Path $rt "9router-runtime"
  $r9dst = Join-Path $env:APPDATA "9router\runtime"
  if ((Test-Path $r9src) -and -not (Test-Path (Join-Path $r9dst "node_modules\sql.js"))) {
    New-Item -ItemType Directory -Force -Path $r9dst | Out-Null
    Copy-Item (Join-Path $r9src "*") $r9dst -Recurse -Force
  }

  # Hanya boleh ada satu autostart 9Router, karena dua 9Router di port yang sama saling mematikan.
  # Kalau 9Router lain di komputer ini sudah punya autostart yang masih berfungsi, itu yang dipakai.
  $lain = $false
  $vbsLain = Join-Path $startup "9router.vbs"
  if (Test-Path $vbsLain) {
    try {
      foreach ($m in [regex]::Matches([IO.File]::ReadAllText($vbsLain), '[A-Za-z]:\\[^"]*cli\.js')) { if (Test-Path $m.Value) { $lain = $true } }
    } catch { }
  }
  $busy9 = Get-NetTCPConnection -LocalPort $Port9 -State Listen -ErrorAction SilentlyContinue
  if ($lain) {
    Remove-Item (Join-Path $startup "9Router (ArthamarAI).lnk") -ErrorAction SilentlyContinue
    Write-Host "     9Router sudah terpasang di komputer ini dan sudah menyala otomatis, jadi itu yang dipakai."
    if (-not $busy9) { Start-Process -FilePath (Join-Path $rt "node.exe") -ArgumentList "`"$latar`" 9router `"$cli9`" $Port9" -WorkingDirectory $rt -WindowStyle Hidden }
  } else {
    $lnk9 = Buat-Autostart "9Router (ArthamarAI)" "`"$latar`" 9router `"$cli9`" $Port9" $rt "9Router untuk Dikon"
    Write-Host "     9Router menyala otomatis setiap masuk ke Windows."
    if ($busy9) { Write-Host "     Port $Port9 sedang dipakai; 9Router dari paket mulai dipakai setelah komputer dinyalakan ulang." -ForegroundColor Yellow }
    else { Start-Process -FilePath $lnk9 }
  }
  for ($i = 0; $i -lt 60 -and -not $nine; $i++) {
    try { $r = Invoke-WebRequest -Uri "http://127.0.0.1:$Port9/v1/models" -UseBasicParsing -TimeoutSec 3; $nine = $r.StatusCode -eq 200 } catch {}
    if (-not $nine) { Start-Sleep -Milliseconds 1000 }
  }
  if ($nine) { Write-Host "     9Router berjalan di http://localhost:$Port9" -ForegroundColor Green }
  else { Write-Host "     9Router belum menjawab. Lihat catatan di $Target\log\9router.log" -ForegroundColor Yellow }
  if ($nine -and -not $Uji) { Start-Process "http://localhost:$Port9/dashboard" }
}

Write-Host ""
Write-Host "=== Selesai ===" -ForegroundColor Green
Write-Host "1. Tutup semua jendela Excel, lalu buka lagi."
if ($viaCatalog) {
  Write-Host "2. SEKALI SAJA: Home > Add-ins > More Add-ins > tab SHARED FOLDER > pilih Dikon > Add."
  Write-Host "   Setelah itu tombol Dikon selalu ada di tab Home setiap Excel dibuka."
} else {
  Write-Host "2. Di tab Home, klik tombol 'Dikon' (paling kanan)."
}
if ($has9 -and -not $Uji) {
  Write-Host "3. Di dashboard 9Router (sudah dibuka di browser): sambungkan provider Anda, lalu buat/salin API key 9Router."
  Write-Host "4. Di panel Dikon, klik ikon roda gigi: pilih penyedia '9Router (lokal)', tempel API key 9Router, Muat daftar model, pilih model, Simpan."
} else {
  Write-Host "3. Di panel, klik ikon roda gigi: + Penyedia baru, isi Alamat API dan API key Anda, pilih model, Simpan."
}
Write-Host ""
Write-Host "Server dan 9Router berjalan di latar belakang, tanpa jendela. Kalau panel bermasalah: jalankan Nyalakan-Ulang.cmd di $Target"
Write-Host "Untuk melepas: jalankan Lepas.cmd di $Target"
