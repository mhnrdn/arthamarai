# Cleaning File untuk Dikon. Workbook asli TIDAK PERNAH diubah: semua perubahan dikerjakan pada salinan.
# -Data: file JSON { mode: "analisa" | "bersihkan", workbook, path, pilihan }. Keluaran: satu baris JSON.
# Catatan: hanya karakter ASCII (PowerShell 5.1 membaca file tanpa BOM sebagai ANSI).
param([Parameter(Mandatory = $true)][string]$Data)
$ErrorActionPreference = "Stop"

function Send-Hasil($h) {
  $b = (New-Object System.Text.UTF8Encoding($false)).GetBytes((ConvertTo-Json $h -Compress -Depth 6))
  $out = [Console]::OpenStandardOutput()
  $out.Write($b, 0, $b.Length)
  $out.Flush()
}

# ---------- isi file (zip) ----------
function Read-Xml($entry) {
  $s = $entry.Open()
  try { $x = New-Object System.Xml.XmlDocument; $x.XmlResolver = $null; $x.Load($s); return , $x } finally { $s.Dispose() }
}

# Rels "xl/drawings/_rels/drawing1.xml.rels" + Target "../media/a.png" -> "xl/media/a.png"
function Resolve-Target([string]$rels, [string]$target) {
  if ($target.StartsWith("/")) { return $target.TrimStart("/") }
  $dasar = $rels -replace "_rels/[^/]+$", ""
  $bagian = New-Object System.Collections.ArrayList
  foreach ($p in (($dasar + $target) -split "/")) {
    if ($p -eq "..") { if ($bagian.Count) { $bagian.RemoveAt($bagian.Count - 1) } }
    elseif ($p -and $p -ne ".") { [void]$bagian.Add($p) }
  }
  return ($bagian -join "/")
}

# Untuk tiap gambar png/jpg: lebar piksel yang dibutuhkan pada dpi tertentu.
# Gambar yang juga dipakai di luar kotak gambar biasa (header, latar, gambar dalam sel, grup) tidak disentuh.
function Get-RencanaGambar($zip, [int]$dpi) {
  $perlu = @{}; $lewati = @{}
  foreach ($r in @($zip.Entries | Where-Object { $_.FullName -like "*.rels" })) {
    $x = Read-Xml $r
    $media = @{}
    foreach ($rel in $x.DocumentElement.ChildNodes) {
      if ($rel.TargetMode -eq "External" -or -not $rel.Target) { continue }
      $t = Resolve-Target $r.FullName $rel.Target
      if ($t -like "xl/media/*") { $media[$rel.Id] = $t }
    }
    if (-not $media.Count) { continue }
    if ($r.FullName -notmatch "^xl/drawings/_rels/(drawing\d+\.xml)\.rels$") { foreach ($m in $media.Values) { $lewati[$m] = $true }; continue }
    $dn = $zip.GetEntry("xl/drawings/" + $Matches[1])
    if ($null -eq $dn) { foreach ($m in $media.Values) { $lewati[$m] = $true }; continue }
    $d = Read-Xml $dn
    foreach ($blip in @($d.SelectNodes("//*[local-name()='blip']"))) {
      $id = $blip.GetAttribute("embed", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
      if (-not $media.ContainsKey($id)) { continue }
      $m = $media[$id]
      $fill = $blip.ParentNode
      $pic = $fill.ParentNode
      if ($pic.LocalName -ne "pic" -or $pic.ParentNode.LocalName -eq "grpSp") { $lewati[$m] = $true; continue }
      $ext = $pic.SelectSingleNode("*[local-name()='spPr']/*[local-name()='xfrm']/*[local-name()='ext']")
      # Sebagian program menyimpan ukuran tampil di anchor, bukan di gambarnya.
      if ($null -eq $ext) { $ext = $pic.ParentNode.SelectSingleNode("*[local-name()='ext']") }
      if ($null -eq $ext -or [double]$ext.cx -le 0 -or [double]$ext.cy -le 0) { $lewati[$m] = $true; continue }
      $tampak = 1.0; $tinggiTampak = 1.0
      $crop = $fill.SelectSingleNode("*[local-name()='srcRect']")
      if ($null -ne $crop) {
        $tampak = 1 - ([double]("0" + $crop.GetAttribute("l")) + [double]("0" + $crop.GetAttribute("r"))) / 100000
        $tinggiTampak = 1 - ([double]("0" + $crop.GetAttribute("t")) + [double]("0" + $crop.GetAttribute("b"))) / 100000
      }
      if ($tampak -le 0.02 -or $tinggiTampak -le 0.02) { $lewati[$m] = $true; continue }
      $px = @([math]::Ceiling([double]$ext.cx / 914400 * $dpi / $tampak), [math]::Ceiling([double]$ext.cy / 914400 * $dpi / $tinggiTampak))
      if (-not $perlu.ContainsKey($m)) { $perlu[$m] = $px }
      else { $perlu[$m] = @([math]::Max($perlu[$m][0], $px[0]), [math]::Max($perlu[$m][1], $px[1])) }
    }
  }
  $hasil = @{}
  foreach ($m in $perlu.Keys) { if (-not $lewati.ContainsKey($m) -and $m -match "\.(png|jpe?g)$") { $hasil[$m] = $perlu[$m] } }
  return $hasil
}

# Mengecilkan satu gambar (format tetap). Mengembalikan $null bila tidak perlu atau tidak aman.
function Resize-Gambar([byte[]]$isi, $px, [string]$nama) {
  $masuk = New-Object System.IO.MemoryStream(, $isi)
  $img = $null; $kecil = $null; $g = $null; $keluar = $null
  try {
    $img = [System.Drawing.Image]::FromStream($masuk)
    # Foto dengan tanda rotasi akan berputar bila disimpan ulang.
    if (($img.PropertyIdList -contains 274) -and $img.GetPropertyItem(274).Value[0] -ne 1) { return $null }
    $f = [math]::Max($px[0] / $img.Width, $px[1] / $img.Height)
    if ($f -ge 0.85) { return $null }
    $w = [int][math]::Max(1, [math]::Round($img.Width * $f)); $h = [int][math]::Max(1, [math]::Round($img.Height * $f))
    $kecil = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($kecil)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.DrawImage($img, 0, 0, $w, $h)
    $keluar = New-Object System.IO.MemoryStream
    if ($nama -match "\.png$") { $kecil.Save($keluar, [System.Drawing.Imaging.ImageFormat]::Png) }
    else {
      $enc = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq "image/jpeg" }
      $p = New-Object System.Drawing.Imaging.EncoderParameters(1)
      $p.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]82)
      $kecil.Save($keluar, $enc, $p)
    }
    return , $keluar.ToArray()
  } catch { return $null } finally {
    foreach ($o in @($g, $kecil, $img, $keluar, $masuk)) { if ($o) { $o.Dispose() } }
  }
}

function Read-Bytes($entry) {
  $s = $entry.Open(); $m = New-Object System.IO.MemoryStream
  try { $s.CopyTo($m); return , $m.ToArray() } finally { $s.Dispose(); $m.Dispose() }
}

function Compress-Gambar([string]$file, [int]$dpi) {
  $zip = [System.IO.Compression.ZipFile]::Open($file, "Update")
  $jumlah = 0; $hemat = 0
  try {
    $rencana = Get-RencanaGambar $zip $dpi
    foreach ($nama in @($rencana.Keys)) {
      $e = $zip.GetEntry($nama)
      if ($null -eq $e) { continue }
      $lama = Read-Bytes $e
      $baru = Resize-Gambar $lama $rencana[$nama] $nama
      if ($null -eq $baru -or $baru.Length -ge $lama.Length) { continue }
      $e.Delete()
      $s = $zip.CreateEntry($nama).Open()
      try { $s.Write($baru, 0, $baru.Length) } finally { $s.Dispose() }
      $jumlah++; $hemat += $lama.Length - $baru.Length
    }
  } finally { $zip.Dispose() }
  return @{ jumlah = $jumlah; hemat = $hemat }
}

# Style buatan sendiri yang tidak dirujuk format sel mana pun. Style yang dipakai tidak boleh dihapus:
# Excel akan mengembalikan format selnya ke Normal.
function Get-StyleTakTerpakai($zip) {
  $e = $zip.GetEntry("xl/styles.xml")
  if ($null -eq $e) { return , @() }
  $x = Read-Xml $e
  $dipakai = @{}
  foreach ($xf in @($x.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']"))) { $dipakai["0" + $xf.GetAttribute("xfId")] = $true }
  $nama = @()
  foreach ($s in @($x.SelectNodes("//*[local-name()='cellStyles']/*[local-name()='cellStyle']"))) {
    if (-not $s.GetAttribute("builtinId") -and -not $dipakai.ContainsKey("0" + $s.GetAttribute("xfId"))) { $nama += $s.GetAttribute("name") }
  }
  return , $nama
}

# ---------- lewat Excel ----------
function Get-Rumus($ws) {
  $f = $ws.UsedRange.Formula
  $hasil = New-Object System.Collections.ArrayList
  foreach ($v in $f) { if ($v -is [string] -and $v.StartsWith("=")) { [void]$hasil.Add($v) } }
  return , $hasil
}

# ada = file sumber ditemukan; hilang = tidak ditemukan; tidak-pasti = alamat web atau server tidak terjangkau.
function Get-StatusLink([string]$p) {
  if ($p -match "^https?:") { return "tidak-pasti" }
  if (Test-Path -LiteralPath $p) { return "ada" }
  $akar = $null
  try { $akar = [IO.Path]::GetPathRoot($p) } catch { }
  if (-not $akar -or -not (Test-Path -LiteralPath $akar)) { return "tidak-pasti" }
  return "hilang"
}

function Get-Link($wb, $rumusSheet) {
  $sumber = $wb.LinkSources(1)
  $hasil = @()
  if ($null -eq $sumber) { return , $hasil }
  foreach ($p in $sumber) {
    $kunci = "[" + ([string]$p -split "[\\/]")[-1] + "]"
    $sel = 0
    foreach ($daftar in $rumusSheet.Values) { foreach ($f in $daftar) { if ($f.IndexOf($kunci, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $sel++ } } }
    $hasil += @{ sumber = [string]$p; status = (Get-StatusLink ([string]$p)); sel = $sel }
  }
  return , $hasil
}

# Name Manager yang rusak. Yang masih disebut rumus (atau nama lain yang sehat) dilaporkan, tidak dihapus.
function Get-NamaRusak($wb, $rumusSheet) {
  $rusak = @(); $sehat = New-Object System.Collections.ArrayList
  foreach ($n in @($wb.Names)) {
    $nama = [string]$n.Name
    if ($nama -match "_xlfn\.|_xlpm\.|_xlws\.") { continue }
    $acuan = ""
    try { $acuan = [string]$n.RefersTo } catch { $acuan = "#REF!" }
    if ($acuan -match "#REF!|#N/A|#VALUE!|#NAME\?|#NULL!|#DIV/0!|#NUM!") { $rusak += @{ nama = $nama; acuan = $acuan } }
    else { [void]$sehat.Add($acuan) }
  }
  $kata = New-Object "System.Collections.Generic.HashSet[string]" ([StringComparer]::OrdinalIgnoreCase)
  $semua = New-Object System.Collections.ArrayList
  foreach ($daftar in $rumusSheet.Values) { $semua.AddRange($daftar) }
  $semua.AddRange($sehat)
  foreach ($f in $semua) { foreach ($m in [regex]::Matches(($f -replace '"[^"]*"', '""'), "[\p{L}_\\][\p{L}\p{N}_.\\?]*")) { [void]$kata.Add($m.Value) } }
  $hasil = @()
  foreach ($r in $rusak) {
    $pendek = ($r.nama -split "!")[-1]
    $r.dipakai = (($pendek -notlike "_xlnm.*") -and $kata.Contains($pendek))
    $hasil += $r
  }
  return , $hasil
}

# Baris/kolom terakhir yang benar-benar berisi (data, komentar, objek, sel gabung).
function Get-AreaLebih($ws) {
  $u = $ws.UsedRange
  $uR = $u.Row + $u.Rows.Count - 1; $uC = $u.Column + $u.Columns.Count - 1
  $kosong = [Type]::Missing
  $a = $ws.Cells.Find("*", $kosong, -4123, 2, 1, 2)
  $b = $ws.Cells.Find("*", $kosong, -4123, 2, 2, 2)
  $r = 1; $c = 1
  if ($null -ne $a) { $m = $a.MergeArea; $r = $m.Row + $m.Rows.Count - 1 }
  if ($null -ne $b) { $m = $b.MergeArea; $c = $m.Column + $m.Columns.Count - 1 }
  foreach ($s in @($ws.Shapes)) { $r = [math]::Max($r, $s.BottomRightCell.Row); $c = [math]::Max($c, $s.BottomRightCell.Column) }
  foreach ($k in @($ws.Comments)) { $r = [math]::Max($r, $k.Parent.Row); $c = [math]::Max($c, $k.Parent.Column) }
  return @{ baris = $r; kolom = $c; pakaiBaris = $uR; pakaiKolom = $uC; lebih = (($uR - $r) -gt 100 -or ($uC - $c) -gt 20) }
}

# Hanya duplikat yang sama persis: jenis, rumus, rentang, dan warna.
function Get-CfDobel($ws) {
  $fc = $ws.Cells.FormatConditions
  $n = $fc.Count
  $hapus = @()
  if ($n -lt 2 -or $n -gt 5000) { return , $hapus }
  $ada = @{}
  for ($i = 1; $i -le $n; $i++) {
    try {
      $c = $fc.Item($i)
      if ($c.Type -ne 1 -and $c.Type -ne 2) { continue }
      $op = ""; $f2 = ""
      if ($c.Type -eq 1) { $op = $c.Operator; try { $f2 = $c.Formula2 } catch { } }
      $k = "$($c.Type)|$op|$($c.Formula1)|$f2|$($c.AppliesTo.Address())|$($c.Interior.Color)|$($c.Font.Color)|$($c.Font.Bold)|$($c.NumberFormat)"
      if ($ada.ContainsKey($k)) { $hapus += $i } else { $ada[$k] = $true }
    } catch { }
  }
  return , $hapus
}

# Gambar, kotak teks, dan bentuk saja. Komentar, tombol, grafik, dan garis tidak disentuh.
function Get-Objek($ws) {
  $nol = @(); $sembunyi = @()
  foreach ($s in @($ws.Shapes)) {
    if (@(1, 11, 13, 17) -notcontains [int]$s.Type) { continue }
    if ($s.Width -lt 1 -and $s.Height -lt 1) { $nol += $s }
    elseif (-not $s.Visible) { $sembunyi += $s }
  }
  return @{ nol = $nol; sembunyi = $sembunyi }
}

function Get-NamaHasil([string]$folder, [string]$dasar, [string]$ext) {
  $f = Join-Path $folder "$dasar - bersih$ext"
  for ($i = 2; Test-Path -LiteralPath $f; $i++) { $f = Join-Path $folder "$dasar - bersih ($i)$ext" }
  return $f
}

$xl = $null; $asli = $null; $salinan = $null; $sementara = $null; $lama = $null
try {
  Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem, System.Drawing
  $d = Get-Content -LiteralPath $Data -Raw -Encoding UTF8 | ConvertFrom-Json
  try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch { throw "Excel desktop tidak terbuka." }
  foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $d.path -or $w.Name -eq $d.workbook) { $asli = $w; break } }
  if ($null -eq $asli) { throw "Workbook tidak ditemukan di Excel. Tutup jendela Excel lain lalu coba lagi." }
  if (-not $asli.Path) { throw "Simpan workbook ini dulu (Ctrl+S), lalu ulangi." }
  $ext = [IO.Path]::GetExtension($asli.Name).ToLowerInvariant()
  $dasar = [IO.Path]::GetFileNameWithoutExtension($asli.Name)
  $folder = [string]$asli.Path
  if ($folder -match "^https?:") {
    $folder = Join-Path ([Environment]::GetFolderPath("MyDocuments")) "Dikon Bersih"
    New-Item -ItemType Directory -Force -Path $folder | Out-Null
  }
  $sementara = Join-Path ([IO.Path]::GetTempPath()) ("dikon-bersih-" + [Guid]::NewGuid().ToString("N") + $ext)
  $asli.SaveCopyAs($sementara)
  $ukuranAwal = (Get-Item -LiteralPath $sementara).Length
  $bisaZip = @(".xlsx", ".xlsm", ".xlsb") -contains $ext

  if ($d.mode -eq "analisa") {
    $gambar = @{ jumlah = 0; ukuran = 0; besar = 0 }
    $style = @(); $styleBisa = ($ext -eq ".xlsx" -or $ext -eq ".xlsm")
    if ($bisaZip) {
      $zip = [System.IO.Compression.ZipFile]::OpenRead($sementara)
      try {
        foreach ($e in $zip.Entries) { if ($e.FullName -like "xl/media/*") { $gambar.jumlah++; $gambar.ukuran += $e.Length } }
        $rencana = Get-RencanaGambar $zip 150
        foreach ($m in $rencana.Keys) { $e = $zip.GetEntry($m); if ($e -and $e.Length -gt 100KB) { $gambar.besar++ } }
        if ($styleBisa) { $style = Get-StyleTakTerpakai $zip }
      } finally { $zip.Dispose() }
    }
    $rumus = @{}; $area = @(); $cf = 0; $nol = 0; $sembunyi = 0; $tersembunyi = @(); $terkunci = @(); $pivot = 0
    foreach ($ws in @($asli.Worksheets)) {
      $rumus[[string]$ws.Name] = Get-Rumus $ws
      if ($ws.Visible -ne -1) { $tersembunyi += [string]$ws.Name }
      if ($ws.ProtectContents) { $terkunci += [string]$ws.Name; continue }
      try { $a = Get-AreaLebih $ws; if ($a.lebih) { $area += @{ sheet = [string]$ws.Name; isi = $a.baris; dipakai = $a.pakaiBaris; kolomIsi = $a.kolom; kolomDipakai = $a.pakaiKolom } } } catch { }
      try { $cf += (Get-CfDobel $ws).Count } catch { }
      try { $o = Get-Objek $ws; $nol += $o.nol.Count; $sembunyi += $o.sembunyi.Count } catch { }
      try { $pivot += $ws.PivotTables().Count } catch { }
    }
    $koneksi = @()
    try { foreach ($k in @($asli.Connections)) { $koneksi += [string]$k.Name } } catch { }
    Send-Hasil @{ file = [string]$asli.Name; ukuran = $ukuranAwal; ext = $ext; gambar = $gambar; bisaGambar = $bisaZip
      link = (Get-Link $asli $rumus); nama = (Get-NamaRusak $asli $rumus); style = $style.Count; bisaStyle = $styleBisa
      area = $area; cfDobel = $cf; objekNol = $nol; objekSembunyi = $sembunyi; koneksi = $koneksi; pivot = $pivot
      sheetTersembunyi = $tersembunyi; sheetTerkunci = $terkunci }
    return
  }

  # ---------- bersihkan (pada salinan) ----------
  $p = $d.pilihan
  $format = @{ ".xlsx" = 51; ".xlsm" = 52; ".xlsb" = 50 }
  $extHasil = if ($p.xlsb) { ".xlsb" } elseif ($format.ContainsKey($ext)) { $ext } else { ".xlsx" }
  $hasil = Get-NamaHasil $folder $dasar $extHasil

  $styleHapus = @()
  if ($p.style -and ($ext -eq ".xlsx" -or $ext -eq ".xlsm")) {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($sementara)
    try { $styleHapus = Get-StyleTakTerpakai $zip } finally { $zip.Dispose() }
  }

  $lama = @{ alerts = $xl.DisplayAlerts; layar = $xl.ScreenUpdating; event = $xl.EnableEvents; tanya = $xl.AskToUpdateLinks; makro = $xl.AutomationSecurity }
  $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.EnableEvents = $false; $xl.AskToUpdateLinks = $false
  $xl.AutomationSecurity = 3
  $salinan = $xl.Workbooks.Open($sementara, 0)

  $catatan = New-Object System.Collections.ArrayList
  $jumlah = @{ link = 0; nama = 0; style = 0; area = 0; cf = 0; objek = 0; koneksi = 0; pivot = 0; gambar = 0 }
  $rumus = @{}
  foreach ($ws in @($salinan.Worksheets)) { $rumus[[string]$ws.Name] = Get-Rumus $ws }

  foreach ($link in @($p.links)) {
    if (-not $link) { continue }
    try { $salinan.BreakLink([string]$link, 1); $jumlah.link++ } catch { [void]$catatan.Add("Link tidak bisa diputus (sheet terproteksi?): $link") }
  }
  if ($p.nama) {
    foreach ($ws in @($salinan.Worksheets)) { $rumus[[string]$ws.Name] = Get-Rumus $ws }
    foreach ($n in (Get-NamaRusak $salinan $rumus)) {
      if ($n.dipakai) { continue }
      try { $salinan.Names.Item($n.nama).Delete(); $jumlah.nama++ } catch { [void]$catatan.Add("Nama tidak bisa dihapus: $($n.nama)") }
    }
  }
  foreach ($s in $styleHapus) { try { $salinan.Styles.Item($s).Delete(); $jumlah.style++ } catch { } }

  foreach ($ws in @($salinan.Worksheets)) {
    if ($ws.ProtectContents) { [void]$catatan.Add("Sheet terproteksi dilewati: $($ws.Name)"); continue }
    if ($p.objekNol -or $p.objekSembunyi) {
      try {
        $o = Get-Objek $ws
        $sasaran = @(); if ($p.objekNol) { $sasaran += $o.nol }; if ($p.objekSembunyi) { $sasaran += $o.sembunyi }
        foreach ($s in $sasaran) { $s.Delete(); $jumlah.objek++ }
      } catch { [void]$catatan.Add("Objek di $($ws.Name) tidak bisa dihapus.") }
    }
    if ($p.cf) {
      try {
        $dobel = Get-CfDobel $ws
        for ($i = $dobel.Count - 1; $i -ge 0; $i--) { $ws.Cells.FormatConditions.Item($dobel[$i]).Delete(); $jumlah.cf++ }
      } catch { [void]$catatan.Add("Conditional Formatting di $($ws.Name) tidak bisa dirapikan.") }
    }
    if ($p.area) {
      try {
        $a = Get-AreaLebih $ws
        if ($a.lebih) {
          # Hanya format yang dibuang; baris tidak dihapus supaya rentang rumus tidak bergeser.
          if ($a.pakaiBaris -gt $a.baris) {
            $r = $ws.Range($ws.Rows.Item($a.baris + 1), $ws.Rows.Item($a.pakaiBaris))
            $r.ClearFormats() | Out-Null; $r.UseStandardHeight = $true
          }
          if ($a.pakaiKolom -gt $a.kolom) {
            $k = $ws.Range($ws.Columns.Item($a.kolom + 1), $ws.Columns.Item($a.pakaiKolom))
            $k.ClearFormats() | Out-Null; $k.UseStandardWidth = $true
          }
          $null = $ws.UsedRange
          $jumlah.area++
        }
      } catch { [void]$catatan.Add("Area kosong di $($ws.Name) tidak bisa dirapikan.") }
    }
    if ($p.pivot) { try { foreach ($pt in @($ws.PivotTables())) { $pt.SaveData = $false; $jumlah.pivot++ } } catch { } }
  }
  if ($p.koneksi) { try { foreach ($k in @($salinan.Connections)) { $k.Delete(); $jumlah.koneksi++ } } catch { [void]$catatan.Add("Sebagian koneksi data tidak bisa dihapus.") } }

  $kode = if ($format.ContainsKey($extHasil)) { $format[$extHasil] } else { 51 }
  if ($extHasil -eq ".xlsx" -and $salinan.HasVBProject) { $hasil = Get-NamaHasil $folder $dasar ".xlsm"; $extHasil = ".xlsm"; $kode = 52 }
  $salinan.SaveAs($hasil, $kode)
  $salinan.Close($false); $salinan = $null

  $dpi = [int]$p.dpi
  if ($dpi -gt 0) {
    try { $g = Compress-Gambar $hasil $dpi; $jumlah.gambar = $g.jumlah } catch { [void]$catatan.Add("Gambar tidak bisa dikecilkan: $($_.Exception.Message)") }
  }
  Send-Hasil @{ file = $hasil; sebelum = $ukuranAwal; sesudah = (Get-Item -LiteralPath $hasil).Length; jumlah = $jumlah; catatan = @($catatan) }
} catch {
  $pesan = $_.Exception.Message
  if ($pesan -match "0x800AC472|0x80010001|rejected") { $pesan = "Excel sedang sibuk. Selesaikan pengetikan di sel (Enter atau Esc), tutup dialog, lalu coba lagi." }
  Send-Hasil @{ error = $pesan }
} finally {
  if ($salinan) { try { $salinan.Close($false) } catch { } }
  if ($xl -and $lama) {
    try { $xl.AutomationSecurity = $lama.makro; $xl.AskToUpdateLinks = $lama.tanya; $xl.EnableEvents = $lama.event; $xl.ScreenUpdating = $lama.layar; $xl.DisplayAlerts = $lama.alerts } catch { }
  }
  if ($sementara) { Remove-Item -LiteralPath $sementara -Force -ErrorAction SilentlyContinue }
}
