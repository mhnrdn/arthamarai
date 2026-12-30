# Membuat PDF dari kolom tertentu di sheet Excel yang sedang terbuka (dipanggil server Dikon).
# Yang diformat hanya salinan sementara sheet itu; workbook asli tidak diubah dan tidak disimpan.
# Masukan: file JSON (-Data). Keluaran: satu baris JSON.
param([Parameter(Mandatory = $true)][string]$Data)
$ErrorActionPreference = "Stop"

function Send-Hasil($h) {
  $b = (New-Object System.Text.UTF8Encoding($false)).GetBytes((ConvertTo-Json $h -Compress -Depth 4))
  $out = [Console]::OpenStandardOutput()
  $out.Write($b, 0, $b.Length)
  $out.Flush()
}

function Get-Rapi($v) { return (([string]$v) -replace "\s+", " ").Trim().ToLowerInvariant() }
function Get-Isi($ws, $r, $c) { return $ws.Cells.Item($r, $c).MergeArea.Cells.Item(1, 1).Value2 }
# Koma: tanpa itu PowerShell memecah Range menjadi daftar sel, dan pengaturan font gagal.
function Get-Blok($ws, $r1, $c1, $r2, $c2) { return , $ws.Range($ws.Cells.Item($r1, $c1), $ws.Cells.Item($r2, $c2)) }

function ConvertTo-Nomor([string]$huruf) {
  $n = 0
  foreach ($ch in $huruf.ToUpperInvariant().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
  return $n
}

# Baris judul tabel: berisi semua nama header yang diminta, atau (tanpa nama) sebagian besar kolom terisi teks.
function Find-BarisHeader($ws, $cols, $nama, $awal, $akhir) {
  for ($r = $awal; $r -le $akhir; $r++) {
    $teks = @()
    foreach ($c in $cols) {
      $v = Get-Isi $ws $r $c
      if ($v -is [string] -and $v.Trim()) { $teks += (Get-Rapi $v) }
    }
    if ($nama.Count) {
      $kurang = @($nama | Where-Object { $n = $_; -not ($teks | Where-Object { $_.Contains($n) }) })
      if (-not $kurang.Count) { return $r }
    } elseif ($teks.Count -ge [math]::Max([math]::Min(2, $cols.Count), [math]::Ceiling($cols.Count * 0.7))) { return $r }
  }
  return 0
}

$xl = $null; $salinan = $null; $asli = $null; $alerts = $true; $layar = $true
try {
  $d = Get-Content -LiteralPath $Data -Raw -Encoding UTF8 | ConvertFrom-Json
  try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch { throw "Excel desktop tidak terbuka." }
  $alerts = $xl.DisplayAlerts; $layar = $xl.ScreenUpdating

  if ($d.workbook) {
    foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $d.path -or $w.Name -eq $d.workbook) { $asli = $w; break } }
  } else { $asli = $xl.ActiveWorkbook }
  if ($null -eq $asli) { throw "Workbook tidak ditemukan di Excel. Tutup jendela Excel lain lalu coba lagi." }
  $ws = if ($d.sheet) { $asli.Worksheets.Item([string]$d.sheet) } else { $asli.ActiveSheet }
  $u = $ws.UsedRange
  $r1 = $u.Row; $rN = $r1 + $u.Rows.Count - 1
  $c1 = $u.Column; $cN = $c1 + $u.Columns.Count - 1
  $batasHeader = [math]::Min($rN, $r1 + 39)

  # Kolom: dari huruf, dari nama header, atau dari seleksi.
  $nama = @(@($d.headers) | Where-Object { $_ } | ForEach-Object { Get-Rapi $_ })
  $cols = New-Object System.Collections.Generic.SortedSet[int]
  if ($d.columns) {
    foreach ($bagian in ([string]$d.columns -split "[,; ]+" | Where-Object { $_ })) {
      if ($bagian -notmatch "^([A-Za-z]{1,3})(?:[:\-]([A-Za-z]{1,3}))?$") { throw "Kolom tidak dikenal: $bagian" }
      $a = ConvertTo-Nomor $Matches[1]
      $z = if ($Matches[2]) { ConvertTo-Nomor $Matches[2] } else { $a }
      for ($c = $a; $c -le [math]::Min($z, $cN); $c++) { [void]$cols.Add($c) }
    }
  }
  $hdr = [int]$d.headerRow
  if ($nama.Count) {
    $semua = @($c1..$cN)
    if (-not $hdr) { $hdr = Find-BarisHeader $ws $semua $nama $r1 $batasHeader }
    if (-not $hdr) { throw "Header tidak ditemukan: $($nama -join ', ')" }
    foreach ($n in $nama) {
      $cocok = @($semua | Where-Object { (Get-Rapi (Get-Isi $ws $hdr $_)) -eq $n })
      if (-not $cocok.Count) { $cocok = @($semua | Where-Object { (Get-Rapi (Get-Isi $ws $hdr $_)).Contains($n) }) }
      if (-not $cocok.Count) { throw "Header tidak ditemukan di baris ${hdr}: $n" }
      foreach ($c in $cocok) { [void]$cols.Add($c) }
    }
  }
  if (-not $cols.Count) {
    $sel = $xl.Selection
    if ($xl.ActiveWorkbook.Name -ne $asli.Name -or $xl.ActiveSheet.Name -ne $ws.Name -or ($sel.Areas.Count -eq 1 -and $sel.Columns.Count -eq 1 -and $sel.Rows.Count -eq 1)) {
      throw "Pilih (blok) kolom yang mau dicetak, atau sebutkan huruf kolom atau nama header."
    }
    foreach ($area in $sel.Areas) {
      for ($c = [math]::Max($area.Column, $c1); $c -le [math]::Min($area.Column + $area.Columns.Count - 1, $cN); $c++) { [void]$cols.Add($c) }
    }
  }
  $cols = @($cols)
  if (-not $cols.Count) { throw "Kolom yang diminta kosong." }
  if (-not $hdr) { $hdr = Find-BarisHeader $ws $cols @() $r1 $batasHeader }
  if (-not $hdr) { throw "Baris header tidak dikenali. Sebutkan nomor barisnya." }
  $kiri = $cols[0]; $kanan = $cols[$cols.Count - 1]

  # Header bisa lebih dari satu baris (sel gabung).
  $hdrAkhir = $hdr
  foreach ($c in $cols) {
    $m = $ws.Cells.Item($hdr, $c).MergeArea
    $hdrAkhir = [math]::Max($hdrAkhir, $m.Row + $m.Rows.Count - 1)
  }
  $akhir = $hdrAkhir
  foreach ($c in $cols) { $akhir = [math]::Max($akhir, $ws.Cells.Item($ws.Rows.Count, $c).End(-4162).Row) }

  # Judul diambil dari sel di atas tabel.
  $judul = @()
  for ($r = $r1; $r -lt $hdr; $r++) {
    $isiBaris = @()
    for ($c = $c1; $c -le $cN; $c++) {
      $t = ([string]$ws.Cells.Item($r, $c).Text).Trim()
      if ($t -and $t -notmatch "^#+$") { $isiBaris += $t }
    }
    if ($isiBaris.Count) { $judul += ($isiBaris -join " ") }
  }
  $judul = @($judul | Select-Object -Last 5)

  # Nama file: di folder workbook; kalau belum disimpan atau di cloud, di Dokumen\Dikon PDF.
  $folder = [string]$asli.Path
  if (-not $folder -or $folder -match "^https?:") {
    $folder = Join-Path ([Environment]::GetFolderPath("MyDocuments")) "Dikon PDF"
    New-Item -ItemType Directory -Force -Path $folder | Out-Null
  }
  $dasar = ([IO.Path]::GetFileNameWithoutExtension($asli.Name) + " - " + $ws.Name) -replace '[\\/:*?"<>|]', "_"
  $pdf = Join-Path $folder "$dasar.pdf"
  for ($i = 2; Test-Path -LiteralPath $pdf; $i++) { $pdf = Join-Path $folder "$dasar ($i).pdf" }

  $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
  $jumlahBuku = $xl.Workbooks.Count
  $ws.Copy()
  if ($xl.Workbooks.Count -le $jumlahBuku) { throw "Sheet tidak bisa disalin." }
  $salinan = $xl.ActiveWorkbook
  $s = $salinan.Worksheets.Item(1)
  if ($s.ProtectContents) {
    try { $s.Unprotect("") } catch { }
    if ($s.ProtectContents) { throw "Sheet terproteksi kata sandi. Buka proteksinya dulu." }
  }

  # Baris judul disisipkan tepat di atas header, supaya rumus tetap utuh.
  $n = $judul.Count
  if ($n) {
    $s.Rows.Item("${hdr}:$($hdr + $n - 1)").Insert() | Out-Null
    $s.Rows.Item("${hdr}:$($hdr + $n - 1)").ClearFormats() | Out-Null
  }
  $atas = $hdr
  $hdr += $n; $hdrAkhir += $n; $akhir += $n
  for ($c = 1; $c -le $kanan; $c++) { $s.Columns.Item($c).Hidden = ($cols -notcontains $c) }

  $tabel = Get-Blok $s $hdr $kiri $akhir $kanan
  $tabel.Font.Name = [string]$d.isi.font; $tabel.Font.Size = [double]$d.isi.ukuran
  $head = Get-Blok $s $hdr $kiri $hdrAkhir $kanan
  $head.Font.Name = [string]$d.header.font; $head.Font.Size = [double]$d.header.ukuran
  $head.Interior.Color = 189 + 215 * 256 + 238 * 65536
  $head.Borders.Item(9).LineStyle = -4119

  for ($i = 0; $i -lt $n; $i++) {
    $baris = Get-Blok $s ($atas + $i) $kiri ($atas + $i) $kanan
    $baris.Merge()
    $sel = $baris.Cells.Item(1, 1)
    $sel.NumberFormat = "@"
    $sel.Value2 = [string]$judul[$i]
    $baris.HorizontalAlignment = -4108
    $baris.Font.Name = [string]$d.judul.font; $baris.Font.Size = [double]$d.judul.ukuran
    $baris.RowHeight = [math]::Ceiling([double]$d.judul.ukuran * 1.5)
  }

  $kertas = @{ A4 = 9; F4 = 14; Legal = 5; Letter = 1; A3 = 8 }
  $ukuran = @{ A4 = @(595, 842); F4 = @(612, 936); Legal = @(612, 1008); Letter = @(612, 792); A3 = @(842, 1191) }
  $k = [string]$d.kertas
  $tegak = $d.arah -ne "landscape"
  $mKiri = $xl.CentimetersToPoints([double]$d.margin.kiri)
  $mKanan = $xl.CentimetersToPoints([double]$d.margin.kanan)
  $lebar = 0.0
  foreach ($c in $cols) { $lebar += [double]$s.Columns.Item($c).Width }
  $muat = [double]$ukuran[$k][$(if ($tegak) { 0 } else { 1 })] - $mKiri - $mKanan
  $min = [int]$d.skalaMin
  $pas = if ($lebar -gt 0) { [int][math]::Floor(98 * $muat / $lebar) } else { 100 }
  $skala = [math]::Max($min, [math]::Min(100, $pas))

  $s.ResetAllPageBreaks()
  $ps = $s.PageSetup
  $ps.PrintArea = (Get-Blok $s $atas $kiri $akhir $kanan).Address()
  $ps.PrintTitleColumns = ""
  $ps.PrintTitleRows = '$' + $hdr + ':$' + $hdrAkhir
  try { $ps.PaperSize = $kertas[$k] } catch { throw "Printer default tidak mendukung kertas $k." }
  $ps.Orientation = $(if ($tegak) { 1 } else { 2 })
  $ps.TopMargin = $xl.CentimetersToPoints([double]$d.margin.atas)
  $ps.BottomMargin = $xl.CentimetersToPoints([double]$d.margin.bawah)
  $ps.LeftMargin = $mKiri
  $ps.RightMargin = $mKanan
  $ps.HeaderMargin = $xl.CentimetersToPoints(0.5)
  $ps.FooterMargin = $xl.CentimetersToPoints(0.5)
  $ps.CenterHorizontally = $true
  $ps.Zoom = $skala

  $s.ExportAsFixedFormat(0, $pdf, 0, $true, $false)
  $salinan.Close($false); $salinan = $null
  Invoke-Item -LiteralPath $pdf -ErrorAction SilentlyContinue

  $huruf = @($cols | ForEach-Object { $ws.Cells.Item(1, $_).Address($false, $false) -replace "\d", "" })
  Send-Hasil @{ file = $pdf; sheet = [string]$ws.Name; kolom = $huruf; barisHeader = $hdr - $n; judul = $judul; kertas = $k; arah = $(if ($tegak) { "portrait" } else { "landscape" }); skala = $skala; lebihDariSatuHalamanLebar = ($pas -lt $min) }
} catch {
  $pesan = $_.Exception.Message
  if ($pesan -match "0x800AC472|0x80010001|rejected") { $pesan = "Excel sedang sibuk. Selesaikan pengetikan di sel (Enter atau Esc), tutup dialog, lalu coba lagi." }
  Send-Hasil @{ error = $pesan }
} finally {
  if ($salinan) { try { $salinan.Close($false) } catch { } }
  if ($xl) {
    try { if ($asli) { $asli.Activate() } } catch { }
    try { $xl.ScreenUpdating = $layar; $xl.DisplayAlerts = $alerts } catch { }
  }
}
