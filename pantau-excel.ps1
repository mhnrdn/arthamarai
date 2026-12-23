# Membaca file Excel yang sedang aktif, untuk Agenda di Dikon. Hanya membaca, tidak mengubah apa pun.
# Dijalankan server Dikon hanya kalau pencatatan dinyalakan pemilik laptop. Berhenti sendiri kalau server mati.
# Hasilnya dikirim ke server di komputer ini lewat stdout: satu baris JSON setiap jeda.
param([int]$Induk, [int]$Jeda = 60)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Web.Extensions
$json = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$json.MaxJsonLength = 50MB
$out = [Console]::OpenStandardOutput()
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Send-Baris($h) {
  $b = $utf8.GetBytes($json.Serialize($h) + "`n")
  $out.Write($b, 0, $b.Length)
  $out.Flush()
}

function Read-Excel {
  $com = New-Object System.Collections.ArrayList
  try {
    try { $x = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch { return @{ tutup = $true } }
    [void]$com.Add($x)
    $wb = $x.ActiveWorkbook
    if ($null -eq $wb) { return @{ tutup = $true } }
    [void]$com.Add($wb)
    $h = @{ path = [string]$wb.FullName; nama = [string]$wb.Name; sheet = ""; sel = "" }
    $ws = $x.ActiveSheet
    if ($null -eq $ws) { return $h }
    [void]$com.Add($ws)
    $h.sheet = [string]$ws.Name
    $sel = $x.ActiveCell
    if ($null -eq $sel) { return $h }
    [void]$com.Add($sel)
    $h.sel = [string]$sel.Address($false, $false)
    $ur = $ws.UsedRange; [void]$com.Add($ur)
    $nr = [int]$ur.Rows.Count; $nc = [math]::Min([int]$ur.Columns.Count, 30)
    $nr = [math]::Min($nr, [int][math]::Floor(30000 / $nc))
    $rg = $ur.Resize($nr, $nc); [void]$com.Add($rg)
    $f = $rg.Formula
    if ($f -isnot [array]) { $f = @([string]$f) }
    $h.baris = $nr; $h.kolom = $nc; $h.isi = $f
    # Tanda tangan format: lebar kolom, warna, tebal, format angka, perataan, dan garis.
    $g = New-Object System.Collections.ArrayList
    for ($c = 1; $c -le [math]::Min($nc, 15); $c++) {
      $k = $rg.Columns.Item($c); [void]$com.Add($k)
      [void]$g.Add("$($k.ColumnWidth)|$($k.Interior.Color)|$($k.Font.Bold)|$($k.NumberFormat)|$($k.HorizontalAlignment)|$($k.Borders.LineStyle)")
    }
    for ($r = 1; $r -le [math]::Min($nr, 12); $r++) {
      $k = $rg.Rows.Item($r); [void]$com.Add($k)
      [void]$g.Add("$($k.RowHeight)|$($k.Interior.Color)|$($k.Font.Bold)|$($k.Font.Size)")
    }
    $h.gaya = $g.ToArray()
    return $h
  } catch {
    # Excel menolak dibaca saat pengguna sedang mengetik di sel atau ada dialog terbuka.
    return @{ sibuk = $true }
  } finally {
    # Lepaskan semuanya supaya Excel bisa ditutup dengan normal.
    foreach ($o in $com) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
    $x = $wb = $ws = $sel = $ur = $rg = $k = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  }
}

while ($true) {
  Send-Baris (Read-Excel)
  for ($i = 0; $i -lt $Jeda; $i += 2) {
    Start-Sleep -Seconds ([math]::Min(2, $Jeda))
    if ($Induk -and -not (Get-Process -Id $Induk -ErrorAction SilentlyContinue)) { exit }
  }
}
