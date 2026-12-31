# Dikon — Add-in Excel dengan 9Router

Panel chat AI di samping Excel. AI bisa membaca, menganalisis, dan mengubah workbook Anda.
Model AI-nya diambil dari **9Router** yang berjalan di laptop Anda (`http://localhost:20128/v1`).

Sebelumnya bernama ArthamarAI. Folder data (`.arthamarai`), folder pemasangan, nama berkas update, dan alamat repositori sengaja
tetap memakai nama lama supaya pemasangan yang sudah ada tetap menerima update.

## Kemampuan

| Alat | Fungsi |
|---|---|
| Lihat struktur workbook | Daftar sheet, header, tabel, grafik, pivot, named range, seleksi |
| Baca range | Nilai dan rumus (range besar dibaca per bagian) |
| Tulis range | Isi nilai atau rumus (`=SUM(...)`) |
| Hapus range | Isi, format, atau keduanya |
| Format | Font, tebal/miring/garis bawah, warna, format angka (mis. `"Rp" #,##0`), perataan, border (sisi, jenis, ketebalan, warna), lebar kolom, tinggi baris |
| **Gabung sel** | Merge/unmerge, untuk judul dan header bertingkat |
| **Tata letak sheet** | Lebar kolom dan tinggi baris satu per satu, gridline, freeze panes |
| Sheet baru, tabel, grafik, pivot table | Membuat objek-objek tersebut |
| Cari nilai | Mencari teks di seluruh workbook |
| Pilih range | Menunjukkan lokasi ke Anda |
| **Lacak rumus** | Sel yang dipakai sebuah rumus (*precedents*) dan sel yang terpengaruh bila sebuah sel diubah (*dependents*), sampai 3 tingkat |
| **Urutkan** | Berdasarkan satu atau beberapa kolom (huruf kolom atau nama header) |
| **Filter** | AutoFilter pada range biasa atau tabel Excel |
| **Sisipkan / hapus** | Sel, baris (`5:7`), atau kolom (`C:D`). Menghapus **selalu** minta persetujuan Anda |
| **Conditional formatting** | Berdasarkan nilai, teks, top/bottom, color scale, data bar, atau rumus |
| **Validasi data** | Dropdown list, batas angka, tanggal, panjang teks, atau rumus |
| **Baca / impor lampiran** | Membaca file yang Anda lampirkan, atau memasukkannya ke workbook |
| **Pengaturan cetak** | Margin (cm), ukuran kertas (A4, F4/Folio, Letter, dll.), orientasi, fit to page, skala, area cetak, baris/kolom judul berulang, header/footer, posisi tengah halaman, gridline/heading cetak, page break |
| **Kelola sheet** | Ganti nama, warna tab, sembunyikan/tampilkan, pindah urutan, salin, aktifkan. Menghapus sheet **selalu** minta persetujuan |
| **Hide & group** | Sembunyikan/tampilkan baris dan kolom, group/ungroup, ciutkan/buka |
| **Format tambahan** | Rotasi teks, shrink to fit, cell style bawaan (Heading 1, Total, Good/Bad, Currency, dll.), kunci/buka sel untuk proteksi |
| **Salin / pindah** | Salin semua, nilai saja, format saja (seperti Format Painter), atau rumus saja; transpose; pindahkan (cut) |
| **Hyperlink** | Ke situs, email, atau lokasi lain di workbook |
| **Named range** | Lihat, buat, hapus |
| **Proteksi sheet** | Proteksi/buka proteksi **tanpa password**. Password ditambahkan manual lewat Review → Protect Sheet |
| **Komentar** | Lihat, tambah, hapus |
| **Cari & ganti** | Seperti Ctrl+H, di range, satu sheet, atau seluruh workbook |
| **Hapus duplikat** | Berdasarkan kolom tertentu |
| **Autofill** | Isi rumus ke bawah, deret angka, tanggal, bulan, hari kerja |
| **Kalkulasi** | Mode Otomatis/Manual, hitung ulang |
| **Ubah tabel** | Nama, style, total row, banded rows, kolom terhitung baru, resize, ubah ke range biasa |
| **Ubah grafik** | Judul, jenis, legenda, label data, judul sumbu, ukuran, posisi, warna seri, hapus |
| **Sisipkan gambar** | Memasang gambar lampiran (mis. logo atau stempel) ke sheet |

Setiap perubahan tampil sebagai kartu di chat. Kebanyakan perubahan punya tombol **Batalkan**.
Perubahan format dan penghapusan sel tidak bisa dibatalkan lewat tombol itu; pakai Ctrl+Z di Excel.
Aktifkan **"Minta persetujuan sebelum AI mengubah workbook"** di Pengaturan bila ingin menyetujui setiap perubahan.

Walaupun pilihan itu mati, persetujuan **selalu** diminta untuk rumus atau tautan yang menuju ke luar (mis. `WEBSERVICE`, `HYPERLINK`,
alamat web atau folder jaringan), impor file Excel, dan cari-ganti yang mengubah rumus. Isi sel atau lampiran bisa saja berisi
perintah titipan untuk AI, jadi tolak bila Anda tidak memintanya.

### Yang tidak bisa dilakukan

Fitur Excel berikut **tidak tersedia** di API resmi add-in (Office.js), jadi tidak bisa dilakukan AI:
- Text to Columns, Goal Seek, Solver, Scenario/Data Table
- Sparklines dan SmartArt
- Mencetak langsung dan Print Preview
- Mengganti tema workbook (warna dan font tema)
- Menjalankan atau membuat macro (VBA)
- Proteksi dengan password (sengaja tidak dibuat, supaya Anda tidak terkunci)

### Pelacakan rumus

Pelacakan memakai fitur bawaan Excel. Bila Excel Anda belum menyediakannya, add-in membaca teks rumus sebagai cadangan.
Cara cadangan ini perkiraan saja: named range, referensi tabel (`Tabel1[Kolom]`), dan `INDIRECT` tidak ikut dilacak.

### Gambar dan screenshot (meniru contoh)

Kirim screenshot sebagai contoh, lalu minta AI membuat tabel, form, atau laporan yang mirip:

1. Ambil screenshot dengan **Win+Shift+S**.
2. Klik kotak chat, lalu tekan **Ctrl+V**. Bisa juga lewat 📎 atau seret file PNG/JPG ke panel.
3. Tulis permintaan, misalnya *"Buatkan tabel seperti di gambar ini di sheet baru, total pakai rumus"*.

AI akan mengisi teks dan rumus, menggabungkan sel, lalu mengatur warna, border, font, lebar kolom, dan tinggi baris sesuai gambar.

Yang perlu diketahui:
- **Model harus bisa membaca gambar.** Di Pengaturan, model seperti ini bertanda *"bisa membaca gambar"*. Kalau model yang dipilih tidak bisa, panel menolak mengirim dan meminta Anda ganti model.
- Hasilnya **mirip, tidak persis**: warna dan ukuran diperkirakan dari gambar, dan teks kecil atau buram bisa salah terbaca. Di akhir, AI akan menyebutkan bagian yang tidak bisa ditiru persis.
- Gambar besar otomatis diperkecil (sisi terpanjang maks. 2000 px).
- Gambar tidak ikut tersimpan di riwayat chat.

### Lampiran file

Klik ikon 📎, seret file ke panel, atau tempel (Ctrl+V). Format yang didukung:
- **Gambar (PNG, JPG, WebP, GIF, BMP)**: lihat bagian di atas.
- **CSV / TSV**: pemisah `,` `;` atau tab dikenali otomatis. Nomor dengan nol di depan (mis. `0812…`) tetap sebagai teks.
- **TXT, JSON, MD, XML, LOG, SQL**: dibaca sebagai teks.
- **Excel (.xlsx, .xlsm, .xls, .ods)**: isi setiap sheet dibaca. File .xlsx/.xlsm bisa diimpor lengkap dengan format dan rumusnya.

Hanya 20.000 karakter pertama yang langsung dikirim ke AI. Sisanya dibaca AI bila perlu.
Membaca file Excel membutuhkan internet, karena pustaka pembacanya (SheetJS) dimuat dari `cdn.sheetjs.com`.
Ukuran file maksimal 25 MB.

### Riwayat chat

Percakapan tersimpan otomatis. Klik ikon jam untuk membuka, melanjutkan, atau menghapus percakapan lama.
Riwayat menyimpan maks. 30 percakapan terakhir, beserta nama workbook-nya.
File lampiran dan tombol **Batalkan** tidak ikut tersimpan.

### Skills, memory, dan belajar
Buka ikon buku di atas panel.
- **Skills**: prosedur kerja yang diikuti AI. Bawaan: *Periksa BQ/RAB*, *Harga satuan AHSP*, *Buat format BQ*. Ketik `/` di kolom
  chat untuk memilih, atau biarkan AI memilih sendiri. Skill bisa ditambah, diubah, dan dikembalikan ke versi sebelumnya.
- **Memory**: hal yang selalu diingat, untuk semua workbook atau satu workbook saja.
- **Pelajari sekarang**: model peninjau (boleh berbeda dari model harian) membaca catatan permintaan dan koreksi Anda, lalu mengusulkan
  aturan baru. Teks yang akan dikirim ditampilkan dulu dan sudah disamarkan. Tidak ada yang disimpan tanpa persetujuan Anda.
- **Folder skill kantor**: folder OneDrive/SharePoint yang tersinkron. Skill dibaca dari subfolder `Resmi/<nama-skill>/SKILL.md`.
- Semua data ada di `%USERPROFILE%\.arthamarai`, dan tidak ikut terhapus saat update.

### BQ dan AHSP
- Pemeriksaan BQ dilakukan kode, bukan perkiraan AI: rumus rusak, jumlah tidak cocok, item yang tidak ikut terjumlah, item ganda, dan lain-lain.
- Koefisien AHSP 2026 (SE DJBK 47/SE/Dk/2026) diambil dari berkas basis data yang lokasinya diisi di panel Skills & Memory.
  Berkas itu tidak termasuk di paket ini. Analisa hanya ditulis otomatis kalau koefisiennya cocok dengan teks halaman dokumen;
  selain itu AI menyebut halamannya untuk Anda cocokkan. Bina Marga (Lampiran V) belum bisa ditulis otomatis.

### AI Agent (MCP)
Agent lain di komputer yang sama (Claude Code, Codex, OpenCode, Command Code, Antigravity, Hermes) bisa mengelola workbook yang terbuka.
1. Di panel: Pengaturan > **AI Agent (MCP)** > centang *Izinkan*. Bawaannya mati.
2. Salin konfigurasi agent Anda dari bagian itu, tempel, lalu jalankan ulang agent.
3. Excel dan panel Dikon harus tetap terbuka.

Perintah agent muncul sebagai kartu di panel, dengan tombol **Batalkan**. Perubahan berisiko (rumus yang mengirim data ke luar, hapus,
gabung sel, ganti massal, proteksi) menunggu **Setujui**; tidak dijawab 4 menit berarti ditolak. Akses memakai token di
`%USERPROFILE%\.arthamarai\agen-token`. Hermes yang berjalan di WSL memakai path `/mnt/c/...` untuk `node.exe`.

### Daftar Harga (DHS)
Buka halaman **Fitur** (ikon kotak empat di atas), klik **Daftar Harga** (atau minta di chat), pilih sheet BQ, lalu *Buat / perbarui*.
- Item dengan uraian dan satuan sama mendapat kode sama (`ITM-001`) di kolom A; kolom baru disisipkan bila A sudah terisi.
- Sheet **DHS**: Kode, Uraian, Satuan, Total Volume, Harga Satuan, Keterangan, Status. Isi harga di sini; harga di BQ memakai VLOOKUP.
- Harga lama di BQ dipindah ke DHS. Item yang harganya beda-beda tidak diubah sampai Anda mengisi harga di DHS.
- Harga BQ yang berupa rumus sendiri (mis. ke AHSP) dipertahankan, dan DHS menarik dari sana.
- Sheet **Cek Item Mirip**: isi `ya` pada pasangan yang sama, lalu jalankan lagi.
- Jalankan lagi setelah BQ berubah: kode dan harga tetap; item yang hilang ditandai *tidak dipakai*.

### Cetak PDF
Contoh: *"buat PDF kolom Uraian, Satuan, Volume"*, *"buat PDF kolom A:D"*, atau blok kolomnya lalu *"buat PDF"*.
- Hanya Excel desktop di Windows. Yang diformat salinan sementara; workbook asli tidak berubah.
- Judul diambil dari sel di atas tabel (logo atau gambar di atas tabel tidak ikut). Baris header diulang di tiap halaman.
- Bawaan: A4 potret, margin atas 2, kiri 2, bawah 1, kanan 1 cm, skala minimal 75%, Arial Narrow 11, judul Arial Black 12,
  header biru muda bergaris bawah ganda. Tombol dan pengaturannya di halaman **Fitur**; bisa juga disebutkan di chat.
- PDF disimpan di folder workbook (workbook belum disimpan atau di OneDrive web: Dokumen\Dikon PDF), lalu dibuka.

### Context percakapan
Di bawah kotak chat: model, pilihan **effort**, dan bar context (terpakai / batas). Tanda ± berarti perkiraan.
- Mendekati 80%, bagian lama percakapan diringkas otomatis. Klik bar untuk meringkas sekarang. Rincian yang tidak masuk ringkasan hilang dari ingatan AI.
- Batas context diambil dari daftar model; bila tidak ada, dianggap 128K. Ubah di Pengaturan.

### Lanjut otomatis
Bila jawaban terpotong batas panjang model, sambungan putus, atau AI bilang akan mengerjakan sesuatu tapi berhenti, Dikon melanjutkan sendiri (maksimal 3 kali berturut-turut), lalu menampilkan tombol **Lanjutkan**. Satu permintaan boleh sampai 90 langkah; sesudah itu tombol **Lanjutkan** muncul.

### Antrian pesan
Saat AI masih bekerja, ketik pesan lalu Enter: pesan masuk antrian dan dibaca AI pada langkah berikutnya. Perubahan workbook yang belum dijalankan ditahan supaya disusun ulang. **Kirim sekarang** memotong jawaban yang sedang dibuat; **Stop** menghentikan semuanya dan mengembalikan antrian ke kotak ketik.

### Cleaning File
Fitur → **Analisa file ini** (Excel desktop Windows, file sudah disimpan). Laporan lalu centang: kecilkan gambar, putuskan link (bawaan hanya yang filenya tidak ditemukan), hapus nama rusak, Cell Style tak dipakai, format di area kosong, Conditional Formatting dobel, objek tak terlihat, koneksi data, cache pivot, simpan `.xlsb`. Hasilnya `nama - bersih.xlsx`; **file asli tidak diubah**. Periksa salinannya sebelum mengganti file asli.

### Lompat ke sel
Rujukan seperti `Hasil Review!H59` atau `B2:D9` di jawaban AI menjadi tombol; klik untuk menuju sel itu di Excel.

### Salin tabel
Setiap tabel di jawaban AI punya tombol **Salin tabel**; tempel di Excel, isinya tetap per sel.

### Tema
Pengaturan → **Tema**: Terang (bawaan, putih), Gelap, atau Ikuti sistem.

### Backup skill dan memory
Saat pertama dibuka, user memilih folder backup (disarankan OneDrive). Skill pribadi, memory, aturan, dan bahan belajar disalin otomatis setiap berubah (30 versi per komputer). Di halaman Fitur: pulihkan dari backup, export skill (`.dikonskill`), dan import skill. API key dan riwayat chat tidak ikut.

### Pengguna aktif
Angka di samping nama Dikon menunjukkan pengguna aktif 24 jam terakhir; klik untuk melihat daftarnya di halaman Fitur. Nama dibaca dari akun Office yang login, tanpa isian; bila tidak ada akun, tampil `Belum login Office (nama PC)`. Daftar **tidak dikunci**: siapa pun yang tahu alamat Worker bisa membacanya. Butuh Worker Cloudflare (`cloudflare/README.md`); selama `ALAMAT` di `aktif.js` kosong, fitur ini mati.

### Skill bersama dan basis data AHSP
Folder `skills/` dibagikan ke semua pengguna lewat tombol Update (cara menambah: `skills/BACA-SAYA.md`). Basis data AHSP 2026 sudah disertakan; lokasi yang diisi di Pengaturan data tetap didahulukan.

### Batalkan sekaligus
Kalau satu permintaan menghasilkan dua perubahan atau lebih, muncul tombol **Batalkan semua perubahan** di bawah jawaban. Urutannya
dari yang terakhir. Edit tangan di sel yang sama setelah permintaan itu ikut tertimpa. Perubahan yang tidak punya tombol Batalkan
(mis. hapus duplikat) tetap tidak bisa dibatalkan; jumlahnya disebutkan.

### Bandingkan BQ (tambah kurang)
Contoh: *"Bandingkan BQ di sheet Kontrak dengan sheet Revisi"*. BQ dari file lain: lampirkan dulu, lalu minta diimpor.
- Item dipasangkan oleh kode: bagian + uraian + satuan. Uraian yang diganti namanya muncul sebagai *item dihapus* dan *item baru*.
- Hasil di sheet baru: volume, harga, dan jumlah berdampingan, kolom Tambah/Kurang, total, dan selisih. Angkanya rumus ke sheet sumber.
- Baris bernilai tanpa satuan, volume, dan harga (mis. lumpsum yang hanya berisi jumlah) tidak ikut; AI akan menyebutkannya.

### Agenda dan laporan kegiatan
Ikon kalender di atas panel. Pencatatan **menyala secara bawaan**; panel memberi tahu pemilik laptop, dan bisa dimatikan di tab ini.
- Setiap menit Dikon membaca file Excel yang sedang aktif, juga saat panel tertutup, dan menulis agenda `PROYEK - aktivitas`.
- Nama proyek diambil dari folder berpola `24-07 NAMA PROYEK`. Bisa diganti sekali untuk semua file di folder itu.
- Aktivitas adalah tebakan dari nama file, sheet, dan jenis perubahan. Bisa diubah, dan kegiatan di luar Excel bisa ditambah sendiri.
- Centang agenda yang perlu dilaporkan, lalu *Buat laporan Excel*. Hasilnya di `Documents\Laporan Dikon`.
- Yang disimpan (di `%USERPROFILE%\.arthamarai\agenda`): nama dan lokasi file, nama sheet, jam, jumlah perubahan per jenis. Isi sel tidak
  disimpan, dan tidak ada yang dikirim ke luar laptop. File atau folder tertentu bisa dikecualikan.

### Update
Update **wajib** (diperiksa saat panel dibuka dan tiap 1 menit): kalau ada versi baru, panel terkunci sampai tombol **Update** diklik. Tanpa internet, Dikon tetap bisa dipakai.
Kalau pemasangan update gagal, muncul tombol *Lanjut sementara*.

Rilis dibuat otomatis oleh GitHub Actions (`.github/workflows/rilis.yml`) setiap ada perubahan program di `main`. Syaratnya satu kali:
simpan isi `kunci-rahasia.pem` sebagai secret `ARTHAMARAI_KUNCI` di **Settings > Secrets and variables > Actions**.
Siapa pun yang bisa menulis ke `main` bisa mengirim program ke semua laptop, jadi batasi aksesnya.

Update juga bisa diperiksa lewat Pengaturan > *Periksa update*. Paket update diperiksa tanda tangannya, dan versi lama
dipakai lagi kalau versi baru gagal menyala.

Rilis manual (bila Actions tidak dipakai): naikkan `version.json`, jalankan `node rilis/buat-rilis.js "catatan"`, lalu
`gh release create v<versi> rilis/keluar/*`.

## Kebutuhan

- Windows dengan Excel Microsoft 365 (desktop)
- Node.js 18 atau lebih baru
- 9Router berjalan, plus API key dari dashboard 9Router

## Pemasangan (sekali saja)

> Letakkan folder ini di lokasi tetap dulu (mis. `Documents\excel-ai-addin`).
> Excel menyimpan lokasi `manifest.xml`, jadi kalau folder dipindah, jalankan `install.ps1` lagi.

1. Buka PowerShell di folder ini, lalu jalankan:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install.ps1
   ```
   Script ini:
   - memasang sertifikat HTTPS untuk `localhost`. Windows akan bertanya apakah sertifikat boleh dipasang; pilih **Yes**.
   - mendaftarkan add-in ke Excel.
2. Jalankan **`start.cmd`**. Biarkan jendela hitamnya terbuka.
3. Tutup lalu buka lagi Excel. Di tab **Home**, klik tombol **Dikon** (paling kanan).
4. Di panel, buka **Pengaturan** (ikon roda gigi):
   - tempel **API key 9Router**,
   - pilih **Model**. Daftarnya hanya berisi model yang mendukung *tools*,
   - klik **Tes koneksi**, lalu **Simpan**.

## Pemakaian sehari-hari

1. Pastikan 9Router berjalan.
2. Jalankan `start.cmd`. Supaya menyala otomatis setiap masuk ke Windows, jalankan sekali `powershell -ExecutionPolicy Bypass -File .\autostart.ps1` (hapus dengan `-Hapus`). Server lalu berjalan tanpa jendela; pakai `Nyalakan-Ulang.cmd` atau `Matikan.cmd` untuk mengaturnya, dan lihat `log\server.log` kalau ada error.
3. Buka Excel, lalu klik **Dikon**.

Contoh permintaan:
- "Jelaskan isi workbook ini"
- "Hitung total penjualan per bulan di sheet Data, taruh hasilnya di sheet baru"
- "Kenapa F12 hasilnya #REF!? Perbaiki"
- "Buat pivot table total Nilai per Wilayah"
- "Format kolom C sebagai Rupiah dan buat grafik batang dari A1:C13"
- "Dari mana angka laba bersih di Ringkasan!F20 berasal?"
- "Kalau saya ubah asumsi inflasi di Asumsi!C4, sel mana saja yang ikut berubah?"
- "Urutkan data berdasarkan Total terbesar, lalu tandai merah yang di bawah 1 juta"
- "Buat dropdown Wilayah di kolom D dari daftar di sheet Master"
- (lampirkan CSV) "Impor file ini ke sheet baru lalu buat pivot per produk"
- (tempel screenshot) "Buatkan format RAB seperti gambar ini, kolom Jumlah = Volume × Harga"
- "Atur sheet ini untuk dicetak A4 landscape, margin 2 cm, muat 1 halaman lebar, baris 1–3 berulang di tiap halaman, footer nomor halaman"
- "Ganti nama Sheet1 jadi RAB dan warnai tabnya hijau"
- "Rapikan sheet ini: header tebal latar biru muda, border tipis, angka format ribuan, lebar kolom pas, freeze baris header"
- "Kunci semua sel kecuali kolom input D, lalu proteksi sheet"
- "Ganti semua 'Jkt' menjadi 'Jakarta' di seluruh workbook"

Tips: pilih (blok) range di Excel sebelum bertanya. AI otomatis tahu seleksi Anda.

## Paket portable untuk komputer lain

Buat paket ZIP yang membawa Node.js lengkap (node, npm) **dan 9Router** dari komputer ini, sehingga komputer tujuan tidak perlu memasang apa pun sendiri. Data dan akun 9Router Anda tidak ikut dikemas. Tambahkan `-Tanpa9Router` untuk paket kecil tanpa 9Router.
```powershell
powershell -ExecutionPolicy Bypass -File .\build-portable.ps1
```
Hasilnya `Documents\Dikon-Portable.zip` (sekitar 32 MB). Di komputer tujuan:
1. Ekstrak ZIP.
2. Klik dua kali `Pasang.cmd` dan pilih **Yes** pada peringatan sertifikat.
3. Buka ulang Excel, lalu isi penyedia API di ⚙️ Pengaturan.

Paket dipasang ke `%LOCALAPPDATA%\Programs\ArthamarAI`, dan server serta 9Router menyala otomatis (di latar belakang, tanpa jendela) setiap kali masuk ke Windows. Kalau komputer itu sudah punya 9Router dengan autostart sendiri, 9Router itu yang dipakai. Untuk melepasnya, jalankan `Lepas.cmd` di folder itu. Petunjuk lengkap ada di `BACA-SAYA.txt` dalam paket.

## Memakai penyedia API lain (tanpa 9Router)

Di ⚙️ Pengaturan, bagian **Penyedia API**:
1. Klik **+ Penyedia baru**.
2. Isi **Nama penyedia**, **Alamat API** (base URL berformat OpenAI), dan **API key**. Alamat siap pakai bisa dipilih langsung dari kolom Alamat API:
   - **Command Code:** `https://api.commandcode.ai/provider/v1` (API key diawali `user_...`, dari commandcode.ai/studio)
   - **OpenRouter:** `https://openrouter.ai/api/v1`
   - **9Router lokal:** `http://localhost:20128/v1` (atau kosongkan)

   Model yang tidak mendukung `/chat/completions` otomatis disembunyikan dari daftar.
3. Klik **Muat daftar model**, pilih model, klik **Tes koneksi**, lalu **Simpan**.

Pindah penyedia cukup dengan memilihnya dari daftar. Setiap penyedia menyimpan API key dan modelnya sendiri. Kosongkan alamat API untuk memakai 9Router lokal.

Syarat: penyedia harus mendukung `/chat/completions` format OpenAI **dengan tools (function calling)**. Penyedia yang hanya memakai format lain (mis. format Anthropic) tidak bisa dipakai langsung. Kalau penyedia tidak punya `/models`, ketik nama modelnya secara manual.

## Pengaturan lanjutan

- Port berbeda untuk 9Router:
  ```powershell
  $env:NINEROUTER_URL="http://localhost:20128/v1"; node server.js
  ```
- Server add-in memakai port **3210**. Kalau ingin mengganti, ubah juga semua `3210` di `manifest.xml`, lalu jalankan `install.ps1` lagi.

## Mengatasi masalah

| Masalah | Solusi |
|---|---|
| Panel kosong / "tidak bisa memuat add-in" | Pastikan `start.cmd` berjalan. Buka `https://localhost:3210` di Edge; harus tampil tanpa peringatan sertifikat. |
| Tombol tidak muncul di tab Home | Tutup semua jendela Excel, hapus isi `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`, lalu buka Excel lagi. Atau lewat **Home → Add-ins → Advanced → Developer Add-ins**. |
| "Tidak bisa terhubung ke 9Router" | 9Router belum berjalan, atau alamat/port-nya berbeda. |
| "Missing API key" / 401 | API key belum diisi atau salah di Pengaturan. |
| AI hanya mengobrol, tidak mengubah sel | Model yang dipilih kurang andal memakai *tools*. Coba model lain. |
| "Fitur ini belum didukung oleh versi Excel ini" | Perbarui Excel lewat File → Account → Update Options. |
| "Ditolak oleh Excel: sheet … diproteksi" | Buka proteksi sheet dulu (Review → Unprotect Sheet). |
| Model kecil sering salah memilih alat | Ada 38 alat, dan model kecil bisa bingung. Pakai model yang lebih besar. |
| "Model … tidak bisa membaca gambar" | Pilih model bertanda *"bisa membaca gambar"* di Pengaturan. |
| Error saat mengirim gambar | Beberapa penyedia membatasi ukuran gambar. Coba screenshot area yang lebih kecil, atau ganti model. |

## Privasi

Isi workbook yang dibaca AI dikirim ke 9Router, lalu diteruskan ke penyedia model yang Anda pilih.
Begitu juga isi file dan gambar yang Anda lampirkan.
Jangan gunakan model pihak ketiga untuk data yang sangat rahasia.
API key dan riwayat chat disimpan hanya di penyimpanan lokal panel di komputer ini.

Catatan permintaan untuk proses belajar tersimpan di komputer ini saja (bisa dimatikan atau dihapus di panel Skills & Memory). Catatan itu
baru dikirim ke model peninjau setelah Anda melihat isinya dan menekan tombol kirim. Pemeriksaan update hanya mengambil berkas dari GitHub.

## Melepas add-in

```powershell
powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
```
