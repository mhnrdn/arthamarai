---
title: Periksa BQ/RAB
description: Memeriksa BQ atau RAB - rumus rusak, jumlah dan total tidak cocok, item ganda, satuan keliru, volume atau harga kosong. Pakai saat diminta memeriksa, mengecek, audit, atau mencari kesalahan di BQ/RAB.
version: 1.0
---
Prinsip: hanya membaca. Jangan memperbaiki apa pun sebelum pengguna menyetujui daftar perbaikannya. Jangan menebak angka yang kosong.

1. `get_workbook_overview`, lalu tentukan sheet BQ dan sheet rekap. Kalau ada beberapa kandidat, tanya pengguna.
2. Jalankan `check_boq` di setiap sheet BQ. Cocokkan `kolom` dan `baris_judul` di hasilnya dengan isi sheet. Kalau salah, ulangi dengan `columns` dan `header_row`.
3. Periksa rekap: setiap angka harus merujuk ke subtotal di sheet BQ lewat rumus (`trace_formula`). PPN dihitung sekali saja, dan tarifnya ada di satu sel.
4. Laporkan:
   - kesimpulan satu kalimat: berapa yang salah, berapa yang perlu dicek;
   - tabel yang **salah** (sel, masalah, seharusnya), dari dampak rupiah terbesar;
   - yang **perlu dicek**, dikelompokkan per jenis, maksimal 10 contoh per jenis.
5. Item ganda, harga berbeda, dan satuan berbeda bukan pasti salah (bisa beda lokasi atau spesifikasi). Sebut sebagai "perlu dicek".
6. Tawarkan perbaikan. Setelah disetujui: tulis rumus, bukan angka, lalu jalankan `check_boq` lagi dan sebutkan sisa temuannya.
