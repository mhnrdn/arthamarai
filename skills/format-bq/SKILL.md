---
title: Buat format BQ
description: Membuat atau merapikan format BQ/RAB - penomoran, subtotal, rekap, PPN, terbilang, dan siap cetak. Pakai saat diminta membuat template BQ, menyusun BQ baru, atau merapikan BQ untuk dicetak.
version: 1.0
---
Kalau pengguna punya template atau contoh, ikuti itu dan abaikan susunan bawaan di bawah.

1. Tanyakan yang belum jelas saja: nama proyek, pembagian pekerjaan, tarif PPN, dan sumber harga satuan. Jangan mengisi volume atau harga dengan perkiraan.
2. Sheet BQ, kolom: No | Uraian Pekerjaan | Satuan | Volume | Harga Satuan (Rp) | Jumlah Harga (Rp).
   - Penomoran: I, II untuk divisi; 1, 2 untuk item; a, b untuk rincian.
   - Jumlah Harga = Volume x Harga Satuan, dengan rumus.
   - Setiap divisi ditutup baris "Jumlah ..." memakai SUM yang mencakup semua item divisinya.
3. Sheet Rekap: satu baris per divisi yang merujuk ke jumlah divisi dengan rumus, lalu Jumlah, PPN (tarif di selnya sendiri), Total, Dibulatkan (rumus ROUNDDOWN ke ribuan, kalau diminta), dan Terbilang.
4. Terbilang: baca nilai total, panggil `terbilang`, lalu tulis teksnya. Beri tahu pengguna bahwa teks ini harus diperbarui kalau total berubah.
5. Format: judul tebal di tengah, header berwarna dan dibekukan, garis tabel, volume `#,##0.00`, rupiah `#,##0.00`, uraian dibungkus (wrap).
6. Cetak: A4 tegak, muat satu halaman lebar, baris header berulang, nomor halaman di footer.
7. Jalankan `check_boq` di sheet BQ dan perbaiki yang salah sebelum melapor selesai.
