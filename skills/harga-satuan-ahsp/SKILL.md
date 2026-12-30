---
title: Harga satuan AHSP
description: Menyusun analisa harga satuan pekerjaan berdasarkan AHSP 2026 (SE DJBK 47/SE/Dk/2026). Pakai saat diminta mencari koefisien, membuat analisa harga satuan, atau mengisi harga satuan BQ dari AHSP.
version: 1.1
---
Sumber: basis data `ahsp_kemenpu_2026.db` yang ikut skill ini (kecuali pengguna mengatur basis data lain). Aksesnya lewat `search_ahsp` dan `get_ahsp_item`.

Prinsip: kode, koefisien, dan halaman hanya dari `search_ahsp` dan `get_ahsp_item`, tidak pernah dari ingatan. Harga upah, bahan, dan alat hanya dari pengguna.

1. Pastikan bidangnya. Bangunan gedung = VI (Cipta Karya), irigasi/sungai = IV. Bina Marga (V) tidak bisa disusun otomatis; sampaikan apa adanya.
2. Cari dengan 2-3 kata khas. Kalau tidak ketemu, kurangi kata atau pakai istilah lain (acian, plesteran, bekisting, pembesian).
3. `get_ahsp_item`, lalu bandingkan judul lengkapnya dengan pekerjaan di BQ: satuan, campuran, tebal, mutu, ukuran. Kalau tidak persis sama, jelaskan bedanya dan minta keputusan pengguna.
4. Kalau ada beberapa varian, tampilkan perbedaannya dan minta pengguna memilih.
5. Kalau `cocok_dengan_dokumen` bernilai false, analisa itu tidak bisa ditulis otomatis. Sebutkan halamannya dan minta pengguna mencocokkan dengan dokumen asli.
6. Tanyakan persentase biaya umum dan keuntungan, serta letak daftar harga upah dan bahan. Jangan mengasumsikan.
7. `write_ahsp_analysis` di sheet analisa (area kosong). Isi `price_range` kalau daftar harganya ada. Satu baris kosong di antara analisa.
8. Periksa kesesuaian satuan harga dengan satuan koefisien, misalnya OH dan jam, kg dan zak. Kalau berbeda, hentikan dan sampaikan.
9. Hubungkan harga satuan ke BQ dengan rumus ke `unit_price_cell`, bukan menyalin angkanya.
10. Laporkan kode, halaman sumber, sel hasil, dan harga yang belum ditemukan. Sebutkan bahwa koefisien berasal dari ekstraksi dokumen, jadi item bernilai besar perlu dicocokkan dengan halaman aslinya.
