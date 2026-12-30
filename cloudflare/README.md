# Memasang penghitung pengguna aktif di Cloudflare

Dilakukan sekali oleh admin. Nama menu Cloudflare bisa sedikit berbeda.

1. Masuk ke dash.cloudflare.com.
2. **Storage & Databases → D1 → Create database**. Nama: `dikon`.
3. **Workers & Pages → Create → Worker** (Hello World). Nama: `dikon-aktif`. **Deploy**.
4. **Edit code**: hapus isinya, tempel seluruh isi `worker.mjs`, lalu **Deploy**.
5. Di Worker itu, **Settings → Bindings → Add → D1 database**. Variable name: `DB`, database: `dikon`.
6. Salin alamat Worker (`https://dikon-aktif.<akun>.workers.dev`) dan isikan di `aktif.js` (`ALAMAT`).

Daftar tidak dikunci: siapa pun yang tahu alamat ini bisa membaca nama pengguna. Untuk menghentikan, hapus Worker.
