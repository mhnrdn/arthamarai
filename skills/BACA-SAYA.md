# Skill bersama

Setiap folder di sini adalah satu skill. Semua pengguna Dikon menerimanya setelah klik **Update**.

## Menambah skill
1. Buat folder dengan nama huruf kecil, angka, atau tanda hubung, mis. `opname-progres`. Nama itu menjadi perintah `/opname-progres`.
2. Di dalamnya buat file `SKILL.md`:

```markdown
---
title: Opname progres
description: Kapan skill ini dipakai (satu atau dua kalimat).
version: 1.0
---
Langkah-langkah yang harus diikuti AI.
```

3. Simpan ke branch `main` (di GitHub: **Add file**, lalu **Commit changes**). Rilis dibuat otomatis beberapa menit kemudian.

## Perhatian
- Repositori ini **publik**. Jangan menaruh harga, data proyek, nama klien, atau kata sandi.
- Nama file hanya huruf, angka, spasi, titik, `_`, dan `-`. File atau folder berawalan `_` atau `.` tidak ikut dirilis.
- Seluruh paket update dibatasi 30 MB.
- Skill pribadi atau kantor dengan nama yang sama didahulukan daripada yang di sini.
