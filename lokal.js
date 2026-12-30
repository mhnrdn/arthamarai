// Data lokal Dikon: skills, memory, bahan belajar, dan basis data AHSP.
// Disimpan di %USERPROFILE%\.arthamarai (di luar folder program), jadi tidak ikut ZIP dan tidak hilang saat update.
"use strict";
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFile } = require("child_process");

const DATA = process.env.ARTHAMARAI_DATA || path.join(os.homedir(), ".arthamarai");
const BAWAAN = path.join(__dirname, "skills");
const PRIBADI = path.join(DATA, "skills");
const MAX_SKILL = 16000; // karakter
const MAX_ATURAN = 30; // per skill
const MAX_MEMORY = 60; // per kelompok
const MAX_BAHAN = 300;

class Salah extends Error {}

// ---------- file JSON + cadangan versi ----------
function bacaJson(nama, awal) {
  const file = path.join(DATA, nama);
  if (!fs.existsSync(file)) return awal;
  try {
    return JSON.parse(fs.readFileSync(file, "utf8"));
  } catch (e) {
    throw new Salah(`File ${file} rusak dan tidak ditimpa. Perbaiki atau pindahkan file itu.`);
  }
}

function tulis(file, isi) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  const tmp = `${file}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, isi);
  fs.renameSync(tmp, file);
}
const tulisJson = (nama, v) => tulis(path.join(DATA, nama), JSON.stringify(v, null, 1));

const idBaru = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const teksWajib = (v, max, nama) => {
  const s = String(v ?? "").trim();
  if (!s) throw new Salah(`${nama} kosong.`);
  if (s.length > max) throw new Salah(`${nama} terlalu panjang (maks. ${max} karakter).`);
  return s;
};

// ---------- pengaturan ----------
function config() {
  return { folderKantor: "", ahspDb: "", ...bacaJson("config.json", {}) };
}
function simpanConfig(b) {
  const c = config();
  if (b.folderKantor !== undefined) {
    const f = String(b.folderKantor).trim();
    if (f && !(path.isAbsolute(f) && fs.existsSync(f) && fs.statSync(f).isDirectory())) throw new Salah("Folder skill kantor tidak ditemukan: " + f);
    c.folderKantor = f;
  }
  if (b.ahspDb !== undefined) {
    const f = String(b.ahspDb).trim();
    if (f && !(path.isAbsolute(f) && fs.existsSync(f) && /\.(db|sqlite)$/i.test(f))) throw new Salah("File basis data AHSP (.db) tidak ditemukan: " + f);
    c.ahspDb = f;
    tutupDb();
  }
  tulisJson("config.json", c);
  return { ...c, ahspAktif: !!lokasiAhsp() };
}

// ---------- skills ----------
const ID = /^[a-z0-9][a-z0-9-]{1,48}$/;
const cekId = (id) => {
  if (!ID.test(String(id))) throw new Salah("Nama skill hanya boleh huruf kecil, angka, dan tanda hubung.");
  return id;
};

function urai(teks) {
  const m = /^\uFEFF?---\r?\n([\s\S]*?)\r?\n---\r?\n?/.exec(teks);
  const meta = {};
  if (m) {
    for (const b of m[1].split(/\r?\n/)) {
      const k = /^([A-Za-z_]+):\s*(.*)$/.exec(b);
      if (k) meta[k[1]] = k[2].replace(/^(["'])([\s\S]*)\1$/, "$2");
    }
  }
  return { meta, isi: m ? teks.slice(m[0].length) : teks };
}

function sumber() {
  const kantor = config().folderKantor;
  // Urutan prioritas: pribadi > kantor > bawaan. Folder kantor memakai subfolder "Resmi" kalau ada.
  const resmi = kantor && (fs.existsSync(path.join(kantor, "Resmi")) ? path.join(kantor, "Resmi") : kantor);
  return [["bawaan", BAWAAN], ...(resmi ? [["kantor", resmi]] : []), ["pribadi", PRIBADI]];
}

function semuaSkill() {
  const hasil = new Map();
  for (const [asal, dir] of sumber()) {
    let isi;
    try {
      isi = fs.readdirSync(dir, { withFileTypes: true });
    } catch (e) {
      continue; // folder belum ada, atau OneDrive kantor sedang tidak tersedia
    }
    for (const d of isi) {
      const file = path.join(dir, d.name, "SKILL.md");
      if (!d.isDirectory() || !ID.test(d.name) || !fs.existsSync(file)) continue;
      const { meta } = urai(fs.readFileSync(file, "utf8"));
      hasil.set(d.name, { id: d.name, nama: meta.title || d.name, deskripsi: meta.description || "", versi: meta.version || "", asal, file });
    }
  }
  return hasil;
}

const aturan = () => bacaJson("aturan.json", {});

function daftarSkill() {
  const a = aturan();
  return [...semuaSkill().values()].map(({ file, ...s }) => ({ ...s, aturan: (a[s.id] || []).length }));
}

function ambilSkill(id) {
  const s = semuaSkill().get(cekId(id));
  if (!s) throw new Salah("Skill tidak ditemukan: " + id);
  const teks = fs.readFileSync(s.file, "utf8");
  const daftar = aturan()[id] || [];
  let isi = urai(teks).isi.trim();
  if (daftar.length) isi += "\n\n## Aturan tambahan dari pengguna (didahulukan bila bertentangan)\n" + daftar.map((x) => "- " + x.teks).join("\n");
  return { id, nama: s.nama, deskripsi: s.deskripsi, versi: s.versi, asal: s.asal, teks, isi, aturan: daftar, bisaKembali: s.asal === "pribadi" && versiSkill(id).length > 0 };
}

const dirVersi = (id) => path.join(DATA, "versi", id);
function versiSkill(id) {
  try {
    return fs.readdirSync(dirVersi(id)).sort();
  } catch (e) {
    return [];
  }
}

function simpanSkill(id, teks) {
  cekId(id);
  teks = teksWajib(teks, MAX_SKILL, "Isi skill") + "\n";
  const { meta, isi } = urai(teks);
  if (!meta.description) throw new Salah("Skill harus punya baris 'description:' di bagian atas, di antara tanda ---.");
  if (!isi.trim()) throw new Salah("Langkah-langkah skill masih kosong.");
  const file = path.join(PRIBADI, id, "SKILL.md");
  if (fs.existsSync(file)) {
    const lama = fs.readFileSync(file, "utf8");
    if (lama === teks) return ambilSkill(id);
    tulis(path.join(dirVersi(id), String(Date.now())), lama);
    for (const v of versiSkill(id).slice(0, -10)) fs.rmSync(path.join(dirVersi(id), v));
  }
  tulis(file, teks);
  return ambilSkill(id);
}

function kembalikanSkill(id) {
  cekId(id);
  const v = versiSkill(id).pop();
  if (!v) throw new Salah("Tidak ada versi sebelumnya.");
  const file = path.join(dirVersi(id), v);
  const lama = fs.readFileSync(file, "utf8");
  fs.rmSync(file); // versi yang sekarang masuk ke cadangan lewat simpanSkill
  return simpanSkill(id, lama);
}

function hapusSkill(id) {
  cekId(id);
  const file = path.join(PRIBADI, id, "SKILL.md");
  if (!fs.existsSync(file)) throw new Salah("Hanya skill pribadi yang bisa dihapus.");
  tulis(path.join(dirVersi(id), String(Date.now())), fs.readFileSync(file, "utf8"));
  fs.rmSync(path.dirname(file), { recursive: true });
  return { ok: true };
}

function simpanAturan({ skill, teks, ganti }) {
  if (!semuaSkill().has(cekId(skill))) throw new Salah("Skill tidak ditemukan: " + skill);
  teks = teksWajib(teks, 500, "Aturan");
  const a = aturan();
  const d = a[skill] || (a[skill] = []);
  const lama = d.find((x) => x.id === ganti);
  if (lama) lama.teks = teks;
  else if (!d.some((x) => x.teks.toLowerCase() === teks.toLowerCase())) {
    if (d.length >= MAX_ATURAN) throw new Salah(`Skill ini sudah punya ${MAX_ATURAN} aturan tambahan. Hapus atau gabungkan yang lama dulu.`);
    d.push({ id: idBaru(), teks, waktu: new Date().toISOString() });
  }
  tulisJson("aturan.json", a);
  return d;
}

function hapusAturan({ skill, id }) {
  const a = aturan();
  a[skill] = (a[skill] || []).filter((x) => x.id !== id);
  if (!a[skill].length) delete a[skill];
  tulisJson("aturan.json", a);
  return a[skill] || [];
}

// ---------- memory ----------
function memory() {
  const m = bacaJson("memory.json", {});
  return { umum: m.umum || [], workbook: m.workbook || {} };
}
function simpanMemory({ teks, workbook, id }) {
  teks = teksWajib(teks, 400, "Catatan");
  const m = memory();
  let d = m.umum;
  if (workbook) d = Object.hasOwn(m.workbook, workbook) ? m.workbook[workbook] : (m.workbook[String(workbook).slice(0, 200)] = []);
  const lama = d.find((x) => x.id === id);
  if (lama) lama.teks = teks;
  else if (!d.some((x) => x.teks.toLowerCase() === teks.toLowerCase())) {
    if (d.length >= MAX_MEMORY) throw new Salah(`Sudah ada ${MAX_MEMORY} catatan. Hapus yang lama dulu.`);
    d.push({ id: idBaru(), teks, waktu: new Date().toISOString() });
  }
  tulisJson("memory.json", m);
  return m;
}
function hapusMemory({ id }) {
  const m = memory();
  m.umum = m.umum.filter((x) => x.id !== id);
  for (const k of Object.keys(m.workbook)) {
    m.workbook[k] = m.workbook[k].filter((x) => x.id !== id);
    if (!m.workbook[k].length) delete m.workbook[k];
  }
  tulisJson("memory.json", m);
  return m;
}

// ---------- bahan belajar ----------
function belajar() {
  return { bahan: [], usulan: [], ditolak: [], terakhir: null, ...bacaJson("belajar.json", {}) };
}
function tambahBahan({ jenis, teks, konteks }) {
  if (!["permintaan", "koreksi", "batal", "tolak"].includes(jenis)) throw new Salah("Jenis bahan tidak dikenal.");
  const b = belajar();
  b.bahan.push({ id: idBaru(), jenis, teks: String(teks || "").slice(0, 600), konteks: String(konteks || "").slice(0, 400), waktu: new Date().toISOString() });
  b.bahan = b.bahan.slice(-MAX_BAHAN);
  tulisJson("belajar.json", b);
  return { jumlah: b.bahan.length };
}
// Setelah ditinjau: bahan yang sudah dikirim dibuang, usulannya disimpan sampai diputuskan.
function simpanTinjauan({ dipakai, usulan }) {
  const b = belajar();
  const s = new Set(dipakai || []);
  b.bahan = b.bahan.filter((x) => !s.has(x.id));
  b.usulan.push(...(usulan || []).slice(0, 20).map((u) => ({ ...u, id: idBaru() })));
  b.terakhir = new Date().toISOString();
  tulisJson("belajar.json", b);
  return b;
}
function putuskan({ id, tolak }) {
  const b = belajar();
  const u = b.usulan.find((x) => x.id === id);
  b.usulan = b.usulan.filter((x) => x.id !== id);
  if (u && tolak) b.ditolak = [...b.ditolak, String(u.teks || u.nama || "").slice(0, 300)].slice(-40);
  tulisJson("belajar.json", b);
  return b;
}
function hapusBahan() {
  tulisJson("belajar.json", { ...belajar(), bahan: [] });
  return belajar();
}

// ---------- AHSP (SQLite, hanya dibaca) ----------
let db = null;
function lokasiAhsp() {
  const c = config();
  const calon = [c.ahspDb];
  for (const dir of [c.folderKantor && path.join(c.folderKantor, "AHSP"), path.join(DATA, "ahsp")]) {
    if (dir && fs.existsSync(dir)) calon.push(...fs.readdirSync(dir).filter((f) => /\.db$/i.test(f)).map((f) => path.join(dir, f)));
  }
  return calon.find((f) => f && fs.existsSync(f)) || ahspBawaan();
}
// Basis data yang ikut program (terkompresi di folder skill) dibuka dulu ke folder data, sekali per versi.
function ahspBawaan() {
  const gz = path.join(BAWAAN, "harga-satuan-ahsp", "ahsp_kemenpu_2026.db.gz");
  if (!fs.existsSync(gz)) return null;
  const hasil = path.join(DATA, "ahsp-bawaan", "ahsp_kemenpu_2026.db");
  const s = fs.statSync(gz);
  const tanda = `${s.size}-${Math.round(s.mtimeMs)}`;
  if (fs.existsSync(hasil) && bacaJson("ahsp-bawaan.json", {}).tanda === tanda) return hasil;
  fs.mkdirSync(path.dirname(hasil), { recursive: true });
  fs.writeFileSync(hasil + ".tmp", require("zlib").gunzipSync(fs.readFileSync(gz)));
  fs.renameSync(hasil + ".tmp", hasil);
  tulisJson("ahsp-bawaan.json", { tanda });
  return hasil;
}
function tutupDb() {
  if (db) db.close();
  db = null;
}
function ahsp() {
  if (db) return db;
  const file = lokasiAhsp();
  if (!file) throw new Salah("Basis data AHSP belum diatur. Isi lokasinya di panel Skills & Memory > Pengaturan data.");
  const { DatabaseSync } = require("node:sqlite");
  db = new DatabaseSync(file, { readOnly: true });
  return db;
}

const BIDANG = { IV: "Sumber Daya Air", V: "Bina Marga", VI: "Cipta Karya" };
const rapikan = (s) => String(s || "").replace(/\s+/g, " ").replace(/ (Normatif|Informatif)\b.*$/, "").trim();

function cariAhsp({ q, bidang }) {
  const kata = teksWajib(q, 200, "Kata kunci").toLowerCase().split(/\s+/).slice(0, 8);
  const d = ahsp();
  const arg = [];
  let sql = "SELECT dok, kode, uraian FROM item WHERE " + kata.map((k) => (arg.push(`%${k.replace(/[\\%_]/g, "\\$&")}%`), "(uraian || ' ' || kode) LIKE ? ESCAPE '\\'")).join(" AND ");
  if (bidang) {
    if (!BIDANG[bidang]) throw new Salah("Bidang harus IV (SDA), V (Bina Marga), atau VI (Cipta Karya).");
    sql += " AND dok = ?";
    arg.push(bidang);
  }
  const ada = d.prepare("SELECT count(*) n FROM koefisien WHERE dok = ? AND item = ?");
  const unik = new Map();
  for (const r of d.prepare(sql + " LIMIT 400").all(...arg)) {
    const k = r.dok + "|" + r.kode;
    const u = rapikan(r.uraian);
    if (!unik.has(k) || u.length > unik.get(k).uraian.length) unik.set(k, { dok: r.dok, bidang: BIDANG[r.dok], kode: r.kode, uraian: u });
  }
  const semua = [...unik.values()].map((x) => ({ ...x, ada_koefisien: ada.get(x.dok, x.kode).n > 0 }));
  semua.sort((a, b) => b.ada_koefisien - a.ada_koefisien || a.uraian.length - b.uraian.length);
  return { jumlah: semua.length, hasil: semua.slice(0, 25), catatan: "Uraian bisa terpotong; ukuran (tebal, diameter, mutu) dipastikan lewat judul di get_ahsp_item." };
}

// Satu kode bisa muncul beberapa kali (varian) atau bersambung ke halaman berikutnya.
// Analisa baru dimulai kalau blok A/B/C mundur atau nomor urutnya mengulang (banyak dokumen tidak bernomor).
function pisahVarian(rows) {
  const hasil = [];
  let v = null;
  for (const r of rows) {
    const no = parseInt(r.no, 10);
    const akhir = v && v.baris[v.baris.length - 1];
    const lanjut = akhir && r.hal - akhir.hal <= 1 && (r.blok > akhir.blok || (r.blok === akhir.blok && !(no <= parseInt(akhir.no, 10))));
    if (!lanjut) hasil.push((v = { baris: [] }));
    v.baris.push(r);
  }
  return hasil;
}

// Pemeriksaan silang: baca ulang koefisien dari teks halaman, terpisah dari tabel koefisien.
const RE_AKHIR = /harga satuan pekerjaan|\(\s*D\s*\+\s*E\s*\)|\(\s*A\s*\+\s*B\s*\+\s*C\s*\)|biaya umum/i;
const RE_KODE = /^\s*[A-Z]?\.?\d+(\.\d+[a-z]?){2,}\.?\s+\S/;
const angka = (t) => (t.includes(",") ? Number(t.replace(/\./g, "").replace(",", ".")) : Number(t));
function koefDariTeks(baris) {
  const hasil = [];
  let blok = null;
  for (const b of baris) {
    if (RE_AKHIR.test(b)) return { hasil, selesai: true };
    const k = /^\s*([ABC])\.?\s+(tenaga|bahan|peralatan|material|alat|upah)/i.exec(b);
    if (k) {
      blok = k[1].toUpperCase();
      continue;
    }
    if (!blok || /jumlah/i.test(b)) continue;
    // Kolom dipisah dua spasi atau lebih: ... satuan | koefisien [| harga | jumlah]
    const kol = b.trim().split(/\s{2,}/);
    const n = kol.findIndex((x, i) => i > 0 && /^\d[\d.]*(,\d+)?$/.test(x) && /^[A-Za-z][\w'./³²-]{0,9}$/.test(kol[i - 1]));
    if (n > 0) hasil.push({ blok, koef: angka(kol[n]) });
  }
  return { hasil, selesai: false };
}
function cocokDenganDokumen(v, teksHal, kode, urutan) {
  const awal = v.baris[0].hal;
  const baris = teksHal(awal);
  const judul = baris.map((b, i) => [b.trim(), i]).filter(([b]) => b.startsWith(kode + " ") || b.startsWith(kode + ". "));
  const n = judul[urutan] ? judul[urutan][1] : -1;
  if (n < 0) return { judul: null, cocok: false };
  const potong = (daftar, dari) => {
    const z = daftar.findIndex((b, i) => i >= dari && RE_KODE.test(b));
    return z < 0 ? [daftar.slice(dari), true] : [daftar.slice(dari, z), false];
  };
  let [isi, sampaiAkhir] = potong(baris, n + 1);
  let t = koefDariTeks(isi);
  if (!t.selesai && sampaiAkhir) {
    isi = isi.concat(potong(teksHal(awal + 1), 0)[0]);
    t = koefDariTeks(isi);
  }
  const a = t.hasil.map((x) => x.blok + x.koef).join("|");
  const b = v.baris.map((x) => x.blok + x.koef).join("|");
  // Judul bisa bersambung ke baris berikutnya, sebelum kepala tabel.
  const lanjutan = [];
  for (const x of baris.slice(n + 1, n + 4)) {
    if (!x.trim()) continue;
    if (/\b(No|Harga|Uraian|Satuan|Koefisien)\b/.test(x)) break;
    lanjutan.push(x);
  }
  return { judul: [baris[n], ...lanjutan].join(" ").replace(/\s+/g, " ").trim().slice(0, 400), cocok: t.selesai && a === b };
}

function itemAhsp({ kode, bidang }) {
  kode = teksWajib(kode, 40, "Kode AHSP");
  if (!BIDANG[bidang]) throw new Salah("Isi bidang: IV (SDA), V (Bina Marga), atau VI (Cipta Karya).");
  if (bidang === "V") throw new Salah("Data Bina Marga di basis data ini tersimpan per seksi, bukan per analisa, jadi koefisiennya tidak bisa dipastikan otomatis. Lihat Lampiran V langsung.");
  const d = ahsp();
  const rows = d.prepare("SELECT hal, blok, no, uraian, kode_hsd, satuan, koef FROM koefisien WHERE dok = ? AND item = ? ORDER BY hal, rowid").all(bidang, kode);
  const judul = d.prepare("SELECT uraian, hal FROM item WHERE dok = ? AND kode = ? ORDER BY length(uraian) DESC").all(bidang, kode);
  if (!rows.length) throw new Salah(judul.length ? `Kode ${kode} ada, tetapi koefisiennya tidak terbaca dari dokumen. Lihat Lampiran ${bidang} langsung.` : `Kode ${kode} tidak ditemukan di Lampiran ${bidang}.`);
  const qHal = d.prepare("SELECT h.hal_pdf, h.teks FROM halaman h JOIN dokumen k ON k.id = h.dokumen_id WHERE k.kode = ? AND h.hal_label = ? ORDER BY length(h.teks) DESC LIMIT 1");
  const cache = new Map();
  const hal = (n) => cache.get(n) || cache.set(n, qHal.get(bidang, n) || {}).get(n);
  const teksHal = (n) => String(hal(n).teks || "").split(/\r?\n/);
  const perHal = {};
  const varian = pisahVarian(rows).map((v, i) => {
    const awal = v.baris[0].hal;
    const urutan = (perHal[awal] = (perHal[awal] ?? -1) + 1);
    const c = cocokDenganDokumen(v, teksHal, kode, urutan);
    return {
      varian: i + 1,
      judul: c.judul || rapikan((judul[0] || {}).uraian),
      halaman_dokumen: awal,
      halaman_pdf: hal(awal).hal_pdf ?? null,
      cocok_dengan_dokumen: c.cocok,
      ...(c.cocok ? {} : { peringatan: "Barisnya tidak bisa dipastikan lengkap. Cocokkan dengan halaman dokumen sebelum dipakai." }),
      komponen: v.baris.map((r) => ({ blok: r.blok, no: r.no, uraian: r.uraian, kode: r.kode_hsd, satuan: r.satuan, koef: r.koef })),
    };
  });
  return { sumber: `SE DJBK 47/SE/Dk/2026 Lampiran ${bidang} (${BIDANG[bidang]})`, bidang, kode, uraian: rapikan((judul[0] || {}).uraian), varian, catatan: "Nama komponen yang panjang bisa terpotong. Pastikan nama bahan lewat judul analisa atau halaman dokumen." };
}

// ---------- cetak PDF ----------
const KERTAS = ["A4", "F4", "Legal", "Letter", "A3"];

// Hanya nilai yang dikenal yang diteruskan ke cetak-pdf.ps1.
function dataPdf(b) {
  const angka = (v, min, max, nama) => {
    const n = Number(v);
    if (!Number.isFinite(n) || n < min || n > max) throw new Salah(`${nama} harus ${min} sampai ${max}.`);
    return n;
  };
  const teks = (v, max = 260) => String(v ?? "").slice(0, max);
  const font = (f, nama) => ({ font: teks(f?.font, 60), ukuran: angka(f?.ukuran, 6, 72, "Ukuran font " + nama) });
  if (!KERTAS.includes(b.kertas)) throw new Salah("Ukuran kertas: " + KERTAS.join(", ") + ".");
  const margin = {};
  for (const sisi of ["atas", "kiri", "bawah", "kanan"]) margin[sisi] = angka(b.margin?.[sisi], 0, 10, "Margin " + sisi);
  return {
    path: teks(b.path, 2000),
    workbook: teks(b.workbook),
    sheet: teks(b.sheet, 31),
    columns: teks(b.columns, 200),
    headers: (Array.isArray(b.headers) ? b.headers : []).slice(0, 40).map((x) => teks(x, 100)),
    headerRow: angka(b.headerRow || 0, 0, 1048576, "Baris header"),
    kertas: b.kertas,
    arah: b.arah === "landscape" ? "landscape" : "portrait",
    skalaMin: Math.round(angka(b.skalaMin, 10, 100, "Skala minimal")),
    margin,
    isi: font(b.isi, "isi"),
    header: font(b.header, "header"),
    judul: font(b.judul, "judul"),
  };
}

function buatPdf(b) {
  const data = dataPdf(b);
  if (process.platform !== "win32") throw new Salah("Cetak PDF hanya untuk Excel desktop di Windows.");
  const akar = path.basename(__dirname).toLowerCase() === "app" ? path.dirname(__dirname) : __dirname;
  // Cadangan di public/ ikut update pada semua jenis pemasangan (lihat rilis/buat-rilis.js).
  const skrip = [path.join(akar, "cetak-pdf.ps1"), path.join(__dirname, "public", "cetak-pdf.ps1")].find((f) => fs.existsSync(f)) || "";
  if (!fs.existsSync(skrip)) throw new Salah("File cetak-pdf.ps1 tidak ada. Pasang ulang Dikon.");
  const file = path.join(os.tmpdir(), `dikon-pdf-${idBaru()}.json`);
  fs.writeFileSync(file, JSON.stringify(data));
  return new Promise((ok, gagal) => {
    const args = ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", skrip, "-Data", file];
    execFile("powershell.exe", args, { windowsHide: true, timeout: 120000, encoding: "utf8" }, (e, keluar) => {
      fs.rmSync(file, { force: true });
      let h;
      try {
        h = JSON.parse(keluar);
      } catch (x) {
        return gagal(new Salah("Cetak PDF gagal" + (e ? ": " + e.message.slice(0, 300) : ".")));
      }
      if (h.error) gagal(new Salah(h.error));
      else ok(h);
    });
  });
}

// ---------- cleaning file ----------
let sedangBersih = false;
// Hanya nilai yang dikenal yang diteruskan ke cleaning-file.ps1.
function dataBersih(b) {
  if (b.mode !== "analisa" && b.mode !== "bersihkan") throw new Salah("Mode tidak dikenal.");
  const p = b.pilihan || {};
  const dpi = Number(p.dpi) || 0;
  if (dpi && !(dpi >= 72 && dpi <= 330)) throw new Salah("DPI harus 72 sampai 330.");
  const pilihan = { dpi, links: (Array.isArray(p.links) ? p.links : []).slice(0, 500).map((x) => String(x).slice(0, 2000)) };
  for (const k of ["nama", "style", "area", "cf", "objekNol", "objekSembunyi", "koneksi", "pivot", "xlsb"]) pilihan[k] = p[k] === true;
  return { mode: b.mode, path: String(b.path || "").slice(0, 2000), workbook: String(b.workbook || "").slice(0, 260), pilihan };
}

async function bersihkanFile(b) {
  const data = dataBersih(b);
  if (process.platform !== "win32") throw new Salah("Cleaning File hanya untuk Excel desktop di Windows.");
  if (sedangBersih) throw new Salah("Cleaning File masih berjalan. Tunggu sampai selesai.");
  const skrip = path.join(__dirname, "public", "cleaning-file.ps1");
  if (!fs.existsSync(skrip)) throw new Salah("File cleaning-file.ps1 tidak ada. Klik Periksa update.");
  const file = path.join(os.tmpdir(), `dikon-bersih-${idBaru()}.json`);
  fs.writeFileSync(file, JSON.stringify(data));
  sedangBersih = true;
  try {
    return await new Promise((ok, gagal) => {
      const args = ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", skrip, "-Data", file];
      execFile("powershell.exe", args, { windowsHide: true, timeout: 15 * 60 * 1000, maxBuffer: 20 * 1024 * 1024, encoding: "utf8" }, (e, keluar) => {
        let h;
        try {
          h = JSON.parse(keluar);
        } catch (x) {
          return gagal(new Salah("Cleaning File gagal" + (e ? ": " + e.message.slice(0, 300) : ".")));
        }
        if (h.error) gagal(new Salah(h.error));
        else ok(h);
      });
    });
  } finally {
    sedangBersih = false;
    fs.rmSync(file, { force: true });
  }
}

// ---------- rute ----------
const RUTE = {
  "GET /config": () => ({ ...config(), ahspAktif: !!lokasiAhsp(), folderData: DATA }),
  "POST /config": simpanConfig,
  "GET /skills": () => ({ skills: daftarSkill() }),
  "GET /skill": (q) => ambilSkill(q.id),
  "POST /skill": (b) => simpanSkill(b.id, b.teks),
  "POST /skill/kembalikan": (b) => kembalikanSkill(b.id),
  "POST /skill/hapus": (b) => hapusSkill(b.id),
  "POST /aturan": simpanAturan,
  "POST /aturan/hapus": hapusAturan,
  "GET /memory": memory,
  "POST /memory": simpanMemory,
  "POST /memory/hapus": hapusMemory,
  "GET /belajar": belajar,
  "POST /belajar/bahan": tambahBahan,
  "POST /belajar/tinjauan": simpanTinjauan,
  "POST /belajar/putuskan": putuskan,
  "POST /belajar/kosongkan": hapusBahan,
  "GET /ahsp/cari": cariAhsp,
  "GET /ahsp/item": itemAhsp,
  "POST /pdf": buatPdf,
  "POST /bersih": bersihkanFile,
};

module.exports = { _data: { DATA, bacaJson, tulisJson, idBaru, teksWajib }, RUTE, Salah, _uji: { urai, pisahVarian, itemAhsp, dataPdf, dataBersih } };
