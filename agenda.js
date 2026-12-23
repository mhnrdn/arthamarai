// Agenda: catatan harian file Excel yang dikerjakan, untuk laporan kegiatan bulanan.
// Menyala secara bawaan; panel memberi tahu pemilik laptop dan menyediakan tombol Matikan. Isi sel hanya dibandingkan di memori untuk mengenali jenis perubahan;
// yang disimpan adalah nama dan lokasi file, nama sheet, jam, dan jumlah perubahan per jenis.
"use strict";
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawn, execFileSync } = require("child_process");
const { Salah, _data } = require("./lokal.js");
const { bacaJson, tulisJson, idBaru, teksWajib, DATA } = _data;
const { buatLaporan } = require("./laporan.js");

const JEDA = Number(process.env.ARTHAMARAI_JEDA || 60); // detik
const DIAM = 5 * 60 * 1000; // tidak ada gerakan selama ini = tidak dihitung bekerja

// ---------- tanggal (waktu setempat) ----------
const dua = (n) => String(n).padStart(2, "0");
const tgl = (d) => `${d.getFullYear()}-${dua(d.getMonth() + 1)}-${dua(d.getDate())}`;
const jam = (d) => `${dua(d.getHours())}:${dua(d.getMinutes())}`;
function cekTgl(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  if (!m || tgl(new Date(+m[1], m[2] - 1, +m[3])) !== s) throw new Salah("Tanggal tidak valid.");
  return s;
}
function cekBulan(s) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(String(s))) throw new Salah("Bulan tidak valid.");
  return s;
}

// ---------- pengenal proyek dari lokasi file ----------
const RE_PROYEK = /^\d{2}-(?:\d{2}|XX)\s+(.+)$/i; // mis. "24-07 HOTEL CONTOH"
const UMUM = new Set(["INT", "INTERNATIONAL", "SCHOOL", "GEDUNG", "PROYEK"]);
const ALIAS = { JAKARTA: ["DKI"], SULTENG: ["PALU"], JOGJA: ["DIY", "YOGYA", "YOGYAKARTA", "JOGJAKARTA"], MAKASSAR: ["MAKASAR"] };
const kata = (s) => String(s).toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();

function bagian(lokasi) {
  const web = /^https?:/i.test(lokasi); // file OneDrive bisa berupa alamat web
  return lokasi.split(/[\\/]+/).filter(Boolean).map((s) => {
    if (!web) return s;
    try {
      return decodeURIComponent(s);
    } catch (e) {
      return s;
    }
  });
}

function kenaliProyek(lokasi) {
  const b = bagian(lokasi);
  const i = b.findIndex((s, n) => n < b.length - 1 && RE_PROYEK.test(s));
  if (i < 0) return { kunci: "folder:" + (b.slice(0, -1).join("/") || "belum disimpan"), nama: "LAIN-LAIN", dikenali: false };
  const asli = RE_PROYEK.exec(b[i])[1].trim();
  const kota = asli.split(",").map((s) => s.trim()).filter(Boolean);
  if (kota.length > 1) {
    // Satu folder untuk beberapa lokasi: cari lokasinya di subfolder atau nama file.
    const depan = kata(kota[0]).split(" ");
    const daftar = [depan[depan.length - 1], ...kota.slice(1).map(kata)];
    for (const s of b.slice(i + 1).map((x) => ` ${kata(x)} `)) {
      const cocok = daftar.filter((k) => [k, ...(ALIAS[k] || [])].some((x) => s.includes(` ${x} `)));
      if (cocok.length === 1) return { kunci: `${b[i]}|${cocok[0]}`, nama: `${depan[0]} ${cocok[0]}`, dikenali: true };
    }
    return { kunci: b[i], nama: `${depan[0]} ${daftar.join(", ")}`, dikenali: true };
  }
  const potong = asli.split("_");
  const nama =
    potong.length > 1
      ? `${kata(potong[0]).split(" ")[0]} ${kata(potong[potong.length - 1])}` // "BANK ABC WILAYAH 5_MEDAN" -> "BANK MEDAN"
      : kata(asli).split(" ").filter((k) => !UMUM.has(k)).join(" ") || kata(asli);
  return { kunci: b[i], nama, dikenali: true };
}

// ---------- pembanding isi sheet ----------
const RE_VOL = /^(vol|volume|qty|quantity|kuantitas)\b/i;
const RE_HARGA = /harga\s*sat|unit\s*(price|rate)|^(hsp|rate)$/i;
function kolomKhusus(s) {
  const k = {};
  for (let r = 0; r < Math.min(s.baris, 40); r++) {
    for (let c = 0; c < s.kolom; c++) {
      const v = String(s.isi[r * s.kolom + c] ?? "").trim();
      if (v.length > 40) continue;
      if (RE_VOL.test(v)) k[c] ??= "volume";
      else if (RE_HARGA.test(v)) k[c] ??= "harga";
    }
  }
  return k;
}
function bandingkan(a, b) {
  const u = {};
  const tambah = (k, n = 1) => (u[k] = (u[k] || 0) + n);
  if (a.gaya && b.gaya && a.baris === b.baris && a.kolom === b.kolom && a.gaya.join("\n") !== b.gaya.join("\n")) tambah("format");
  if (!a.isi || !b.isi) return u;
  const jenis = (v, c, khusus) => (v.startsWith("=") ? "rumus" : khusus[c] && /^-?[\d.]/.test(v) ? khusus[c] : /^-?[\d.]+(E[+-]?\d+)?$/i.test(v) ? "angka" : "teks");
  const khusus = kolomKhusus(b);
  if (a.baris === b.baris && a.kolom === b.kolom) {
    for (let i = 0; i < b.isi.length; i++) {
      const x = String(a.isi[i] ?? "");
      const y = String(b.isi[i] ?? "");
      if (x !== y) tambah(jenis(y || x, i % b.kolom, khusus));
    }
    return u;
  }
  // Baris atau kolom bertambah/berkurang: rumus di bawahnya ikut bergeser, jadi bandingkan baris tanpa rumus.
  const baris = (s) => Array.from({ length: s.baris }, (_, r) => s.isi.slice(r * s.kolom, (r + 1) * s.kolom).map((v) => String(v ?? "")).map((v) => (v.startsWith("=") ? "=" : v)).join("\u001f").replace(/\u001f+$/, ""));
  const lama = new Set(baris(a));
  const baru = baris(b).filter((s) => s && !lama.has(s)).length;
  if (baru) tambah("baris", baru);
  else tambah("format"); // hanya baris/kolom kosong yang berubah
  return u;
}

// ---------- tebakan aktivitas ----------
const OBJEK = [
  [/\bkurva s\b|\bschedule\b|\bjadwal\b/, "kurva S"],
  [/\bopname\b|\bprogress?\b|\btermin\b|\bmc ?\d/, "opname progres"],
  [/\bcco\b|\bvo\b|\badd?endum\b|tambah kurang/, "perhitungan tambah kurang"],
  [/\bfinal account\b/, "final account"],
  [/\bpenawaran\b|\btender\b|\bevaluasi\b/, "evaluasi penawaran"],
  [/\bahsp\b|\banalisa\b|\bhsp\b|\bdhs\b|harga satuan|\bharsat\b/, "analisa harga satuan"],
  [/\brab\b/, "RAB"],
  [/\bbo?q\b/, "BQ"],
  [/\bcost plan\b|\bestimasi\b/, "estimasi biaya"],
  [/\bback ?up\b|\btake ?off\b|\bvolume\b/, "perhitungan volume"],
  [/\brekap/, "rekapitulasi"],
];
const LINGKUP = [
  [/\bstruktur\b/, "Struktur"], [/\barsitek/, "Arsitektur"], [/\bmep\b/, "MEP"], [/\bmekanikal\b/, "Mekanikal"],
  [/\belektrikal\b|\belectrical\b/, "Elektrikal"], [/\bplumbing\b/, "Plumbing"], [/\blands[ck]ape\b|\blans[ek]+ap\b|\blanskap\b/, "Lanskap"],
  [/\binterior\b/, "Interior"], [/\binfrastru/, "Infrastruktur"], [/\bsignage\b/, "Signage"], [/\bpintu\b/, "Pintu"],
  [/\bfurniture\b|\bmebel/, "Furniture"], [/\bpersiapan\b|\bpreliminar/, "Persiapan"],
];
const ALAT = { check_boq: "Cek aritmatik", write_ahsp_analysis: "Menyusun analisa AHSP" };

function tebak(e) {
  const sheet = Object.entries(e.sheet || {}).sort((a, b) => b[1] - a[1]).map(([n]) => n);
  const norm = (s) => ` ${String(s).toLowerCase().replace(/\.(xls\w?|csv)$/, "").replace(/[^a-z0-9]+/g, " ")} `;
  // Nama file didahulukan, baru sheet yang paling lama dibuka.
  const cari = (daftar) => [e.file, sheet[0] || ""].map(norm).map((t) => daftar.find(([re]) => re.test(t))).find(Boolean);
  const o = cari(OBJEK);
  const l = cari(LINGKUP);
  const mc = /\bmc ?(\d{1,3})\b/.exec(norm(e.file)); // nomor sertifikat bulanan
  const objek = o ? o[1] + (l ? " " + l[1] : "") + (mc && o[1] === "opname progres" ? ` MC-${mc[1]}` : "") : `file ${String(e.file).replace(/\.\w+$/, "")}`;
  const u = e.ubah || {};
  const nilai = (k) => u[k] || 0;
  const alat = Object.keys(e.alat || {}).map((k) => ALAT[k]).find(Boolean);
  if (alat) return /AHSP$/.test(alat) ? alat : `${alat} ${objek}`;
  if (nilai("baris") + nilai("teks") >= 20) return `Menyusun ${objek}`;
  const kerja = [["volume", "Memperbarui volume"], ["harga", "Mengisi harga satuan"], ["rumus", "Memperbaiki rumus"]].filter(([k]) => nilai(k)).sort((a, b) => nilai(b[0]) - nilai(a[0]))[0];
  if (kerja) return objek.startsWith("analisa harga") && kerja[0] === "harga" ? `Mengisi ${objek}` : `${kerja[1]} ${objek}`;
  if (nilai("baris") + nilai("teks") + nilai("angka")) return `Memperbarui ${objek}`;
  if (nilai("format")) return `Merapikan ${objek}`;
  return `Memeriksa ${objek}`;
}

// ---------- penyimpanan: satu file per bulan ----------
const namaFile = (bulan) => `agenda/${bulan}.json`;
const bacaBulan = (bulan) => bacaJson(namaFile(bulan), { entri: [] });
const atur = () => ({ aktif: true, nama: "", jabatan: "", abaikan: "", proyek: {}, ...bacaJson("agenda/pengaturan.json", {}) });

function tampil(e, a) {
  const p = e.manual ? null : kenaliProyek(e.path);
  const proyek = e.proyek || (p && Object.hasOwn(a.proyek, p.kunci) ? a.proyek[p.kunci] : p.nama);
  const aktivitas = e.aktivitas || tebak(e);
  const berubah = Object.values(e.ubah || {}).some(Boolean) || Object.keys(e.alat || {}).length > 0;
  return {
    id: e.id, tgl: e.tgl, proyek, aktivitas, teks: `${proyek} - ${aktivitas}`,
    lapor: e.lapor ?? (berubah || (e.menit || 0) >= 10),
    menit: Math.round(e.menit || 0), mulai: e.mulai, selesai: e.selesai, manual: !!e.manual,
    ...(p ? { file: e.file, folder: bagian(e.path).slice(0, -1).join("\\"), sheet: Object.keys(e.sheet || {}), kunci: p.kunci, dikenali: p.dikenali || Object.hasOwn(a.proyek, p.kunci) } : {}),
  };
}
function rentang(dari, sampai) {
  cekTgl(dari);
  cekTgl(sampai);
  if (dari > sampai) throw new Salah("Tanggal awal harus sebelum tanggal akhir.");
  const a = atur();
  const hasil = [];
  let [y, m] = dari.split("-").map(Number);
  for (let i = 0; `${y}-${dua(m)}` <= sampai.slice(0, 7); i++) {
    if (i > 24) throw new Salah("Rentang laporan paling lama dua tahun.");
    hasil.push(...bacaBulan(`${y}-${dua(m)}`).entri.filter((e) => e.tgl >= dari && e.tgl <= sampai).map((e) => tampil(e, a)));
    if (++m > 12) [y, m] = [y + 1, 1];
  }
  return hasil.sort((p, q) => (p.tgl + (p.mulai || "99")).localeCompare(q.tgl + (q.mulai || "99")));
}
function ubahEntri(t, id, fn) {
  const bulan = cekTgl(t).slice(0, 7);
  const d = bacaBulan(bulan);
  const i = d.entri.findIndex((e) => e.id === id);
  if (i < 0) throw new Salah("Agenda tidak ditemukan.");
  fn(d.entri, i);
  tulisJson(namaFile(bulan), d);
  return bulan;
}

// ---------- pencatat ----------
const ingatan = new Map(); // isi sheet terakhir, hanya di memori
let lalu = null; // { waktu, path, sheet, sel, gerak }
const diabaikan = (lokasi, a) => a.abaikan.split(/[,\n]/).map((s) => s.trim().toLowerCase()).filter(Boolean).some((k) => bagian(lokasi).join("\\").toLowerCase().includes(k));

function cariAtauBuat(d, t, lokasi, kini) {
  const kunci = lokasi.toLowerCase();
  let e = d.entri.find((x) => !x.manual && x.tgl === t && x.path.toLowerCase() === kunci);
  if (!e) {
    e = { id: idBaru(), tgl: t, path: lokasi, file: bagian(lokasi).pop(), sheet: {}, mulai: jam(kini), selesai: jam(kini), menit: 0, ubah: {}, alat: {} };
    d.entri.push(e);
  }
  return e;
}

function catat(s, kini = new Date()) {
  const a = atur();
  if (!a.aktif) return null;
  if (s.sibuk && lalu) s = { ...lalu.sampel, sibuk: true }; // sedang mengetik di sel
  if (s.tutup || s.sibuk === true && !s.path || !s.path || diabaikan(s.path, a)) {
    lalu = null;
    return null;
  }
  const kunci = `${s.path}\n${s.sheet}`;
  let ubah = {};
  if (s.isi && !s.sibuk) {
    const lama = ingatan.get(kunci);
    if (lama) ubah = bandingkan(lama, s);
    ingatan.delete(kunci);
    ingatan.set(kunci, { baris: s.baris, kolom: s.kolom, isi: s.isi, gaya: s.gaya });
    if (ingatan.size > 12) ingatan.delete(ingatan.keys().next().value);
  }
  const pindah = !lalu || lalu.path !== s.path || lalu.sheet !== s.sheet || lalu.sel !== s.sel;
  const gerak = s.sibuk || pindah || Object.keys(ubah).length ? kini : lalu.gerak;
  const jarak = lalu ? kini - lalu.waktu : 0;
  // Jarak terlalu panjang berarti laptop tidur, jadi tidak dihitung.
  const menit = lalu && kini - gerak <= DIAM && jarak <= JEDA * 3000 ? jarak / 60000 : 0;
  lalu = { waktu: kini, path: s.path, sheet: s.sheet, sel: s.sel, gerak, sampel: { path: s.path, nama: s.nama, sheet: s.sheet, sel: s.sel } };
  if (kini - gerak > DIAM) return null;
  const t = tgl(kini);
  const d = bacaBulan(t.slice(0, 7));
  const e = cariAtauBuat(d, t, s.path, kini);
  e.menit = Math.round((e.menit + menit) * 100) / 100;
  e.selesai = jam(kini);
  if (s.sheet) e.sheet[s.sheet] = Math.round(((e.sheet[s.sheet] || 0) + menit) * 100) / 100;
  for (const [k, n] of Object.entries(ubah)) e.ubah[k] = (e.ubah[k] || 0) + n;
  tulisJson(namaFile(t.slice(0, 7)), d);
  return e;
}

let proses = null;
let berhentiSengaja = false;
const status = { jalan: false, terakhir: "", waktu: "", masalah: "" };
function skrip() {
  const akar = path.basename(__dirname).toLowerCase() === "app" ? path.dirname(__dirname) : __dirname;
  return path.join(akar, "pantau-excel.ps1");
}
function nyalakan() {
  if (proses || process.platform !== "win32") return;
  berhentiSengaja = false;
  if (!fs.existsSync(skrip())) {
    status.masalah = "File pantau-excel.ps1 tidak ada. Pasang ulang Dikon.";
    return;
  }
  const p = spawn("powershell.exe", ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", skrip(), "-Induk", String(process.pid), "-Jeda", String(JEDA)], { windowsHide: true, stdio: ["ignore", "pipe", "pipe"] });
  proses = p;
  Object.assign(status, { jalan: true, masalah: "" });
  let sisa = "";
  let salah = "";
  p.stdout.setEncoding("utf8");
  p.stdout.on("data", (t) => {
    const baris = (sisa + t).split("\n");
    sisa = baris.pop();
    for (const b of baris) {
      try {
        const s = JSON.parse(b);
        catat(s);
        Object.assign(status, { waktu: jam(new Date()), terakhir: s.path ? bagian(s.path).pop() : s.sibuk ? status.terakhir : "", masalah: "" });
      } catch (e) {
        status.masalah = e.message;
      }
    }
  });
  p.stderr.on("data", (t) => (salah = (salah + t).slice(-500)));
  p.on("error", (e) => (salah = e.message));
  p.on("close", () => {
    if (proses !== p) return;
    proses = null;
    lalu = null;
    status.jalan = false;
    if (berhentiSengaja) return;
    status.masalah = "Pencatat berhenti dan akan dicoba lagi. " + salah.trim();
    setTimeout(() => atur().aktif && nyalakan(), 60000).unref();
  });
}
function matikan() {
  berhentiSengaja = true;
  if (proses) proses.kill();
  proses = null;
  lalu = null;
  ingatan.clear();
  Object.assign(status, { jalan: false, terakhir: "", masalah: "" });
}
function mulai() {
  try {
    if (atur().aktif) nyalakan();
  } catch (e) {
    status.masalah = e.message;
  }
  process.on("exit", () => proses && proses.kill());
}

// ---------- laporan ----------
function folderDokumen() {
  if (process.env.ARTHAMARAI_LAPORAN) return process.env.ARTHAMARAI_LAPORAN;
  let dok = path.join(os.homedir(), "Documents");
  try {
    const t = execFileSync("reg", ["query", "HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\User Shell Folders", "/v", "Personal"], { encoding: "utf8", windowsHide: true });
    const m = /REG_\w+\s+(.+?)\s*$/m.exec(t);
    const p = m && m[1].replace(/%([^%]+)%/g, (_, v) => process.env[v] || "");
    if (p && fs.existsSync(p)) dok = p;
  } catch (e) { /* pakai lokasi bawaan */ }
  return path.join(dok, "Laporan Dikon");
}
let laporanTerakhir = "";
function laporan(b) {
  const a = atur();
  const semua = rentang(b.dari, b.sampai).filter((e) => e.lapor);
  // Agenda yang sama di hari yang sama cukup satu baris.
  const gabung = new Map();
  for (const e of semua) {
    const k = `${e.tgl}\n${e.teks.toLowerCase()}`;
    if (gabung.has(k)) gabung.get(k).menit += e.menit;
    else gabung.set(k, { tgl: e.tgl, proyek: e.proyek, teks: e.teks, menit: e.menit });
  }
  if (!gabung.size) throw new Salah("Belum ada agenda yang dicentang untuk dilaporkan di rentang ini.");
  const folder = folderDokumen();
  fs.mkdirSync(folder, { recursive: true });
  const orang = a.nama.replace(/[\\/:*?"<>|]+/g, " ").trim();
  const dasar = `Laporan Kegiatan ${orang ? orang + " " : ""}${b.dari} sd ${b.sampai}`;
  let file = path.join(folder, dasar + ".xlsx");
  for (let i = 2; fs.existsSync(file); i++) file = path.join(folder, `${dasar} (${i}).xlsx`); // jangan menimpa laporan yang sudah diedit
  fs.writeFileSync(file, buatLaporan({ nama: a.nama, jabatan: a.jabatan, dari: b.dari, sampai: b.sampai, durasi: !!b.durasi, baris: [...gabung.values()] }));
  laporanTerakhir = file;
  return { file, jumlah: gabung.size };
}

const lihat = (bulan) => {
  const [y, m] = cekBulan(bulan).split("-").map(Number);
  const { proyek, ...a } = atur();
  return { bulan, atur: a, status, entri: rentang(`${bulan}-01`, `${bulan}-${dua(new Date(y, m, 0).getDate())}`) };
};
const RUTE = {
  "GET /agenda": (q) => lihat(q.bulan || tgl(new Date()).slice(0, 7)),
  "POST /agenda/atur": (b) => {
    const a = atur();
    for (const k of ["nama", "jabatan"]) if (b[k] !== undefined) a[k] = String(b[k]).trim().slice(0, 100);
    if (b.abaikan !== undefined) a.abaikan = String(b.abaikan).slice(0, 2000);
    if (b.aktif !== undefined) a.aktif = b.aktif === true;
    tulisJson("agenda/pengaturan.json", a);
    if (a.aktif) nyalakan();
    else matikan();
    return lihat(tgl(new Date()).slice(0, 7));
  },
  "POST /agenda/ubah": (b) => {
    const bulan = ubahEntri(b.tgl, b.id, (l, i) => {
      const e = l[i];
      if (b.lapor !== undefined) e.lapor = b.lapor === true;
      if (b.aktivitas !== undefined) e.aktivitas = teksWajib(b.aktivitas, 200, "Aktivitas");
      if (b.proyek !== undefined) {
        const nama = teksWajib(b.proyek, 80, "Nama proyek");
        if (b.semua && !e.manual) {
          // Nama ini dipakai untuk semua file di folder proyek yang sama.
          const a = atur();
          a.proyek[kenaliProyek(e.path).kunci] = nama;
          tulisJson("agenda/pengaturan.json", a);
          delete e.proyek;
        } else e.proyek = nama;
      }
    });
    return lihat(bulan);
  },
  "POST /agenda/tambah": (b) => {
    const bulan = cekTgl(b.tgl).slice(0, 7);
    const d = bacaBulan(bulan);
    d.entri.push({ id: idBaru(), tgl: b.tgl, manual: true, proyek: teksWajib(b.proyek, 80, "Nama proyek"), aktivitas: teksWajib(b.aktivitas, 200, "Aktivitas"), lapor: true });
    tulisJson(namaFile(bulan), d);
    return lihat(bulan);
  },
  "POST /agenda/hapus": (b) => lihat(ubahEntri(b.tgl, b.id, (l, i) => l.splice(i, 1))),
  // Alat Dikon yang dipakai di workbook, supaya tebakan aktivitas lebih tepat.
  "POST /agenda/alat": (b) => {
    const a = atur();
    const lokasi = String(b.path || "");
    if (!a.aktif || !lokasi || !Object.hasOwn(ALAT, b.alat) || diabaikan(lokasi, a)) return { dicatat: false };
    const kini = new Date();
    const t = tgl(kini);
    const d = bacaBulan(t.slice(0, 7));
    // Panel dan pencatat bisa memberi alamat berbeda (web dan lokal) untuk file yang sama.
    const nama = bagian(lokasi).pop().toLowerCase();
    const e = d.entri.find((x) => !x.manual && x.tgl === t && x.file.toLowerCase() === nama) || cariAtauBuat(d, t, lokasi, kini);
    (e.alat ??= {})[b.alat] = (e.alat[b.alat] || 0) + 1;
    e.selesai = jam(kini);
    tulisJson(namaFile(t.slice(0, 7)), d);
    return { dicatat: true };
  },
  "POST /agenda/laporan": laporan,
  "POST /agenda/buka": () => {
    if (!laporanTerakhir || !fs.existsSync(laporanTerakhir)) throw new Salah("Buat laporan dulu.");
    spawn("explorer.exe", [laporanTerakhir], { detached: true, stdio: "ignore" }).unref();
    return { dibuka: true };
  },
};

module.exports = { RUTE, mulai, matikan, _uji: { kenaliProyek, bandingkan, tebak, catat, DATA } };
