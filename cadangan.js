// Backup otomatis skill pribadi, memory, aturan, dan bahan belajar ke folder pilihan user; pulihkan; export skill.
// API key dan riwayat chat tidak ada di folder data, jadi tidak pernah ikut.
"use strict";
const crypto = require("crypto");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFile } = require("child_process");
const { _data, _uji, RUTE: LOKAL, Salah } = require("./lokal.js");
const { DATA, bacaJson, tulisJson } = _data;

const SIMPAN = 30; // versi per komputer
const NAMA_FILE = /^dikon-backup-\d{8}-\d{9}\.json$/;
const komputer = `${os.hostname()}-${os.userInfo().username}`.replace(/[^\w.-]+/g, "_").slice(0, 60);

const atur = () => bacaJson("cadangan.json", {});
const catat = (ubah) => tulisJson("cadangan.json", { ...atur(), ...ubah });

function saran() {
  const od = process.env.OneDriveCommercial || process.env.OneDrive;
  return path.join(od && fs.existsSync(od) ? od : path.join(os.homedir(), "Documents"), "Dikon Backup");
}

function skillPribadi() {
  const dir = path.join(DATA, "skills");
  const hasil = {};
  if (!fs.existsSync(dir)) return hasil;
  for (const id of fs.readdirSync(dir).sort()) {
    const file = path.join(dir, id, "SKILL.md");
    if (fs.existsSync(file)) hasil[id] = fs.readFileSync(file, "utf8");
  }
  return hasil;
}

const isiSekarang = () => ({
  skills: skillPribadi(),
  memory: LOKAL["GET /memory"](),
  aturan: bacaJson("aturan.json", {}),
  bahan: LOKAL["GET /belajar"]().bahan,
});

const kosong = (i) => !Object.keys(i.skills).length && !i.memory.umum.length && !Object.keys(i.memory.workbook).length && !Object.keys(i.aturan).length && !i.bahan.length;

const daftarVersi = (dir) => (fs.existsSync(dir) ? fs.readdirSync(dir).filter((f) => NAMA_FILE.test(f)).sort() : []);

// Menulis versi baru hanya bila isinya berubah. Data kosong tidak dicadangkan, supaya laptop baru tidak menumpuk versi kosong.
function cadangkan() {
  const { folder, sidik } = atur();
  if (!folder) return;
  try {
    const isi = isiSekarang();
    if (kosong(isi)) return catat({ galat: "" });
    const baru = crypto.createHash("sha256").update(JSON.stringify(isi)).digest("hex");
    const dir = path.join(folder, komputer);
    if (baru === sidik && daftarVersi(dir).length) return catat({ galat: "" });
    fs.mkdirSync(dir, { recursive: true });
    const t = new Date().toISOString().replace(/\D/g, "");
    const file = path.join(dir, `dikon-backup-${t.slice(0, 8)}-${t.slice(8, 17)}.json`);
    fs.writeFileSync(file, JSON.stringify({ jenis: "dikon-backup", komputer, waktu: new Date().toISOString(), ...isi }, null, 1));
    for (const f of daftarVersi(dir).slice(0, -SIMPAN)) fs.rmSync(path.join(dir, f), { force: true });
    catat({ sidik: baru, terakhir: new Date().toISOString(), galat: "" });
  } catch (e) {
    catat({ galat: e.message.slice(0, 300), galatSejak: atur().galat ? atur().galatSejak : new Date().toISOString() });
  }
}

let tunda = null;
function jadwalkan() {
  clearTimeout(tunda);
  tunda = setTimeout(aman, 3000);
}
function aman() {
  try {
    cadangkan();
  } catch (e) {
    console.error("Backup gagal: " + e.message); // tidak boleh mematikan server
  }
}
function mulai() {
  aman();
  setInterval(aman, 60 * 60 * 1000).unref();
}

function status() {
  const c = atur();
  return { folder: c.folder || "", terakhir: c.terakhir || null, galat: c.galat || "", galatSejak: c.galatSejak || null, saran: c.folder ? "" : saran() };
}

function simpanFolder({ folder }) {
  const f = String(folder || "").trim();
  if (!path.isAbsolute(f) || f.length > 400) throw new Salah("Isi alamat folder lengkap, mis. C:\\Users\\Anda\\OneDrive\\Dikon Backup.");
  try {
    fs.mkdirSync(f, { recursive: true });
    const uji = path.join(f, `.dikon-uji-${process.pid}`);
    fs.writeFileSync(uji, "");
    fs.rmSync(uji);
  } catch (e) {
    throw new Salah("Folder tidak bisa ditulis: " + e.message.slice(0, 200));
  }
  catat({ folder: f, sidik: "", galat: "" });
  cadangkan();
  return status();
}

// Dialog pilih folder Windows. Kosong bila dibatalkan.
function pilihFolder() {
  if (process.platform !== "win32") throw new Salah("Dialog folder hanya ada di Windows. Ketik alamatnya.");
  const skrip =
    "Add-Type -AssemblyName System.Windows.Forms; [Console]::OutputEncoding = [Text.Encoding]::UTF8; " +
    "$o = New-Object System.Windows.Forms.Form -Property @{TopMost=$true}; " +
    "$d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'Folder backup Dikon'; " +
    "if ($d.ShowDialog($o) -eq 'OK') { [Console]::Write($d.SelectedPath) }";
  return new Promise((ok, gagal) =>
    execFile("powershell.exe", ["-NoProfile", "-STA", "-Command", skrip], { windowsHide: true, timeout: 300000, encoding: "utf8" }, (e, keluar) =>
      e ? gagal(new Salah("Dialog folder gagal dibuka. Ketik alamatnya.")) : ok({ folder: String(keluar).trim() })
    )
  );
}

function daftar() {
  const { folder } = atur();
  if (!folder || !fs.existsSync(folder)) throw new Salah("Folder backup tidak ditemukan.");
  const hasil = [];
  for (const d of fs.readdirSync(folder, { withFileTypes: true })) {
    if (!d.isDirectory()) continue;
    for (const f of daftarVersi(path.join(folder, d.name))) {
      const t = /(\d{4})(\d\d)(\d\d)-(\d\d)(\d\d)(\d\d)/.exec(f);
      hasil.push({ file: `${d.name}/${f}`, komputer: d.name, waktu: `${t[1]}-${t[2]}-${t[3]}T${t[4]}:${t[5]}:${t[6]}Z` });
    }
  }
  return { daftar: hasil.sort((a, b) => b.waktu.localeCompare(a.waktu)).slice(0, 100) };
}

function baca(file) {
  const [dir, nama, lebih] = String(file || "").split("/");
  if (lebih !== undefined || !dir || dir === ".." || dir === "." || /\\/.test(dir) || !NAMA_FILE.test(nama || "")) throw new Salah("File backup tidak dikenal.");
  let b;
  try {
    b = JSON.parse(fs.readFileSync(path.join(atur().folder, dir, nama), "utf8"));
  } catch (e) {
    throw new Salah("File backup tidak bisa dibaca.");
  }
  if (b.jenis !== "dikon-backup") throw new Salah("Ini bukan file backup Dikon.");
  return { skills: b.skills || {}, memory: { umum: b.memory?.umum || [], workbook: b.memory?.workbook || {} }, aturan: b.aturan || {}, bahan: b.bahan || [] };
}

function isi({ file }) {
  const b = baca(file);
  const kini = skillPribadi();
  return {
    skills: Object.entries(b.skills).map(([id, teks]) => ({ id, teks: String(teks), keadaan: !kini[id] ? "baru" : kini[id] === teks ? "sama" : "beda" })),
    memory: b.memory.umum.length + Object.values(b.memory.workbook).reduce((n, x) => n + x.length, 0),
    aturan: Object.values(b.aturan).reduce((n, x) => n + x.length, 0),
    bahan: b.bahan.length,
  };
}

// Gabung tanpa membuang data yang sudah ada.
const gabung = (lama, baru) => [...lama, ...baru.filter((x) => x && typeof x.teks === "string" && !lama.some((y) => y.id === x.id || y.teks.toLowerCase() === x.teks.toLowerCase()))];

function pulihkan({ file, skills, memory, aturan, bahan }) {
  const b = baca(file);
  cadangkan(); // keadaan sebelum import ikut tersimpan
  const gagal = [];
  for (const id of Array.isArray(skills) ? skills : []) {
    if (!Object.hasOwn(b.skills, id)) continue;
    try {
      LOKAL["POST /skill"]({ id, teks: b.skills[id] });
    } catch (e) {
      gagal.push(`${id}: ${e.message}`);
    }
  }
  if (memory) {
    const m = LOKAL["GET /memory"]();
    m.umum = gabung(m.umum, b.memory.umum);
    for (const [k, v] of Object.entries(b.memory.workbook)) {
      if (k === "__proto__") continue;
      m.workbook[k] = gabung(Object.hasOwn(m.workbook, k) ? m.workbook[k] : [], v);
    }
    tulisJson("memory.json", m);
  }
  if (aturan) {
    const a = bacaJson("aturan.json", {});
    for (const [k, v] of Object.entries(b.aturan)) if (/^[a-z0-9-]+$/.test(k)) a[k] = gabung(Object.hasOwn(a, k) ? a[k] : [], v);
    tulisJson("aturan.json", a);
  }
  if (bahan) {
    const x = LOKAL["GET /belajar"]();
    x.bahan = gabung(x.bahan, b.bahan).slice(-300);
    tulisJson("belajar.json", x);
  }
  jadwalkan();
  return { ok: true, gagal };
}

function exportSkill({ id }) {
  const { folder } = atur();
  if (!folder) throw new Salah("Pilih folder backup dulu.");
  const s = LOKAL["GET /skill"]({ id });
  const file = path.join(folder, "Bagikan", `${s.id}.dikonskill`);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, JSON.stringify({ jenis: "dikonskill", id: s.id, teks: s.teks, aturan: s.aturan.map((x) => x.teks) }, null, 1));
  if (process.platform === "win32") execFile("explorer.exe", [`/select,${file}`], () => {});
  return { file };
}

const RUTE = {
  "GET /cadangan": status,
  "POST /cadangan": simpanFolder,
  "POST /cadangan/pilih": pilihFolder,
  "POST /cadangan/sekarang": () => (cadangkan(), status()),
  "GET /cadangan/daftar": daftar,
  "GET /cadangan/isi": isi,
  "POST /cadangan/pulihkan": pulihkan,
  "POST /cadangan/export": exportSkill,
};

module.exports = { RUTE, mulai, jadwalkan };
