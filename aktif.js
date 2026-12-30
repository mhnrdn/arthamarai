// Pengguna aktif: nama (dari akun Office), ID acak, dan versi dikirim ke Worker milik tim. Lihat cloudflare/README.md.
// Email, nama file, dan isi Excel tidak dikirim. Fitur mati selama ALAMAT kosong.
"use strict";
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");
const { execFile } = require("child_process");
const { _data, Salah } = require("./lokal.js");
const { bacaJson, tulisJson } = _data;

const ALAMAT = process.env.DIKON_AKTIF_URL || ""; // mis. https://dikon-aktif.akun.workers.dev

function data() {
  const d = bacaJson("aktif.json", {});
  if (!d.id) {
    d.id = crypto.randomUUID();
    tulisJson("aktif.json", d);
  }
  return d;
}

const regQuery = (args) => new Promise((ok) => execFile("reg.exe", ["query", ...args], { windowsHide: true, timeout: 5000 }, (e, out) => ok(e ? "" : String(out))));
const nilai = (teks, nama) => (new RegExp(`^\\s*${nama}\\s+REG_SZ\\s+(.+?)\\s*$`, "m").exec(teks) || [])[1] || "";

// Nama akun Office di komputer ini, hanya sebagai saran isian. Kunci registry ini tidak resmi, jadi boleh gagal.
async function namaOffice() {
  if (process.platform !== "win32") return "";
  const akun = await regQuery(["HKCU\\Software\\Microsoft\\Office\\16.0\\Common\\Identity\\Identities", "/s", "/v", "FriendlyName"]);
  return nilai(akun, "FriendlyName") || nilai(await regQuery(["HKCU\\Software\\Microsoft\\Office\\Common\\UserInfo", "/v", "UserName"]), "UserName");
}

async function status() {
  if (!ALAMAT) return { siap: false };
  const d = data();
  return { siap: true, nama: d.nama || "", adaKode: !!d.kode, saran: d.nama ? "" : await namaOffice() };
}

function simpan(b) {
  const d = data();
  if (b.nama !== undefined) {
    const nama = String(b.nama).replace(/\s+/g, " ").trim().slice(0, 60);
    if (nama.length < 2) throw new Salah("Nama wajib diisi.");
    d.nama = nama;
  }
  if (b.kode !== undefined && String(b.kode).trim()) d.kode = String(b.kode).trim().slice(0, 200);
  tulisJson("aktif.json", d);
  return { nama: d.nama || "", adaKode: !!d.kode };
}

async function lapor() {
  const d = data();
  if (!ALAMAT || !d.nama || !d.kode) throw new Salah("Isi nama dan kode tim dulu.");
  const { version } = JSON.parse(fs.readFileSync(path.join(__dirname, "version.json"), "utf8"));
  let res, hasil;
  try {
    res = await fetch(new URL("/aktif", ALAMAT), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: d.id, nama: d.nama, versi: version, kode: d.kode }),
      signal: AbortSignal.timeout(10000),
    });
    hasil = await res.json();
  } catch (e) {
    throw new Salah("Daftar pengguna tidak bisa dihubungi. Periksa internet.");
  }
  if (!res.ok) throw new Salah(hasil.error || `Server daftar pengguna menjawab ${res.status}.`);
  return hasil;
}

const RUTE = { "GET /aktif": status, "POST /aktif": simpan, "POST /aktif/lapor": lapor };

module.exports = { RUTE, _uji: { nilai } };
