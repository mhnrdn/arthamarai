// Pengguna aktif: nama (akun Office, atau nama user Windows), ID acak, dan versi dikirim ke Worker. Lihat cloudflare/README.md.
// Email, nama file, dan isi Excel tidak dikirim. Fitur mati selama ALAMAT kosong.
"use strict";
const crypto = require("crypto");
const fs = require("fs");
const os = require("os");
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

// Nama akun Office di komputer ini. Kunci registry ini tidak resmi, jadi boleh gagal.
async function namaOffice() {
  if (process.platform !== "win32") return "";
  const akun = await regQuery(["HKCU\\Software\\Microsoft\\Office\\16.0\\Common\\Identity\\Identities", "/s", "/v", "FriendlyName"]);
  return nilai(akun, "FriendlyName") || nilai(await regQuery(["HKCU\\Software\\Microsoft\\Office\\Common\\UserInfo", "/v", "UserName"]), "UserName");
}

const nama = async () => ((await namaOffice()) || os.userInfo().username).replace(/\s+/g, " ").trim().slice(0, 60);

async function lapor() {
  const d = data();
  if (!ALAMAT) throw new Salah("Daftar pengguna belum diaktifkan.");
  const { version } = JSON.parse(fs.readFileSync(path.join(__dirname, "version.json"), "utf8"));
  let res, hasil;
  try {
    res = await fetch(new URL("/aktif", ALAMAT), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: d.id, nama: await nama(), versi: version }),
      signal: AbortSignal.timeout(10000),
    });
    hasil = await res.json();
  } catch (e) {
    throw new Salah("Daftar pengguna tidak bisa dihubungi. Periksa internet.");
  }
  if (!res.ok) throw new Salah(hasil.error || `Server daftar pengguna menjawab ${res.status}.`);
  return hasil;
}

const RUTE = { "GET /aktif": () => ({ siap: !!ALAMAT }), "POST /aktif/lapor": lapor };

module.exports = { RUTE, _uji: { nilai } };
