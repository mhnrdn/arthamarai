// Pembaruan Dikon dari GitHub Releases.
// Satu rilis berisi dua file: arthamarai-update.json (isi program) dan arthamarai-update.json.sig (tanda tangan Ed25519).
// File hanya dipasang kalau tanda tangannya cocok dengan kunci-publik.pem dan versinya lebih baru.
"use strict";
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const { spawn } = require("child_process");
const { Salah } = require("./lokal.js");

const APP = __dirname;
const IN_PACKAGE = path.basename(APP).toLowerCase() === "app";
const ROOT = IN_PACKAGE ? path.dirname(APP) : APP;
const WORK = path.join(ROOT, ".update");
const BASE = process.env.ARTHAMARAI_UPDATE_URL || "https://github.com/mhnrdn/arthamarai/releases/latest/download/";
const MAX_BYTES = 30 * 1024 * 1024;

function versiSekarang() {
  return JSON.parse(fs.readFileSync(path.join(APP, "version.json"), "utf8")).version;
}

function bandingkan(a, b) {
  const p = (v) => {
    if (!/^\d+\.\d+\.\d+$/.test(String(v))) throw new Error("Nomor versi tidak valid: " + v);
    return v.split(".").map(Number);
  };
  const x = p(a);
  const y = p(b);
  for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return x[i] < y[i] ? -1 : 1;
  return 0;
}

async function unduh(nama) {
  let res;
  try {
    res = await fetch(new URL(nama, BASE), { redirect: "follow", signal: AbortSignal.timeout(60000) });
  } catch (e) {
    throw new Salah("Tidak bisa menghubungi GitHub. Periksa koneksi internet.");
  }
  if (res.status === 404) return null;
  if (!res.ok) throw new Error(`Server update menjawab ${res.status}.`);
  const buf = Buffer.from(await res.arrayBuffer());
  if (buf.length > MAX_BYTES) throw new Error("File update terlalu besar.");
  return buf;
}

// Tujuan file di dalam folder pemasangan. Hanya file program; sertifikat, log, dan data tidak bisa ditimpa.
function tujuan(rel) {
  const parts = String(rel).split("/");
  const bersih = parts.every((s) => /^[A-Za-z0-9][A-Za-z0-9._ -]*$/.test(s) && !s.endsWith(".") && !s.endsWith(" "));
  if (!bersih) throw new Error("Path tidak diizinkan: " + rel);
  const [zona, ...sisa] = parts;
  const p = sisa.join("/");
  if (zona === "app" && (/^(public|skills)\/.+/.test(p) || /^[\w-]+\.js$/.test(p) || ["version.json", "manifest.xml", "package.json"].includes(p))) {
    return path.join(APP, ...sisa);
  }
  if (zona === "root" && /^[\w-]+\.(ps1|cmd|txt)$/i.test(p)) {
    const file = path.join(ROOT, p);
    return IN_PACKAGE || fs.existsSync(file) ? file : null; // salinan pengembangan tidak perlu file pelepas
  }
  throw new Error("Path tidak diizinkan: " + rel);
}

function periksa(json, sig, kunci) {
  const pub = crypto.createPublicKey(kunci || fs.readFileSync(path.join(APP, "kunci-publik.pem")));
  if (!crypto.verify(null, json, pub, Buffer.from(sig.toString("utf8").trim(), "base64"))) {
    throw new Error("Tanda tangan update tidak cocok. File ditolak dan tidak dipasang.");
  }
  const b = JSON.parse(json.toString("utf8"));
  if (b.product !== "arthamarai" || !b.files) throw new Error("Isi update tidak dikenal.");
  return b;
}

// Tanda tangan (kurang dari 100 byte) diunduh dulu; paket hanya diunduh ulang bila tanda tangannya berubah.
async function ambil(lama) {
  const sig = await unduh("arthamarai-update.json.sig");
  if (sig && lama?.sig?.equals(sig)) return lama;
  const json = await unduh("arthamarai-update.json");
  if (!json) return { sig: null, bundle: null };
  if (!sig) throw new Error("Tanda tangan update tidak ada. File ditolak.");
  return { sig, bundle: periksa(json, sig) };
}

let cache = null; // { waktu, sig, bundle }
async function cek(paksa) {
  const current = versiSekarang();
  if (paksa || !cache || Date.now() - cache.waktu > 30 * 1000) cache = { ...(await ambil(cache)), waktu: Date.now() };
  const b = cache.bundle;
  if (!b) return { current, available: false, note: "Belum ada rilis yang bisa diambil." };
  return { current, latest: b.version, available: bandingkan(b.version, current) > 0, notes: String(b.notes || "") };
}

// Siapkan file baru, lalu serahkan pertukarannya ke terap-update.js karena server ini harus berhenti dulu.
async function pasang({ port, http }) {
  const info = await cek(true);
  if (!info.available) throw new Error("Dikon sudah versi terbaru.");
  const b = cache.bundle;
  fs.rmSync(WORK, { recursive: true, force: true });
  fs.mkdirSync(path.join(WORK, "baru"), { recursive: true });
  const daftar = [];
  for (const [rel, f] of Object.entries(b.files)) {
    const file = tujuan(rel);
    if (!file) continue;
    const simpan = path.join(WORK, "baru", String(daftar.length));
    fs.writeFileSync(simpan, Buffer.from(f, "base64"));
    daftar.push({ file, baru: simpan });
  }
  if (IN_PACKAGE && b.files["app/manifest.xml"] && fs.existsSync(path.join(ROOT, "catalog"))) {
    daftar.push({ file: path.join(ROOT, "catalog", "manifest.xml"), baru: daftar.find((d) => d.file === path.join(APP, "manifest.xml")).baru });
  }
  const rencana = path.join(WORK, "rencana.json");
  fs.writeFileSync(rencana, JSON.stringify({ dari: info.current, ke: b.version, port, http, pid: process.pid, app: APP, root: ROOT, daftar }));
  // Salinan terpisah, supaya bisa menimpa terap-update.js yang lama.
  const kerja = path.join(WORK, "terap-update.js");
  fs.copyFileSync(path.join(APP, "terap-update.js"), kerja);
  spawn(process.execPath, [kerja, rencana], { cwd: ROOT, detached: true, windowsHide: true, stdio: "ignore" }).unref();
  return { dari: info.current, ke: b.version };
}

function hasilTerakhir() {
  try {
    return JSON.parse(fs.readFileSync(path.join(WORK, "hasil.json"), "utf8"));
  } catch (e) {
    return null;
  }
}

module.exports = { versiSekarang, bandingkan, periksa, tujuan, cek, pasang, hasilTerakhir };
