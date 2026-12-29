// Penghubung AI Agent (lewat mcp.js) dengan panel Dikon. Server hanya meneruskan: pekerjaan di Excel
// tetap dilakukan panel, jadi persetujuan dan tombol Batalkan berlaku.
"use strict";
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const lokal = require("./lokal.js");
const { DATA, bacaJson, tulisJson } = lokal._data;
const { Salah } = lokal;

const FILE_TOKEN = path.join(DATA, "agen-token");
const FILE_ALAT = path.join(DATA, "agen-alat.json");
const HIDUP = 40000; // panel dianggap ada bila meminta pekerjaan dalam selang ini
const TUNGGU_AMBIL = 25000;
let BATAS = 300000; // satu pekerjaan, termasuk menunggu persetujuan

function token() {
  try {
    const t = fs.readFileSync(FILE_TOKEN, "utf8").trim();
    if (t) return t;
  } catch (e) {
    /* belum ada */
  }
  fs.mkdirSync(DATA, { recursive: true });
  const t = crypto.randomBytes(32).toString("hex");
  fs.writeFileSync(FILE_TOKEN, t, { mode: 0o600 });
  return t;
}

function cekToken(t) {
  const a = Buffer.from(String(t || ""));
  const b = Buffer.from(token());
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) throw new Salah("Token AI Agent salah.");
}

let panel = null; // { id, workbook, terlihat }
let penunggu = null; // fungsi penerima pekerjaan dari panel yang sedang menunggu
const antre = [];
const jalan = new Map(); // id pekerjaan -> selesai(hasil)

const panelAda = () => !!panel && Date.now() - panel.terlihat < HIDUP;

function kirim() {
  if (!penunggu || !antre.length) return;
  const terima = penunggu;
  penunggu = null;
  terima(antre.shift());
}

// Panel meminta pekerjaan (menunggu sampai ada). Hanya satu panel yang dilayani.
function ambil(b) {
  const id = String(b.panel || "").slice(0, 40);
  if (!id) throw new Salah("Panel tidak dikenal.");
  if (panelAda() && panel.id !== id) return { lain: panel.workbook };
  panel = { id, workbook: String(b.workbook || "").slice(0, 260), terlihat: Date.now() };
  if (Array.isArray(b.alat)) {
    fs.mkdirSync(DATA, { recursive: true });
    tulisJson(FILE_ALAT, b.alat);
  }
  if (penunggu) penunggu(null);
  return new Promise((ok) => {
    const waktu = setTimeout(() => terima(null), TUNGGU_AMBIL);
    waktu.unref();
    const terima = (kerja) => {
      clearTimeout(waktu);
      if (penunggu === terima) penunggu = null;
      if (panel?.id === id) panel.terlihat = Date.now();
      ok({ kerja });
    };
    penunggu = terima;
    kirim();
  });
}

function hasil(b) {
  const selesai = jalan.get(b.id);
  if (panel) panel.terlihat = Date.now();
  if (selesai) selesai({ isi: b.isi, gagal: !!b.gagal, workbook: panel?.workbook || "" });
  return { diterima: !!selesai };
}

// Pemilik menutup akses dari panel.
function lepas(b) {
  if (panel && panel.id === b.panel) {
    panel = null;
    if (penunggu) penunggu(null);
  }
  return { dilepas: true };
}

const TIDAK_ADA = "Panel Dikon tidak tersambung. Buka Excel dan panel Dikon, lalu di Pengaturan centang 'Izinkan AI Agent'.";

function panggil(b) {
  cekToken(b.token);
  // Sedang mengerjakan sesuatu yang lama juga berarti panel ada.
  if (!panelAda() && !jalan.size) throw new Salah(TIDAK_ADA);
  const id = crypto.randomBytes(8).toString("hex");
  return new Promise((ok, gagal) => {
    const waktu = setTimeout(() => {
      jalan.delete(id);
      const i = antre.findIndex((k) => k.id === id);
      if (i >= 0) antre.splice(i, 1);
      gagal(new Salah("Panel Dikon tidak menyelesaikan permintaan. Periksa workbook sebelum mencoba lagi."));
    }, BATAS);
    waktu.unref();
    jalan.set(id, (h) => {
      clearTimeout(waktu);
      jalan.delete(id);
      ok(h);
    });
    antre.push({ id, nama: String(b.nama || ""), args: b.args || {}, agen: String(b.agen || "AI Agent").slice(0, 40) });
    kirim();
  });
}

const RUTE = {
  // dipakai panel
  "POST /agen/ambil": ambil,
  "POST /agen/hasil": hasil,
  "POST /agen/lepas": lepas,
  "GET /agen/config": () => ({ node: process.execPath, skrip: path.join(__dirname, "mcp.js") }),
  // dipakai mcp.js (wajib token)
  "POST /agen/daftar": (b) => (cekToken(b.token), { alat: bacaJson(FILE_ALAT, []) }),
  "POST /agen/panggil": panggil,
};

module.exports = { RUTE, token, _uji: { setBatas: (ms) => (BATAS = ms) } };
