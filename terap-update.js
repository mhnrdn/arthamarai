// Dijalankan oleh update.js di proses terpisah: tunggu server lama berhenti, cadangkan, tukar file,
// nyalakan versi baru, dan kembalikan versi lama kalau versi baru tidak menjawab.
"use strict";
const fs = require("fs");
const path = require("path");
const { spawnSync } = require("child_process");

const r = JSON.parse(fs.readFileSync(process.argv[2], "utf8"));
const WORK = path.dirname(process.argv[2]);
const tidur = (ms) => new Promise((ok) => setTimeout(ok, ms));

function health() {
  return new Promise((ok) => {
    const mod = require(r.http ? "http" : "https");
    const req = mod.get({ host: "127.0.0.1", port: r.port, path: "/health", rejectUnauthorized: false, timeout: 2000 }, (res) => {
      let s = "";
      res.on("data", (d) => (s += d));
      res.on("end", () => {
        try {
          ok(JSON.parse(s));
        } catch (e) {
          ok(null);
        }
      });
    });
    req.on("timeout", () => req.destroy());
    req.on("error", () => ok(null));
  });
}

async function cobaTulis(fn) {
  for (let i = 0; ; i++) {
    try {
      return fn();
    } catch (e) {
      if (i >= 20 || !["EBUSY", "EPERM", "EACCES"].includes(e.code)) throw e; // mis. sedang disinkron OneDrive
      await tidur(250);
    }
  }
}

function nyalakan() {
  // Dijalankan sebagai proses sendiri supaya selalu memakai latar.js yang sekarang terpasang.
  const args = [path.join(r.app, "latar.js"), "server"];
  if (r.http) args.push("--http");
  spawnSync(process.execPath, args, { windowsHide: true, stdio: "ignore", timeout: 15000, env: { ...process.env, PORT: String(r.port) } });
}

async function kembalikan(catatan) {
  for (const d of [...catatan].reverse()) {
    if (d.cadangan) await cobaTulis(() => fs.copyFileSync(d.cadangan, d.file));
    else await cobaTulis(() => fs.rmSync(d.file, { force: true }));
  }
}

(async () => {
  const hasil = { dari: r.dari, ke: r.ke, waktu: new Date().toISOString(), berhasil: false };
  const catatan = [];
  try {
    for (let i = 0; i < 40 && (await health()); i++) await tidur(250);
    if (await health()) throw new Error("Server lama tidak mau berhenti.");
    fs.mkdirSync(path.join(WORK, "lama"), { recursive: true });
    for (const [i, d] of r.daftar.entries()) {
      const ada = fs.existsSync(d.file);
      const cadangan = ada ? path.join(WORK, "lama", String(i)) : null;
      if (ada) fs.copyFileSync(d.file, cadangan);
      catatan.push({ file: d.file, cadangan });
      fs.mkdirSync(path.dirname(d.file), { recursive: true });
      await cobaTulis(() => fs.copyFileSync(d.baru, d.file));
    }
    nyalakan();
    let h = null;
    for (let i = 0; i < 40; i++) {
      await tidur(500);
      h = await health();
      if (h) break;
    }
    if (!h || h.version !== r.ke) {
      if (h && h.pid) try { process.kill(h.pid); } catch (e) { /* sudah berhenti */ }
      throw new Error("Versi baru tidak menyala dengan benar.");
    }
    hasil.berhasil = true;
  } catch (e) {
    hasil.pesan = e.message + " Versi lama dipakai lagi.";
    try {
      await kembalikan(catatan);
    } catch (e2) {
      hasil.pesan = `${e.message} Pengembalian versi lama juga gagal (${e2.message}). Jalankan Pasang.cmd lagi.`;
    }
    await tidur(500);
    if (!(await health())) nyalakan();
  }
  fs.writeFileSync(path.join(WORK, "hasil.json"), JSON.stringify(hasil));
})();
