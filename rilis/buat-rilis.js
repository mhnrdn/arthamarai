// Membuat paket update bertanda tangan di rilis/keluar/.
//   node rilis/buat-rilis.js "Catatan perubahan"
// Unggah dengan: gh release create v<versi> rilis/keluar/* --notes "..."
"use strict";
const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");
const root = path.join(__dirname, "..");
const kunci = process.env.ARTHAMARAI_KUNCI || path.join(os.homedir(), ".arthamarai-kunci", "kunci-rahasia.pem");
const keluar = process.env.ARTHAMARAI_KELUAR || path.join(__dirname, "keluar");

const files = {};
const tambah = (rel, src) => (files[rel] = fs.readFileSync(src).toString("base64"));
const telusuri = (dir, rel) => {
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    if (e.name.startsWith("_") || e.name.startsWith(".")) continue;
    if (e.isDirectory()) telusuri(path.join(dir, e.name), `${rel}/${e.name}`);
    else tambah(`${rel}/${e.name}`, path.join(dir, e.name));
  }
};
for (const f of ["server.js", "latar.js", "lokal.js", "agenda.js", "laporan.js", "agen.js", "mcp.js", "aktif.js", "cadangan.js", "update.js", "terap-update.js", "version.json", "manifest.xml"]) tambah("app/" + f, path.join(root, f));
telusuri(path.join(root, "public"), "app/public");
telusuri(path.join(root, "skills"), "app/skills");
for (const f of ["layanan.ps1", "pantau-excel.ps1", "cetak-pdf.ps1", "Nyalakan-Ulang.cmd", "Matikan.cmd"]) tambah("root/" + f, path.join(root, f));
for (const f of ["lepas.ps1", "Lepas.cmd", "BACA-SAYA.txt"]) tambah("root/" + f, path.join(root, "portable", f));

// Salinan cadangan: pemasangan yang folder programnya bukan "app" tidak menerima file root/ yang belum ada.
tambah("app/public/cetak-pdf.ps1", path.join(root, "cetak-pdf.ps1"));

const { version } = JSON.parse(fs.readFileSync(path.join(root, "version.json"), "utf8"));
const json = Buffer.from(JSON.stringify({ product: "arthamarai", version, notes: process.argv[2] || "", files }));
const sig = crypto.sign(null, json, crypto.createPrivateKey(fs.readFileSync(kunci))).toString("base64");
require("../update.js").periksa(json, Buffer.from(sig)); // pastikan cocok dengan kunci publik di program
Object.keys(files).forEach((f) => require("../update.js").tujuan(f));
fs.mkdirSync(keluar, { recursive: true });
fs.writeFileSync(path.join(keluar, "arthamarai-update.json"), json);
fs.writeFileSync(path.join(keluar, "arthamarai-update.json.sig"), sig);
console.log(`Rilis ${version}: ${Object.keys(files).length} file, ${(json.length / 1024).toFixed(0)} KB -> ${keluar}`);
