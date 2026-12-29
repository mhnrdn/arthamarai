// Dipakai GitHub Actions: menentukan versi rilis berikutnya dan menuliskannya ke version.json (hanya di mesin build).
//   node rilis/versi-baru.js [versi-rilis-terakhir]
// Dipakai versi di version.json bila sudah lebih tinggi; kalau tidak, rilis terakhir dinaikkan satu.
"use strict";
const fs = require("fs");
const path = require("path");
const { bandingkan } = require("../update.js");

const file = path.join(__dirname, "..", "version.json");
let { version } = JSON.parse(fs.readFileSync(file, "utf8"));
const lama = String(process.argv[2] || "").replace(/^v/, "");
if (lama && bandingkan(version, lama) <= 0) {
  const [a, b, c] = lama.split(".").map(Number);
  version = `${a}.${b}.${c + 1}`;
  fs.writeFileSync(file, JSON.stringify({ version }) + "\n");
}
console.log(version);
