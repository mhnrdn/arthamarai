// Menjalankan server ArthamarAI atau 9Router di latar belakang (tanpa jendela), lalu langsung selesai.
//   node latar.js server
//   node latar.js 9router <path cli.js> <port>
// Pesan dan error program dicatat di folder "log" (ditulis ulang setiap kali dinyalakan).
"use strict";
const { spawn } = require("child_process");
const fs = require("fs");
const path = require("path");

const [mode, cli, port] = process.argv.slice(2);
const inPackage = path.basename(__dirname).toLowerCase() === "app";
const logDir = path.join(inPackage ? path.dirname(__dirname) : __dirname, "log");

let args;
if (mode === "server") {
  args = [path.join(__dirname, "server.js")];
} else if (mode === "9router" && cli && port) {
  // --tray: tanpa menu. 127.0.0.1: hanya untuk komputer ini.
  args = [cli, "--tray", "--skip-update", "--host", "127.0.0.1", "--port", port];
} else {
  console.error("Pemakaian: node latar.js server | node latar.js 9router <cli.js> <port>");
  process.exit(2);
}

fs.mkdirSync(logDir, { recursive: true });
const logFile = path.join(logDir, `${mode}.log`);
fs.writeFileSync(logFile, `[${new Date().toLocaleString("id-ID")}] menyalakan ${mode}\n`);
const out = fs.openSync(logFile, "a");

const child = spawn(process.execPath, args, {
  cwd: path.dirname(args[0]),
  detached: true,
  windowsHide: true,
  stdio: ["ignore", out, out],
  env: { ...process.env, ARTHAMARAI_LATAR: "1" },
});
child.on("error", (err) => {
  fs.appendFileSync(logFile, `Gagal menyalakan ${mode}: ${err.message}\n`);
  process.exit(1);
});
child.on("spawn", () => process.exit(0));
