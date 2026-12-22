// Menjalankan server ArthamarAI atau 9Router di latar belakang (tanpa jendela), lalu langsung selesai.
//   node latar.js server
//   node latar.js 9router <path cli.js> <port>
// Pesan dan error program dicatat di folder "log" (ditulis ulang setiap kali dinyalakan).
"use strict";
const { spawn } = require("child_process");
const fs = require("fs");
const path = require("path");

const inPackage = path.basename(__dirname).toLowerCase() === "app";
const logDir = path.join(inPackage ? path.dirname(__dirname) : __dirname, "log");

function nyalakan(mode, args) {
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
  fs.closeSync(out);
  child.on("error", (err) => fs.appendFileSync(logFile, `Gagal menyalakan ${mode}: ${err.message}\n`));
  child.unref();
  return child;
}

const nyalakanServer = () => nyalakan("server", [path.join(__dirname, "server.js"), ...process.argv.filter((a) => a === "--http")]);
module.exports = { nyalakanServer };

if (require.main === module) {
  const [mode, cli, port] = process.argv.slice(2);
  let child;
  if (mode === "server") {
    child = nyalakanServer();
  } else if (mode === "9router" && cli && port) {
    // --tray: tanpa menu. 127.0.0.1: hanya untuk komputer ini.
    child = nyalakan("9router", [cli, "--tray", "--skip-update", "--host", "127.0.0.1", "--port", port]);
  } else {
    console.error("Pemakaian: node latar.js server | node latar.js 9router <cli.js> <port>");
    process.exit(2);
  }
  child.on("error", () => process.exit(1));
  child.on("spawn", () => process.exit(0));
}
