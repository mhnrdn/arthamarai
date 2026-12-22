// Membuat pasangan kunci tanda tangan rilis (sekali saja). Kunci rahasia disimpan di luar folder proyek.
"use strict";
const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");
const { execFileSync } = require("child_process");
const dir = path.join(os.homedir(), ".arthamarai-kunci");
const file = path.join(dir, "kunci-rahasia.pem");
if (fs.existsSync(file)) {
  console.error("Kunci sudah ada, tidak ditimpa: " + file);
  process.exit(1);
}
const { publicKey, privateKey } = crypto.generateKeyPairSync("ed25519");
fs.mkdirSync(dir, { recursive: true });
fs.writeFileSync(file, privateKey.export({ type: "pkcs8", format: "pem" }), { mode: 0o600 });
execFileSync("icacls", [dir, "/inheritance:r", "/grant:r", `${os.userInfo().username}:(OI)(CI)F`], { stdio: "ignore" });
fs.writeFileSync(path.join(__dirname, "..", "kunci-publik.pem"), publicKey.export({ type: "spki", format: "pem" }));
console.log("Kunci rahasia: " + file + "\nKunci publik : kunci-publik.pem");
