// Server MCP (stdio) untuk AI Agent: OpenCode, Claude Code, Codex, dan lainnya.
// Meneruskan permintaan ke server Dikon di komputer ini. stdout hanya untuk pesan MCP.
"use strict";
const fs = require("fs");
const os = require("os");
const path = require("path");
const http = require("http");
const https = require("https");
const readline = require("readline");
const tls = require("tls");
const { X509Certificate } = require("crypto");
const agen = require("./agen.js");

const PORT = Number(process.env.PORT || 3210);
const PAKAI_HTTP = process.argv.includes("--http");
// CA pembuat sertifikat localhost: ca.cer di paket portable, atau milik office-addin-dev-certs.
const DAFTAR_CA = [path.join(__dirname, "ca.cer"), path.join(os.homedir(), ".office-addin-dev-certs", "ca.crt")];
let namaAgen = "AI Agent";

function dikon(jalur, data) {
  const body = Buffer.from(JSON.stringify({ ...data, token: agen.token() }));
  const opsi = { host: "localhost", port: PORT, path: "/local/agen/" + jalur, method: "POST", headers: { "Content-Type": "application/json", "Content-Length": body.length } };
  // X509Certificate menerima DER maupun PEM.
  if (!PAKAI_HTTP) opsi.ca = [...tls.rootCertificates, ...DAFTAR_CA.filter((f) => fs.existsSync(f)).map((f) => new X509Certificate(fs.readFileSync(f)).toString())];
  return new Promise((ok, gagal) => {
    const req = (PAKAI_HTTP ? http : https).request(opsi, (res) => {
      const potong = [];
      res.on("data", (d) => potong.push(d));
      res.on("end", () => {
        try {
          const j = JSON.parse(Buffer.concat(potong).toString("utf8"));
          if (res.statusCode !== 200) return gagal(new Error(j.error || `Dikon menjawab ${res.statusCode}.`));
          ok(j);
        } catch (e) {
          gagal(new Error("Jawaban Dikon tidak dikenal."));
        }
      });
    });
    req.on("error", (e) => gagal(new Error(`Server Dikon tidak menjawab di port ${PORT} (${e.message}). Jalankan Nyalakan-Ulang.cmd.`)));
    req.end(body);
  });
}

async function layani(method, params) {
  if (method === "initialize") {
    namaAgen = params?.clientInfo?.name || namaAgen;
    return {
      protocolVersion: params?.protocolVersion || "2025-06-18",
      capabilities: { tools: {} },
      serverInfo: { name: "dikon", version: "1.0.0" },
      instructions: "Manage the Excel workbook open with the Dikon panel. Start with get_workbook_overview and read before writing. Risky changes wait for the user to approve them in the panel.",
    };
  }
  if (method === "ping") return {};
  if (method === "tools/list") {
    const { alat } = await dikon("daftar", {});
    return { tools: alat };
  }
  if (method === "tools/call") {
    try {
      const h = await dikon("panggil", { nama: params?.name, args: params?.arguments || {}, agen: namaAgen });
      return { content: [{ type: "text", text: `[workbook: ${h.workbook || "tanpa nama"}]\n${h.isi}` }], isError: h.gagal };
    } catch (e) {
      return { content: [{ type: "text", text: e.message }], isError: true };
    }
  }
  throw Object.assign(new Error("Method not found: " + method), { code: -32601 });
}

const jawab = (x) => process.stdout.write(JSON.stringify({ jsonrpc: "2.0", ...x }) + "\n");

readline.createInterface({ input: process.stdin }).on("line", async (baris) => {
  if (!baris.trim()) return;
  let m;
  try {
    m = JSON.parse(baris);
  } catch (e) {
    return jawab({ id: null, error: { code: -32700, message: "Parse error" } });
  }
  if (m.id === undefined || !m.method) return; // notifikasi atau jawaban
  try {
    jawab({ id: m.id, result: await layani(m.method, m.params) });
  } catch (e) {
    jawab({ id: m.id, error: { code: e.code || -32603, message: e.message } });
  }
});
