// Server lokal untuk add-in "Dikon".
// - Menyajikan file panel (folder public/) lewat HTTPS di https://localhost:3210
// - Meneruskan /api/* ke 9Router (default http://localhost:20128/v1)
// - Menyimpan skills, memory, dan bahan belajar lewat /local/* (lihat lokal.js), dan memasang update (update.js)
// Tanpa dependensi npm. Sertifikat diambil dari office-addin-dev-certs.
//
// Pemakaian:  node server.js            (HTTPS, untuk Excel)
//             node server.js --http     (HTTP biasa, hanya untuk uji di browser)

const http = require("http");
const https = require("https");
const fs = require("fs");
const path = require("path");
const os = require("os");
const lokal = require("./lokal.js");
const update = require("./update.js");
const agenda = require("./agenda.js");
const agen = require("./agen.js");
const aktif = require("./aktif.js");
const cadangan = require("./cadangan.js");

const VERSION = update.versiSekarang();
const PORT = Number(process.env.PORT || 3210);
const UPSTREAM = new URL(process.env.NINEROUTER_URL || "http://localhost:20128/v1");
const PUBLIC_DIR = path.join(__dirname, "public");
const USE_HTTP = process.argv.includes("--http");

const CERT_DIR = path.join(os.homedir(), ".office-addin-dev-certs");
const CERT_FILE = path.join(CERT_DIR, "localhost.crt");
const KEY_FILE = path.join(CERT_DIR, "localhost.key");

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".json": "application/json; charset=utf-8",
  ".ico": "image/x-icon",
};

function sendJson(res, status, obj) {
  res.writeHead(status, { "Content-Type": "application/json; charset=utf-8" });
  res.end(JSON.stringify(obj));
}

// Hanya panel add-in sendiri yang boleh memakai proxy (bukan situs lain yang dibuka di browser).
function allowedOrigin(req) {
  const origin = req.headers.origin;
  if (!origin) return true; // permintaan dari halaman yang sama (GET) atau dari alat lokal
  try {
    const u = new URL(origin);
    return (u.hostname === "localhost" || u.hostname === "127.0.0.1") && Number(u.port) === PORT;
  } catch (e) {
    return false;
  }
}

// Alamat API bisa dipilih per permintaan lewat header X-Upstream-Base (profil penyedia di panel).
function upstreamFor(req) {
  const custom = req.headers["x-upstream-base"];
  if (!custom) return UPSTREAM;
  let u;
  try {
    u = new URL(String(custom).trim());
  } catch (e) {
    throw new Error(`Alamat API tidak valid: ${custom}`);
  }
  if (u.protocol !== "http:" && u.protocol !== "https:") throw new Error("Alamat API harus diawali http:// atau https://");
  return u;
}

function proxy(req, res) {
  if (!allowedOrigin(req)) return sendJson(res, 403, { error: { message: "Ditolak: hanya panel add-in yang boleh memakai server ini." } });
  let upstream;
  try {
    upstream = upstreamFor(req);
  } catch (e) {
    return sendJson(res, 400, { error: { message: e.message } });
  }
  const rest = req.url.slice("/api".length); // contoh: /models, /chat/completions
  const basePath = upstream.pathname.replace(/\/$/, "");
  const target = new URL(basePath + rest, upstream);
  const label = upstream === UPSTREAM ? "9Router" : "penyedia API";

  const headers = {};
  for (const h of ["content-type", "authorization", "accept"]) {
    if (req.headers[h]) headers[h] = req.headers[h];
  }

  const client = target.protocol === "https:" ? https : http;
  const upstreamReq = client.request(
    target,
    { method: req.method, headers },
    (upRes) => {
      const outHeaders = { "Cache-Control": "no-store" };
      if (upRes.headers["content-type"]) outHeaders["Content-Type"] = upRes.headers["content-type"];
      res.writeHead(upRes.statusCode || 502, outHeaders);
      upRes.pipe(res);
    }
  );
  upstreamReq.setTimeout(10 * 60 * 1000, () => upstreamReq.destroy(new Error("timeout")));
  upstreamReq.on("error", (err) => {
    if (res.headersSent) return res.end();
    sendJson(res, 502, {
      error: {
        message:
          label === "9Router"
            ? `Tidak bisa terhubung ke 9Router di ${upstream.origin} (${err.message}). Pastikan 9Router sedang berjalan.`
            : `Tidak bisa terhubung ke ${upstream.origin} (${err.message}). Periksa alamat API dan koneksi internet.`,
      },
    });
  });
  // Batalkan permintaan ke 9Router bila panel membatalkan (tombol Stop).
  res.on("close", () => {
    if (!res.writableFinished) upstreamReq.destroy();
  });
  req.pipe(upstreamReq);
}

function serveStatic(req, res) {
  let urlPath = decodeURIComponent(new URL(req.url, "http://x").pathname);
  if (urlPath === "/") urlPath = "/taskpane.html";
  const filePath = path.normalize(path.join(PUBLIC_DIR, urlPath));
  if (!filePath.startsWith(PUBLIC_DIR + path.sep)) {
    res.writeHead(403);
    return res.end("Forbidden");
  }
  fs.readFile(filePath, (err, data) => {
    if (err) {
      res.writeHead(404);
      return res.end("Not found");
    }
    res.writeHead(200, {
      "Content-Type": MIME[path.extname(filePath).toLowerCase()] || "application/octet-stream",
      "Cache-Control": "no-cache",
    });
    res.end(data);
  });
}

function bacaBody(req) {
  return new Promise((ok, gagal) => {
    const potong = [];
    let n = 0;
    req.on("data", (d) => {
      n += d.length;
      if (n > 1024 * 1024) return gagal(new lokal.Salah("Data terlalu besar."));
      potong.push(d);
    });
    req.on("error", gagal);
    req.on("end", () => {
      try {
        ok(n ? JSON.parse(Buffer.concat(potong).toString("utf8")) : {});
      } catch (e) {
        gagal(new lokal.Salah("Data bukan JSON yang valid."));
      }
    });
  });
}

const RUTE_LOKAL = {
  ...lokal.RUTE,
  ...agenda.RUTE,
  ...agen.RUTE,
  ...aktif.RUTE,
  ...cadangan.RUTE,
  "GET /versi": () => ({ version: VERSION, hasil: update.hasilTerakhir() }),
  "GET /update": (q) => update.cek(q.paksa === "1"),
  "POST /update": async () => {
    const r = await update.pasang({ port: PORT, http: USE_HTTP });
    setTimeout(() => process.exit(0), 500); // terap-update.js melanjutkan
    return r;
  },
};

// Data lokal hanya untuk panel sendiri. POST wajib JSON, supaya situs lain tidak bisa mengirim tanpa izin CORS.
async function localApi(req, res) {
  const u = new URL(req.url, "http://x");
  const host = String(req.headers.host || "").replace(/:\d+$/, "");
  const json = /^application\/json\b/.test(req.headers["content-type"] || "");
  if (!allowedOrigin(req) || !["localhost", "127.0.0.1", "[::1]"].includes(host) || (req.method === "POST" && !json)) {
    return sendJson(res, 403, { error: "Ditolak: hanya panel add-in yang boleh memakai server ini." });
  }
  const fn = Object.hasOwn(RUTE_LOKAL, `${req.method} ${u.pathname.slice("/local".length)}`) && RUTE_LOKAL[`${req.method} ${u.pathname.slice("/local".length)}`];
  if (!fn) return sendJson(res, 404, { error: "Tidak ditemukan." });
  try {
    const arg = req.method === "POST" ? await bacaBody(req) : Object.fromEntries(u.searchParams);
    sendJson(res, 200, await fn(arg));
    if (req.method === "POST" && /^\/local\/(skill|aturan|memory|belajar)\b/.test(u.pathname)) cadangan.jadwalkan();
  } catch (e) {
    if (!(e instanceof lokal.Salah)) console.error(e);
    sendJson(res, 400, { error: e.message });
  }
}

// Alamat yang cacat (mis. "/%" atau "//") tidak boleh mematikan server.
function handler(req, res) {
  const gagal = (e) => {
    console.error(`Permintaan ditolak (${req.url}): ${e.message}`);
    if (res.headersSent) return res.end();
    sendJson(res, 400, { error: "Permintaan tidak valid." });
  };
  try {
    const hasil = rute(req, res);
    if (hasil && hasil.catch) hasil.catch(gagal);
  } catch (e) {
    gagal(e);
  }
}

function rute(req, res) {
  if (req.url === "/health") return sendJson(res, 200, { ok: true, version: VERSION, pid: process.pid, upstream: UPSTREAM.href });
  if (req.url.startsWith("/local/")) return localApi(req, res);
  if (req.url.startsWith("/api/")) return proxy(req, res);
  if (req.method !== "GET" && req.method !== "HEAD") {
    res.writeHead(405);
    return res.end();
  }
  serveStatic(req, res);
}

// Paket portable membuat sertifikatnya sendiri (cert.pfx + cert-pass.txt di folder server).
const PFX_FILE = path.join(__dirname, "cert.pfx");
const PFX_PASS = path.join(__dirname, "cert-pass.txt");
function tlsOptions() {
  if (fs.existsSync(PFX_FILE) && fs.existsSync(PFX_PASS)) {
    return { pfx: fs.readFileSync(PFX_FILE), passphrase: fs.readFileSync(PFX_PASS, "utf8").trim() };
  }
  return { cert: fs.readFileSync(CERT_FILE), key: fs.readFileSync(KEY_FILE) };
}

let server;
if (USE_HTTP) {
  server = http.createServer(handler);
} else {
  const hasPfx = fs.existsSync(PFX_FILE) && fs.existsSync(PFX_PASS);
  if (!hasPfx && (!fs.existsSync(CERT_FILE) || !fs.existsSync(KEY_FILE))) {
    console.error(
      "Sertifikat HTTPS belum ada.\n" +
        "Jalankan sekali:  npx office-addin-dev-certs install\n" +
        "(atau jalankan install.ps1), lalu jalankan server ini lagi."
    );
    process.exit(1);
  }
  server = https.createServer(tlsOptions(), handler);
}

// Hanya mendengarkan di loopback, supaya tidak bisa diakses dari jaringan lain.
server.on("error", (err) => {
  if (err.code === "EADDRINUSE") {
    console.error(`Port ${PORT} sudah dipakai. Mungkin server ini sudah berjalan di jendela lain.`);
  } else {
    console.error(err);
  }
  process.exit(1);
});
server.listen(PORT, "127.0.0.1", () => {
  agenda.mulai(); // jalan kecuali pencatatan dimatikan pemilik laptop
  cadangan.mulai();
  const scheme = USE_HTTP ? "http" : "https";
  console.log(`Dikon berjalan di ${scheme}://localhost:${PORT}`);
  console.log(`Meneruskan /api ke 9Router: ${UPSTREAM.href} (atau ke penyedia yang dipilih di panel)`);
  if (!process.env.ARTHAMARAI_LATAR) console.log("Biarkan jendela ini terbuka selama memakai add-in di Excel. Tekan Ctrl+C untuk berhenti.");
});
// Juga di ::1 agar "localhost" yang diselesaikan ke IPv6 tetap bisa.
const server6 = USE_HTTP
  ? http.createServer(handler)
  : https.createServer(tlsOptions(), handler);
server6.on("error", () => {}); // abaikan bila IPv6 tidak tersedia
server6.listen(PORT, "::1");
