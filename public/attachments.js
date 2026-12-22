// Lampiran file untuk chat: CSV/TSV/teks dibaca langsung, Excel diurai dengan SheetJS (dimuat saat perlu).
(function () {
  const INLINE_CHARS = 20000; // bagian awal yang langsung dikirim di pesan
  const MAX_FILE_BYTES = 25 * 1024 * 1024;
  const TEXT_EXT = ["csv", "tsv", "txt", "json", "md", "xml", "html", "htm", "log", "sql"];
  const BOOK_EXT = ["xlsx", "xlsm", "xlsb", "xls", "ods"];
  const IMAGE_EXT = ["png", "jpg", "jpeg", "webp", "gif", "bmp"];
  const IMAGE_MAX_SIDE = 2000; // piksel; gambar lebih besar diperkecil
  const IMAGE_MAX_BYTES = 3.5 * 1024 * 1024; // setelah diperkecil (base64 ±4,7 MB)
  const SHEETJS_URL = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";

  const store = new Map(); // nama -> lampiran

  function detectDelimiter(text) {
    const first = text.split(/\r?\n/).slice(0, 5).join("\n");
    const counts = { ",": 0, ";": 0, "\t": 0, "|": 0 };
    let inQ = false;
    for (const ch of first) {
      if (ch === '"') inQ = !inQ;
      else if (!inQ && ch in counts) counts[ch]++;
    }
    return Object.entries(counts).sort((a, b) => b[1] - a[1])[0][1] > 0
      ? Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0]
      : ",";
  }

  function parseDelimited(text, delim) {
    const rows = [];
    let row = [];
    let field = "";
    let inQ = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQ) {
        if (ch === '"') {
          if (text[i + 1] === '"') {
            field += '"';
            i++;
          } else inQ = false;
        } else field += ch;
      } else if (ch === '"' && field === "") inQ = true;
      else if (ch === delim) {
        row.push(field);
        field = "";
      } else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && text[i + 1] === "\n") i++;
        row.push(field);
        rows.push(row);
        row = [];
        field = "";
      } else field += ch;
    }
    if (field !== "" || row.length) {
      row.push(field);
      rows.push(row);
    }
    // Ubah angka yang jelas menjadi number. Pemisah ";" biasanya berarti format Indonesia
    // (titik = ribuan), jadi di situ hanya bilangan bulat yang diubah. Angka dengan nol di depan
    // (mis. nomor telepon 0812...) tetap teks.
    const numRe = delim === ";" ? /^-?(0|[1-9]\d*)$/ : /^-?(0|[1-9]\d*)(\.\d+)?$/;
    return rows.map((r) => r.map((v) => (numRe.test(v.trim()) && v.trim().length < 16 ? Number(v) : v)));
  }

  function toBase64(buf) {
    const bytes = new Uint8Array(buf);
    let s = "";
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(s);
  }

  let sheetJsPromise = null;
  function loadSheetJS() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    if (!sheetJsPromise) {
      sheetJsPromise = new Promise((resolve, reject) => {
        const s = document.createElement("script");
        s.src = SHEETJS_URL;
        s.onload = () => (window.XLSX ? resolve(window.XLSX) : reject(new Error("SheetJS tidak termuat")));
        s.onerror = () => {
          sheetJsPromise = null;
          reject(new Error("Gagal memuat pembaca file Excel (perlu internet)."));
        };
        document.head.appendChild(s);
      });
    }
    return sheetJsPromise;
  }

  function uniqueName(name) {
    if (!store.has(name)) return name;
    const dot = name.lastIndexOf(".");
    const base = dot > 0 ? name.slice(0, dot) : name;
    const ext = dot > 0 ? name.slice(dot) : "";
    let n = 2;
    while (store.has(`${base} (${n})${ext}`)) n++;
    return `${base} (${n})${ext}`;
  }

  function loadImage(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => resolve({ img, url });
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error(`${file.name} bukan gambar yang bisa dibaca.`));
      };
      img.src = url;
    });
  }

  function dataUrlBytes(dataUrl) {
    return Math.round(((dataUrl.length - dataUrl.indexOf(",") - 1) * 3) / 4);
  }

  // Baca gambar, perkecil bila perlu, kembalikan data URL (PNG untuk screenshot, JPEG bila terlalu besar).
  async function readImage(file) {
    const { img, url } = await loadImage(file);
    try {
      const w0 = img.naturalWidth;
      const h0 = img.naturalHeight;
      const scale = Math.min(1, IMAGE_MAX_SIDE / Math.max(w0, h0));
      const w = Math.max(1, Math.round(w0 * scale));
      const h = Math.max(1, Math.round(h0 * scale));
      const canvas = document.createElement("canvas");
      canvas.width = w;
      canvas.height = h;
      const g = canvas.getContext("2d");
      g.fillStyle = "#ffffff"; // latar putih untuk gambar transparan
      g.fillRect(0, 0, w, h);
      g.drawImage(img, 0, 0, w, h);
      let dataUrl = canvas.toDataURL("image/png");
      let q = 0.92;
      while (dataUrlBytes(dataUrl) > IMAGE_MAX_BYTES && q > 0.4) {
        dataUrl = canvas.toDataURL("image/jpeg", q);
        q -= 0.12;
      }
      if (dataUrlBytes(dataUrl) > IMAGE_MAX_BYTES) throw new Error(`${file.name} terlalu besar meski sudah diperkecil.`);
      return { dataUrl, width: w, height: h, originalWidth: w0, originalHeight: h0 };
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  function screenshotName(file) {
    // Gambar hasil tempel (Ctrl+V) biasanya bernama "image.png": beri nama yang jelas.
    if (!/^image\.(png|jpe?g|gif|bmp|webp)$/i.test(file.name)) return file.name;
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `screenshot-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}.png`;
  }

  async function addFile(file) {
    if (file.size > MAX_FILE_BYTES) throw new Error(`${file.name} terlalu besar (maks 25 MB).`);
    let ext = (file.name.split(".").pop() || "").toLowerCase();
    if (!ext || ext === file.name.toLowerCase()) ext = (file.type.split("/")[1] || "").toLowerCase();
    let att;

    if (IMAGE_EXT.includes(ext) || /^image\//.test(file.type)) {
      const name = uniqueName(screenshotName(file));
      const im = await readImage(file);
      att = {
        name,
        kind: "image",
        ext: ext || "png",
        size: dataUrlBytes(im.dataUrl),
        dataUrl: im.dataUrl,
        width: im.width,
        height: im.height,
        summary: `gambar ${im.originalWidth}×${im.originalHeight}` + (im.width !== im.originalWidth ? ` (diperkecil ke ${im.width}×${im.height})` : ""),
        text: "",
      };
      store.set(name, att);
      return att;
    }

    const name = uniqueName(file.name);
    if (TEXT_EXT.includes(ext)) {
      const text = await file.text();
      att = { name, kind: "text", ext, size: file.size, text };
      if (ext === "csv" || ext === "tsv") {
        const delim = ext === "tsv" ? "\t" : detectDelimiter(text);
        att.rows = parseDelimited(text, delim);
        att.summary = `${att.rows.length} baris × ${Math.max(0, ...att.rows.map((r) => r.length))} kolom (pemisah "${delim === "\t" ? "tab" : delim}")`;
      }
    } else if (BOOK_EXT.includes(ext)) {
      const buf = await file.arrayBuffer();
      att = { name, kind: "workbook", ext, size: file.size };
      if (ext === "xlsx" || ext === "xlsm") att.base64 = toBase64(buf);
      try {
        const XLSX = await loadSheetJS();
        const wb = XLSX.read(buf, { type: "array", cellDates: true });
        att.sheets = {};
        const parts = [];
        for (const sn of wb.SheetNames) {
          const ws = wb.Sheets[sn];
          att.sheets[sn] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" }).map((r) =>
            r.map((v) => (v instanceof Date ? v.toISOString().slice(0, 10) : v))
          );
          parts.push(`### Sheet: ${sn} (${att.sheets[sn].length} baris)\n` + XLSX.utils.sheet_to_csv(ws));
        }
        att.text = parts.join("\n\n");
        att.summary = `${wb.SheetNames.length} sheet: ${wb.SheetNames.join(", ")}`;
      } catch (e) {
        if (!att.base64) throw e;
        att.text = `(Isi ${name} tidak bisa dibaca: ${e.message} File tetap bisa diimpor ke workbook dengan import_attachment.)`;
        att.summary = "isi belum terbaca";
      }
    } else {
      throw new Error(`Tipe file .${ext} belum didukung. Gunakan gambar (PNG/JPG), CSV, TSV, TXT, JSON, atau Excel (.xlsx).`);
    }
    store.set(name, att);
    return att;
  }

  function messageBlock(att) {
    if (att.kind === "image") {
      return `<image name="${att.name.replace(/"/g, "'")}" info="${att.summary}"/>`;
    }
    const total = att.text.length;
    const head = att.text.slice(0, INLINE_CHARS);
    const more =
      total > INLINE_CHARS
        ? `\n[... dipotong: ${INLINE_CHARS} dari ${total} karakter ditampilkan. Pakai read_attachment untuk membaca sisanya, atau import_attachment untuk memasukkannya ke workbook.]`
        : "";
    const meta = att.summary ? ` info="${att.summary.replace(/"/g, "'")}"` : "";
    return `<attachment name="${att.name.replace(/"/g, "'")}" type="${att.ext}"${meta}>\n${head}${more}\n</attachment>`;
  }

  window.Attachments = {
    addFile,
    get: (name) => {
      if (store.has(name)) return store.get(name);
      const lower = String(name || "").toLowerCase();
      for (const [k, v] of store) if (k.toLowerCase() === lower) return v;
      return null;
    },
    remove: (name) => store.delete(name),
    names: () => [...store.keys()],
    clear: () => store.clear(),
    messageBlock,
    accept: [...IMAGE_EXT, ...TEXT_EXT, ...BOOK_EXT].map((e) => "." + e).join(","),
    _parseDelimited: parseDelimited,
    _detectDelimiter: detectDelimiter,
  };
})();
