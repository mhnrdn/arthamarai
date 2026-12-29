// Alat QS: pemeriksa BQ/RAB, pencari & penyusun AHSP, terbilang.
// Pemeriksaan dan penyalinan koefisien dikerjakan program ini, bukan oleh model AI.
/* global Excel, ExcelTools, Lokal */
(function () {
  // ---------- terbilang ----------
  const SATUAN = ["", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas"];
  function terbilang(n) {
    n = Math.round(Number(n));
    if (!Number.isSafeInteger(n) || Math.abs(n) >= 1e15) throw new Error("Angka tidak valid untuk terbilang.");
    if (n < 0) return "minus " + terbilang(-n);
    if (n === 0) return "nol";
    const f = (x) => {
      if (x < 12) return SATUAN[x];
      if (x < 20) return f(x - 10) + " belas";
      if (x < 100) return f(Math.floor(x / 10)) + " puluh " + f(x % 10);
      if (x < 200) return "seratus " + f(x - 100);
      if (x < 1000) return f(Math.floor(x / 100)) + " ratus " + f(x % 100);
      if (x < 2000) return "seribu " + f(x - 1000);
      for (const [b, nama] of [[1e12, "triliun"], [1e9, "miliar"], [1e6, "juta"], [1e3, "ribu"]]) {
        if (x >= b) return f(Math.floor(x / b)) + " " + nama + " " + f(x % b);
      }
      return "";
    };
    return f(n).replace(/\s+/g, " ").trim();
  }

  // ---------- pemeriksa BQ/RAB ----------
  const KOLOM = [
    ["price", /harga\s*sat|unit\s*(price|rate|cost)|^rate$|^hsp$/],
    ["qty", /^(vol|volume|qty|quantity|kuantitas|kwantitas|banyaknya)\b/],
    ["unit", /^(sat|satuan|unit|uom)\.?$/],
    ["amount", /jumlah|total|amount|harga\s*\(?rp\)?$/],
    ["desc", /uraian|deskripsi|description|pekerjaan|item/],
  ];
  const RE_TOTAL = /^\s*(grand\s*total|sub\s*-?\s*total|total|jumlah)\b/i;
  const kosong = (v) => v === null || v === undefined || String(v).trim() === "";
  const rapi = (v) => String(v ?? "").toLowerCase().replace(/\s+/g, " ").trim();
  const angkaTeks = (v) => typeof v === "string" && /^\s*(rp\.?\s*)?-?\d[\d.,]*\s*$/i.test(v);
  const satuanBaku = (v) => rapi(v).replace(/[.\s]/g, "").replace("²", "2").replace("³", "3").replace(/^m'$|^mtr$|^m1$|^meter$/, "m");

  // Judul kolom satu baris: { price: [kolom, ...], qty: [...], ... }
  function bacaJudul(baris) {
    const m = {};
    (baris || []).forEach((v, c) => {
      if (typeof v !== "string") return;
      const t = rapi(v);
      if (!t || t.length > 40) return;
      const k = KOLOM.find(([, re]) => re.test(t));
      if (k) (m[k[0]] ??= []).push(c);
    });
    return m;
  }

  function cariKolom(values) {
    let best = null;
    for (let r = 0; r < Math.min(values.length, 40); r++) {
      const m = bacaJudul(values[r]);
      if (Object.keys(m).length < 2 && !(m.qty && values[r].filter((v) => !kosong(v)).length > 2)) continue;
      let akhir = r;
      // Judul bertingkat: baris di bawahnya melengkapi jenis kolom yang belum ada.
      for (let k = 1; k <= 2; k++) {
        const b = bacaJudul(values[r + k]);
        const baru = Object.keys(b).filter((x) => !m[x]);
        if (!baru.length) continue;
        baru.forEach((x) => (m[x] = b[x]));
        akhir = r + k;
      }
      if (!m.qty) continue;
      const map = {};
      for (const k of Object.keys(m)) map[k] = m[k][0];
      if (m.amount) {
        // Ada beberapa pasang harga: pakai jumlah milik harga pertama. Selain itu jumlah paling kanan.
        const antara = m.price && m.price.length > 1 ? m.amount.find((c) => c > m.price[0] && c < m.price[1]) : undefined;
        map.amount = antara ?? m.amount[m.amount.length - 1];
      }
      if (map.desc === undefined && map.price !== undefined && map.amount !== undefined) {
        // Judul uraian tidak lazim: pakai kolom teks terpanjang di kiri volume.
        let top = 0;
        for (let c = 0; c < map.qty; c++) {
          const n = values.slice(akhir + 1).reduce((a, b) => a + (typeof b[c] === "string" ? b[c].trim().length : 0), 0);
          if (n > top) [top, map.desc] = [n, c];
        }
      }
      const n = Object.keys(map).length;
      if (map.desc !== undefined && n >= 3 && (!best || n > best.n)) best = { row: akhir, map, n, hargaGanda: (m.price || []).length > 1 };
    }
    return best;
  }

  // values/formulas: isi area terpakai; r0/c0: posisi sel pertama (mulai 0).
  function periksaBq(values, formulas, r0, c0, opsi) {
    const L = ExcelTools.helpers.colToLetters;
    const o = opsi || {};
    const tol = o.tolerance ?? 1;
    let head = cariKolom(values);
    if (o.columns) {
      const map = { ...(head ? head.map : {}) };
      for (const [k, v] of Object.entries(o.columns)) if (v) map[k] = ExcelTools.helpers.lettersToCol(v) - c0;
      head = { row: o.header_row ? o.header_row - 1 - r0 : head ? head.row : -1, map };
    } else if (head && o.header_row) head.row = o.header_row - 1 - r0;
    if (!head || head.map.desc === undefined || head.map.qty === undefined) return null;
    const m = head.map;
    const sel = (r, c) => L(c + c0) + (r + r0 + 1);
    const temuan = [];
    const catat = (tingkat, jenis, cell, pesan) => temuan.push({ tingkat, jenis, sel: cell, pesan });
    const ambil = (r, k) => (m[k] === undefined ? null : values[r][m[k]]);
    const rumus = (r, k) => (m[k] === undefined ? "" : formulas[r][m[k]]);
    const adaRumus = (r, k) => ExcelTools.helpers.isFormula(rumus(r, k));
    const rp = (n) => Number(n).toLocaleString("id-ID", { maximumFractionDigits: 2 });

    for (let r = 0; r < values.length; r++)
      values[r].forEach((v, c) => {
        if (typeof v === "string" && /^#(REF|VALUE|DIV\/0|NAME|N\/A|NUM|NULL|SPILL|CALC)[!?]?$/.test(v)) catat("salah", "error rumus", sel(r, c), `Sel berisi ${v}`);
      });

    const baris = []; // { r, tipe: item|total|judul }
    const items = [];
    let bagian = "";
    let judulBagian = ""; // bagian, dengan huruf aslinya
    for (let r = head.row + 1; r < values.length; r++) {
      const desc = ambil(r, "desc");
      const teksTotal = values[r].find((v) => typeof v === "string" && RE_TOTAL.test(v));
      const unit = ambil(r, "unit");
      const qty = ambil(r, "qty");
      const price = ambil(r, "price");
      const amount = ambil(r, "amount");
      if (teksTotal && kosong(unit) && kosong(qty)) {
        baris[r] = "total";
        continue;
      }
      // Baris total tanpa kata "total": tanpa satuan dan volume, tetapi jumlahnya memakai SUM.
      if (kosong(unit) && kosong(qty) && typeof price !== "number" && /SUM\(|SUBTOTAL\(/i.test(String(rumus(r, "amount")))) {
        baris[r] = "total";
        continue;
      }
      if (kosong(desc)) continue;
      if (kosong(unit) && kosong(qty) && kosong(price)) {
        baris[r] = "judul";
        if (kosong(amount)) [bagian, judulBagian] = [rapi(desc), String(desc).trim()];
        else if (typeof amount === "number" && amount) o.lewat?.push(sel(r, m.amount)); // bernilai tapi tanpa satuan/volume/harga
        continue;
      }
      if (typeof qty === "number" && typeof price === "number" && kosong(unit) && qty === m.qty + 1) continue; // baris nomor kolom (1, 2, 3, ...)
      baris[r] = "item";
      items.push({ r, desc: rapi(desc), tampil: String(desc).trim().slice(0, 60), unit: satuanBaku(unit), price, bagian });
      o.kumpul?.push({ ...items[items.length - 1], uraian: String(desc).trim(), judulBagian, satuan: String(unit ?? "").trim(), qty, amount });
      for (const [k, nama] of [["qty", "Volume"], ["price", "Harga satuan"], ["amount", "Jumlah harga"]])
        if (angkaTeks(ambil(r, k))) catat("salah", "angka tersimpan sebagai teks", sel(r, m[k]), `${nama} berupa teks, jadi tidak ikut terhitung`);
      if (m.unit !== undefined && kosong(unit)) catat("periksa", "satuan kosong", sel(r, m.unit), `"${String(desc).slice(0, 60)}" tidak punya satuan`);
      if (kosong(qty) || qty === 0) catat("periksa", "volume kosong", sel(r, m.qty), `"${String(desc).slice(0, 60)}" volumenya kosong atau nol`);
      else if (qty < 0) catat("periksa", "volume negatif", sel(r, m.qty), `Volume ${rp(qty)}`);
      if (m.price !== undefined && (kosong(price) || price === 0)) catat("periksa", "harga kosong", sel(r, m.price), `"${String(desc).slice(0, 60)}" belum punya harga satuan`);
      if (m.amount !== undefined && typeof qty === "number" && typeof price === "number") {
        const harus = qty * price;
        if (typeof amount === "number") {
          if (Math.abs(harus - amount) > tol) catat("salah", "jumlah tidak cocok", sel(r, m.amount), `Tertulis ${rp(amount)}, volume x harga = ${rp(harus)} (selisih ${rp(amount - harus)})`);
          if (!adaRumus(r, "amount") && harus !== 0) catat("periksa", "jumlah diketik manual", sel(r, m.amount), "Bukan rumus, jadi tidak berubah kalau volume atau harga berubah");
        } else if (kosong(amount) && harus !== 0) catat("salah", "jumlah kosong", sel(r, m.amount), `Seharusnya ${rp(harus)}`);
      }
    }

    // Item ganda dan harga berbeda untuk uraian yang sama.
    const grup = new Map();
    for (const it of items) grup.set(it.desc, [...(grup.get(it.desc) || []), it]);
    for (const g of grup.values()) {
      if (g.length < 2) continue;
      const lokasi = g.map((x) => sel(x.r, m.desc)).slice(0, 8).join(", ");
      if (new Set(g.map((x) => x.unit)).size > 1) catat("periksa", "satuan berbeda", sel(g[0].r, m.unit ?? m.desc), `"${g[0].tampil}" memakai satuan berbeda: ${lokasi}`);
      const harga = [...new Set(g.map((x) => x.price).filter((p) => typeof p === "number" && p))];
      if (harga.length > 1) catat("periksa", "harga berbeda", sel(g[0].r, m.price), `"${g[0].tampil}" punya ${harga.length} harga satuan (${harga.slice(0, 4).map(rp).join("; ")}): ${lokasi}`);
      const perBagian = new Map();
      g.forEach((x) => perBagian.set(x.bagian, [...(perBagian.get(x.bagian) || []), x]));
      for (const d of perBagian.values()) if (d.length > 1) catat("periksa", "item ganda", sel(d[1].r, m.desc), `"${d[0].tampil}" muncul ${d.length} kali di bagian yang sama: ${d.map((x) => sel(x.r, m.desc)).slice(0, 8).join(", ")}`);
    }

    // Baris total: rumus, cakupan SUM, dan hitung ganda.
    if (m.amount !== undefined) {
      const kol = L(m.amount + c0);
      const rentang = {};
      for (let r = head.row + 1; r < values.length; r++) {
        if (baris[r] !== "total" || typeof values[r][m.amount] !== "number") continue;
        if (!adaRumus(r, "amount")) {
          if (values[r][m.amount] !== 0) catat("salah", "total diketik manual", sel(r, m.amount), "Total bukan rumus, jadi tidak mengikuti perubahan item");
          continue;
        }
        const x = new RegExp(`^=\\s*SUM\\(\\$?${kol}\\$?(\\d+):\\$?${kol}\\$?(\\d+)\\)$`, "i").exec(String(rumus(r, "amount")).trim());
        if (!x) continue;
        const a = Math.min(+x[1], +x[2]) - 1 - r0;
        const b = Math.max(+x[1], +x[2]) - 1 - r0;
        rentang[r] = [a, b];
        const luput = [];
        for (let i = b + 1; i < r; i++) if (baris[i] === "item" && values[i][m.amount]) luput.push(i);
        for (let i = a - 1; i > head.row && baris[i] === "item"; i--) if (values[i][m.amount]) luput.push(i);
        if (luput.length) catat("salah", "item tidak ikut terjumlah", sel(r, m.amount), `${rumus(r, "amount")} tidak mencakup ${luput.slice(0, 8).map((i) => sel(i, m.amount)).join(", ")}`);
        if (a <= r && r <= b) catat("salah", "rumus melingkar", sel(r, m.amount), "SUM mencakup selnya sendiri");
        for (let i = Math.max(a, 0); i <= b && i < r; i++) {
          const d = rentang[i];
          if (d && d[0] <= b && d[1] >= a) catat("salah", "terhitung dua kali", sel(r, m.amount), `SUM mencakup subtotal ${sel(i, m.amount)} sekaligus item di dalamnya`);
        }
      }
    }

    // Hampir semua baris tidak cocok berarti kolomnya salah tebak, bukan BQ-nya yang salah.
    const meleset = temuan.filter((t) => t.jenis === "jumlah tidak cocok").length;
    const kolomRagu = !o.columns && meleset > 4 && meleset > items.length / 2;
    const urut = { salah: 0, periksa: 1 };
    temuan.sort((x, y) => urut[x.tingkat] - urut[y.tingkat]);
    const ringkas = {};
    temuan.forEach((t) => (ringkas[t.jenis] = (ringkas[t.jenis] || 0) + 1));
    const NAMA = { desc: "uraian", unit: "satuan", qty: "volume", price: "harga_satuan", amount: "jumlah" };
    return {
      kolom: Object.fromEntries(Object.entries(m).map(([k, c]) => [NAMA[k] || k, L(c + c0)])),
      baris_judul: head.row + r0 + 1,
      jumlah_item: items.length,
      ...(kolomRagu ? { peringatan: "Lebih dari separuh baris tidak cocok. Kemungkinan kolom salah dikenali: baca judul kolomnya, lalu panggil lagi dengan parameter columns sebelum melaporkan temuan." } : {}),
      jumlah_temuan: temuan.length,
      ringkasan: ringkas,
      temuan: temuan.slice(0, 150),
      ...(temuan.length > 150 ? { catatan: `Hanya 150 dari ${temuan.length} temuan ditampilkan; yang salah didahulukan.` } : {}),
    };
  }

  // ---------- banding BQ (tambah kurang / evaluasi penawaran) ----------
  // Baca item satu sheet. data = { sheet, values, formulas, r0, c0 }
  function bacaBq(data, opsi) {
    const kumpul = [];
    const lewat = [];
    const h = periksaBq(data.values, data.formulas, data.r0, data.c0, { ...opsi, kumpul, lewat });
    if (!h) throw new Error(`Sheet "${data.sheet}": kolom uraian dan volume tidak dikenali. Baca sheet dulu, lalu isi 'columns' dan 'header_row'.`);
    if (!kumpul.length) throw new Error(`Sheet "${data.sheet}" tidak punya item BQ.`);
    const kolom = {};
    for (const [nama, k] of [["volume", "qty"], ["harga_satuan", "price"], ["jumlah", "amount"]]) if (h.kolom[nama]) kolom[k] = h.kolom[nama];
    if (!kolom.qty || (!kolom.price && !kolom.amount)) throw new Error(`Sheet "${data.sheet}": kolom harga satuan atau jumlah tidak dikenali. Isi 'columns'.`);
    const ganda = !opsi?.columns && cariKolom(data.values)?.hargaGanda;
    return { ...data, items: kumpul, lewat, kolom, ganda, barisJudul: h.baris_judul };
  }

  // Pasangkan item: bagian+uraian+satuan, lalu uraian+satuan, lalu uraian saja. Item kembar dipasangkan berurutan.
  function pasangkan(a, b) {
    const pasangan = new Map(); // item a -> item b
    const terpakai = new Set();
    for (const kunci of [(x) => [x.bagian, x.desc, x.unit], (x) => [x.desc, x.unit], (x) => [x.desc]]) {
      const antre = new Map();
      for (const y of b) {
        if (terpakai.has(y)) continue;
        const k = JSON.stringify(kunci(y));
        antre.set(k, [...(antre.get(k) || []), y]);
      }
      for (const x of a) {
        if (pasangan.has(x)) continue;
        const y = antre.get(JSON.stringify(kunci(x)))?.shift();
        if (y) {
          pasangan.set(x, y);
          terpakai.add(y);
        }
      }
    }
    return [...a.map((x) => [x, pasangan.get(x) || null]), ...b.filter((y) => !terpakai.has(y)).map((y) => [null, y])];
  }

  const angka = (v) => (typeof v === "number" ? v : 0);
  const nilaiItem = (x) => (!x ? 0 : typeof x.amount === "number" ? x.amount : angka(x.qty) * angka(x.price));

  // Menyusun isi sheet hasil (mulai A1). Angka berupa rumus ke sheet sumber.
  function bandingkanBq(awal, baru) {
    const H = ExcelTools.helpers;
    const teks = (v) => (v ? "'" + v : ""); // uraian dari sel tidak boleh menjadi rumus
    const rujuk = (s, x, k) => (s.kolom[k] ? `=${H.quoteSheet(s.sheet)}!${s.kolom[k]}${x.r + s.r0 + 1}` : "");
    const sisi = (s, x, baris, v, h) => (!x ? ["", "", 0] : [rujuk(s, x, "qty"), rujuk(s, x, "price"), rujuk(s, x, "amount") || `=${v}${baris}*${h}${baris}`]);
    const isi = [
      [teks(`PERBANDINGAN BQ: ${awal.sheet} (awal) dan ${baru.sheet} (baru)`)],
      ["No", "Bagian", "Uraian", "Satuan", "Volume Awal", "Harga Awal", "Jumlah Awal", "Volume Baru", "Harga Baru", "Jumlah Baru", "Selisih Volume", "Tambah", "Kurang", "Keterangan"],
    ];
    const ringkas = {};
    const perubahan = [];
    let totalAwal = 0;
    let totalBaru = 0;
    for (const [x, y] of pasangkan(awal.items, baru.items)) {
      const r = isi.length + 1;
      const [na, nb] = [nilaiItem(x), nilaiItem(y)];
      totalAwal += na;
      totalBaru += nb;
      let ket = !x ? "item baru" : !y ? "item dihapus" : "";
      if (!ket) {
        const beda = [];
        if (x.unit !== y.unit) beda.push("satuan");
        if (Math.abs(angka(x.qty) - angka(y.qty)) > 1e-6) beda.push("volume");
        if (Math.abs(angka(x.price) - angka(y.price)) > 0.5) beda.push("harga");
        if (!beda.length && Math.abs(na - nb) > 1) beda.push("jumlah");
        ket = beda.length ? beda.join(" & ") + " berubah" : "tetap";
      }
      ringkas[ket] = (ringkas[ket] || 0) + 1;
      const acuan = y || x;
      isi.push([
        isi.length - 1,
        teks(acuan.judulBagian),
        teks(acuan.uraian),
        teks(x && y && x.unit !== y.unit ? `${x.satuan} -> ${y.satuan}` : acuan.satuan),
        ...sisi(awal, x, r, "E", "F"),
        ...sisi(baru, y, r, "H", "I"),
        `=N(H${r})-N(E${r})`,
        `=MAX(N(J${r})-N(G${r}),0)`,
        `=MAX(N(G${r})-N(J${r}),0)`,
        ket,
      ]);
      if (ket !== "tetap") perubahan.push({ uraian: acuan.uraian.slice(0, 60), keterangan: ket, selisih: Math.round(nb - na) });
    }
    const akhir = isi.length;
    const jumlah = (k) => `=SUM(${k}3:${k}${akhir})`;
    isi.push(["", "", "TOTAL", "", "", "", jumlah("G"), "", "", jumlah("J"), "", jumlah("L"), jumlah("M"), ""]);
    isi.push(["", "", "SELISIH (baru - awal)", "", "", "", "", "", "", `=J${akhir + 1}-G${akhir + 1}`, "", "", "", ""]);
    const peringatan = [];
    for (const s of [awal, baru]) {
      if (s.lewat.length) peringatan.push(`Sheet "${s.sheet}": ${s.lewat.length} baris bernilai tanpa satuan/volume/harga tidak ikut dibandingkan (${s.lewat.slice(0, 8).join(", ")}).`);
      if (s.ganda) peringatan.push(`Sheet "${s.sheet}" punya lebih dari satu kolom harga satuan; hanya kolom ${s.kolom.price} yang dibandingkan.`);
    }
    perubahan.sort((p, q) => Math.abs(q.selisih) - Math.abs(p.selisih));
    return {
      isi: isi.map((r) => [...r, ...Array(14 - r.length).fill("")]),
      ringkasan: ringkas,
      total_awal: Math.round(totalAwal),
      total_baru: Math.round(totalBaru),
      selisih: Math.round(totalBaru - totalAwal),
      perubahan_terbesar: perubahan.slice(0, 20),
      peringatan,
    };
  }

  window.QS = { terbilang, periksaBq, bacaBq, bandingkanBq, muatBq };

  const { register } = ExcelTools;
  const H = ExcelTools.helpers;

  register(
    {
      name: "check_boq",
      description:
        "Deterministic audit of a BQ/RAB sheet, done by code: formula errors, volume x price mismatches, hard-coded amounts or totals, SUM ranges that miss items or double count subtotals, numbers stored as text, empty volume/price/unit, duplicate items, and different unit prices for the same description. Always use this instead of checking by eye. It only reads. If columns are detected wrongly, pass 'columns' and 'header_row'.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Default: active sheet" },
          header_row: { type: "integer", description: "Row number of the table header" },
          columns: {
            type: "object",
            description: "Column letters, only when auto-detection is wrong",
            properties: { desc: { type: "string" }, unit: { type: "string" }, qty: { type: "string" }, price: { type: "string" }, amount: { type: "string" } },
          },
          tolerance: { type: "number", description: "Allowed rounding difference in Rp, default 1" },
        },
      },
    },
    (a) =>
      Excel.run(async (ctx) => {
        const ws = H.getSheet(ctx, a.sheet);
        const u = ws.getUsedRangeOrNullObject(true);
        ws.load("name");
        u.load("rowIndex,columnIndex,rowCount,columnCount");
        await ctx.sync();
        if (u.isNullObject) throw new Error("Sheet ini kosong.");
        if (u.rowCount * u.columnCount > 400000) throw new Error("Sheet terlalu besar untuk diperiksa sekaligus. Hapus area kosong yang ikut terpakai atau pisahkan sheet.");
        u.load("values,formulas");
        await ctx.sync();
        const h = periksaBq(u.values, u.formulas, u.rowIndex, u.columnIndex, a);
        if (!h) throw new Error("Kolom uraian dan volume tidak dikenali. Baca sheet dulu, lalu isi 'columns' dan 'header_row'.");
        return { result: { sheet: ws.name, ...h }, summary: `Memeriksa ${h.jumlah_item} item: ${h.jumlah_temuan} temuan` };
      }),
    { describe: (a) => `Memeriksa BQ/RAB${a.sheet ? " di " + a.sheet : ""}` }
  );

  const KOLOM_SCHEMA = {
    type: "object",
    description: "Column letters, only when auto-detection is wrong",
    properties: { desc: { type: "string" }, unit: { type: "string" }, qty: { type: "string" }, price: { type: "string" }, amount: { type: "string" } },
  };

  async function muatBq(ctx, nama) {
    const ws = ctx.workbook.worksheets.getItem(nama);
    const u = ws.getUsedRangeOrNullObject(true);
    ws.load("name");
    u.load("rowIndex,columnIndex,rowCount,columnCount");
    await ctx.sync();
    if (u.isNullObject) throw new Error(`Sheet "${nama}" kosong.`);
    if (u.rowCount * u.columnCount > 400000) throw new Error(`Sheet "${nama}" terlalu besar.`);
    u.load("values,formulas");
    await ctx.sync();
    return { sheet: ws.name, values: u.values, formulas: u.formulas, r0: u.rowIndex, c0: u.columnIndex };
  }

  register(
    {
      name: "compare_boq",
      description:
        "Compare two BQ/RAB sheets in this workbook (contract vs revision for tambah-kurang/CCO, or a base BQ vs a bid). Done by code: items are matched by section, description and unit, and a new sheet is written with formulas linking to both sources: volume, price and amount side by side, additions, deductions and totals. Always use this instead of comparing by eye. If the other BQ is a separate file, ask the user to attach it and run import_attachment first. Renamed items appear as removed plus new.",
      parameters: {
        type: "object",
        properties: {
          base_sheet: { type: "string", description: "Original/contract BQ sheet" },
          new_sheet: { type: "string", description: "Revised or bid BQ sheet" },
          output_sheet: { type: "string", description: "Name of the result sheet, default 'Tambah Kurang'" },
          base_columns: KOLOM_SCHEMA,
          base_header_row: { type: "integer" },
          new_columns: KOLOM_SCHEMA,
          new_header_row: { type: "integer" },
        },
        required: ["base_sheet", "new_sheet"],
      },
    },
    (a) =>
      Excel.run(async (ctx) => {
        if (String(a.base_sheet).toLowerCase() === String(a.new_sheet).toLowerCase()) throw new Error("base_sheet dan new_sheet harus sheet yang berbeda.");
        const awal = bacaBq(await muatBq(ctx, a.base_sheet), { columns: a.base_columns, header_row: a.base_header_row });
        const baru = bacaBq(await muatBq(ctx, a.new_sheet), { columns: a.new_columns, header_row: a.new_header_row });
        const { isi, ...h } = bandingkanBq(awal, baru);
        const semua = ctx.workbook.worksheets;
        semua.load("items/name");
        await ctx.sync();
        const ada = new Set(semua.items.map((s) => s.name.toLowerCase()));
        const dasar = (String(a.output_sheet || "Tambah Kurang").replace(/[\\/?*[\]:]/g, " ").trim() || "Tambah Kurang").slice(0, 27);
        let nama = dasar;
        for (let i = 2; ada.has(nama.toLowerCase()); i++) nama = `${dasar} (${i})`;
        const ws = semua.add(nama);
        const n = isi.length;
        ws.getRange(`A1:N${n}`).formulas = isi;
        ws.getRange(`A1:N2`).format.font.bold = true;
        ws.getRange(`A2:N2`).format.fill.color = "#D9EAD3";
        ws.getRange(`A${n - 1}:N${n}`).format.font.bold = true;
        for (const k of ["E", "H", "K"]) ws.getRange(`${k}3:${k}${n}`).numberFormat = Array(n - 2).fill(["#,##0.00"]);
        for (const k of ["F", "G", "I", "J", "L", "M"]) ws.getRange(`${k}3:${k}${n}`).numberFormat = Array(n - 2).fill(["#,##0"]);
        const tabel = ws.getRange(`A2:N${n}`);
        for (const e of ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"]) tabel.format.borders.getItem(e).style = "Continuous";
        [30, 120, 260, 45, 60, 75, 90, 60, 75, 90, 60, 80, 80, 130].forEach((w, i) => (ws.getRange(`${H.colToLetters(i)}:${H.colToLetters(i)}`).format.columnWidth = w));
        ws.freezePanes.freezeRows(2);
        ws.activate();
        await ctx.sync();
        return {
          result: { sheet: nama, kolom_awal: awal.kolom, kolom_baru: baru.kolom, ...h },
          summary: `Membandingkan ${awal.sheet} dan ${baru.sheet}: hasil di sheet "${nama}"`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(nama).delete();
              await c.sync();
            }),
        };
      }),
    { mutating: true, describe: (a) => `Membandingkan BQ ${a.base_sheet} dan ${a.new_sheet}` }
  );

  const BIDANG = { type: "string", enum: ["IV", "V", "VI"], description: "IV = Sumber Daya Air, V = Bina Marga, VI = Cipta Karya (bangunan gedung)" };

  register(
    {
      name: "search_ahsp",
      description:
        "Search the AHSP 2026 database (SE DJBK 47/SE/Dk/2026) by words or code. All words must match, so use few, distinctive Indonesian words (e.g. 'plesteran 1SP 4PP'). Never state AHSP codes or coefficients from memory.",
      parameters: { type: "object", properties: { query: { type: "string" }, bidang: BIDANG }, required: ["query"] },
    },
    (a) => Lokal.get("/ahsp/cari", { q: a.query, bidang: a.bidang }),
    { describe: (a) => `Mencari AHSP "${a.query}"` }
  );

  register(
    {
      name: "get_ahsp_item",
      description: "Get the coefficients, full title and page number of one AHSP code. Some codes have several variants: show them to the user and let them choose.",
      parameters: { type: "object", properties: { kode: { type: "string" }, bidang: BIDANG }, required: ["kode", "bidang"] },
    },
    (a) => Lokal.get("/ahsp/item", { kode: a.kode, bidang: a.bidang }),
    { describe: (a) => `Mengambil koefisien AHSP ${a.kode}` }
  );

  const BLOK = { A: "TENAGA KERJA", B: "BAHAN", C: "PERALATAN" };

  // Menyusun baris analisa. row0/col0 mulai 0; harga = { sheet, r1, r2, c1, c2 } (kolom pertama nama, terakhir harga).
  function susunAnalisa(item, v, row0, col0, persen, harga) {
    const L = (i) => H.colToLetters(col0 + i);
    const isi = [];
    const tambah = (arr) => isi.push([...arr, ...Array(7 - arr.length).fill("")]) && row0 + isi.length; // nomor baris Excel
    const tebal = [];
    tambah([v.judul || item.uraian]);
    tambah([`${item.sumber}, kode ${item.kode}, halaman ${v.halaman_dokumen}${v.halaman_pdf ? ` (PDF hal. ${v.halaman_pdf})` : ""}`]);
    const judul = tambah(["No", "Uraian", "Kode", "Satuan", "Koefisien", "Harga Satuan (Rp)", "Jumlah Harga (Rp)"]);
    const sub = [];
    const kolomHarga = [];
    for (const b of ["A", "B", "C"]) {
      tebal.push(tambah([b, BLOK[b]]));
      const awal = row0 + isi.length + 1;
      for (const k of v.komponen.filter((x) => x.blok === b)) {
        const r = row0 + isi.length + 1;
        const cari = harga
          ? `=INDEX(${H.quoteSheet(harga.sheet)}!$${H.colToLetters(harga.c2)}$${harga.r1 + 1}:$${H.colToLetters(harga.c2)}$${harga.r2 + 1},MATCH(${L(1)}${r},${H.quoteSheet(harga.sheet)}!$${H.colToLetters(harga.c1)}$${harga.r1 + 1}:$${H.colToLetters(harga.c1)}$${harga.r2 + 1},0))`
          : "";
        tambah([k.no || "", k.uraian, k.kode || "", k.satuan || "", k.koef, cari, `=${L(4)}${r}*${L(5)}${r}`]);
        kolomHarga.push(r);
      }
      const akhir = row0 + isi.length;
      const r = tambah(["", `Jumlah ${BLOK[b].toLowerCase()}`, "", "", "", "", akhir >= awal ? `=SUM(${L(6)}${awal}:${L(6)}${akhir})` : 0]);
      sub.push(r);
      tebal.push(r);
    }
    const d = tambah(["D", "Jumlah tenaga kerja, bahan, dan peralatan (A+B+C)", "", "", "", "", "=" + sub.map((r) => L(6) + r).join("+")]);
    const e = tambah(["E", "Biaya umum dan keuntungan", "", "", persen / 100, "", `=${L(4)}${d + 1}*${L(6)}${d}`]);
    const f = tambah(["F", "Harga satuan pekerjaan (D+E)", "", "", "", "", `=${L(6)}${d}+${L(6)}${e}`]);
    tebal.push(d, f);
    return { isi, judul, tebal, kolomHarga, persen: e, hasil: f };
  }
  window.QS.susunAnalisa = susunAnalisa;

  register(
    {
      name: "write_ahsp_analysis",
      description:
        "Write one AHSP unit-price analysis into the sheet. Coefficients are copied by code from the AHSP 2026 database and all amounts are formulas, so never retype them. Needs an empty area of 7 columns. Labour/material/equipment prices come from the user's price list through price_range, otherwise the price cells stay empty (yellow) for the user to fill. Ask the user for the overhead & profit percentage; do not assume it.",
      parameters: {
        type: "object",
        properties: {
          kode: { type: "string" },
          bidang: { ...BIDANG, enum: ["IV", "VI"] },
          varian: { type: "integer", description: "Variant number from get_ahsp_item, default 1 if there is only one" },
          address: { type: "string", description: "Top-left cell, e.g. 'A1'" },
          sheet: { type: "string" },
          overhead_percent: { type: "number", description: "Overhead & profit in percent, e.g. 10" },
          price_range: { type: "string", description: "Optional price list with sheet name, e.g. 'HSD!B5:E200': first column = name exactly as in the AHSP, last column = price" },
        },
        required: ["kode", "bidang", "address", "overhead_percent"],
      },
    },
    async (a) => {
      const item = await Lokal.get("/ahsp/item", { kode: a.kode, bidang: a.bidang });
      if (item.varian.length > 1 && !a.varian) throw new Error(`Kode ini punya ${item.varian.length} varian. Tanyakan ke pengguna, lalu isi 'varian'.`);
      const v = item.varian[(a.varian || 1) - 1];
      if (!v) throw new Error("Varian tidak ada.");
      if (v.peringatan) throw new Error(v.peringatan + " Analisa tidak ditulis otomatis.");
      if (!(a.overhead_percent >= 0 && a.overhead_percent <= 100)) throw new Error("overhead_percent harus 0 sampai 100.");
      return Excel.run(async (ctx) => {
        const cell = H.getRange(ctx, a.address, a.sheet).getCell(0, 0);
        const ws = cell.worksheet;
        cell.load("rowIndex,columnIndex");
        ws.load("name");
        let harga = null;
        if (a.price_range) {
          const { sheetName, ref } = H.splitAddress(a.price_range);
          const p = ref.match(/^([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)$/);
          if (!p) throw new Error("price_range harus seperti 'HSD!B5:E200'.");
          harga = { sheet: sheetName, c1: H.lettersToCol(p[1]), r1: +p[2] - 1, c2: H.lettersToCol(p[3]), r2: +p[4] - 1 };
        }
        await ctx.sync();
        if (harga && !harga.sheet) harga.sheet = ws.name;
        const s = susunAnalisa(item, v, cell.rowIndex, cell.columnIndex, a.overhead_percent, harga);
        const area = ws.getRangeByIndexes(cell.rowIndex, cell.columnIndex, s.isi.length, 7);
        area.load("values,address");
        await ctx.sync();
        if (area.values.some((r) => r.some((x) => x !== ""))) throw new Error(`Area ${area.address} tidak kosong. Pilih tempat lain.`);
        // Kolom teks diformat sebagai teks dulu, supaya kode seperti 3.7.1 tidak berubah menjadi tanggal.
        const kolom = (i, dari, n) => ws.getRangeByIndexes(dari - 1, cell.columnIndex + i, n, 1);
        kolom(0, cell.rowIndex + 1, s.isi.length).numberFormat = s.isi.map(() => ["@"]);
        kolom(2, cell.rowIndex + 1, s.isi.length).numberFormat = s.isi.map(() => ["@"]);
        area.formulas = s.isi;
        kolom(4, s.judul + 1, s.persen - s.judul - 1).numberFormat = Array(s.persen - s.judul - 1).fill(["0.0000##"]);
        kolom(4, s.persen, 1).numberFormat = [["0.0%"]];
        for (const i of [5, 6]) kolom(i, s.judul + 1, s.hasil - s.judul).numberFormat = Array(s.hasil - s.judul).fill(["#,##0.00"]);
        const baris = (r) => ws.getRangeByIndexes(r - 1, cell.columnIndex, 1, 7);
        [cell.rowIndex + 1, s.judul, ...s.tebal].forEach((r) => (baris(r).format.font.bold = true));
        baris(s.judul).format.fill.color = "#D9EAD3";
        const tabel = ws.getRangeByIndexes(s.judul - 1, cell.columnIndex, s.hasil - s.judul + 1, 7);
        for (const e of ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"]) tabel.format.borders.getItem(e).style = "Continuous";
        if (!harga) s.kolomHarga.forEach((r) => (kolom(5, r, 1).format.fill.color = "#FFF2CC"));
        const cekHarga = harga && ws.getRangeByIndexes(s.judul, cell.columnIndex, s.hasil - s.judul, 7);
        if (cekHarga) cekHarga.load("values");
        await ctx.sync();
        const belum = harga ? cekHarga.values.filter((r) => typeof r[4] === "number" && String(r[5]).startsWith("#")).map((r) => r[1]) : [];
        const alamat = area.address;
        return {
          result: {
            written: alamat,
            unit_price_cell: `${H.colToLetters(cell.columnIndex + 6)}${s.hasil}`,
            source: s.isi[1][0],
            ...(harga ? { prices_not_found: belum } : { prices: "Sel kuning belum diisi; minta harga ke pengguna." }),
          },
          summary: `Menyusun analisa AHSP ${item.kode} di ${alamat}` + (belum.length ? ` (${belum.length} harga tidak ditemukan)` : ""),
          undo: () =>
            Excel.run(async (c) => {
              H.getRange(c, alamat).clear();
              await c.sync();
            }),
        };
      });
    },
    { mutating: true, describe: (a) => `Menyusun analisa AHSP ${a.kode} di ${a.address}` }
  );

  register(
    {
      name: "terbilang",
      description: "Convert a number to Indonesian words (terbilang) exactly. Pass the value read from the total cell. The text is static, so tell the user to refresh it when the total changes.",
      parameters: { type: "object", properties: { number: { type: "number" } }, required: ["number"] },
    },
    async (a) => {
      const t = terbilang(a.number);
      return { text: t.charAt(0).toUpperCase() + t.slice(1) + " rupiah" };
    },
    { describe: () => "Menyusun terbilang" }
  );
})();
