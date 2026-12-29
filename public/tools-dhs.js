// Kode item BQ dan Daftar Harga (sheet DHS). Pengelompokan dikerjakan program ini, bukan oleh model AI.
/* global Excel, ExcelTools, QS */
(function () {
  const DHS = "DHS";
  const CEK = "Cek Item Mirip";
  const JUDUL_DHS = ["Kode", "Uraian", "Satuan", "Total Volume", "Harga Satuan", "Keterangan", "Status"];
  const JUDUL_CEK = ["Uraian A", "Uraian B", "Satuan", "Kode A", "Kode B", "Gabungkan? (ya/tidak)"];
  const FORMAT_HARGA = '#,##0;-#,##0;""';

  const H = () => ExcelTools.helpers;
  const teks = (v) => String(v ?? "").trim();
  const kosong = (v) => teks(v) === "";
  const satuanBaku = (v) => teks(v).toLowerCase().replace(/[.\s]/g, "").replace("²", "2").replace("³", "3").replace(/^m'$|^mtr$|^m1$|^meter$/, "m");
  // Huruf besar, spasi, dan tanda baca diabaikan; pemisah antar angka (1,5 / 1:2) tetap membedakan.
  const inti = (v) => teks(v).toLowerCase().replace(/(?<=\d)[^\p{L}\p{N}]+(?=\d)/gu, "_").replace(/[^\p{L}\p{N}_]+/gu, "");
  const kunci = (uraian, satuan) => inti(uraian) + "|" + satuanBaku(satuan);
  const amanTeks = (v) => (v === "" ? "" : "'" + v); // teks dari sel tidak boleh menjadi rumus
  const lookupKita = (f) => /VLOOKUP\([^)]*\bDHS'?!/i.test(String(f));
  const rp = (n) => Number(n).toLocaleString("id-ID", { maximumFractionDigits: 2 });

  // Harga DHS berupa rumus ke satu sel BQ: { sheet, sel }
  function rujukan(f) {
    const x = /^=(?:'((?:[^']|'')+)'|([^'!+*/()-]+))!\$?([A-Z]+)\$?(\d+)$/i.exec(String(f));
    return x ? { sheet: (x[1] ? x[1].replace(/''/g, "'") : x[2]).toLowerCase(), sel: x[3].toUpperCase() + x[4] } : null;
  }

  function gabungan(pasangan) {
    const induk = new Map();
    const akar = (k) => (induk.has(k) ? akar(induk.get(k)) : k);
    for (const p of pasangan) {
      if (teks(p.jawab).toLowerCase() !== "ya") continue;
      const [a, b] = [akar(kunci(p.a, p.satuan)), akar(kunci(p.b, p.satuan))];
      if (a !== b) induk.set(b, a);
    }
    return akar;
  }

  // Item mirip: satuan sama, angka di uraian sama persis (K-225 bukan K-300), dan kata-katanya berdekatan.
  function cariMirip(grup, sudahAda) {
    const olah = grup.map((g) => ({
      g,
      kata: new Set(teks(g.uraian).toLowerCase().match(/\p{L}+/gu) || []),
      angka: (teks(g.uraian).match(/\d+([.,]\d+)?/g) || []).sort().join(" "),
    }));
    const hasil = [];
    for (let i = 0; i < olah.length && hasil.length < 200; i++)
      for (let j = i + 1; j < olah.length && hasil.length < 200; j++) {
        const [x, y] = [olah[i], olah[j]];
        if (satuanBaku(x.g.satuan) !== satuanBaku(y.g.satuan) || x.angka !== y.angka) continue;
        const sama = [...x.kata].filter((k) => y.kata.has(k)).length;
        const gabung = x.kata.size + y.kata.size - sama;
        const mirip = gabung && (sama / gabung >= 0.6 || (sama >= 2 && sama === Math.min(x.kata.size, y.kata.size)));
        const id = [kunci(x.g.uraian, x.g.satuan), kunci(y.g.uraian, y.g.satuan)].sort().join("~");
        if (mirip && !sudahAda.has(id)) hasil.push({ a: x.g.uraian, b: y.g.uraian, satuan: x.g.satuan, jawab: "" });
      }
    return hasil;
  }

  // Menghitung isi DHS, sheet cek, dan perubahan sel BQ. Tidak menyentuh Excel.
  // sheets: hasil QS.bacaBq + { kolom: {qty, price, amount}, kodeKol: "A" }; lama: baris DHS; cek: baris sheet cek
  function rencana(sheets, lama, cek) {
    const akar = gabungan(cek);
    const items = [];
    for (const s of sheets)
      for (const it of s.items) {
        if (kosong(it.satuan)) continue;
        const baris = it.r + s.r0 + 1;
        const k = kunci(it.uraian, it.satuan);
        const rumus = (kol) => (kol ? s.formulas[it.r][H().lettersToCol(kol) - s.c0] ?? "" : "");
        items.push({ ...it, s, baris, k, g: akar(k), fHarga: rumus(s.kolom.price), fJumlah: rumus(s.kolom.amount) });
      }
    if (!items.length) throw new Error("Tidak ada item BQ bersatuan yang bisa diberi kode.");

    const kodeLama = new Map(lama.map((b) => [kunci(b.uraian, b.satuan), b]));
    let nomor = Math.max(0, ...lama.map((b) => +(/^ITM-(\d+)$/i.exec(b.kode)?.[1] || 0)));
    const grup = new Map();
    for (const it of items) {
      if (!grup.has(it.g)) grup.set(it.g, []);
      grup.get(it.g).push(it);
    }
    for (const [k, anggota] of grup) {
      // Kode lama dipertahankan; bila beberapa digabung, pakai milik kunci utama atau yang paling kecil.
      const punya = [k, ...anggota.map((x) => x.k)].map((x) => kodeLama.get(x)).filter(Boolean);
      const utama = kodeLama.get(k) || punya.sort((a, b) => a.kode.localeCompare(b.kode, "id", { numeric: true }))[0];
      const contoh = anggota.find((x) => x.k === k) || anggota[0];
      grup.set(k, {
        anggota,
        kode: utama ? utama.kode : "ITM-" + String(++nomor).padStart(3, "0"),
        uraian: utama ? utama.uraian : contoh.uraian,
        satuan: utama ? utama.satuan : contoh.satuan,
        lama: utama || null,
      });
    }

    const ubah = []; // { sheet, sel, nilai, format? }
    const catatan = [];
    let diganti = 0;
    let bedaHarga = 0;
    const barisDhs = new Map();
    for (const g of grup.values()) {
      const rumusLain = g.anggota.filter((x) => H().isFormula(x.fHarga) && !lookupKita(x.fHarga));
      const angkaKetik = g.anggota.filter((x) => !H().isFormula(x.fHarga) && typeof x.price === "number" && x.price);
      const nilai = [...new Set([...rumusLain, ...angkaKetik].map((x) => x.price).filter((p) => typeof p === "number" && p))];
      let harga = g.lama && !kosong(g.lama.harga) ? g.lama.harga : "";
      let hargaAngka = harga === "" ? 0 : typeof g.lama.nilai === "number" ? g.lama.nilai : 0;
      let status = "";
      if (harga === "") {
        // Harga beda-beda tidak dipilihkan: pengguna yang mengisi.
        if (nilai.length > 1) status = `harga beda: ${nilai.map(rp).join(" / ")} - isi harga yang dipakai`;
        else if (rumusLain.length) {
          const x = rumusLain[0];
          harga = `=${H().quoteSheet(x.s.sheet)}!${x.s.kolom.price}${x.baris}`;
          hargaAngka = typeof x.price === "number" ? x.price : 0;
        } else if (nilai.length === 1) [harga, hargaAngka] = [nilai[0], nilai[0]];
      }
      if (status) bedaHarga++;
      const sumber = rujukan(harga);
      for (const x of g.anggota) {
        ubah.push({ sheet: x.s.sheet, sel: x.s.kodeKol + x.baris, nilai: g.kode });
        const sel = x.s.kolom.price + x.baris;
        const jadiSumber = sumber && sumber.sheet === x.s.sheet.toLowerCase() && sumber.sel === sel;
        const rumusSendiri = H().isFormula(x.fHarga) && !lookupKita(x.fHarga);
        // Angka ketikan baru diganti setelah DHS punya harga.
        const bisaDiisi = !jadiSumber && !rumusSendiri && (kosong(x.fHarga) || lookupKita(x.fHarga) || (typeof x.price === "number" && (harga !== "" || !x.price)));
        if (bisaDiisi) {
          if (typeof x.price === "number" && x.price && !lookupKita(x.fHarga) && hargaAngka && Math.abs(x.price - hargaAngka) > 0.5) diganti++;
          ubah.push({ sheet: x.s.sheet, sel, nilai: `=IFERROR(VLOOKUP($${x.s.kodeKol}${x.baris},${DHS}!$A:$E,5,FALSE),0)`, format: FORMAT_HARGA });
        }
        if (x.s.kolom.amount && typeof x.qty === "number" && !H().isFormula(x.fJumlah)) {
          // Jumlah ketikan hanya diganti bila memang hasil volume x harga; selain itu dibiarkan.
          const hasilKali = typeof x.price === "number" && typeof x.amount === "number" && Math.abs(x.qty * x.price - x.amount) <= 1;
          if (kosong(x.amount) || hasilKali) ubah.push({ sheet: x.s.sheet, sel: x.s.kolom.amount + x.baris, nilai: `=${x.s.kolom.qty}${x.baris}*${sel}`, format: FORMAT_HARGA });
          else catatan.push(`${x.s.sheet}!${x.s.kolom.amount}${x.baris}: jumlah ketikan dibiarkan`);
        }
      }
      barisDhs.set(g.kode, { kode: g.kode, uraian: g.uraian, satuan: g.satuan, harga, ket: g.lama?.ket ?? "", status, dipakai: true });
    }

    // Baris DHS lama tetap di urutannya, supaya kolom tambahan milik pengguna tidak bergeser.
    const urut = [];
    for (const b of lama) {
      const aktif = barisDhs.get(b.kode);
      if (aktif) {
        urut.push(aktif);
        barisDhs.delete(b.kode);
        continue;
      }
      const tujuan = grup.get(akar(kunci(b.uraian, b.satuan)));
      let status = "tidak dipakai";
      if (tujuan && tujuan.kode !== b.kode) {
        status = "digabung ke " + tujuan.kode;
        const kini = lama.find((x) => x.kode === tujuan.kode)?.nilai;
        if (typeof b.nilai === "number" && b.nilai && typeof kini === "number" && Math.abs(kini - b.nilai) > 0.5) status += ` (harga lama ${rp(b.nilai)}, kini ${rp(kini)})`;
      }
      urut.push({ ...b, status, dipakai: false });
    }
    urut.push(...barisDhs.values());

    const volume = (r) => "=" + sheets.map((s) => `SUMIF(${H().quoteSheet(s.sheet)}!$${s.kodeKol}:$${s.kodeKol},$A${r},${H().quoteSheet(s.sheet)}!$${s.kolom.qty}:$${s.kolom.qty})`).join("+");
    const dhs = urut.map((b, i) => [
      amanTeks(b.kode),
      amanTeks(b.uraian),
      amanTeks(b.satuan),
      volume(i + 3),
      typeof b.harga === "string" && b.harga && !H().isFormula(b.harga) ? amanTeks(b.harga) : b.harga,
      H().isFormula(b.ket) ? b.ket : amanTeks(String(b.ket)),
      amanTeks(b.status),
    ]);

    const kodeDari = (u, s) => grup.get(akar(kunci(u, s)))?.kode || "";
    const sudahAda = new Set(cek.map((p) => [kunci(p.a, p.satuan), kunci(p.b, p.satuan)].sort().join("~")));
    const mirip = [...cek, ...cariMirip([...grup.values()], sudahAda)];
    const barisCek = mirip.map((p) => [amanTeks(p.a), amanTeks(p.b), amanTeks(p.satuan), kodeDari(p.a, p.satuan), kodeDari(p.b, p.satuan), amanTeks(teks(p.jawab))]);

    return {
      ubah,
      dhs,
      cek: barisCek,
      ringkasan: {
        item_bq: items.length,
        kode_dipakai: grup.size,
        harga_belum_diisi: urut.filter((b) => b.dipakai && b.harga === "").length,
        harga_beda: bedaHarga,
        harga_bq_diganti_harga_dhs: diganti,
        item_mirip_belum_dijawab: mirip.filter((p) => kosong(p.jawab)).length,
        catatan: catatan.slice(0, 15),
      },
    };
  }

  // ---------- Excel ----------
  async function daftarSheetBq(ctx) {
    const semua = ctx.workbook.worksheets;
    semua.load("items/name,items/visibility");
    await ctx.sync();
    return semua.items.filter((s) => s.visibility !== "Hidden" && s.visibility !== "VeryHidden" && s.name !== DHS && s.name !== CEK && !/^tambah kurang/i.test(s.name)).map((s) => s.name);
  }

  async function baca(ctx, nama) {
    const bq = QS.bacaBq(await QS.muatBq(ctx, nama));
    if (!bq.kolom.price) throw new Error(`Sheet "${nama}": kolom harga satuan tidak dikenali.`);
    if (!bq.items.some((x) => !kosong(x.satuan))) throw new Error(`Sheet "${nama}" tidak punya item bersatuan.`);
    return bq;
  }

  async function cariSheetBq(ctx) {
    const ada = [];
    for (const nama of await daftarSheetBq(ctx)) {
      try {
        await baca(ctx, nama);
        ada.push(nama);
      } catch (e) {
        /* bukan sheet BQ */
      }
    }
    return ada;
  }

  // Kolom kode: pakai "Kode" yang sudah ada di A, atau A yang kosong; selain itu sisipkan kolom baru.
  function perluKolom(bq) {
    if (bq.c0 > 0) return false;
    const h = bq.barisJudul - 1 - bq.r0;
    if (bq.values.slice(Math.max(0, h - 2), h + 1).some((b) => teks(b[0]).toLowerCase() === "kode")) return false;
    return bq.values.slice(Math.max(0, h)).some((b) => !kosong(b[0]));
  }

  async function lembarLama(ctx, nama) {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(nama);
    await ctx.sync();
    if (ws.isNullObject) return null;
    const u = ws.getUsedRangeOrNullObject(true);
    u.load("rowIndex,rowCount,columnIndex,columnCount");
    await ctx.sync();
    if (u.isNullObject) return { baris: [], nilai: [], n: 0 };
    const n = u.rowIndex + u.rowCount;
    const r = ws.getRange(`A1:G${n}`);
    r.load(H().SNAP_PROPS + ",values");
    await ctx.sync();
    return { baris: r.formulas, nilai: r.values, n, snap: H().snapshotOf(r) };
  }

  async function susun(a) {
    return Excel.run(async (ctx) => {
      const nama = a.sheets?.length ? a.sheets : await cariSheetBq(ctx);
      if (!nama.length) throw new Error("Tidak ada sheet BQ yang dikenali.");
      if (nama.some((n) => [DHS.toLowerCase(), CEK.toLowerCase()].includes(n.toLowerCase()))) throw new Error("DHS dan Cek Item Mirip bukan sheet BQ.");
      // Semua dibaca dan diperiksa dulu, supaya tidak berhenti di tengah perubahan.
      const sheets = [];
      for (const n of nama) sheets.push(await baca(ctx, n));
      const lamaDhs = await lembarLama(ctx, DHS);
      if (lamaDhs?.n && teks(lamaDhs.nilai[1]?.[0]) !== "Kode") throw new Error(`Sheet "${DHS}" sudah ada tetapi bukan buatan Dikon. Ganti namanya dulu.`);
      const lamaCek = await lembarLama(ctx, CEK);

      const disisipi = [];
      for (let i = 0; i < sheets.length; i++) {
        if (perluKolom(sheets[i])) {
          ctx.workbook.worksheets.getItem(sheets[i].sheet).getRange("A:A").insert("Right");
          await ctx.sync();
          disisipi.push(sheets[i].sheet);
          sheets[i] = await baca(ctx, sheets[i].sheet);
        }
        sheets[i].kodeKol = "A";
      }

      // Dibaca lagi setelah penyisipan: rumus DHS yang menunjuk BQ ikut bergeser.
      const dhsKini = disisipi.length ? await lembarLama(ctx, DHS) : lamaDhs;
      const lama = (dhsKini?.baris || []).slice(2).map((b, i) => ({ kode: teks(b[0]), uraian: teks(b[1]), satuan: teks(b[2]), harga: b[4], nilai: dhsKini.nilai[i + 2][4], ket: b[5] })).filter((b) => b.kode);
      const cek = (lamaCek?.nilai || []).slice(2).map((b) => ({ a: teks(b[0]), b: teks(b[1]), satuan: teks(b[2]), jawab: teks(b[5]) })).filter((p) => p.a && p.b);
      const r = rencana(sheets, lama, cek);

      // Tulis BQ, simpan isi lama untuk Batalkan.
      const sel = r.ubah.concat(sheets.map((s) => ({ sheet: s.sheet, sel: "A" + s.barisJudul, nilai: "Kode" })));
      const target = sel.map((x) => {
        const rg = ctx.workbook.worksheets.getItem(x.sheet).getRange(x.sel);
        rg.load(H().SNAP_PROPS);
        return [x, rg];
      });
      await ctx.sync();
      const sebelum = target.map(([x, rg]) => [x, H().snapshotOf(rg)]);
      target.forEach(([x, rg], i) => {
        if (x.format && sebelum[i][1].numberFormat[0][0] === "General") rg.numberFormat = [[x.format]];
        rg.formulas = [[x.nilai]];
      });

      const buat = [];
      const lembar = async (n, ada) => {
        if (!ada) {
          ctx.workbook.worksheets.add(n);
          buat.push(n);
        }
        return ctx.workbook.worksheets.getItem(n);
      };
      const tabel = async (ws, judul, kepala, baris, lamaN) => {
        const akhirKol = H().colToLetters(kepala.length - 1);
        if (lamaN > 2) ws.getRange(`A3:${akhirKol}${lamaN}`).clear("Contents");
        const atas = [[judul, ...Array(kepala.length - 1).fill("")], kepala];
        ws.getRange(`A1:${akhirKol}2`).values = atas;
        ws.getRange(`A1:${akhirKol}2`).format.font.bold = true;
        ws.getRange(`A2:${akhirKol}2`).format.fill.color = "#BDD7EE";
        if (baris.length) ws.getRange(`A3:${akhirKol}${baris.length + 2}`).formulas = baris;
        ws.freezePanes.freezeRows(2);
      };

      const wsDhs = await lembar(DHS, lamaDhs);
      await tabel(wsDhs, "DAFTAR HARGA SATUAN", JUDUL_DHS, r.dhs, dhsKini?.n || 0);
      const n = r.dhs.length + 2;
      wsDhs.getRange(`D3:D${n}`).numberFormat = Array(n - 2).fill(["#,##0.00"]);
      wsDhs.getRange(`E3:E${n}`).numberFormat = Array(n - 2).fill(["#,##0"]);
      [70, 260, 50, 80, 90, 160, 180].forEach((w, i) => (wsDhs.getRange(`${H().colToLetters(i)}:${H().colToLetters(i)}`).format.columnWidth = w));
      const harga = wsDhs.getRange(`E3:E${n}`);
      harga.conditionalFormats.clearAll();
      const kuning = harga.conditionalFormats.add("Custom").custom;
      kuning.rule.formula = '=AND($A3<>"",$E3="")';
      kuning.format.fill.color = "#FFF2A8";

      if (r.cek.length || lamaCek) {
        const wsCek = await lembar(CEK, lamaCek);
        await tabel(wsCek, "Isi 'ya' untuk digabung, lalu jalankan Daftar Harga lagi", JUDUL_CEK, r.cek, lamaCek?.n || 0);
        [240, 240, 50, 70, 70, 130].forEach((w, i) => (wsCek.getRange(`${H().colToLetters(i)}:${H().colToLetters(i)}`).format.columnWidth = w));
        if (r.cek.length) {
          const jawab = wsCek.getRange(`F3:F${r.cek.length + 2}`);
          jawab.dataValidation.clear();
          jawab.dataValidation.rule = { list: { inCellDropDown: true, source: "ya,tidak" } };
        }
      }
      wsDhs.activate();
      await ctx.sync();

      const undo = () =>
        Excel.run(async (c) => {
          const lembarnya = (n) => c.workbook.worksheets.getItem(n);
          for (const [x, snap] of [...sebelum].reverse()) H().writeSnapshot(lembarnya(x.sheet).getRange(x.sel), snap);
          for (const s of disisipi) lembarnya(s).getRange("A:A").delete("Left");
          for (const [namaLembar, dulu] of [[DHS, lamaDhs], [CEK, lamaCek]]) {
            if (buat.includes(namaLembar)) lembarnya(namaLembar).delete();
            else if (dulu) {
              const ws = lembarnya(namaLembar);
              ws.getRange(`A1:G${Math.max(n, r.cek.length + 2, dulu.n)}`).clear("Contents");
              if (dulu.n) H().writeSnapshot(ws.getRange(`A1:G${dulu.n}`), dulu.snap); // kolom sisipan sudah dihapus
            }
          }
          await c.sync();
        });

      return {
        result: { sheet_bq: nama, kolom_kode_disisipkan: disisipi, sheet_harga: DHS, ...r.ringkasan },
        summary:
          `${r.ringkasan.item_bq} item, ${r.ringkasan.kode_dipakai} kode. ${r.ringkasan.harga_belum_diisi} harga belum diisi.` +
          (r.ringkasan.harga_beda ? `\n${r.ringkasan.harga_beda} item harganya beda: lihat kolom Status di DHS.` : "") +
          (r.ringkasan.harga_bq_diganti_harga_dhs ? `\n${r.ringkasan.harga_bq_diganti_harga_dhs} harga di BQ diganti harga DHS.` : "") +
          (r.ringkasan.item_mirip_belum_dijawab ? `\n${r.ringkasan.item_mirip_belum_dijawab} pasang item mirip: lihat sheet ${CEK}.` : ""),
        undo,
      };
    });
  }

  ExcelTools.register(
    {
      name: "make_price_list",
      description:
        "Give every BQ item a code (column A, ITM-001) and build or update the price list sheet 'DHS'. Same description and unit = same code and same price; BQ unit prices become VLOOKUP formulas to DHS. Similar items are listed in sheet 'Cek Item Mirip' for the user to answer 'ya'; run again to merge. Run again after BQ changes: codes and filled prices are kept. Always use this instead of writing codes or lookups yourself.",
      parameters: { type: "object", properties: { sheets: { type: "array", items: { type: "string" }, description: "BQ sheets; omit to use every recognised BQ sheet" } } },
    },
    susun,
    { mutating: true, describe: () => "Menyusun Daftar Harga" }
  );

  // ---------- tombol di panel ----------
  function mulai(app) {
    const tombol = document.getElementById("btnDhs");
    tombol.hidden = false;
    tombol.onclick = async () => {
      if (app.sibuk()) return;
      tombol.disabled = true;
      const kartu = document.createElement("div");
      kartu.className = "tool pilih-dhs";
      try {
        const ada = await Excel.run(cariSheetBq);
        const judul = document.createElement("div");
        judul.className = "tool-title";
        judul.textContent = ada.length ? "Daftar Harga: pilih sheet BQ" : "Tidak ada sheet BQ yang dikenali (perlu kolom uraian, satuan, volume, harga satuan).";
        kartu.append(judul);
        const kotak = ada.map((nama) => {
          const label = document.createElement("label");
          const c = document.createElement("input");
          c.type = "checkbox";
          c.checked = true;
          c.value = nama;
          label.append(c, " " + nama);
          kartu.append(label);
          return c;
        });
        const aksi = document.createElement("div");
        aksi.className = "card-actions";
        if (ada.length) {
          const ya = document.createElement("button");
          ya.textContent = "Buat / perbarui";
          ya.onclick = () => {
            const sheets = kotak.filter((c) => c.checked).map((c) => c.value);
            if (!sheets.length || app.sibuk()) return;
            kartu.remove();
            app.jalankan({ nama: "make_price_list", args: { sheets }, agen: "Panel" });
          };
          aksi.append(ya);
        }
        const batal = document.createElement("button");
        batal.textContent = "Tutup";
        batal.className = "secondary";
        batal.onclick = () => kartu.remove();
        aksi.append(batal);
        kartu.append(aksi);
      } catch (e) {
        kartu.textContent = "Gagal membaca workbook: " + e.message;
      }
      document.querySelector(".pilih-dhs")?.remove();
      document.getElementById("welcome").hidden = true;
      document.getElementById("chat").append(kartu);
      kartu.scrollIntoView({ block: "end" });
      tombol.disabled = false;
    };
  }

  window.Dhs = { mulai, rencana, kunci, perluKolom };
})();
