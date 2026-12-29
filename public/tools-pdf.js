// Cetak PDF: kolom terpilih atau berdasarkan nama header. Pengerjaan oleh cetak-pdf.ps1 di komputer ini.
/* global ExcelTools, Lokal, Office, Excel */
(function () {
  const BAWAAN = {
    kertas: "A4", arah: "portrait", skalaMin: 75,
    margin: { atas: 2, kiri: 2, bawah: 1, kanan: 1 },
    isi: { font: "Arial Narrow", ukuran: 11 },
    header: { font: "Arial Narrow", ukuran: 11 },
    judul: { font: "Arial Black", ukuran: 12 },
  };

  function atur() {
    let s = {};
    try {
      s = JSON.parse(localStorage.getItem("asel.pdf") || "{}");
    } catch (e) {
      /* pakai bawaan */
    }
    const h = {};
    for (const [k, v] of Object.entries(BAWAAN)) h[k] = typeof v === "object" ? { ...v, ...s[k] } : s[k] ?? v;
    return h;
  }

  // Permintaan di chat mengalahkan pengaturan.
  function susun(a, s) {
    const h = { ...s, margin: { ...s.margin, ...a.margin_cm } };
    if (a.paper) h.kertas = a.paper;
    if (a.orientation) h.arah = a.orientation;
    if (a.min_scale) h.skalaMin = a.min_scale;
    for (const [en, id] of [["content_font", "isi"], ["header_font", "header"], ["title_font", "judul"]]) {
      if (a[en]) h[id] = { font: a[en].name || s[id].font, ukuran: a[en].size || s[id].ukuran };
    }
    return { ...h, columns: a.columns || "", headers: a.headers || [], headerRow: a.header_row || 0, sheet: a.sheet || "" };
  }

  const FONT = { type: "object", properties: { name: { type: "string" }, size: { type: "number" } } };
  ExcelTools.register(
    {
      name: "export_pdf",
      description:
        "Create a PDF from selected columns of a sheet (Excel desktop on Windows). Give 'headers' (header cell texts) or 'columns' (letters, e.g. 'A:C,F'); with neither, the columns the user has selected are used. The title comes from the cells above the table. The workbook itself is not changed. Paper, orientation, margins and fonts follow the user's PDF settings; only pass them when the user asks for something else.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          columns: { type: "string" },
          headers: { type: "array", items: { type: "string" } },
          header_row: { type: "integer" },
          paper: { type: "string", enum: ["A4", "F4", "Legal", "Letter", "A3"] },
          orientation: { type: "string", enum: ["portrait", "landscape"] },
          min_scale: { type: "integer" },
          margin_cm: { type: "object", properties: { atas: { type: "number" }, kiri: { type: "number" }, bawah: { type: "number" }, kanan: { type: "number" } } },
          content_font: FONT,
          header_font: FONT,
          title_font: FONT,
        },
      },
    },
    async (a) => {
      const url = (window.Office && Office.context?.document?.url) || "";
      let nama = url.split(/[\\/]/).pop() || "";
      if (/^https?:/i.test(url)) nama = decodeURIComponent(nama.split("?")[0]);
      const data = { ...susun(a, atur()), path: url, workbook: nama };
      if (!data.sheet) {
        data.sheet = await Excel.run(async (ctx) => {
          const ws = ctx.workbook.worksheets.getActiveWorksheet();
          ws.load("name");
          await ctx.sync();
          return ws.name;
        });
      }
      const h = await Lokal.post("/pdf", data);
      return { result: h, summary: `PDF dibuat: ${h.file}` + (h.lebihDariSatuHalamanLebar ? ` (lebih dari 1 halaman lebar pada skala ${h.skala}%)` : "") };
    },
    { describe: () => "Membuat PDF" }
  );

  // ---------- Pengaturan > PDF ----------
  const ISIAN = [
    ["pdfKertas", "kertas"], ["pdfArah", "arah"], ["pdfSkala", "skalaMin"],
    ["pdfAtas", "margin.atas"], ["pdfKiri", "margin.kiri"], ["pdfBawah", "margin.bawah"], ["pdfKanan", "margin.kanan"],
    ["pdfFontIsi", "isi.font"], ["pdfUkuranIsi", "isi.ukuran"],
    ["pdfFontHeader", "header.font"], ["pdfUkuranHeader", "header.ukuran"],
    ["pdfFontJudul", "judul.font"], ["pdfUkuranJudul", "judul.ukuran"],
  ];
  function pasangIsian() {
    const s = atur();
    for (const [id, kunci] of ISIAN) {
      const el = document.getElementById(id);
      if (!el) return;
      const [a, b] = kunci.split(".");
      el.value = b ? s[a][b] : s[a];
      el.onchange = () => {
        const baru = atur();
        const bawaan = b ? BAWAAN[a][b] : BAWAAN[a];
        let v = typeof bawaan === "number" ? Number(el.value) : el.value.trim();
        if (el.value.trim() === "" || Number.isNaN(v)) v = bawaan;
        if (b) baru[a][b] = v;
        else baru[a] = v;
        el.value = v;
        localStorage.setItem("asel.pdf", JSON.stringify(baru));
      };
    }
  }
  if (typeof document !== "undefined") pasangIsian();
  window.CetakPdf = { atur, susun };
})();
