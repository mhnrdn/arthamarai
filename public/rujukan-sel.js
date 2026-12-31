// Rujukan sel di jawaban AI (mis. 'Hasil Review'!H59) jadi tombol: diklik, Excel lompat ke sel itu.
/* global Excel */
(function () {
  const chat = document.getElementById("chat");
  const ALAMAT = "\\$?[A-Z]{1,3}\\$?[1-9][0-9]{0,6}(?::\\$?[A-Z]{1,3}\\$?[1-9][0-9]{0,6})?";
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

  // Alamat tanpa nama sheet hanya dianggap sel bila jelas: rentang (A1:B9), berdiri sendiri di kolom tabel
  // atau `kode`, atau sesudah kata "sel". Supaya D13 (besi), K250 (beton), atau A4 (kertas) tidak ikut.
  function cariRujukan(teks, sheets, utuh) {
    const nama = [...sheets].sort((a, b) => b.length - a.length).map(esc).join("|");
    const pola = new RegExp(`(?<![\\w$])(?:(?:'(${nama || "(?!)"})'|(${nama || "(?!)"}))(?:!|\\s+(?=\\$?[A-Z]{1,3}\\$?\\d)))?(${ALAMAT})(?![\\w$])`, "g");
    const hasil = [];
    let akhirSel = -1; // akhir daftar "sel H59, H74 dan H133"
    for (const m of teks.matchAll(pola)) {
      const sheet = m[1] || m[2] || "";
      const alamat = m[3];
      const awal = m.index;
      if (!sheet) {
        const sebelum = teks.slice(0, awal);
        const daftar = akhirSel >= 0 && /^\s*(,|dan|&|s\.d\.|sampai)\s*(dan\s+)?$/i.test(teks.slice(akhirSel, awal));
        const jelas = alamat.includes(":") || (utuh && teks.trim() === alamat) || /\b(sel|cell)\s+$/i.test(sebelum) || daftar;
        if (!jelas || /!$/.test(sebelum)) continue; // "SheetTidakDikenal!A1" dibiarkan
        if (/\b(sel|cell)\s+$/i.test(sebelum) || daftar) akhirSel = awal + m[0].length;
      }
      hasil.push({ awal, akhir: awal + m[0].length, teks: m[0], sheet, alamat });
    }
    return hasil;
  }

  async function lompat(tombol) {
    try {
      await Excel.run(async (ctx) => {
        const ws = tombol.dataset.sheet ? ctx.workbook.worksheets.getItemOrNullObject(tombol.dataset.sheet) : ctx.workbook.worksheets.getActiveWorksheet();
        ws.load("isNullObject");
        await ctx.sync();
        if (ws.isNullObject) throw new Error("Sheet sudah tidak ada: " + tombol.dataset.sheet);
        ws.activate();
        ws.getRange(tombol.dataset.alamat).select();
        await ctx.sync();
      });
      tombol.title = "Klik untuk menuju sel ini";
      tombol.classList.remove("gagal");
    } catch (e) {
      tombol.title = e.message;
      tombol.classList.add("gagal");
    }
  }

  // Rujukan tanpa nama sheet mengikuti sheet yang disebut terakhir di jawaban itu, atau sheet saat dijawab.
  function tautkan(pesan, sheets, aktif) {
    pesan.dataset.sheet = pesan.dataset.sheet || aktif;
    const jalan = document.createTreeWalker(pesan, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => (n.parentElement.closest("button, a, pre") ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT),
    });
    const simpul = [];
    while (jalan.nextNode()) simpul.push(jalan.currentNode);
    let terakhir = pesan.dataset.sheet;
    for (const n of simpul) {
      const induk = n.parentElement;
      const temuan = cariRujukan(n.data, sheets, !!induk.closest("code, td") && induk.textContent.trim() === n.data.trim());
      if (!temuan.length) continue;
      const potongan = [];
      let dari = 0;
      for (const t of temuan) {
        if (t.sheet) terakhir = t.sheet;
        const b = document.createElement("button");
        b.type = "button";
        b.className = "rujukan";
        b.textContent = t.teks;
        b.title = "Klik untuk menuju sel ini";
        b.dataset.sheet = t.sheet || terakhir;
        b.dataset.alamat = t.alamat.replace(/\$/g, "");
        b.onclick = () => lompat(b);
        potongan.push(n.data.slice(dari, t.awal), b);
        dari = t.akhir;
      }
      potongan.push(n.data.slice(dari));
      n.replaceWith(...potongan);
    }
  }

  let tunda = null;
  async function proses() {
    if (!window.Excel?.run || !chat.querySelector(".msg.assistant")) return;
    let sheets, aktif;
    try {
      await Excel.run(async (ctx) => {
        const semua = ctx.workbook.worksheets;
        const ws = semua.getActiveWorksheet();
        semua.load("items/name");
        ws.load("name");
        await ctx.sync();
        sheets = semua.items.map((s) => s.name);
        aktif = ws.name;
      });
    } catch (e) {
      return; // Excel sedang sibuk; dicoba lagi saat chat berubah
    }
    for (const pesan of chat.querySelectorAll(".msg.assistant")) tautkan(pesan, sheets, aktif);
  }

  // Jawaban digambar ulang selama streaming, jadi diproses sesudah teksnya tenang.
  new MutationObserver((daftar) => {
    if (daftar.every((m) => [...m.addedNodes].every((n) => n.classList?.contains("rujukan")))) return;
    clearTimeout(tunda);
    tunda = setTimeout(proses, 200);
  }).observe(chat, { childList: true, subtree: true });

  window.RujukanSel = { cariRujukan };
})();
