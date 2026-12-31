/* global Office, ExcelTools, Kalender, Pengetahuan, renderMarkdown */
(function () {
  const $ = (id) => document.getElementById(id);
  const MAX_STEPS = 30;
  const MAX_TOOL_RESULT_CHARS = 30000;

  // ---------- pengaturan ----------
  const store = {
    get: (k, d) => {
      const v = localStorage.getItem("asel." + k);
      return v === null ? d : v;
    },
    set: (k, v) => localStorage.setItem("asel." + k, v),
  };
  // ---------- profil penyedia API ----------
  // Setiap profil: { id, name, baseUrl ("" = 9Router lokal lewat server), apiKey, model }
  function loadProfiles() {
    let list = [];
    try {
      list = JSON.parse(store.get("profiles", "[]")) || [];
    } catch (e) {
      list = [];
    }
    if (!list.length) {
      // Migrasi dari pengaturan lama (satu API key + model 9Router).
      list = [{ id: "p9r", name: "9Router (lokal)", baseUrl: "", apiKey: store.get("apiKey", ""), model: store.get("model", "") }];
      store.set("profiles", JSON.stringify(list));
      store.set("activeProfile", "p9r");
    }
    return list;
  }
  const profiles = {
    all: loadProfiles,
    save(list) {
      store.set("profiles", JSON.stringify(list));
    },
    get active() {
      const list = loadProfiles();
      return list.find((p) => p.id === store.get("activeProfile", "")) || list[0];
    },
    setActive(id) {
      store.set("activeProfile", id);
    },
    update(id, patch) {
      const list = loadProfiles();
      const p = list.find((x) => x.id === id);
      if (p) Object.assign(p, patch);
      this.save(list);
    },
  };
  const settings = {
    get apiKey() { return profiles.active.apiKey || ""; },
    get model() { return profiles.active.model || ""; },
    get baseUrl() { return profiles.active.baseUrl || ""; },
    get providerName() { return profiles.active.name || "penyedia API"; },
    get approve() { return store.get("approve", "0") === "1"; },
    get temperature() { return Number(store.get("temperature", "0.2")); },
    get effort() { return store.get("effort", ""); },
  };

  // ---------- state ----------
  let inExcel = false;
  let messages = [];
  let busy = false;
  let controller = null;
  let pendingNotes = [];
  let grup = { daftar: [], tanpaUndo: 0 }; // perubahan dari permintaan yang sedang berjalan
  let pendingAttachments = []; // lampiran yang akan ikut di pesan berikutnya
  let convId = null;
  let workbookName = "";

  function newId() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  }

  function systemPrompt() {
    return [
      "You are Dikon, an expert spreadsheet assistant working inside Microsoft Excel through tools.",
      "Always reply in the same language the user writes in (usually Indonesian).",
      "",
      "How to work:",
      "- If you don't know the workbook structure, call get_workbook_overview first. Read the relevant ranges before you explain or change them; never guess cell contents.",
      "- When you explain numbers or formulas, cite the exact cells (e.g. Sheet1!C12).",
      "- Always write a cell or range reference as SheetName!A1 (e.g. Hasil Review!H59 or RAB!B2:D9), one per cell: the panel turns it into a button that jumps to that cell.",
      "- When you build or change models, write real Excel formulas (English function names, comma separators) instead of hardcoded results, so dependencies keep working.",
      "- To explain how a number is calculated, use trace_formula with direction 'precedents' (depth 2-3 for deeper chains). Before changing an input/assumption, or deleting/moving data, use trace_formula with 'dependents' to see what will be affected, and tell the user.",
      "- Before overwriting cells that already contain data, make sure that is what the user wants. Prefer writing to empty areas or new sheets for new outputs.",
      "- delete_cells and delete_sheet always ask the user for approval; explain why before calling them.",
      "- Tidying/formatting requests: you have tools for page setup & printing (page_setup: margins in cm, paper size, orientation, fit to page, print titles, header/footer), sheets (manage_sheet: rename, tab color, hide, move, copy), hide/group rows & columns, copy formats (copy_range what='formats'), cell styles and text rotation (format_range), hyperlinks, named ranges, sheet protection (no passwords: tell the user to add one manually if wanted), comments, find & replace, remove duplicates, autofill, table and chart changes, and inserting attached images (e.g. a logo).",
      "- To 'tidy up' (merapikan) a sheet: read it first, then apply consistent formatting in few calls (header style, borders, number formats, alignment, column widths, freeze header row), and summarise what you changed.",
      "- Indonesian paper names: 'F4' = Folio; 'kertas A4' = A4. Margins the user gives in cm go directly into the *_cm parameters.",
      "- Files the user attaches appear in <attachment> blocks (only the beginning if large). Use read_attachment to read more and import_attachment to load CSV/Excel data into the workbook. Don't retype large files with write_range.",
      "",
      "Images / screenshots (<image> tags; the image itself is attached to the message):",
      "- When the user asks you to follow, copy or recreate what is in a screenshot (a table, form, report layout, format), first look carefully and briefly describe what you see: the structure (title, header rows, columns, totals), merged cells, colors, borders, fonts, number formats and alignment.",
      "- Unless the user says where, build it on a new sheet (create_sheet) or in an empty area, never over existing data.",
      "- Build in this order: 1) write_range for all text, numbers and formulas (use real formulas for totals/calculations you can infer, e.g. =SUM()); 2) merge_cells for titles and grouped headers; 3) format_range for fonts, fills (estimate hex colors from the image), borders (border_sides/style/weight), alignment and number formats; 4) set_sheet_layout for column widths and row heights (estimate from the image: 1 px ≈ 0.75 pt) and gridlines (hide them if the screenshot shows none).",
      "- Combine adjacent cells with the same formatting into one format_range call instead of formatting cell by cell.",
      "- If text in the image is unreadable, use a clear placeholder and tell the user. At the end, list what you could not reproduce exactly.",
      "- Keep changes minimal and targeted. After making changes, briefly list what you changed and where.",
      "- For large data, read in parts and summarise; don't dump huge tables into the chat.",
      "- Use Markdown for answers: short paragraphs, bullet lists, and small tables when helpful.",
      "- The user can undo most changes with the 'Batalkan' button shown under each change.",
      "",
      `Today's date: ${new Date().toISOString().slice(0, 10)}.`,
      "",
      Pengetahuan.prompt(),
    ].join("\n");
  }

  function clearChatView() {
    $("chat").querySelectorAll(".msg, .tool, .thinking, .notice").forEach((el) => el.remove());
  }

  function resetConversation() {
    messages = [{ role: "system", content: systemPrompt() }];
    pakai = null;
    pendingNotes = [];
    pendingAttachments = [];
    convId = newId();
    if (window.Attachments) Attachments.clear();
    renderAttachChips();
    clearChatView();
    $("welcome").hidden = false;
    gambarContext();
  }

  // ---------- riwayat percakapan (localStorage) ----------
  const HISTORY_MAX = 30;
  const PERSIST_TOOL_CHARS = 4000;

  function loadIndex() {
    try {
      return JSON.parse(store.get("convIndex", "[]")) || [];
    } catch (e) {
      return [];
    }
  }

  function saveIndex(idx) {
    store.set("convIndex", JSON.stringify(idx));
  }

  // Isi pesan bisa berupa teks atau array bagian (teks + gambar).
  function textOf(content) {
    if (Array.isArray(content)) {
      return content
        .filter((p) => p && p.type === "text")
        .map((p) => p.text)
        .join("\n");
    }
    return String(content || "");
  }

  function userDisplayText(content) {
    const s = textOf(content);
    const cut = s.search(/\n\n<(attachment|context|image|skill)[\s>]/);
    return (cut >= 0 ? s.slice(0, cut) : s).trim();
  }

  function attachmentNamesIn(content) {
    return [...textOf(content).matchAll(/<(?:attachment|image) name="([^"]*)"/g)].map((m) => m[1]);
  }

  function saveConversation() {
    const real = messages.filter((m) => m.role !== "system");
    if (!real.length) return;
    const firstUser = real.find((m) => m.role === "user" && !String(m.content).startsWith("<ringkasan>"));
    const judulLama = loadIndex().find((x) => x.id === convId)?.title;
    const title = (judulLama || userDisplayText(firstUser && firstUser.content) || "Percakapan").slice(0, 80);
    // Persingkat hasil alat & lampiran supaya muat di penyimpanan lokal.
    const slim = real.map((m) => {
      if (m.role === "user" && Array.isArray(m.content)) {
        // Gambar tidak disimpan (terlalu besar); sisakan penandanya saja.
        m = {
          ...m,
          content: textOf(m.content).replace(/<image ([^>]*?)\/>/g, '<image $1 note="gambar tidak disimpan di riwayat"/>'),
        };
      }
      if (m.role === "tool" && m.content.length > PERSIST_TOOL_CHARS) {
        return { ...m, content: m.content.slice(0, PERSIST_TOOL_CHARS) + "…[dipotong saat disimpan]" };
      }
      if (m.role === "user" && m.content.length > 8000) {
        return {
          ...m,
          content: m.content.replace(/(<attachment [^>]*>\n)([\s\S]*?)(\n<\/attachment>)/g, (all, a, body, z) =>
            a + body.slice(0, 2000) + "\n[... isi lampiran dipotong saat disimpan; file asli tidak tersedia lagi]" + z
          ),
        };
      }
      return m;
    });
    let idx = loadIndex().filter((x) => x.id !== convId);
    idx.unshift({ id: convId, title, workbook: workbookName, updated: Date.now() });
    const dropped = idx.slice(HISTORY_MAX);
    idx = idx.slice(0, HISTORY_MAX);
    dropped.forEach((x) => localStorage.removeItem("asel.conv." + x.id));
    const data = JSON.stringify(slim);
    for (;;) {
      try {
        store.set("conv." + convId, data);
        saveIndex(idx);
        return;
      } catch (e) {
        // penyimpanan penuh: hapus percakapan tertua lalu coba lagi
        const old = idx.length > 1 ? idx.pop() : null;
        if (!old) return;
        localStorage.removeItem("asel.conv." + old.id);
      }
    }
  }

  function deleteConversation(id) {
    localStorage.removeItem("asel.conv." + id);
    saveIndex(loadIndex().filter((x) => x.id !== id));
    if (id === convId) resetConversation();
    renderHistory();
  }

  function openConversation(id) {
    let saved;
    try {
      saved = JSON.parse(store.get("conv." + id, "null"));
    } catch (e) {
      saved = null;
    }
    if (!saved) {
      deleteConversation(id);
      return;
    }
    if (busy && controller) controller.abort();
    resetConversation();
    convId = id;
    messages = [{ role: "system", content: systemPrompt() }, ...saved];
    renderFromMessages();
    pakai = null;
    gambarContext();
    $("history").hidden = true;
  }

  function renderFromMessages() {
    clearChatView();
    $("welcome").hidden = true;
    let hadAttachments = false;
    const toolResults = {};
    messages.forEach((m) => {
      if (m.role === "tool") toolResults[m.tool_call_id] = m.content;
    });
    for (const m of messages) {
      if (m.role === "user" && String(m.content).startsWith("<lanjut>")) {
        continue; // catatan otomatis, bukan ketikan pengguna
      } else if (m.role === "user" && String(m.content).startsWith("<ringkasan>")) {
        addEl("notice", "").textContent = "Bagian awal percakapan ini sudah diringkas.";
      } else if (m.role === "user") {
        const names = attachmentNamesIn(m.content);
        if (names.length) hadAttachments = true;
        addUser(userDisplayText(m.content), names);
      } else if (m.role === "assistant") {
        if (m.content) addEl("msg assistant", renderMarkdown(m.content));
        for (const tc of m.tool_calls || []) {
          let args = {};
          try {
            args = JSON.parse(tc.function.arguments || "{}");
          } catch (e) {
            /* abaikan */
          }
          const card = toolCard(tc.function.name, args);
          const res = toolResults[tc.id] || "";
          const failed = /^\{"error"/.test(res);
          card.className = card.className.replace("running", failed ? "fail" : "ok");
          card.querySelector(".res").textContent = "Hasil: " + res.slice(0, 4000);
        }
      }
    }
    const n = document.createElement("div");
    n.className = "notice";
    n.textContent =
      "Percakapan dipulihkan. Tombol Batalkan dari sesi sebelumnya tidak tersedia" +
      (hadAttachments ? ", dan file atau gambar lampiran perlu dilampirkan ulang bila dibutuhkan." : ".");
    $("chat").insertBefore(n, $("chat").children[1] || null);
    scrollDown();
  }

  function renderHistory() {
    const list = $("historyList");
    list.innerHTML = "";
    const idx = loadIndex();
    if (!idx.length) {
      const li = document.createElement("li");
      li.className = "empty";
      li.textContent = "Belum ada riwayat.";
      list.appendChild(li);
      return;
    }
    for (const item of idx) {
      const li = document.createElement("li");
      if (item.id === convId) li.className = "current";
      const main = document.createElement("div");
      main.className = "h-main";
      const t = document.createElement("div");
      t.className = "h-title";
      t.textContent = item.title;
      const meta = document.createElement("div");
      meta.className = "h-meta";
      const d = new Date(item.updated);
      meta.textContent =
        d.toLocaleDateString("id-ID", { day: "numeric", month: "short" }) +
        " " +
        d.toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" }) +
        (item.workbook ? " · " + item.workbook : "");
      main.append(t, meta);
      const del = document.createElement("button");
      del.className = "h-del";
      del.title = "Hapus percakapan ini";
      del.setAttribute("aria-label", "Hapus percakapan ini");
      del.textContent = "×";
      del.onclick = (e) => {
        e.stopPropagation();
        deleteConversation(item.id);
      };
      li.onclick = () => openConversation(item.id);
      li.append(main, del);
      list.appendChild(li);
    }
  }

  // ---------- lampiran ----------
  function formatSize(n) {
    return n < 1024 ? n + " B" : n < 1048576 ? (n / 1024).toFixed(0) + " KB" : (n / 1048576).toFixed(1) + " MB";
  }

  function renderAttachChips() {
    const box = $("attachList");
    if (!box) return;
    box.innerHTML = "";
    for (const p of pendingAttachments) {
      const chip = document.createElement("span");
      chip.className = "att-chip" + (p.loading ? " loading" : "");
      if (p.att && p.att.kind === "image") {
        const th = document.createElement("img");
        th.className = "att-thumb";
        th.src = p.att.dataUrl;
        th.alt = "";
        chip.appendChild(th);
      }
      const nm = document.createElement("span");
      nm.className = "att-name";
      nm.textContent = p.name;
      const info = document.createElement("span");
      info.className = "att-info";
      info.textContent = p.loading ? "membaca…" : p.att ? formatSize(p.att.size) + (p.att.summary ? " · " + p.att.summary : "") : "";
      const x = document.createElement("button");
      x.textContent = "×";
      x.title = "Hapus lampiran";
      x.setAttribute("aria-label", "Hapus lampiran " + p.name);
      x.onclick = () => {
        pendingAttachments = pendingAttachments.filter((q) => q !== p);
        if (p.att) Attachments.remove(p.att.name);
        renderAttachChips();
      };
      chip.append(nm, info, x);
      box.appendChild(chip);
    }
  }

  async function addFiles(files) {
    for (const file of files) {
      const p = { name: file.name, loading: true, att: null };
      pendingAttachments.push(p);
      renderAttachChips();
      try {
        p.att = await Attachments.addFile(file);
        p.name = p.att.name;
        p.loading = false;
      } catch (e) {
        pendingAttachments = pendingAttachments.filter((q) => q !== p);
        addError(e.message || String(e));
      }
      renderAttachChips();
    }
  }

  // ---------- UI helper ----------
  function scrollDown() {
    const c = $("chat");
    c.scrollTop = c.scrollHeight;
  }

  function addEl(cls, html) {
    $("welcome").hidden = true;
    const el = document.createElement("div");
    el.className = cls;
    if (html !== undefined) el.innerHTML = html;
    $("chat").appendChild(el);
    scrollDown();
    return el;
  }

  function addUser(text, attachmentNames, images) {
    const el = addEl("msg user");
    el.textContent = text;
    for (const im of images || []) {
      const img = document.createElement("img");
      img.className = "msg-image";
      img.src = im.dataUrl;
      img.alt = im.name;
      img.title = im.name;
      el.appendChild(img);
    }
    const shown = new Set((images || []).map((i) => i.name));
    for (const n of (attachmentNames || []).filter((x) => !shown.has(x))) {
      const line = document.createElement("span");
      line.className = "att-line";
      line.textContent = "📎 " + n;
      el.appendChild(line);
    }
  }

  function addError(text) {
    const el = addEl("msg error");
    el.textContent = text;
  }

  // ---------- lanjut otomatis ----------
  const MAX_LANJUT = 3;
  const bertanda = new Set(); // model yang pernah mengirim [DONE] / finish_reason
  // Kalimat terakhir yang menjanjikan pekerjaan ("Saya akan cek sheet lainnya.") tanpa memanggil alat.
  const JANJI = /(^|[.!\n:]\s*)[^.!?\n]{0,40}\b(saya akan|saya (baca|cek|periksa|lanjutkan) dulu|(?<!sudah |telah )akan saya|mari (saya|kita)|let me|i will|i'll)\b[^.!?\n]{0,160}(\.|:|\u2026|\.\.\.)?\s*$/i;
  const sebabHenti = (msg) => (msg.alasan === "length" ? "jawaban mencapai batas panjang model" : msg.terpotong ? "sambungan ke penyedia terputus" : "model berhenti sebelum selesai");

  const pesanLanjut = (teks) => ({ role: "user", content: `<lanjut>\n${teks}\n</lanjut>` });
  const bukanLanjut = (m) => m.role === "user" && !String(m.content).startsWith("<lanjut>");

  function tombolLanjut(alasan) {
    const n = addEl("notice", "");
    const b = document.createElement("button");
    b.type = "button";
    b.className = "secondary lanjutkan";
    b.textContent = "Lanjutkan";
    b.onclick = () => {
      if (busy) return;
      n.remove();
      send("Lanjutkan pekerjaan yang belum selesai.", true);
    };
    n.append(`Berhenti: ${alasan}. `, b);
    scrollDown();
  }

  function setBusy(b) {
    busy = b;
    // Tombol Kirim tetap ada saat AI bekerja: pesannya masuk antrian.
    $("btnStop").hidden = !b;
    $("input").disabled = false;
    $("input").placeholder = b ? "Ketik perubahan atau permintaan berikutnya, lalu Enter (masuk antrian)" : placeholderAwal;
    if (!b && antrian.length) setTimeout(() => !busy && antrian.length && send(antrian.shift(), true), 0);
    gambarAntrian();
  }

  // ---------- antrian pesan ----------
  let antrian = [];
  let placeholderAwal = "";
  function gambarAntrian() {
    const kotak = $("antrian");
    kotak.hidden = !antrian.length;
    kotak.replaceChildren(
      ...antrian.map((teks, i) => {
        const baris = document.createElement("div");
        const isi = document.createElement("span");
        isi.textContent = "Antri: " + teks;
        const sekarang = document.createElement("button");
        sekarang.className = "secondary";
        sekarang.textContent = "Kirim sekarang";
        sekarang.title = "Hentikan jawaban yang sedang dibuat, lalu kerjakan pesan ini";
        sekarang.onclick = () => {
          antrian.unshift(...antrian.splice(i, 1));
          if (controller) controller.abort();
          else gambarAntrian();
        };
        const buang = document.createElement("button");
        buang.className = "secondary";
        buang.textContent = "×";
        buang.setAttribute("aria-label", "Hapus dari antrian");
        buang.onclick = () => {
          antrian.splice(i, 1);
          gambarAntrian();
        };
        baris.append(isi, sekarang, buang);
        return baris;
      })
    );
  }
  // Tombol Stop menghentikan semuanya: antrian dikembalikan ke kotak ketik supaya tidak jalan sendiri.
  function kembalikanAntrian() {
    if (!antrian.length) return;
    $("input").value = [...antrian, $("input").value].filter(Boolean).join("\n");
    antrian = [];
    autoresize();
    gambarAntrian();
  }
  function antrikan(teks) {
    if (!teks) return;
    antrian.push(teks);
    $("input").value = "";
    autoresize();
    gambarAntrian();
  }
  // Pesan antrian yang disisipkan ke tugas yang sedang berjalan.
  async function sisipkanAntrian() {
    while (antrian.length) {
      const teks = antrian.shift();
      addUser(teks, [], []);
      let isi = teks;
      try {
        isi += await Pengetahuan.skillDariPesan(teks);
      } catch (e) {
        addError("Skill tidak bisa dibuka: " + e.message);
      }
      Pengetahuan.bahan("permintaan", teks);
      messages.push({ role: "user", content: isi + "\n\n<context>\nSent while you were working. It may change or replace the earlier request.\n</context>" });
    }
    gambarAntrian();
  }

  function updateModelBadge() {
    $("effort").value = settings.effort;
    gambarContext();
    const v = settings.model ? modelVision(settings.model) : null;
    $("modelBadge").textContent = settings.model
      ? (profiles.all().length > 1 ? settings.providerName + " · " : "") + "Model: " + settings.model + (v === true ? " · bisa membaca gambar" : v === false ? " · tanpa gambar" : "")
      : "Belum memilih model — buka Pengaturan";
  }

  async function updateContextBar() {
    if (!inExcel) {
      $("contextBar").textContent = "Mode pratinjau (di luar Excel): alat workbook nonaktif.";
      return;
    }
    try {
      const c = await ExcelTools.getContext();
      $("contextBar").textContent = `Sheet: ${c.sheet}` + (c.selection ? ` · Seleksi: ${c.selection.split("!").pop()}` : "");
    } catch (e) {
      $("contextBar").textContent = "";
    }
  }

  // ---------- panggilan ke penyedia API (lewat server lokal) ----------
  function authHeaders() {
    const h = { "Content-Type": "application/json" };
    if (settings.apiKey) h.Authorization = "Bearer " + settings.apiKey;
    if (settings.baseUrl) h["X-Upstream-Base"] = settings.baseUrl;
    return h;
  }

  async function readError(res) {
    const text = await res.text();
    try {
      const j = JSON.parse(text);
      return (j.error && (j.error.message || j.error)) || j.message || text;
    } catch (e) {
      return text || res.statusText;
    }
  }

  // ---------- context ----------
  let pakai = null; // { token, perkiraan } dari permintaan terakhir
  let koreksi = 1; // token asli / perkiraan, bila penyedia melaporkan pemakaian
  const ditolak = new Set(); // "model|parameter" yang tidak diterima penyedia
  const batasContext = () => Number(store.get("ctx." + settings.model, "")) * 1000 || modelCaps()[settings.model]?.context || Konteks.BATAS_BAWAAN;
  const taksirKini = () => Math.round(Konteks.taksir(messages, inExcel ? ExcelTools.definitions : null) * koreksi);
  function gambarContext() {
    const batas = batasContext();
    Konteks.tampil({ batas, terpakai: pakai ? pakai.token : messages.length > 1 ? taksirKini() : 0, perkiraan: !pakai || pakai.perkiraan });
  }

  // Meringkas pesan sebelum indeks `sampai` menjadi satu catatan. Pesan sesudahnya dipertahankan.
  async function ringkas(sampai) {
    const lama = messages.slice(1, sampai);
    if (lama.length < 2) return false;
    const tanda = addEl("thinking", "Meringkas percakapan…");
    try {
      const maks = Math.round(batasContext() * Konteks.HURUF_PER_TOKEN * 0.5);
      const h = await callModel(() => {}, () => {}, {
        pesan: [{ role: "system", content: Konteks.PERINTAH_RINGKAS }, { role: "user", content: Konteks.transkrip(lama, maks) }],
        tanpaAlat: true,
      });
      if (!h.content.trim()) return false;
      messages.splice(
        1,
        lama.length,
        { role: "user", content: `<ringkasan>\n${h.content.trim()}\n</ringkasan>` },
        { role: "assistant", content: "Baik, saya lanjutkan dari ringkasan ini." }
      );
      pakai = null;
      const n = addEl("notice", "");
      n.textContent = "Percakapan lama diringkas supaya context tidak penuh.";
      return true;
    } finally {
      tanda.remove();
      gambarContext();
    }
  }

  async function ringkasSekarang() {
    if (busy || messages.length < 3) return;
    controller = new AbortController();
    setBusy(true);
    try {
      if (await ringkas(messages.length)) saveConversation();
      else addError("Belum bisa diringkas.");
    } catch (e) {
      if (e.name !== "AbortError") addError("Gagal meringkas: " + e.message);
    } finally {
      setBusy(false);
      controller = null;
    }
  }

  // Riwayat yang sangat panjang bisa membuat model diam. Hasil alat lama dipendekkan di kiriman saja.
  const UTUH_TERAKHIR = 6; // hasil alat terbaru yang dikirim lengkap
  function riwayatKirim() {
    if (Konteks.huruf(messages) <= Math.max(120000, batasContext() * Konteks.HURUF_PER_TOKEN * 0.85)) return messages;
    const alat = messages.filter((m) => m.role === "tool");
    const lama = new Set(alat.slice(0, Math.max(0, alat.length - UTUH_TERAKHIR)));
    return messages.map((m) => (lama.has(m) && m.content.length > 300 ? { ...m, content: m.content.slice(0, 300) + "…[hasil lama dipendekkan; baca lagi bila perlu]" } : m));
  }

  // Mengirim permintaan streaming dan mengumpulkan hasilnya.
  // onText(fullText) dipanggil setiap ada potongan teks baru.
  // opsi (untuk meringkas): { pesan, tanpaAlat }.
  async function callModel(onText, onReasoning, opsi) {
    const model = settings.model;
    const body = {
      model,
      messages: opsi?.pesan || riwayatKirim(),
      stream: true,
      temperature: settings.temperature,
    };
    const tambahan = { reasoning_effort: settings.effort || null, stream_options: { include_usage: true } };
    for (const [k, v] of Object.entries(tambahan)) if (v && !ditolak.has(model + "|" + k)) body[k] = v;
    if (inExcel && !opsi?.tanpaAlat) {
      body.tools = ExcelTools.definitions;
      body.tool_choice = "auto";
    }
    const res = await fetch("/api/chat/completions", {
      method: "POST",
      headers: authHeaders(),
      body: JSON.stringify(body),
      signal: controller.signal,
    });
    if (!res.ok) {
      const pesan = String(await readError(res));
      // Penyedia yang tidak mengenal parameter tambahan: ulangi tanpa parameter itu.
      const k = res.status === 400 || res.status === 422 ? Object.keys(tambahan).find((x) => body[x] && pesan.includes(x.split("_")[0])) : null;
      if (k) {
        ditolak.add(model + "|" + k);
        if (k === "reasoning_effort") addError(`Model ini tidak menerima pilihan effort, jadi diabaikan.`);
        return callModel(onText, onReasoning, opsi);
      }
      throw new Error(`${settings.providerName} (${res.status}): ${pesan}`);
    }

    const msg = { role: "assistant", content: "", reasoning: "", tool_calls: [] };
    const ctype = res.headers.get("content-type") || "";

    if (!ctype.includes("text/event-stream")) {
      // Penyedia yang tidak mendukung streaming: respons JSON biasa.
      const j = await res.json();
      if (j.error) throw new Error(j.error.message || JSON.stringify(j.error));
      const m = (j.choices && j.choices[0] && j.choices[0].message) || {};
      msg.content = m.content || "";
      msg.reasoning = m.reasoning_content || "";
      msg.tool_calls = m.tool_calls || [];
      msg.alasan = j.choices?.[0]?.finish_reason || "";
      msg.usage = j.usage || null;
      if (msg.content) onText(msg.content);
      return msg;
    }

    const reader = res.body.getReader();
    const decoder = new TextDecoder();
    let buf = "";
    let tamat = false; // aliran ditutup dengan benar ([DONE] atau finish_reason)
    let putus = false;
    for (;;) {
      let value, done;
      try {
        ({ value, done } = await reader.read());
      } catch (e) {
        // Sambungan putus: yang sudah diterima dipertahankan lalu dilanjutkan.
        if (e.name === "AbortError" || !(msg.content || msg.tool_calls.length)) throw e;
        putus = true;
        break;
      }
      if (done) break;
      buf += decoder.decode(value, { stream: true });
      let nl;
      while ((nl = buf.indexOf("\n")) >= 0) {
        const line = buf.slice(0, nl).trim();
        buf = buf.slice(nl + 1);
        if (!line.startsWith("data:")) {
          // Sebagian penyedia mengirim pesan error sebagai JSON biasa di dalam aliran.
          if (line.startsWith("{") || line.startsWith("event: error")) msg.alasan = line.slice(0, 300);
          continue;
        }
        const data = line.slice(5).trim();
        if (data === "[DONE]") tamat = true;
        if (!data || data === "[DONE]") continue;
        let chunk;
        try {
          chunk = JSON.parse(data);
        } catch (e) {
          continue;
        }
        if (chunk.error) throw new Error(chunk.error.message || JSON.stringify(chunk.error));
        if (chunk.usage) msg.usage = chunk.usage;
        if (chunk.choices?.[0]?.finish_reason) {
          msg.alasan = chunk.choices[0].finish_reason;
          tamat = true;
        }
        const delta = chunk.choices && chunk.choices[0] && chunk.choices[0].delta;
        if (!delta) continue;
        if (delta.reasoning_content || delta.reasoning) {
          msg.reasoning += delta.reasoning_content || delta.reasoning;
          onReasoning();
        }
        if (delta.content) {
          msg.content += delta.content;
          onText(msg.content);
        }
        for (const tc of delta.tool_calls || []) {
          const i = tc.index ?? msg.tool_calls.length;
          const slot = (msg.tool_calls[i] = msg.tool_calls[i] || {
            id: "",
            type: "function",
            function: { name: "", arguments: "" },
          });
          if (tc.id) slot.id = tc.id;
          if (tc.function && tc.function.name) slot.function.name += tc.function.name;
          if (tc.function && tc.function.arguments) slot.function.arguments += tc.function.arguments;
        }
      }
    }
    msg.tool_calls = msg.tool_calls.filter(Boolean).map((tc, i) => ({ ...tc, id: tc.id || `call_${Date.now()}_${i}` }));
    // Sebagian penyedia tidak pernah mengirim tanda selesai: tanda yang hilang hanya dihitung bila model ini biasanya mengirim.
    if (tamat) bertanda.add(settings.model);
    msg.terpotong = msg.alasan === "length" || putus || (!tamat && bertanda.has(settings.model) && !!(msg.content || msg.tool_calls.length));
    return msg;
  }

  // ---------- kartu alat ----------
  function toolCard(name, args) {
    const mutating = ExcelTools.isMutating(name);
    const el = addEl("tool running" + (mutating ? " mutating" : ""));
    el.innerHTML = `<div class="tool-head"><span class="dot"></span><span class="tool-title"></span></div>
      <div class="tool-detail"></div>
      <details><summary>Detail</summary><pre class="args"></pre><pre class="res"></pre></details>
      <div class="card-actions"></div>`;
    el.querySelector(".tool-title").textContent = ExcelTools.describe(name, args);
    el.querySelector(".args").textContent = "Input: " + JSON.stringify(args, null, 1);
    return el;
  }

  function askApproval(card, alasan) {
    card.classList.add("pending-approval");
    card.querySelector(".tool-detail").textContent = alasan
      ? "Periksa dulu: perubahan ini bisa mengirim data ke luar atau mengubah rumus. Setujui hanya bila Anda memang memintanya.\n" + alasan
      : "Menunggu persetujuan Anda…";
    const actions = card.querySelector(".card-actions");
    return new Promise((resolve) => {
      const yes = document.createElement("button");
      yes.textContent = "Setujui";
      const no = document.createElement("button");
      no.textContent = "Tolak";
      no.className = "secondary";
      const done = (v) => {
        actions.innerHTML = "";
        card.classList.remove("pending-approval");
        card.querySelector(".tool-detail").textContent = "";
        controller.signal.removeEventListener("abort", onAbort);
        resolve(v);
      };
      const onAbort = () => done(false);
      if (controller.signal.aborted) return done(false); // Stop ditekan saat perubahan sedang diperiksa
      controller.signal.addEventListener("abort", onAbort);
      yes.onclick = () => done(true);
      no.onclick = () => done(false);
      actions.append(yes, no);
      scrollDown();
    });
  }

  function addUndo(card, undo, summary) {
    const actions = card.querySelector(".card-actions");
    const btn = document.createElement("button");
    btn.textContent = "Batalkan";
    btn.className = "secondary";
    const entri = { selesai: false, proses: null };
    // Satu proses saja, walau tombol kartu dan "Batalkan semua" ditekan bersamaan. Hasil: berhasil atau tidak.
    entri.batalkan = () =>
      (entri.proses ||= (async () => {
        btn.disabled = true;
        try {
          await undo();
        } catch (e) {
          entri.proses = null;
          btn.disabled = false;
          card.querySelector(".tool-detail").textContent = "Gagal membatalkan: " + (e.message || e);
          return false;
        }
        entri.selesai = true;
        card.querySelector(".tool-detail").textContent = "Perubahan dibatalkan.";
        btn.remove();
        pendingNotes.push(`The user undid this change: ${summary}.`);
        Pengetahuan.bahan("batal", summary);
        updateContextBar();
        return true;
      })());
    btn.onclick = entri.batalkan;
    actions.appendChild(btn);
    grup.daftar.push(entri);
  }

  // Satu tombol untuk semua perubahan dari satu permintaan, dibatalkan dari yang terakhir.
  function addUndoSemua({ daftar, tanpaUndo }) {
    if (daftar.filter((x) => !x.selesai).length < 2) return;
    const el = addEl("notice batal-semua");
    const ket = document.createElement("span");
    const catatan = tanpaUndo ? ` ${tanpaUndo} perubahan lain tidak bisa dibatalkan.` : "";
    ket.textContent = catatan.trim();
    const actions = document.createElement("div");
    actions.className = "card-actions";
    const btn = document.createElement("button");
    btn.textContent = "Batalkan semua perubahan";
    btn.className = "secondary";
    btn.onclick = async () => {
      if (busy) return void (ket.textContent = "Tunggu AI selesai dulu.");
      btn.disabled = true;
      let jumlah = 0;
      for (const entri of [...daftar].reverse()) {
        if (entri.selesai) continue;
        if (!(await entri.batalkan())) {
          // Berhenti: membatalkan yang lebih lama dulu bisa merusak data.
          btn.disabled = false;
          ket.textContent = `${jumlah} perubahan dibatalkan, lalu gagal. Lihat kartu yang gagal.` + catatan;
          return;
        }
        jumlah++;
      }
      btn.remove();
      ket.textContent = `${jumlah} perubahan dibatalkan.` + catatan;
    };
    actions.appendChild(btn);
    el.append(actions, ket);
    scrollDown();
  }

  // Menjalankan satu alat dan menampilkan kartunya. opsi (AI Agent): { agen, wajibSetuju }.
  async function executeTool(tc, opsi) {
    const name = tc.function.name;
    let args = {};
    let parseError = null;
    try {
      args = tc.function.arguments ? JSON.parse(tc.function.arguments) : {};
    } catch (e) {
      parseError = "Argumen alat bukan JSON yang valid: " + e.message;
    }
    const card = toolCard(name, args);
    if (opsi?.agen) card.querySelector(".tool-title").textContent = `${opsi.agen}: ${ExcelTools.describe(name, args)}`;
    let content;
    const alasan = parseError ? null : await ExcelTools.approvalReason(name, args);

    if (parseError) {
      content = { error: parseError };
      card.className = card.className.replace("running", "fail");
    } else if (
      (alasan || (ExcelTools.isMutating(name) && settings.approve) || ExcelTools.alwaysApprove(name) || opsi?.wajibSetuju) &&
      !(await askApproval(card, alasan))
    ) {
      content = { error: "The user rejected this change. Do not retry it unless the user asks." };
      card.className = card.className.replace("running", "fail");
      card.querySelector(".tool-detail").textContent = "Ditolak.";
      Pengetahuan.bahan("tolak", ExcelTools.describe(name, args));
    } else {
      const out = await ExcelTools.run(name, args);
      content = out.result;
      card.className = card.className.replace("running", out.ok ? "ok" : "fail");
      if (!out.ok) card.querySelector(".tool-detail").textContent = out.result.error;
      else if (out.summary) card.querySelector(".tool-detail").textContent = out.summary;
      if (out.ok) Kalender.alat(name);
      if (out.ok && out.undo) addUndo(card, out.undo, out.summary || name);
      else if (out.ok && ExcelTools.isMutating(name)) grup.tanpaUndo++;
    }

    let text = JSON.stringify(content);
    if (text.length > MAX_TOOL_RESULT_CHARS) {
      text = text.slice(0, MAX_TOOL_RESULT_CHARS) + "…[dipotong; baca range yang lebih kecil]";
    }
    card.querySelector(".res").textContent = "Hasil: " + text.slice(0, 4000);
    scrollDown();
    return { isi: text, gagal: card.classList.contains("fail") };
  }

  // Perintah dari AI Agent. Tidak masuk riwayat chat.
  async function jalankanAgen(kerja, wajibSetuju) {
    while (busy) await new Promise((ok) => setTimeout(ok, 500));
    controller = new AbortController();
    setBusy(true);
    grup = { daftar: [], tanpaUndo: 0 };
    // Persetujuan yang terlalu lama ditolak sendiri, sebelum agent menyerah dan perubahan terjadi diam-diam.
    const batas = setTimeout(() => controller.abort(), 4 * 60 * 1000);
    try {
      const tc = { function: { name: kerja.nama, arguments: JSON.stringify(kerja.args || {}) } };
      return await executeTool(tc, { agen: kerja.agen, wajibSetuju });
    } catch (e) {
      return { isi: String(e.message || e), gagal: true };
    } finally {
      clearTimeout(batas);
      setBusy(false);
      controller = null;
      updateContextBar();
    }
  }

  // Pastikan setiap tool_call punya jawaban (mis. setelah dihentikan di tengah jalan).
  function repairHistory() {
    for (let i = 0; i < messages.length; i++) {
      const m = messages[i];
      if (m.role !== "assistant" || !m.tool_calls) continue;
      const answered = new Set();
      for (let j = i + 1; j < messages.length && messages[j].role === "tool"; j++) answered.add(messages[j].tool_call_id);
      const missing = m.tool_calls.filter((tc) => !answered.has(tc.id));
      let insertAt = i + 1 + answered.size;
      for (const tc of missing) {
        messages.splice(insertAt++, 0, { role: "tool", tool_call_id: tc.id, content: '{"error":"Cancelled by the user."}' });
      }
    }
  }

  // ---------- alur percakapan ----------
  async function send(text, dariAntrian) {
    text = text.trim();
    if (busy) return antrikan(text);
    if (pendingAttachments.some((p) => p.loading)) {
      addError("Tunggu sampai lampiran selesai dibaca.");
      return;
    }
    const atts = pendingAttachments.map((p) => p.att).filter(Boolean);
    const images = atts.filter((a) => a.kind === "image");
    if (!text && !atts.length) return;
    if (!text) text = images.length === atts.length ? "Lihat gambar yang saya lampirkan." : "Lihat file yang saya lampirkan.";
    if (!settings.model) {
      openSettings("Pilih model dulu.");
      return;
    }
    if (images.length && modelVision(settings.model) === false) {
      addError(
        `Model "${settings.model}" tidak bisa membaca gambar. Buka Pengaturan dan pilih model bertanda "bisa membaca gambar", lalu kirim lagi.`
      );
      return;
    }
    addUser(text, atts.map((a) => a.name), images);
    if (!dariAntrian) $("input").value = ""; // yang sedang diketik tidak ikut terhapus
    autoresize();
    pendingAttachments = [];
    renderAttachChips();

    controller = new AbortController();
    setBusy(true);
    const milikku = (grup = { daftar: [], tanpaUndo: 0 });
    const percakapan = convId;
    let content = text;
    try {
      content += await Pengetahuan.skillDariPesan(text);
    } catch (e) {
      addError("Skill tidak bisa dibuka: " + e.message);
    }
    Pengetahuan.bahan("permintaan", text);
    messages[0] = { role: "system", content: systemPrompt() }; // skill dan memory terbaru
    for (const att of atts) content += "\n\n" + Attachments.messageBlock(att);
    const extras = [...pendingNotes];
    pendingNotes = [];
    if (inExcel) {
      try {
        const c = await ExcelTools.getContext();
        extras.push(`Active sheet: ${c.sheet}. Current selection: ${c.selection || "(none)"}.`);
      } catch (e) {
        /* abaikan */
      }
    }
    if (extras.length) content += `\n\n<context>\n${extras.join("\n")}\n</context>`;
    if (images.length) {
      messages.push({
        role: "user",
        content: [
          { type: "text", text: content },
          ...images.map((im) => ({ type: "image_url", image_url: { url: im.dataUrl } })),
        ],
      });
    } else {
      messages.push({ role: "user", content });
    }

    try {
      let lanjut = 0; // lanjutan otomatis berturut-turut
      let memakaiAlat = false;
      let didorong = false;
      for (let step = 0; step < MAX_STEPS; step++) {
        const thinking = addEl("thinking", "Berpikir…");
        let bubble = null;
        let pending = false;
        let latest = "";
        const onText = (full) => {
          latest = full;
          if (!bubble) {
            thinking.remove();
            bubble = addEl("msg assistant");
          }
          if (!pending) {
            pending = true;
            requestAnimationFrame(() => {
              pending = false;
              bubble.innerHTML = renderMarkdown(latest);
              scrollDown();
            });
          }
        };
        const onReasoning = () => {
          thinking.textContent = "Berpikir…";
        };

        if (taksirKini() >= batasContext() * Konteks.AMBANG_RINGKAS) {
          try {
            await ringkas(messages.findLastIndex(bukanLanjut));
          } catch (e) {
            if (e.name === "AbortError") throw e;
            addError("Gagal meringkas: " + e.message);
          }
        }

        let msg;
        const perkiraan = Konteks.taksir(messages, inExcel ? ExcelTools.definitions : null);
        try {
          msg = await callModel(onText, onReasoning);
          // Jawaban kosong sering hanya gangguan sesaat: coba sekali lagi.
          if (!msg.content && !msg.tool_calls.length && !controller.signal.aborted) msg = await callModel(onText, onReasoning);
        } finally {
          thinking.remove();
        }
        if (bubble) bubble.innerHTML = renderMarkdown(msg.content);
        // Panggilan alat yang terpotong tidak bisa dijalankan dan bisa merusak riwayat: dibuang, diminta ulang.
        let alatPotong = false;
        if (msg.terpotong) {
          const utuh = msg.tool_calls.filter((tc) => {
            try {
              JSON.parse(tc.function.arguments || "{}");
              return !!tc.function.name;
            } catch (e) {
              return false;
            }
          });
          alatPotong = utuh.length < msg.tool_calls.length;
          msg.tool_calls = utuh;
        }
        if (!msg.content && !msg.tool_calls.length && !alatPotong) {
          // Tidak disimpan: pesan kosong di riwayat bisa membuat permintaan berikutnya ikut gagal.
          const huruf = Math.round(JSON.stringify(riwayatKirim()).length / 1000);
          addError(
            `Model tidak memberi jawaban (alasan: ${msg.alasan || "tidak disebutkan"}; riwayat ${huruf} ribu karakter). ` +
              "Klik + untuk percakapan baru. Bila masih sama, ganti model di Pengaturan atau periksa kuota penyedia."
          );
          if (msg.terpotong) tombolLanjut(sebabHenti(msg));
          break;
        }

        const stored = { role: "assistant", content: msg.content || (msg.tool_calls.length ? null : "(terpotong)") };
        if (msg.reasoning) stored.reasoning_content = msg.reasoning;
        if (msg.tool_calls.length) stored.tool_calls = msg.tool_calls;
        messages.push(stored);

        const u = msg.usage;
        if (u?.prompt_tokens) {
          if (riwayatKirim() === messages) koreksi = Math.min(3, Math.max(0.3, u.prompt_tokens / perkiraan));
          pakai = { token: u.prompt_tokens + (u.completion_tokens || 0), perkiraan: false };
        } else pakai = { token: taksirKini(), perkiraan: true };
        gambarContext();

        if (!msg.tool_calls.length) {
          if (controller.signal.aborted) break;
          if (antrian.length) {
            await sisipkanAntrian();
            step = -1;
            continue;
          }
          const janji = !msg.terpotong && !didorong && (memakaiAlat || msg.content.length < 300) && inExcel && JANJI.test(msg.content.slice(-260));
          if (!msg.terpotong && !janji) break;
          if (janji) didorong = true;
          if (lanjut >= MAX_LANJUT) {
            tombolLanjut(sebabHenti(msg));
            break;
          }
          lanjut++;
          addEl("notice", "").textContent = `Melanjutkan otomatis (${lanjut}/${MAX_LANJUT}): ${sebabHenti(msg)}.`;
          messages.push(
            pesanLanjut(
              alatPotong
                ? "Your tool call was cut off before it was complete. Call it again with a smaller range or fewer rows."
                : janji
                  ? "Do it now by calling the tools. If everything is already finished, give the final answer."
                  : "Your reply was cut off. Continue exactly where you stopped, without repeating. Keep tool inputs small."
            )
          );
          continue;
        }
        memakaiAlat = true;
        if (!msg.terpotong) lanjut = 0;
        for (const tc of msg.tool_calls) {
          if (controller.signal.aborted) break;
          // Ada instruksi baru: perubahan yang belum dijalankan ditahan supaya disusun ulang. Membaca tetap jalan.
          if (antrian.length && ExcelTools.isMutating(tc.function.name)) {
            messages.push({ role: "tool", tool_call_id: tc.id, content: '{"error":"Not executed: the user sent a new instruction. Re-plan with it."}' });
            continue;
          }
          const { isi } = await executeTool(tc);
          messages.push({ role: "tool", tool_call_id: tc.id, content: isi });
        }
        if (controller.signal.aborted) break;
        if (antrian.length) {
          await sisipkanAntrian();
          step = -1;
        }
        updateContextBar();
        if (step === MAX_STEPS - 1) tombolLanjut(`sudah ${MAX_STEPS} langkah dalam satu permintaan`);
      }
    } catch (e) {
      if (e.name === "AbortError") addEl("msg assistant muted", "<p><em>Dihentikan.</em></p>");
      else {
        addError(e.message || String(e));
        kembalikanAntrian();
      }
    } finally {
      repairHistory();
      saveConversation();
      setBusy(false);
      controller = null;
      if (convId === percakapan) addUndoSemua(milikku);
      updateContextBar();
      $("input").focus();
    }
  }

  // ---------- pengaturan UI ----------
  function renderProfileSelect() {
    const sel = $("profile");
    const act = profiles.active;
    sel.innerHTML = "";
    for (const p of profiles.all()) {
      const o = document.createElement("option");
      o.value = p.id;
      o.textContent = p.name || "(tanpa nama)";
      if (p.id === act.id) o.selected = true;
      sel.appendChild(o);
    }
    $("profileName").value = act.name || "";
    $("baseUrl").value = act.baseUrl || "";
    $("apiKey").value = act.apiKey || "";
    $("model").value = act.model || "";
    $("btnDelProfile").disabled = profiles.all().length < 2;
  }

  function formToProfile() {
    profiles.update(profiles.active.id, {
      name: $("profileName").value.trim() || "Penyedia",
      baseUrl: $("baseUrl").value.trim().replace(/\/+$/, ""),
      apiKey: $("apiKey").value.trim(),
      model: $("model").value.trim(),
    });
  }

  function switchProfile(id) {
    formToProfile();
    profiles.setActive(id);
    renderProfileSelect();
    $("modelList").innerHTML = "";
    $("modelStatus").textContent = "";
    updateVisionHint();
    updateModelBadge();
    if (settings.apiKey || !settings.baseUrl) loadModels();
  }

  function addProfile() {
    formToProfile();
    const list = profiles.all();
    const id = "p" + Date.now().toString(36);
    list.push({ id, name: "Penyedia baru", baseUrl: "", apiKey: "", model: "" });
    profiles.save(list);
    profiles.setActive(id);
    renderProfileSelect();
    $("modelList").innerHTML = "";
    $("modelStatus").textContent = "";
    $("settingsMsg").textContent = "Isi nama, alamat API, dan API key penyedia, lalu klik Muat daftar model.";
    $("profileName").focus();
    $("profileName").select();
  }

  function deleteProfile() {
    const list = profiles.all();
    if (list.length < 2) return;
    const act = profiles.active;
    if (!confirm(`Hapus penyedia "${act.name}" beserta API key-nya dari panel ini?`)) return;
    const rest = list.filter((p) => p.id !== act.id);
    profiles.save(rest);
    try {
      localStorage.removeItem("asel.modelCaps." + act.id);
    } catch (e) {}
    profiles.setActive(rest[0].id);
    renderProfileSelect();
    $("modelList").innerHTML = "";
    updateVisionHint();
    updateModelBadge();
    loadModels();
  }

  function openSettings(msg) {
    $("settings").hidden = false;
    renderProfileSelect();
    $("approve").checked = settings.approve;
    $("temperature").value = settings.temperature;
    $("ctxBatas").value = store.get("ctx." + settings.model, "");
    $("settingsMsg").textContent = msg || "";
    updateVisionHint();
    if (!$("modelList").children.length) loadModels();
  }

  function saveSettings() {
    formToProfile();
    renderProfileSelect();
    store.set("approve", $("approve").checked ? "1" : "0");
    store.set("temperature", String($("temperature").value || "0.2"));
    if (settings.model) store.set("ctx." + settings.model, String($("ctxBatas").value || ""));
    updateModelBadge();
  }

  // ---------- kemampuan model (vision) ----------
  function modelCaps() {
    try {
      return JSON.parse(store.get("modelCaps." + profiles.active.id, "{}")) || {};
    } catch (e) {
      return {};
    }
  }

  // true = bisa membaca gambar, false = tidak, null = tidak diketahui
  function modelVision(id) {
    const c = modelCaps()[id];
    if (!c || c.vision === undefined || c.vision === null) return null;
    return !!c.vision;
  }

  async function fetchModels() {
    const res = await fetch("/api/models", { headers: authHeaders() });
    if (!res.ok) throw new Error(await readError(res));
    const j = await res.json();
    const caps = {};
    for (const m of j.data || []) {
      const c = m.capabilities || {};
      // Model yang tidak melayani /chat/completions (mis. hanya /messages) tidak bisa dipakai panel.
      const eps = Array.isArray(m.supported_endpoints) ? m.supported_endpoints : null;
      if (eps && !eps.includes("/chat/completions")) {
        m.capabilities = Object.assign({}, c, { tools: false });
      }
      const context = m.context_length || m.context_window || m.max_context_length || m.contextLength || c.context_length || c.context_window;
      caps[m.id] = { tools: m.capabilities ? m.capabilities.tools : c.tools, vision: c.vision, context: Number(context) || undefined };
    }
    store.set("modelCaps." + profiles.active.id, JSON.stringify(caps));
    return j.data || [];
  }

  function updateVisionHint() {
    const el = $("modelVision");
    if (!el) return;
    const v = modelVision($("model").value.trim());
    el.textContent =
      v === true ? "✓ Model ini bisa membaca gambar/screenshot." : v === false ? "Model ini tidak bisa membaca gambar." : "";
    el.className = "small " + (v === true ? "ok-text" : "muted");
  }

  async function loadModels() {
    // Pakai isian formulir saat ini (alamat/key yang baru diketik) untuk memuat model.
    if (!$("settings").hidden) formToProfile();
    $("modelStatus").textContent = "Memuat…";
    try {
      const all = await fetchModels();
      const list = all.filter((m) => !m.capabilities || m.capabilities.tools !== false);
      const dl = $("modelList");
      dl.innerHTML = "";
      let vis = 0;
      for (const m of list) {
        const o = document.createElement("option");
        o.value = m.id;
        if (m.capabilities && m.capabilities.vision) {
          o.label = "bisa membaca gambar";
          vis++;
        }
        dl.appendChild(o);
      }
      const visKnown = list.some((m) => m.capabilities && m.capabilities.vision !== undefined);
      $("modelStatus").textContent = visKnown
        ? `${list.length} model mendukung tools, ${vis} bisa membaca gambar`
        : `${list.length} model tersedia`;
      updateVisionHint();
      updateModelBadge();
      $("ctxBatas").value = store.get("ctx." + settings.model, "");
    } catch (e) {
      $("modelStatus").textContent = "Gagal: " + (e.message || e);
    }
  }

  async function testConnection() {
    saveSettings();
    const out = $("settingsMsg");
    if (!settings.model) {
      out.textContent = "Isi model dulu.";
      return;
    }
    out.textContent = "Menguji…";
    try {
      const res = await fetch("/api/chat/completions", {
        method: "POST",
        headers: authHeaders(),
        body: JSON.stringify({
          model: settings.model,
          messages: [{ role: "user", content: "Reply with the single word: OK" }],
          max_tokens: 20,
          stream: false,
        }),
      });
      if (!res.ok) throw new Error(`(${res.status}) ${await readError(res)}`);
      const j = await res.json();
      const reply = j.choices && j.choices[0] && j.choices[0].message && j.choices[0].message.content;
      out.textContent = "Berhasil terhubung. Jawaban model: " + String(reply || "(kosong)").slice(0, 80);
    } catch (e) {
      out.textContent = "Gagal: " + (e.message || e);
    }
  }

  function autoresize() {
    const t = $("input");
    t.style.height = "auto";
    t.style.height = Math.min(t.scrollHeight, 160) + "px";
  }

  // ---------- inisialisasi ----------
  function init() {
    Kalender.mulai();
    if (inExcel) DikonAgen.mulai({ sibuk: () => busy, jalankan: jalankanAgen });
    Fitur.mulai({
      diExcel: inExcel,
      sibuk: () => busy,
      jalankan: (kerja) => jalankanAgen(kerja),
      skills: () => Pengetahuan.daftarSkill(),
      isiPesan: (t) => {
        $("input").value = t;
        autoresize();
        $("input").focus();
      },
    });
    Pengetahuan.mulai({
      store,
      profiles,
      workbook: () => workbookName,
      sibuk: () => busy,
      isiPesan(t) {
        $("input").value = t;
        autoresize();
        $("input").focus();
      },
    });
    resetConversation();
    updateModelBadge();
    updateContextBar();

    $("btnSend").onclick = () => send($("input").value);
    $("ctxMeter").onclick = ringkasSekarang;
    $("effort").onchange = () => store.set("effort", $("effort").value);
    placeholderAwal = $("input").placeholder;
    $("btnStop").onclick = () => {
      kembalikanAntrian();
      if (controller) controller.abort();
    };
    $("btnNew").onclick = () => {
      antrian = [];
      gambarAntrian();
      if (busy && controller) controller.abort();
      resetConversation();
    };
    $("btnSettings").onclick = () => {
      $("history").hidden = $("knowledge").hidden = true;
      if ($("settings").hidden) openSettings();
      else $("settings").hidden = true;
    };
    $("btnHistory").onclick = () => {
      $("settings").hidden = $("knowledge").hidden = true;
      if ($("history").hidden) {
        renderHistory();
        $("history").hidden = false;
      } else $("history").hidden = true;
    };
    $("btnClearHistory").onclick = () => {
      if (!confirm("Hapus semua riwayat percakapan di komputer ini?")) return;
      loadIndex().forEach((x) => localStorage.removeItem("asel.conv." + x.id));
      saveIndex([]);
      renderHistory();
    };

    // lampiran: tombol, pilih file, seret & lepas, tempel file
    $("fileInput").accept = Attachments.accept;
    $("btnAttach").onclick = () => $("fileInput").click();
    $("fileInput").onchange = (e) => {
      addFiles([...e.target.files]);
      e.target.value = "";
    };
    document.addEventListener("dragover", (e) => e.preventDefault());
    document.addEventListener("drop", (e) => {
      e.preventDefault();
      if (e.dataTransfer && e.dataTransfer.files.length) addFiles([...e.dataTransfer.files]);
    });
    $("input").addEventListener("paste", (e) => {
      const files = e.clipboardData && [...e.clipboardData.files];
      if (files && files.length) {
        e.preventDefault();
        addFiles(files);
      }
    });
    $("btnSaveSettings").onclick = () => {
      saveSettings();
      $("settingsMsg").textContent = "Tersimpan.";
      setTimeout(() => ($("settings").hidden = true), 500);
    };
    $("btnLoadModels").onclick = loadModels;
    $("profile").addEventListener("change", (e) => switchProfile(e.target.value));
    $("btnAddProfile").onclick = addProfile;
    $("baseUrl").addEventListener("change", () => {
      const known = { "api.commandcode.ai": "Command Code", "openrouter.ai": "OpenRouter", "localhost:20128": "9Router (lokal)" };
      const name = $("profileName").value.trim();
      if (name && name !== "Penyedia baru") return;
      for (const [host, label] of Object.entries(known)) if ($("baseUrl").value.includes(host)) $("profileName").value = label;
    });
    $("btnDelProfile").onclick = deleteProfile;
    $("model").addEventListener("input", updateVisionHint);
    // Ambil kemampuan model (mis. vision) di latar belakang.
    fetchModels()
      .then(updateModelBadge)
      .catch(() => {});
    $("btnTest").onclick = testConnection;
    $("input").addEventListener("input", autoresize);
    $("input").addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.shiftKey && !e.isComposing) {
        e.preventDefault();
        if (!Pengetahuan.pilihDariMenu()) send($("input").value);
      }
    });
    document.querySelectorAll(".chip").forEach((c) => (c.onclick = () => send(c.textContent)));

    if (!settings.model || !settings.apiKey) openSettings("Isi API key penyedia dan pilih model untuk mulai.");
  }

  let started = false;
  function start(host) {
    if (started) return;
    started = true;
    inExcel = !!(window.Office && host === Office.HostType.Excel);
    if (inExcel) {
      try {
        const url = Office.context.document.url || "";
        workbookName = decodeURIComponent(url.split(/[\\/]/).pop() || "") || "Workbook belum disimpan";
      } catch (e) {
        workbookName = "";
      }
    }
    init();
    if (inExcel) {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => updateContextBar());
    }
  }

  if (window.Office && Office.onReady) {
    Office.onReady((info) => start(info && info.host));
  } else {
    // office.js tidak termuat (mis. tidak ada internet): jalankan tanpa alat Excel.
    start(null);
  }
})();
