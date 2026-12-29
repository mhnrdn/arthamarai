// Sisi panel untuk AI Agent (MCP): mengambil pekerjaan dari server, menjalankannya seperti perintah dari chat.
/* global ExcelTools, Lokal, Office */
(function () {
  const $ = (id) => document.getElementById(id);
  const TIDAK_DIBUKA = new Set(["read_attachment", "import_attachment", "remember"]);
  const BERISIKO = new Set(["clear_range", "remove_duplicates", "find_replace", "protect_sheet", "merge_cells", "make_price_list"]);
  const tidur = (ms) => new Promise((ok) => setTimeout(ok, ms));
  const aktif = () => localStorage.getItem("asel.agen") === "1";
  let app = null;
  let berjalan = false;

  // Persetujuan tambahan untuk permintaan dari agent: apa pun yang menghapus atau menimpa luas.
  const berisiko = (nama, args) => BERISIKO.has(nama) || /delete|remove|clear|hapus/i.test(String(args?.action || args?.operation || ""));

  const daftarAlat = () =>
    ExcelTools.definitions
      .map((d) => d.function)
      .filter((f) => !TIDAK_DIBUKA.has(f.name))
      .map((f) => ({ name: f.name, description: f.description, inputSchema: f.parameters || { type: "object", properties: {} } }));

  function idPanel() {
    let id = sessionStorage.getItem("asel.panel");
    if (!id) sessionStorage.setItem("asel.panel", (id = Date.now().toString(36) + Math.random().toString(36).slice(2, 8)));
    return id;
  }

  const status = (t) => ($("agenStatus").textContent = t);

  async function ulang() {
    if (berjalan || !app) return;
    berjalan = true;
    let kirimAlat = true;
    while (aktif()) {
      // Jangan mengambil pekerjaan saat chat sedang bekerja atau panel terkunci update.
      if (app.sibuk() || document.querySelector(".wajib")) {
        await tidur(1000);
        continue;
      }
      try {
        const workbook = (window.Office && Office.context?.document?.url?.split(/[\\/]/).pop()) || "";
        const r = await Lokal.post("/agen/ambil", { panel: idPanel(), workbook, alat: kirimAlat ? daftarAlat() : undefined });
        if (r.lain !== undefined) {
          status(`AI Agent sedang dipakai panel lain (${r.lain || "tanpa nama"}).`);
          await tidur(5000);
          continue;
        }
        kirimAlat = false;
        status("Siap menerima perintah AI Agent.");
        const k = r.kerja;
        if (!k) continue;
        let h;
        if (!aktif()) h = { isi: "Pemilik mematikan akses AI Agent.", gagal: true };
        else if (!daftarAlat().some((a) => a.name === k.nama)) h = { isi: "Alat tidak dikenal: " + k.nama, gagal: true };
        else h = await app.jalankan(k, berisiko(k.nama, k.args));
        await Lokal.post("/agen/hasil", { id: k.id, ...h });
      } catch (e) {
        status("Tidak tersambung: " + e.message);
        kirimAlat = true;
        await tidur(5000);
      }
    }
    berjalan = false;
    status("");
    Lokal.post("/agen/lepas", { panel: idPanel() }).catch(() => {});
  }

  // Potongan konfigurasi siap tempel untuk tiap agent.
  function konfigurasi({ node, skrip }) {
    const j = (x) => JSON.stringify(x);
    const q = (x) => "'" + x.replace(/'/g, "''") + "'";
    return [
      `# Claude Code (PowerShell)\nclaude mcp add --scope user dikon -- "${node}" "${skrip}"`,
      `# Command Code\ncmd mcp add --scope user dikon -- "${node}" "${skrip}"`,
      `# Codex: ~/.codex/config.toml\n[mcp_servers.dikon]\ncommand = ${j(node)}\nargs = [${j(skrip)}]\ntool_timeout_sec = 300`,
      `# OpenCode: opencode.json\n${JSON.stringify({ mcp: { dikon: { type: "local", command: [node, skrip], enabled: true, timeout: 300000 } } }, null, 2)}`,
      `# Antigravity: mcp_config.json\n${JSON.stringify({ mcpServers: { dikon: { command: node, args: [skrip] } } }, null, 2)}`,
      `# Hermes: ~/.hermes/config.yaml\nmcp_servers:\n  dikon:\n    command: ${q(node)}\n    args: [${q(skrip)}]\n    timeout: 300`,
    ].join("\n\n");
  }

  function mulai(a) {
    app = a;
    const kotak = $("agenAktif");
    kotak.checked = aktif();
    kotak.onchange = () => {
      localStorage.setItem("asel.agen", kotak.checked ? "1" : "0");
      if (kotak.checked) ulang();
      else {
        status("");
        Lokal.post("/agen/lepas", { panel: idPanel() }).catch(() => {});
      }
    };
    Lokal.get("/agen/config").then((c) => ($("agenConfig").textContent = konfigurasi(c))).catch(() => {});
    ulang();
  }

  window.DikonAgen = { mulai, berisiko, daftarAlat, konfigurasi };
})();
