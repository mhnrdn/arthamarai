// Backup skill dan memory: folder wajib dipilih sekali, pulihkan dari backup, export dan import skill.
/* global Lokal */
(function () {
  const $ = (id) => document.getElementById(id);
  const el = (tag, attr = {}, ...anak) => {
    const e = Object.assign(document.createElement(tag), attr);
    e.append(...anak);
    return e;
  };
  const tombol = (textContent, onclick, className = "secondary") => el("button", { textContent, onclick, className });
  let info = null;

  function jendela(judul, ...isi) {
    const lapisan = el("div", { className: "wajib cadangan-form" }, el("div", { className: "wajib-kotak" }, el("strong", { textContent: judul }), ...isi));
    document.body.append(lapisan);
    return lapisan;
  }

  function pilihFolder(wajib) {
    const alamat = el("input", { id: "cadFolder", value: info.folder || info.saran });
    const salah = el("p", { className: "small" });
    const jalankan = async (fn) => {
      salah.textContent = "";
      try {
        await fn();
      } catch (e) {
        salah.textContent = e.message;
      }
    };
    const aksi = [
      tombol("Pakai folder ini", () => jalankan(async () => {
        info = await Lokal.post("/cadangan", { folder: alamat.value });
        lapisan.remove();
        gambar();
        // Laptop baru yang menunjuk folder berisi backup: tawarkan pemulihan.
        const d = await Lokal.get("/cadangan/daftar");
        if (wajib && d.daftar.length && !info.terakhir) daftarBackup(d.daftar);
      }), "primary"),
      tombol("Pilih folder lain…", () => jalankan(async () => {
        salah.textContent = "Dialog folder dibuka. Bila tidak terlihat, lihat di taskbar.";
        const { folder } = await Lokal.post("/cadangan/pilih", {});
        if (folder) alamat.value = folder;
        salah.textContent = "";
      })),
    ];
    if (!wajib) aksi.push(tombol("Batal", () => lapisan.remove()));
    const lapisan = jendela(
      "Folder backup Dikon",
      el("p", { className: "small", textContent: "Skill pribadi dan memory disalin otomatis ke folder ini. Disarankan folder OneDrive. Siapa pun yang bisa membuka folder itu bisa membaca isinya. API key dan riwayat chat tidak ikut." }),
      el("label", {}, "Alamat folder", alamat),
      salah,
      ...aksi
    );
  }

  function daftarBackup(daftar) {
    const pilih = el("select", {}, ...daftar.map((d) => el("option", { value: d.file, textContent: `${new Date(d.waktu).toLocaleString("id-ID")} · ${d.komputer}` })));
    const lapisan = jendela(
      "Pulihkan dari backup",
      pilih,
      tombol("Lihat isi", async () => {
        lapisan.remove();
        lihatIsi(pilih.value);
      }, "primary"),
      tombol("Batal", () => lapisan.remove())
    );
  }

  async function lihatIsi(file) {
    let h;
    try {
      h = await Lokal.get("/cadangan/isi", { file });
    } catch (e) {
      return pesan(e.message);
    }
    const centang = (teks, aktif, id) => {
      const c = el("input", { type: "checkbox", checked: aktif, value: id || "" });
      return { c, baris: el("label", { className: "cad-pilih" }, c, " " + teks) };
    };
    const KET = { baru: "baru", sama: "sudah sama", beda: "berbeda: menimpa milik Anda" };
    const skills = h.skills.map((s) => ({ ...centang(`${s.id} (${KET[s.keadaan]})`, s.keadaan === "baru", s.id), teks: s.teks }));
    const memory = centang(`Memory: ${h.memory} catatan`, h.memory > 0);
    const aturan = centang(`Aturan tambahan: ${h.aturan}`, h.aturan > 0);
    const bahan = centang(`Bahan belajar: ${h.bahan}`, h.bahan > 0);
    const lapisan = jendela(
      "Isi backup",
      ...skills.flatMap((s) => [s.baris, el("details", { className: "small" }, el("summary", { textContent: "Lihat isi" }), el("pre", { textContent: s.teks }))]),
      memory.baris,
      aturan.baris,
      bahan.baris,
      el("p", { className: "small muted", textContent: "Memory dan aturan digabung dengan yang sudah ada." }),
      tombol("Pulihkan yang dicentang", async () => {
        lapisan.remove();
        try {
          const r = await Lokal.post("/cadangan/pulihkan", { file, skills: skills.filter((s) => s.c.checked).map((s) => s.c.value), memory: memory.c.checked, aturan: aturan.c.checked, bahan: bahan.c.checked });
          pesan(r.gagal.length ? "Sebagian gagal: " + r.gagal.join("; ") : "Sudah dipulihkan. Tutup lalu buka panel agar daftar skill diperbarui.");
        } catch (e) {
          pesan(e.message);
        }
      }, "primary"),
      tombol("Batal", () => lapisan.remove())
    );
  }

  function pesan(teks) {
    const lapisan = jendela("Backup Dikon", el("p", { className: "small", textContent: teks }), tombol("Tutup", () => lapisan.remove(), "primary"));
  }

  // File skill dari orang lain: isinya ditampilkan dulu, karena skill adalah perintah untuk AI.
  async function importSkill(file) {
    let s;
    try {
      if (file.size > 100000) throw new Error("File terlalu besar.");
      s = JSON.parse(await file.text());
      if (s.jenis !== "dikonskill" || typeof s.id !== "string" || typeof s.teks !== "string") throw new Error("Ini bukan file skill Dikon.");
    } catch (e) {
      return pesan("Tidak bisa dibuka: " + e.message);
    }
    const aturan = (Array.isArray(s.aturan) ? s.aturan : []).filter((x) => typeof x === "string").slice(0, 30);
    const ada = (await Lokal.get("/skills")).skills.find((x) => x.id === s.id);
    const lapisan = jendela(
      `Import skill /${s.id}`,
      el("p", { className: "small", textContent: "Skill adalah perintah yang akan diikuti AI. Pasang hanya dari orang yang Anda percaya." + (ada ? ` Skill ${ada.asal} bernama sama akan diganti.` : "") }),
      el("pre", { className: "small", textContent: s.teks + (aturan.length ? "\n\nAturan tambahan:\n- " + aturan.join("\n- ") : "") }),
      tombol("Pasang skill ini", async () => {
        lapisan.remove();
        try {
          await Lokal.post("/skill", { id: s.id, teks: s.teks });
          for (const teks of aturan) await Lokal.post("/aturan", { skill: s.id, teks });
          pesan("Skill terpasang. Tutup lalu buka panel agar muncul di daftar.");
        } catch (e) {
          pesan(e.message);
        }
      }, "primary"),
      tombol("Batal", () => lapisan.remove())
    );
  }

  async function gambar() {
    const isi = $("cadanganIsi");
    const status = el("p", { className: "small" + (info.galat ? "" : " muted") });
    status.textContent = info.galat
      ? `Backup GAGAL sejak ${new Date(info.galatSejak).toLocaleString("id-ID")}: ${info.galat}`
      : info.terakhir ? `Backup terakhir ${new Date(info.terakhir).toLocaleString("id-ID")}` : "Belum ada yang perlu dibackup.";
    const skills = (await Lokal.get("/skills")).skills;
    const mana = el("select", { id: "cadSkill" }, ...skills.map((s) => el("option", { value: s.id, textContent: s.nama })));
    const berkas = el("input", { type: "file", accept: ".dikonskill", hidden: true, id: "cadBerkas" });
    berkas.onchange = () => berkas.files[0] && importSkill(berkas.files[0]);
    const coba = (fn) => async () => {
      try {
        await fn();
      } catch (e) {
        pesan(e.message);
      }
    };
    isi.replaceChildren(
      el("p", { className: "small", textContent: info.folder || "Folder belum dipilih." }),
      status,
      tombol("Backup sekarang", coba(async () => { info = await Lokal.post("/cadangan/sekarang", {}); await gambar(); })),
      tombol("Ganti folder", () => pilihFolder(false)),
      tombol("Pulihkan dari backup", coba(async () => {
        const d = await Lokal.get("/cadangan/daftar");
        if (d.daftar.length) daftarBackup(d.daftar);
        else pesan("Belum ada file backup di folder itu.");
      })),
      el("label", { className: "small" }, "Bagikan skill", mana),
      tombol("Export skill", coba(async () => {
        const r = await Lokal.post("/cadangan/export", { id: mana.value });
        pesan("File dibuat: " + r.file + ". Kirim file itu ke teman.");
      })),
      tombol("Import skill", () => berkas.click()),
      berkas
    );
  }

  async function muat() {
    info = await Lokal.get("/cadangan");
    await gambar();
  }

  async function mulai() {
    try {
      info = await Lokal.get("/cadangan");
      if (!("folder" in info)) return;
    } catch (e) {
      return; // server lama atau tidak menjawab: Dikon tetap jalan
    }
    $("fiturCadangan").hidden = false;
    $("btnFitur").addEventListener("click", () => !$("fitur").hidden && muat().catch(() => {}));
    if (!info.folder) return pilihFolder(true);
    if (info.galat) pesan(`Backup gagal: ${info.galat}. Buka Fitur untuk mengganti folder.`);
    await gambar().catch(() => {});
  }

  mulai();
})();
