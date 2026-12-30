// Cleaning File: analisa workbook, user mencentang yang dibersihkan, hasilnya disimpan sebagai salinan.
/* global Lokal, Office */
(function () {
  const $ = (id) => document.getElementById(id);
  const el = (tag, attr = {}, ...anak) => {
    const e = Object.assign(document.createElement(tag), attr);
    e.append(...anak);
    return e;
  };
  const tombol = (textContent, onclick, className = "secondary") => el("button", { textContent, onclick, className });
  const ukuran = (n) => (n >= 1048576 ? (n / 1048576).toFixed(1) + " MB" : Math.ceil(n / 1024) + " KB");

  function buku() {
    const url = (window.Office && Office.context?.document?.url) || "";
    let nama = url.split(/[\\/]/).pop() || "";
    if (/^https?:/i.test(url)) nama = decodeURIComponent(nama.split("?")[0]);
    return { path: url, workbook: nama };
  }

  function jendela(judul, ...isi) {
    const lapisan = el("div", { className: "wajib cadangan-form bersih" }, el("div", { className: "wajib-kotak" }, el("strong", { textContent: judul }), ...isi));
    document.body.append(lapisan);
    return lapisan;
  }

  async function kerjakan(pesan, data) {
    const tunggu = jendela("Cleaning File", el("p", { className: "small", textContent: pesan + " File besar bisa beberapa menit. Jangan mengetik di Excel dulu." }));
    try {
      return await Lokal.post("/bersih", { ...buku(), ...data });
    } catch (e) {
      const l = jendela("Cleaning File", el("p", { className: "small", textContent: e.message }), tombol("Tutup", () => l.remove(), "primary"));
      return null;
    } finally {
      tunggu.remove();
    }
  }

  const centang = (teks, aktif) => {
    const c = el("input", { type: "checkbox", checked: aktif });
    return { c, baris: el("label", { className: "cad-pilih small" }, c, " " + teks) };
  };
  const rinci = (judul, baris) => el("details", { className: "small" }, el("summary", { textContent: judul }), el("pre", { textContent: baris.join("\n") }));

  const STATUS = { ada: "file ada", hilang: "file TIDAK ditemukan", "tidak-pasti": "tidak bisa dicek" };

  function laporan(h) {
    const isi = [el("p", { className: "small", textContent: `${h.file}: ${ukuran(h.ukuran)}. File asli tidak diubah; hasil disimpan sebagai salinan.` })];
    const pilih = {};
    const tambah = (kunci, teks, aktif) => {
      pilih[kunci] = centang(teks, aktif);
      isi.push(pilih[kunci].baris);
    };

    const dpi = el("select", { id: "bersihDpi" }, ...[[150, "150 dpi (cetak, disarankan)"], [96, "96 dpi (layar)"], [90, "90 dpi"], [220, "220 dpi"], [0, "Jangan kecilkan gambar"]].map(([v, t]) => el("option", { value: v, textContent: t })));
    if (h.bisaGambar && h.gambar.jumlah) {
      isi.push(el("label", { className: "small" }, `Gambar: ${h.gambar.jumlah} (${ukuran(h.gambar.ukuran)}), ${h.gambar.besar} terlalu besar`, dpi), el("p", { className: "small muted", textContent: "Gambar yang dikecilkan akan pecah bila nanti diperbesar lagi." }));
    }

    const link = h.link.map((l) => ({ ...centang(`${STATUS[l.status]} · ${l.sel} sel · ${l.sumber}`, l.status === "hilang"), sumber: l.sumber }));
    if (link.length) isi.push(el("strong", { className: "small", textContent: "Putuskan link (rumus jadi angka terakhir):" }), ...link.map((l) => l.baris));

    const rusak = h.nama.filter((n) => !n.dipakai);
    const dipakai = h.nama.filter((n) => n.dipakai);
    if (rusak.length) {
      tambah("nama", `Hapus ${rusak.length} nama rusak di Name Manager`, true);
      isi.push(rinci("Lihat daftar", rusak.map((n) => `${n.nama} → ${n.acuan}`)));
    }
    if (dipakai.length) isi.push(rinci(`${dipakai.length} nama rusak masih dipakai rumus (tidak dihapus)`, dipakai.map((n) => `${n.nama} → ${n.acuan}`)));

    if (h.style) tambah("style", `Hapus ${h.style} Cell Style yang tidak dipakai`, true);
    if (!h.bisaStyle) isi.push(el("p", { className: "small muted", textContent: "Cell Style hanya bisa diperiksa pada .xlsx dan .xlsm." }));
    if (h.area.length) {
      tambah("area", `Buang format di area kosong (${h.area.length} sheet)`, true);
      isi.push(rinci("Lihat sheet", h.area.map((a) => `${a.sheet}: isi sampai baris ${a.isi}, terpakai sampai ${a.dipakai}`)));
    }
    if (h.cfDobel) tambah("cf", `Hapus ${h.cfDobel} Conditional Formatting dobel`, true);
    if (h.objekNol) tambah("objekNol", `Hapus ${h.objekNol} objek berukuran nol (tak terlihat)`, true);
    if (h.objekSembunyi) tambah("objekSembunyi", `Hapus ${h.objekSembunyi} objek tersembunyi (cek dulu, bisa dipakai macro)`, false);
    if (h.koneksi.length) tambah("koneksi", `Hapus ${h.koneksi.length} koneksi data`, false);
    if (h.pivot) tambah("pivot", `Jangan simpan cache pivot (${h.pivot} pivot; perlu Refresh)`, false);
    if (h.ext !== ".xlsb") tambah("xlsb", "Simpan sebagai .xlsb (biasanya jauh lebih kecil)", false);
    if (h.sheetTersembunyi.length) isi.push(rinci(`${h.sheetTersembunyi.length} sheet tersembunyi (tidak dihapus)`, h.sheetTersembunyi));
    if (h.sheetTerkunci.length) isi.push(rinci(`${h.sheetTerkunci.length} sheet terproteksi (dilewati)`, h.sheetTerkunci));

    const lapisan = jendela(
      "Hasil analisa",
      ...isi,
      tombol("Bersihkan ke salinan", async () => {
        const pilihan = { dpi: h.bisaGambar && h.gambar.jumlah ? Number(dpi.value) : 0, links: link.filter((l) => l.c.checked).map((l) => l.sumber) };
        for (const [k, v] of Object.entries(pilih)) pilihan[k] = v.c.checked;
        lapisan.remove();
        const r = await kerjakan("Membersihkan salinan…", { mode: "bersihkan", pilihan });
        if (r) selesai(r);
      }, "primary"),
      tombol("Batal", () => lapisan.remove())
    );
  }

  function selesai(r) {
    const n = r.jumlah;
    const rincian = [["gambar", n.gambar], ["link", n.link], ["nama", n.nama], ["cell style", n.style], ["area sheet", n.area], ["conditional formatting", n.cf], ["objek", n.objek], ["koneksi", n.koneksi], ["pivot", n.pivot]]
      .filter(([, v]) => v)
      .map(([k, v]) => `${k}: ${v}`)
      .join(", ");
    const catatan = [].concat(r.catatan || []);
    const lapisan = jendela(
      "Selesai",
      el("p", { className: "small", textContent: `Ukuran ${ukuran(r.sebelum)} → ${ukuran(r.sesudah)}. ${rincian || "Tidak ada yang diubah."}` }),
      el("p", { className: "small", textContent: "Salinan: " + r.file }),
      ...(catatan.length ? [rinci(`${catatan.length} catatan`, catatan)] : []),
      el("p", { className: "small muted", textContent: "Buka salinannya dan periksa dulu sebelum mengganti file asli." }),
      tombol("Tutup", () => lapisan.remove(), "primary")
    );
  }

  function mulai() {
    const b = $("btnBersih");
    if (!b) return;
    b.onclick = async () => {
      $("fitur").hidden = true;
      const h = await kerjakan("Menganalisa workbook…", { mode: "analisa" });
      if (h) laporan(h);
    };
  }

  mulai();
})();
