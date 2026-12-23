// Tab Agenda: kalender kegiatan harian dan laporan bulanan. Datanya dari /local/agenda (lihat agenda.js).
/* global Lokal, Pengetahuan, Office */
(function () {
  const $ = (id) => document.getElementById(id);
  const { el, pita } = Pengetahuan;
  const HARI = ["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"];
  const dua = (n) => String(n).padStart(2, "0");
  const teksTgl = (d) => `${d.getFullYear()}-${dua(d.getMonth() + 1)}-${dua(d.getDate())}`;
  const dariTeks = (t) => new Date(...t.split("-").map((n, i) => (i === 1 ? n - 1 : +n)));
  const indah = (t, opsi) => dariTeks(t).toLocaleDateString("id-ID", opsi || { weekday: "long", day: "numeric", month: "long" });

  const PENJELASAN = "Dikon melihat file Excel yang sedang aktif setiap menit, juga saat panel ini tertutup. Yang disimpan: nama dan lokasi file, nama sheet, jam, dan jenis perubahan. Isi sel dan harga tidak disimpan. Catatan hanya ada di laptop ini dan tidak dikirim ke siapa pun.";

  // Pencatatan menyala tanpa diminta, jadi pemilik laptop diberi tahu sampai pemberitahuannya ditutup.
  async function beritahu() {
    const KUNCI = "asel.agendaDiberitahu";
    if (localStorage.getItem(KUNCI)) return;
    const d = await Lokal.get("/agenda");
    if (!d.atur.aktif) return;
    const tutup = () => {
      localStorage.setItem(KUNCI, "1");
      p.remove();
    };
    const p = pita(
      "Dikon mencatat file Excel yang Anda kerjakan untuk Agenda & Laporan. Catatannya hanya ada di laptop ini.",
      tombol("Lihat", () => { tutup(); if ($("agenda").hidden) $("btnAgenda").click(); }, true),
      tombol("Matikan", async () => {
        await Lokal.post("/agenda/atur", { aktif: false });
        tutup();
        if (!$("agenda").hidden) await buka();
      })
    );
    p.querySelector(".tutup").onclick = tutup;
  }

  let data = null; // { bulan, atur, status, entri }
  let pilih = teksTgl(new Date()); // tanggal terpilih, atau "" = sebulan penuh
  let ubahId = ""; // agenda yang sedang diubah, atau "baru"

  const pesan = (t) => ($("agendaMsg").textContent = t || "");
  function tombol(teks, fn, utama) {
    return el("button", {
      class: utama ? "small-btn" : "secondary small-btn",
      onclick: async (e) => {
        const b = e.currentTarget;
        b.disabled = true;
        pesan("");
        try {
          await fn(b);
        } catch (err) {
          pesan(err.message || String(err));
        } finally {
          b.disabled = false;
        }
      },
    }, teks);
  }
  const kirim = async (path, body) => {
    data = await Lokal.post("/agenda/" + path, body);
    render();
  };
  async function muat(bulan) {
    data = await Lokal.get("/agenda", { bulan });
    render();
  }

  async function pindahBulan(n) {
    const [y, m] = data.bulan.split("-").map(Number);
    const d = new Date(y, m - 1 + n, 1);
    const kini = new Date();
    pilih = d.getFullYear() === kini.getFullYear() && d.getMonth() === kini.getMonth() ? teksTgl(kini) : "";
    ubahId = "";
    await muat(teksTgl(d).slice(0, 7));
  }

  function kalender() {
    const [y, m] = data.bulan.split("-").map(Number);
    const geser = (new Date(y, m - 1, 1).getDay() + 6) % 7; // minggu mulai Senin
    const jumlah = new Date(y, m, 0).getDate();
    const hariIni = teksTgl(new Date());
    const sel = HARI.map((h) => el("span", { class: "kal-hari" }, h));
    for (let i = 0; i < geser; i++) sel.push(el("span", {}));
    for (let d = 1; d <= jumlah; d++) {
      const t = `${data.bulan}-${dua(d)}`;
      const isi = data.entri.filter((e) => e.tgl === t);
      const lapor = isi.filter((e) => e.lapor).length;
      const kelas = ["kal-tgl", t === hariIni ? "kini" : "", t === pilih ? "pilih" : "", (geser + d - 1) % 7 > 4 ? "libur" : ""].filter(Boolean).join(" ");
      sel.push(el("button", {
        class: kelas,
        "aria-label": `${indah(t)}, ${isi.length} agenda`,
        "aria-pressed": t === pilih ? "true" : "false",
        onclick: () => {
          pilih = t;
          ubahId = "";
          render();
        },
      }, String(d), el("span", { class: isi.length ? (lapor ? "kal-n" : "kal-n redup") : "kal-n kosong" }, isi.length ? String(isi.length) : "")));
    }
    return el("div", { class: "kal" }, ...sel);
  }

  function formulir(e) {
    const proyek = el("input", { placeholder: "mis. BANK MEDAN", "aria-label": "Proyek", list: "daftarProyek" });
    const aktivitas = el("input", { placeholder: "mis. Rapat koordinasi desain", "aria-label": "Aktivitas" });
    const semua = el("input", { type: "checkbox" });
    if (e) {
      proyek.value = e.proyek;
      aktivitas.value = e.aktivitas;
      semua.checked = !e.manual;
    }
    const simpan = async () => {
      if (!e) await Lokal.post("/agenda/tambah", { tgl: pilih, proyek: proyek.value, aktivitas: aktivitas.value });
      else {
        const b = { tgl: e.tgl, id: e.id };
        if (aktivitas.value.trim() !== e.aktivitas) b.aktivitas = aktivitas.value;
        if (proyek.value.trim() !== e.proyek) Object.assign(b, { proyek: proyek.value, semua: semua.checked });
        await Lokal.post("/agenda/ubah", b);
      }
      ubahId = "";
      await muat(data.bulan);
    };
    return el("div", { class: "k-kartu" },
      el("label", {}, "Proyek", proyek),
      el("datalist", { id: "daftarProyek" }, ...[...new Set(data.entri.map((x) => x.proyek))].map((p) => el("option", { value: p }))),
      e && !e.manual ? el("label", { class: "check" }, semua, "Pakai nama proyek ini untuk semua file di folder yang sama") : null,
      el("label", {}, "Aktivitas", aktivitas),
      el("div", { class: "row" }, tombol("Simpan", simpan, true), tombol("Batal", () => { ubahId = ""; render(); })));
  }

  function baris(e) {
    if (ubahId === e.id) return el("li", {}, formulir(e));
    const cek = el("input", { type: "checkbox", "aria-label": "Laporkan: " + e.teks });
    cek.checked = e.lapor;
    cek.onchange = () => kirim("ubah", { tgl: e.tgl, id: e.id, lapor: cek.checked }).catch((x) => pesan(x.message));
    const ket = e.manual ? "Ditambahkan sendiri" : `${e.mulai}-${e.selesai} · ±${e.menit} menit · ${e.file}`;
    let yakin = false;
    return el("li", { class: e.lapor ? "" : "redup" },
      el("label", { class: "check k-teks" }, cek, el("span", {}, e.teks, el("br"), el("span", { class: "small muted", title: e.folder }, ket),
        e.dikenali === false ? el("span", { class: "small kal-tanya" }, " · Proyek belum dikenali") : null)),
      el("span", { class: "k-aksi" },
        tombol("Ubah", () => { ubahId = e.id; render(); }),
        tombol("Hapus", async (b) => {
          if (yakin) return kirim("hapus", { tgl: e.tgl, id: e.id });
          yakin = true;
          b.textContent = "Yakin?";
          setTimeout(() => { yakin = false; b.textContent = "Hapus"; }, 3000);
        })));
  }

  function daftar() {
    const isi = pilih ? data.entri.filter((e) => e.tgl === pilih) : data.entri;
    const grup = [...new Set(isi.map((e) => e.tgl))];
    const kosong = el("p", { class: "small muted" }, "Belum ada agenda.");
    return [
      el("div", { class: "row space" }, el("h3", {}, pilih ? indah(pilih) : "Semua agenda bulan ini"),
        el("span", { class: "row" }, pilih ? tombol("+ Tambah", () => { ubahId = "baru"; render(); }) : null, pilih ? tombol("Lihat sebulan", () => { pilih = ""; ubahId = ""; render(); }) : null)),
      ubahId === "baru" && pilih ? formulir(null) : null,
      ...(isi.length ? grup.flatMap((t) => [pilih ? null : el("h4", {}, indah(t)), el("ul", { class: "k-daftar" }, ...isi.filter((e) => e.tgl === t).map(baris))]) : [kosong]),
    ];
  }

  function bagianLaporan() {
    const [y, m] = data.bulan.split("-").map(Number);
    const dari = el("input", { type: "date", "aria-label": "Dari tanggal" });
    const sampai = el("input", { type: "date", "aria-label": "Sampai tanggal" });
    dari.value = `${data.bulan}-01`;
    sampai.value = teksTgl(new Date(y, m, 0));
    const durasi = el("input", { type: "checkbox" });
    const nama = el("input", { placeholder: "Nama Anda" });
    const jabatan = el("input", { placeholder: "mis. Quantity Surveyor" });
    nama.value = data.atur.nama;
    jabatan.value = data.atur.jabatan;
    const hasil = el("div", {});
    const buat = async () => {
      if (nama.value.trim() !== data.atur.nama || jabatan.value.trim() !== data.atur.jabatan) {
        data.atur = (await Lokal.post("/agenda/atur", { nama: nama.value, jabatan: jabatan.value })).atur;
      }
      const r = await Lokal.post("/agenda/laporan", { dari: dari.value, sampai: sampai.value, durasi: durasi.checked });
      hasil.replaceChildren(el("p", { class: "small" }, `${r.jumlah} agenda tersimpan di ${r.file}`), tombol("Buka file", () => Lokal.post("/agenda/buka"), true));
    };
    return el("details", { open: !pilih }, el("summary", {}, `Buat laporan (${data.entri.filter((e) => e.lapor).length} agenda dicentang bulan ini)`),
      el("p", { class: "small muted" }, "Hanya agenda yang dicentang yang masuk laporan. Periksa dulu daftarnya, karena aktivitas adalah tebakan Dikon."),
      el("div", { class: "row" }, dari, "s.d.", sampai),
      el("label", {}, "Nama", nama),
      el("label", {}, "Jabatan", jabatan),
      el("label", { class: "check" }, durasi, "Tampilkan perkiraan jam (waktu Excel aktif, bukan jam kerja sebenarnya)"),
      el("div", { class: "row" }, tombol("Buat laporan Excel", buat, true)),
      hasil);
  }

  function bagianPencatat() {
    const a = data.atur;
    const s = data.status;
    if (!a.aktif) {
      return el("div", { class: "k-kartu" },
        el("strong", {}, "Pencatatan otomatis mati"),
        el("p", { class: "small" }, "Anda mematikannya di laptop ini. " + PENJELASAN),
        el("div", { class: "row" }, tombol("Nyalakan pencatatan", () => kirim("atur", { aktif: true }), true)));
    }
    const abaikan = el("textarea", { rows: 2, placeholder: "mis. pribadi, gaji (pisahkan dengan koma)" });
    abaikan.value = a.abaikan;
    const ket = s.masalah ? s.masalah : s.terakhir ? `Mencatat: ${s.terakhir} (${s.waktu})` : "Pencatatan menyala. Menunggu file Excel yang terbuka.";
    return el("details", {}, el("summary", {}, "Pencatatan otomatis: menyala"),
      el("p", { class: "small muted" }, ket),
      el("p", { class: "small muted" }, PENJELASAN),
      el("label", {}, "Jangan catat file atau folder yang mengandung kata", abaikan),
      el("div", { class: "row" }, tombol("Simpan", async () => { await kirim("atur", { abaikan: abaikan.value }); pesan("Tersimpan."); }, true), tombol("Matikan pencatatan", () => kirim("atur", { aktif: false }))));
  }

  function render() {
    const judul = new Date(...data.bulan.split("-").map((n, i) => (i ? n - 1 : +n)), 1).toLocaleDateString("id-ID", { month: "long", year: "numeric" });
    const pencatat = bagianPencatat();
    $("agendaBody").replaceChildren(...[
      data.atur.aktif ? null : pencatat,
      el("div", { class: "row space kal-kepala" }, tombol("‹", () => pindahBulan(-1)), el("h3", {}, judul), tombol("›", () => pindahBulan(1))),
      kalender(),
      ...daftar(),
      bagianLaporan(),
      data.atur.aktif ? pencatat : null,
    ].filter(Boolean));
  }

  async function buka() {
    $("agenda").hidden = false;
    pesan("");
    try {
      await muat(data ? data.bulan : undefined);
    } catch (e) {
      pesan(e.message);
    }
  }

  window.Kalender = {
    mulai() {
      $("btnAgenda").onclick = () => {
        $("settings").hidden = $("history").hidden = $("knowledge").hidden = true;
        if ($("agenda").hidden) buka();
        else $("agenda").hidden = true;
      };
      for (const id of ["btnSettings", "btnHistory", "btnKnowledge"]) $(id).addEventListener("click", () => ($("agenda").hidden = true));
      beritahu().catch((e) => console.warn(e));
    },
    // Beri tahu agenda alat QS mana yang dipakai, supaya aktivitasnya tidak perlu ditebak.
    alat(nama) {
      if (!["check_boq", "write_ahsp_analysis"].includes(nama)) return;
      const lokasi = window.Office && Office.context && Office.context.document && Office.context.document.url;
      if (lokasi) Lokal.post("/agenda/alat", { path: lokasi, alat: nama }).catch(() => {});
    },
  };
})();
