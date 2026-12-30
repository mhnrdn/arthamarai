// Pengguna aktif: minta nama sekali (wajib), lapor saat panel dibuka, dan tampilkan daftarnya di halaman Fitur.
/* global Lokal */
(function () {
  const $ = (id) => document.getElementById(id);
  const el = (tag, attr = {}, ...anak) => {
    const e = Object.assign(document.createElement(tag), attr);
    e.append(...anak);
    return e;
  };
  let info = { siap: false };
  const INFO = "Yang dikirim sekali setiap Dikon dibuka: nama Anda, ID acak, dan versi Dikon. Nama Anda terlihat oleh semua anggota tim yang punya kode. Email dan isi Excel tidak dikirim.";

  function formulir(wajib) {
    const nama = el("input", { id: "aktifNama", value: info.nama || info.saran || "", maxLength: 60 });
    const kode = el("input", { id: "aktifKode", type: "password", placeholder: info.adaKode ? "(tersimpan)" : "minta ke admin; bisa diisi nanti" });
    const salah = el("p", { className: "small" });
    const simpan = el("button", { className: "primary", textContent: "Simpan" });
    const kotak = el("div", { className: "wajib-kotak" }, el("strong", { textContent: "Nama pengguna Dikon" }), el("p", { className: "small", textContent: INFO }), el("label", {}, "Nama", nama), el("label", {}, "Kode tim", kode), salah, simpan);
    const lapisan = el("div", { className: "wajib aktif-form" }, kotak);
    if (!wajib) kotak.append(el("button", { className: "secondary", textContent: "Batal", onclick: () => lapisan.remove() }));
    simpan.onclick = async () => {
      try {
        Object.assign(info, await Lokal.post("/aktif", { nama: nama.value, kode: kode.value }));
        lapisan.remove();
        muat();
      } catch (e) {
        salah.textContent = e.message;
      }
    };
    document.body.append(lapisan);
  }

  const lalu = (t) => {
    const jam = Math.floor((Date.now() - t) / 3600000);
    return jam < 1 ? "baru saja" : jam < 24 ? `${jam} jam lalu` : `${Math.floor(jam / 24)} hari lalu`;
  };

  async function muat() {
    const isi = $("aktifIsi");
    const ubah = el("button", { className: "secondary", textContent: info.adaKode ? "Ubah nama / kode" : "Isi kode tim", onclick: () => formulir(false) });
    if (!info.nama || !info.adaKode) return isi.replaceChildren(el("p", { className: "small muted", textContent: "Isi kode tim untuk melihat pengguna aktif." }), ubah);
    try {
      const h = await Lokal.post("/aktif/lapor", {});
      isi.replaceChildren(
        el("p", { textContent: `24 jam: ${h.sehari} · 7 hari: ${h.tujuhHari} · 30 hari: ${h.tigaPuluhHari}` }),
        el("ul", { className: "aktif-daftar small" }, ...h.daftar.map((u) => el("li", { textContent: `${u.nama} · v${u.versi} · ${lalu(u.terakhir)}` }))),
        ubah
      );
    } catch (e) {
      isi.replaceChildren(el("p", { className: "small muted", textContent: e.message }), ubah);
    }
  }

  async function mulai() {
    try {
      info = await Lokal.get("/aktif");
    } catch (e) {
      return; // server lama atau tidak menjawab: Dikon tetap jalan
    }
    if (!info.siap) return;
    $("fiturAktif").hidden = false;
    $("btnFitur").addEventListener("click", () => !$("fitur").hidden && muat());
    if (!info.nama) formulir(true);
    else muat();
  }

  mulai();
})();
