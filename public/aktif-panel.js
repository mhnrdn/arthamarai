// Pengguna aktif: lapor otomatis saat panel dibuka, dan tampilkan daftarnya di halaman Fitur. User tidak mengisi apa pun.
/* global Lokal */
(function () {
  const $ = (id) => document.getElementById(id);
  const el = (tag, attr = {}, ...anak) => {
    const e = Object.assign(document.createElement(tag), attr);
    e.append(...anak);
    return e;
  };
  const INFO = "Dikon mengirim nama akun Office Anda, ID acak, dan versi Dikon setiap dibuka. Nama Anda terlihat oleh semua pengguna Dikon, dan bisa dibaca siapa saja di internet yang tahu alamat daftarnya. Email dan isi Excel tidak dikirim.";

  const lalu = (t) => {
    const jam = Math.floor((Date.now() - t) / 3600000);
    return jam < 1 ? "baru saja" : jam < 24 ? `${jam} jam lalu` : `${Math.floor(jam / 24)} hari lalu`;
  };

  // Angka di samping nama Dikon: pengguna aktif 24 jam terakhir. Klik membuka rinciannya.
  function badge(n) {
    const b = $("aktifBadge");
    b.textContent = n;
    b.title = `${n} pengguna aktif dalam 24 jam. Klik untuk daftarnya.`;
    b.setAttribute("aria-label", b.title);
    b.hidden = false;
  }

  function buka() {
    if ($("fitur").hidden) $("btnFitur").click();
    $("fiturAktif").scrollIntoView({ block: "nearest" });
  }

  async function muat() {
    const isi = $("aktifIsi");
    const info = el("p", { className: "small muted", textContent: INFO });
    try {
      const h = await Lokal.post("/aktif/lapor", {});
      badge(h.sehari);
      isi.replaceChildren(
        el("p", { textContent: `24 jam: ${h.sehari} · 7 hari: ${h.tujuhHari} · 30 hari: ${h.tigaPuluhHari}` }),
        el("ul", { className: "aktif-daftar small" }, ...h.daftar.map((u) => el("li", { textContent: `${u.nama} · v${u.versi} · ${lalu(u.terakhir)}` }))),
        info
      );
    } catch (e) {
      $("aktifBadge").hidden = true;
      isi.replaceChildren(el("p", { className: "small muted", textContent: e.message }), info);
    }
  }

  // Pemberitahuan sekali saja, tanpa isian.
  function beriTahu() {
    if (localStorage.getItem("asel.aktifDiberitahu")) return;
    const tutup = el("button", { className: "secondary", textContent: "Mengerti" });
    const pita = el("div", { className: "aktif-pita small" }, el("span", { textContent: INFO }), tutup);
    tutup.onclick = () => {
      localStorage.setItem("asel.aktifDiberitahu", "1");
      pita.remove();
    };
    document.body.prepend(pita);
  }

  async function mulai() {
    try {
      if (!(await Lokal.get("/aktif")).siap) return;
    } catch (e) {
      return; // server lama atau tidak menjawab: Dikon tetap jalan
    }
    beriTahu();
    $("fiturAktif").hidden = false;
    $("btnFitur").addEventListener("click", () => !$("fitur").hidden && muat());
    $("aktifBadge").onclick = buka;
    muat();
    setInterval(muat, 10 * 60 * 1000);
  }

  mulai();
})();
