// Halaman Fitur: alat yang dijalankan dengan tombol, dan daftar skill.
/* global Dhs */
(function () {
  const $ = (id) => document.getElementById(id);
  const LAIN = ["settings", "history", "knowledge", "agenda"];

  function mulai(app) {
    const hal = $("fitur");
    const tutup = () => (hal.hidden = true);
    for (const id of ["btnSettings", "btnHistory", "btnKnowledge", "btnAgenda"]) $(id).addEventListener("click", tutup);
    const pakai = (teks) => {
      tutup();
      app.isiPesan(teks);
    };
    const tombol = (teks, aksi) => {
      const b = document.createElement("button");
      b.className = "secondary";
      b.textContent = teks;
      b.onclick = aksi;
      return b;
    };
    const gambarSkill = () =>
      $("fiturSkill").replaceChildren(
        ...app.skills().map((s) => {
          const b = tombol(s.nama, () => pakai(`/${s.id} `));
          b.title = s.deskripsi || "";
          return b;
        })
      );

    $("btnFitur").onclick = () => {
      for (const id of LAIN) if ($(id)) $(id).hidden = true;
      hal.hidden = !hal.hidden;
      if (!hal.hidden) gambarSkill();
    };
    $("btnBanding").onclick = () => pakai("Bandingkan BQ di sheet ... dengan sheet ...");
    if (!app.diExcel) return;
    Dhs.mulai(app);
    // Kartu Daftar Harga muncul di chat, jadi halaman ini ditutup dulu.
    $("btnDhs").addEventListener("click", tutup);
    $("btnPdf").hidden = false;
    $("btnPdf").onclick = () => {
      if (app.sibuk()) return;
      tutup();
      app.jalankan({ nama: "export_pdf", args: {}, agen: "Panel" });
    };
  }

  window.Fitur = { mulai };
})();
