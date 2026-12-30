// Tema panel: terang (bawaan, senada dengan sel Excel yang putih), gelap, atau ikuti sistem.
// Dimuat di <head> supaya warnanya sudah benar sebelum panel tampil.
(function () {
  const ambil = () => {
    const t = localStorage.getItem("asel.tema");
    return t === "gelap" || t === "sistem" ? t : "terang";
  };
  const pasang = (t) => (document.documentElement.dataset.tema = t);
  pasang(ambil());
  document.addEventListener("DOMContentLoaded", () => {
    const pilih = document.getElementById("tema");
    if (!pilih) return;
    pilih.value = ambil();
    // Langsung berlaku, tanpa tombol Simpan.
    pilih.onchange = () => {
      localStorage.setItem("asel.tema", pilih.value);
      pasang(ambil());
    };
  });
})();
