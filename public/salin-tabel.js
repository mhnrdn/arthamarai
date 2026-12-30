// Tombol "Salin tabel" di bawah setiap tabel jawaban AI. Hasilnya bisa ditempel ke Excel, tetap per sel.
(function () {
  const chat = document.getElementById("chat");

  // Isi tabel berasal dari model: rumus yang menjangkau ke luar workbook ditempel sebagai teks, bukan rumus.
  const BAHAYA = /\||\[|\\\\|https?:|\b(WEBSERVICE|HYPERLINK|IMAGE|RTD|CALL|REGISTER)\b/i;
  const bersih = (sel) => {
    const t = sel.textContent.replace(/\s+/g, " ").trim();
    return /^[=+\-@]/.test(t) && BAHAYA.test(t) ? "'" + t : t;
  };
  const escHtml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

  function isi(tabel) {
    const baris = [...tabel.rows].map((r) => [...r.cells].map(bersih));
    const html = baris
      .map((r, i) => "<tr>" + r.map((s) => `<${i ? "td" : "th"} style="border:1px solid #999">${escHtml(s)}</${i ? "td" : "th"}>`).join("") + "</tr>")
      .join("");
    return { teks: baris.map((r) => r.join("\t")).join("\n"), html: `<table style="border-collapse:collapse">${html}</table>` };
  }

  // execCommand lebih dulu: di panel Office, navigator.clipboard sering ditolak.
  async function salin({ teks, html }) {
    let terisi = false;
    const isikan = (e) => {
      e.preventDefault();
      e.clipboardData.setData("text/plain", teks);
      e.clipboardData.setData("text/html", html);
      terisi = true;
    };
    document.addEventListener("copy", isikan);
    const ok = document.execCommand("copy");
    document.removeEventListener("copy", isikan);
    if (!ok || !terisi) await navigator.clipboard.writeText(teks);
  }

  function pasang() {
    for (const tabel of chat.querySelectorAll(".msg.assistant table")) {
      if (tabel.nextElementSibling?.classList.contains("salin-tabel")) continue;
      const b = document.createElement("button");
      b.type = "button";
      b.className = "salin-tabel secondary";
      b.textContent = "Salin tabel";
      b.onclick = async () => {
        try {
          await salin(isi(tabel));
          b.textContent = "Tersalin. Tempel di Excel dengan Ctrl+V";
        } catch (e) {
          b.textContent = "Gagal menyalin. Blok tabelnya lalu Ctrl+C";
        }
        setTimeout(() => (b.textContent = "Salin tabel"), 2500);
      };
      tabel.after(b);
    }
  }

  // Jawaban digambar ulang selama streaming, jadi tombol dipasang lagi setiap isi chat berubah.
  new MutationObserver(pasang).observe(chat, { childList: true, subtree: true });
})();
