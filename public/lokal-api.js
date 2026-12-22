// Panggilan ke data lokal (skills, memory, AHSP, update) di server ArthamarAI.
(function () {
  async function panggil(path, opsi) {
    let res;
    try {
      res = await fetch("/local" + path, opsi);
    } catch (e) {
      throw new Error("Server ArthamarAI tidak menjawab. Jalankan Nyalakan-Ulang.cmd.");
    }
    const j = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(j.error || `Server lokal menjawab ${res.status}.`);
    return j;
  }
  window.Lokal = {
    get(path, q) {
      const p = new URLSearchParams(Object.entries(q || {}).filter(([, v]) => v !== undefined && v !== null && v !== ""));
      return panggil(path + (p.size ? "?" + p : ""));
    },
    post: (path, body) => panggil(path, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body || {}) }),
  };
})();
