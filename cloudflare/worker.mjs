// Penghitung pengguna aktif Dikon (Cloudflare Worker + D1). Cara memasang: cloudflare/README.md.
// Butuh binding D1 bernama DB. Terbuka tanpa kunci: siapa pun yang tahu alamatnya bisa membaca daftar nama dan mengirim data.
const HARI = 24 * 60 * 60 * 1000;
const jawab = (status, isi) => new Response(JSON.stringify(isi), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const rapi = (v, max) => String(v ?? "").replace(/[\u0000-\u001f<>]/g, " ").replace(/\s+/g, " ").trim().slice(0, max);

export default {
  async fetch(req, env) {
    if (!env.DB) return jawab(500, { error: "Worker belum diatur: tambahkan binding D1 bernama DB." });
    if (new URL(req.url).pathname !== "/aktif" || req.method !== "POST") return jawab(404, { error: "Tidak ditemukan." });
    let b;
    try {
      b = await req.json();
    } catch (e) {
      return jawab(400, { error: "Data bukan JSON." });
    }
    const id = rapi(b.id, 64);
    const nama = rapi(b.nama, 60);
    const versi = rapi(b.versi, 20);
    if (!/^[A-Za-z0-9-]{8,64}$/.test(id) || !nama) return jawab(400, { error: "ID atau nama tidak valid." });

    const kini = Date.now();
    await env.DB.prepare("CREATE TABLE IF NOT EXISTS pengguna (id TEXT PRIMARY KEY, nama TEXT, versi TEXT, terakhir INTEGER)").run();
    // Batas jumlah baris, supaya kiriman palsu tidak bisa memenuhi basis data.
    const ada = await env.DB.prepare("SELECT id FROM pengguna WHERE id = ?1").bind(id).all();
    const { results: jumlah } = await env.DB.prepare("SELECT count(*) AS n FROM pengguna").all();
    if (!ada.results.length && jumlah[0].n >= 500) return jawab(429, { error: "Daftar pengguna penuh." });
    await env.DB.prepare("INSERT INTO pengguna (id, nama, versi, terakhir) VALUES (?1, ?2, ?3, ?4) ON CONFLICT(id) DO UPDATE SET nama = ?2, versi = ?3, terakhir = ?4")
      .bind(id, nama, versi, kini)
      .run();
    await env.DB.prepare("DELETE FROM pengguna WHERE terakhir < ?1").bind(kini - 90 * HARI).run();
    const { results } = await env.DB.prepare("SELECT nama, versi, terakhir FROM pengguna WHERE terakhir >= ?1 ORDER BY terakhir DESC LIMIT 500").bind(kini - 30 * HARI).all();
    const sejak = (n) => results.filter((r) => r.terakhir >= kini - n * HARI).length;
    return jawab(200, { sehari: sejak(1), tujuhHari: sejak(7), tigaPuluhHari: results.length, daftar: results });
  },
};
