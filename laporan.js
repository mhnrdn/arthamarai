// Membuat file laporan .xlsx tanpa pustaka tambahan (xlsx = beberapa file XML di dalam ZIP).
"use strict";
const zlib = require("zlib");

const TABEL = Array.from({ length: 256 }, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
  return n >>> 0;
});
const crc32 = (b) => {
  let c = 0xffffffff;
  for (const x of b) c = TABEL[(c ^ x) & 255] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
};
function zip(berkas) {
  const isi = [];
  const pusat = [];
  let pos = 0;
  for (const [nama, teks] of Object.entries(berkas)) {
    const n = Buffer.from(nama);
    const mentah = Buffer.from(teks, "utf8");
    const padat = zlib.deflateRawSync(mentah);
    const h = Buffer.alloc(26); // bagian yang sama di kepala lokal dan daftar pusat
    h.writeUInt16LE(20, 0);
    h.writeUInt16LE(0x0800, 2);
    h.writeUInt16LE(8, 4);
    h.writeUInt16LE(0, 6);
    h.writeUInt16LE(0x5a21, 8);
    h.writeUInt32LE(crc32(mentah), 10);
    h.writeUInt32LE(padat.length, 14);
    h.writeUInt32LE(mentah.length, 18);
    h.writeUInt16LE(n.length, 22);
    const akhir = Buffer.alloc(14);
    akhir.writeUInt32LE(pos, 10);
    isi.push(Buffer.from("PK\x03\x04", "latin1"), h, n, padat);
    pusat.push(Buffer.from("PK\x01\x02\x14\x00", "latin1"), h, akhir.subarray(0, 4), akhir.subarray(4), n);
    pos += 4 + h.length + n.length + padat.length;
  }
  const daftar = Buffer.concat(pusat);
  const tutup = Buffer.alloc(22);
  tutup.write("PK\x05\x06", 0, "latin1");
  tutup.writeUInt16LE(Object.keys(berkas).length, 8);
  tutup.writeUInt16LE(Object.keys(berkas).length, 10);
  tutup.writeUInt32LE(daftar.length, 12);
  tutup.writeUInt32LE(pos, 16);
  return Buffer.concat([...isi, daftar, tutup]);
}

const esc = (s) => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const HARI = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
const BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
const urai = (t) => t.split("-").map(Number);
const seri = (t) => Date.UTC(...((p) => [p[0], p[1] - 1, p[2]])(urai(t))) / 86400000 + 25569;
const hari = (t) => HARI[new Date(seri(t) * 86400000 - 25569 * 86400000).getUTCDay()];
const panjang = (t) => ((p) => `${p[2]} ${BULAN[p[1] - 1]} ${p[0]}`)(urai(t));

// Gaya sel (indeks cellXfs): 0 biasa, 1 judul, 2 kepala, 3 teks, 4 tengah, 5 tanggal, 6 jam, 7 label tebal, 8 jumlah
const GAYA = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="0.0"/></numFmts><fonts count="4"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="14"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B5D3B"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7F3EC"/></patternFill></fill></fills><borders count="2"><border/><border><left style="thin"><color rgb="FFB5BDB8"/></left><right style="thin"><color rgb="FFB5BDB8"/></right><top style="thin"><color rgb="FFB5BDB8"/></top><bottom style="thin"><color rgb="FFB5BDB8"/></bottom></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="9"><xf/><xf fontId="1" applyFont="1"/><xf fontId="2" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf borderId="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="164" borderId="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="165" borderId="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf fontId="3" applyFont="1"/><xf fontId="3" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf></cellXfs></styleSheet>`;

const huruf = (c) => String.fromCharCode(65 + c);
// Sel: null | [nilai, gaya] | { f: rumus, v: hasil, s: gaya }
function sheet(baris, { lebar, beku }) {
  const isi = baris.map((r, i) => {
    const sel = (r || []).map((x, c) => {
      if (!x) return "";
      const ref = huruf(c) + (i + 1);
      if (x.f) return `<c r="${ref}" s="${x.s}"><f>${esc(x.f)}</f><v>${x.v}</v></c>`;
      const [v, s = 0] = x;
      return typeof v === "number" ? `<c r="${ref}" s="${s}"><v>${v}</v></c>` : `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    });
    return `<row r="${i + 1}">${sel.join("")}</row>`;
  });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0">${beku ? `<pane ySplit="${beku}" topLeftCell="A${beku + 1}" activePane="bottomLeft" state="frozen"/>` : ""}</sheetView></sheetViews><cols>${lebar.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols><sheetData>${isi.join("")}</sheetData><printOptions horizontalCentered="1"/><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/><headerFooter><oddFooter>&amp;CHalaman &amp;P dari &amp;N</oddFooter></headerFooter></worksheet>`;
}

function buatLaporan({ nama, jabatan, dari, sampai, durasi, baris }) {
  const kepala = [
    [["LAPORAN KEGIATAN", 1]],
    [["Nama", 7], null, [": " + (nama || "-")]],
    [["Jabatan", 7], null, [": " + (jabatan || "-")]],
    [["Periode", 7], null, [`: ${panjang(dari)} s.d. ${panjang(sampai)}`]],
    [],
  ];
  const kol = ["No", "Tanggal", "Hari", "Proyek", "Agenda", ...(durasi ? ["Perkiraan jam di Excel"] : [])];
  const awal = kepala.length + 2;
  const akhir = awal + baris.length - 1;
  const utama = [
    ...kepala,
    kol.map((k) => [k, 2]),
    ...baris.map((b, i) => [[i + 1, 4], [seri(b.tgl), 5], [hari(b.tgl), 4], [b.proyek, 3], [b.teks, 3], ...(durasi ? [b.menit ? [Math.max(0.1, Math.round(b.menit / 6) / 10), 6] : ["-", 4]] : [])]),
    [],
    [],
    [null, ["Dibuat oleh,"], null, null, ["Diperiksa oleh,"]],
    [], [], [],
    [null, [nama ? `( ${nama} )` : "(                              )"], null, null, ["(                              )"]],
  ];
  const proyek = new Map();
  for (const b of baris) {
    const p = proyek.get(b.proyek) || proyek.set(b.proyek, { n: 0, hari: new Set() }).get(b.proyek);
    p.n++;
    p.hari.add(b.tgl);
  }
  const urut = [...proyek].sort((a, b) => b[1].n - a[1].n);
  const rekap = [
    [["REKAP PER PROYEK", 1]],
    [[`Periode ${panjang(dari)} s.d. ${panjang(sampai)}`]],
    [],
    ["No", "Proyek", "Jumlah agenda", "Jumlah hari"].map((k) => [k, 2]),
    ...urut.map(([p, d], i) => [[i + 1, 4], [p, 3], { f: `COUNTIF(Laporan!$D$${awal}:$D$${akhir},B${i + 5})`, v: d.n, s: 4 }, [d.hari.size, 4]]),
    [["", 8], ["Total", 8], { f: `SUM(C5:C${4 + urut.length})`, v: baris.length, s: 8 }, ["", 8]],
  ];
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  return zip({
    "[Content_Types].xml": `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    "_rels/.rels": `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${X}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets><sheet name="Laporan" sheetId="1" r:id="rId1"/><sheet name="Rekap" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">Laporan!$${kepala.length + 1}:$${kepala.length + 1}</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    "xl/_rels/workbook.xml.rels": `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    "xl/styles.xml": GAYA,
    "xl/worksheets/sheet1.xml": sheet(utama, { lebar: [6, 13, 11, 24, 62, ...(durasi ? [14] : [])], beku: kepala.length + 1 }),
    "xl/worksheets/sheet2.xml": sheet(rekap, { lebar: [6, 40, 18, 16] }),
  });
}

module.exports = { buatLaporan };
