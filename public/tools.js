// Alat-alat Excel yang bisa dipanggil model (function calling).
// Setiap alat: definisi (schema OpenAI), fungsi run(args) -> { result, undo?, summary }.
/* global Excel */
(function () {
  const MAX_CELLS = 4000;

  // ---------- helper ----------
  function splitAddress(address, sheet) {
    let ref = String(address || "").trim();
    let sheetName = sheet || null;
    const bang = ref.lastIndexOf("!");
    if (bang >= 0) {
      sheetName = ref.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
      ref = ref.slice(bang + 1);
    }
    return { sheetName, ref: ref.replace(/\$/g, "") };
  }

  function getSheet(ctx, name) {
    return name ? ctx.workbook.worksheets.getItem(name) : ctx.workbook.worksheets.getActiveWorksheet();
  }

  function getRange(ctx, address, sheet) {
    const { sheetName, ref } = splitAddress(address, sheet);
    const ws = getSheet(ctx, sheetName);
    return ref ? ws.getRange(ref) : ws.getUsedRange(true);
  }

  function colToLetters(n) {
    // 0 -> A
    let s = "";
    n += 1;
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function lettersToCol(s) {
    let n = 0;
    for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  function topLeftOf(address) {
    const { ref } = splitAddress(address);
    const m = ref.split(":")[0].match(/^([A-Za-z]+)(\d+)$/);
    if (!m) return { col: 0, row: 0 };
    return { col: lettersToCol(m[1]), row: Number(m[2]) - 1 };
  }

  function isFormula(f) {
    return typeof f === "string" && f.startsWith("=");
  }

  function fill2D(rows, cols, v) {
    return Array.from({ length: rows }, () => Array(cols).fill(v));
  }

  function errMsg(e) {
    if (e && e.code === "ItemNotFound") return "Sheet, range, atau objek tidak ditemukan. Periksa nama sheet/alamat.";
    if (e && (e.code === "ApiNotFound" || /is not a function|not supported/i.test(e.message || ""))) {
      return "Fitur ini belum didukung oleh versi Excel ini. Perbarui Excel (Microsoft 365) atau lakukan secara manual.";
    }
    if (e && e.code === "AccessDenied") return "Ditolak oleh Excel: sheet atau workbook mungkin diproteksi.";
    return (e && (e.message || e.code)) || String(e);
  }

  function quoteSheet(name) {
    return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${String(name).replace(/'/g, "''")}'`;
  }

  function cellCount(rows, cols) {
    return rows * cols;
  }

  // ---------- pengurai referensi rumus (cadangan untuk pelacakan) ----------
  const MAX_ROW = 1048575;
  const MAX_COL = 16383;
  const REF_RE =
    /(?<![\w.$'À-￿])(?:(?:'((?:[^']|'')+)'|([A-Za-z_À-￿][\w.À-￿]*))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\w(!À-￿])/g;

  function boundsOf(ref) {
    const parts = ref.replace(/\$/g, "").toUpperCase().split(":");
    const parse = (s) => {
      const m = s.match(/^([A-Z]+)?(\d+)?$/) || [];
      return { c: m[1] !== undefined ? lettersToCol(m[1]) : null, r: m[2] !== undefined ? Number(m[2]) - 1 : null };
    };
    const p = parse(parts[0]);
    const q = parse(parts[1] || parts[0]);
    return {
      r1: p.r === null ? 0 : p.r,
      c1: p.c === null ? 0 : p.c,
      r2: q.r === null ? MAX_ROW : q.r,
      c2: q.c === null ? MAX_COL : q.c,
    };
  }

  function boundsToRef(b) {
    if (b.r1 === 0 && b.r2 === MAX_ROW) return `${colToLetters(b.c1)}:${colToLetters(b.c2)}`;
    if (b.c1 === 0 && b.c2 === MAX_COL) return `${b.r1 + 1}:${b.r2 + 1}`;
    const a = `${colToLetters(b.c1)}${b.r1 + 1}`;
    const z = `${colToLetters(b.c2)}${b.r2 + 1}`;
    return a === z ? a : `${a}:${z}`;
  }

  function extractRefs(formula, currentSheet) {
    const f = String(formula).replace(/"(?:[^"]|"")*"/g, '""');
    const out = [];
    for (const m of f.matchAll(REF_RE)) {
      if (/^\$?[A-Za-z]{1,3}\$?\d+/.test(m[3])) {
        const col = m[3].replace(/\$/g, "").match(/^[A-Za-z]+/)[0];
        if (lettersToCol(col) > MAX_COL) continue; // bukan alamat sel (mis. nama fungsi)
      }
      const sheet = m[1] ? m[1].replace(/''/g, "'") : m[2] || currentSheet;
      out.push({ sheet, b: boundsOf(m[3]) });
    }
    return out;
  }

  function intersects(a, b) {
    return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
  }

  function normAddr(addr) {
    const { sheetName, ref } = splitAddress(String(addr).replace(/^\[[^\]]*\]/, ""));
    return `${(sheetName || "").toLowerCase()}!${ref.toUpperCase()}`;
  }

  async function nativeDirect(ctx, address, direction) {
    const { sheetName, ref } = splitAddress(address);
    const r = getSheet(ctx, sheetName).getRange(ref);
    const areas = direction === "precedents" ? r.getDirectPrecedents() : r.getDirectDependents();
    areas.load("addresses");
    try {
      await ctx.sync();
    } catch (e) {
      if (e && e.code === "ItemNotFound") return []; // tidak ada precedents/dependents
      throw e;
    }
    return areas.addresses
      .flatMap((a) => String(a).split(","))
      .map((s) => s.trim().replace(/^\[[^\]]*\]/, ""))
      .filter(Boolean);
  }

  async function fallbackPrecedents(ctx, address) {
    const { sheetName, ref } = splitAddress(address);
    const ws = getSheet(ctx, sheetName);
    ws.load("name");
    const r = ws.getRange(ref);
    r.load("formulas");
    await ctx.sync();
    const out = [];
    for (const f of r.formulas.flat()) {
      if (!isFormula(f)) continue;
      for (const x of extractRefs(f, ws.name)) out.push(`${quoteSheet(x.sheet)}!${boundsToRef(x.b)}`);
    }
    return out;
  }

  async function scanFormulas(ctx) {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name");
    await ctx.sync();
    const useds = sheets.items.map((ws) => {
      const u = ws.getUsedRangeOrNullObject();
      u.load("address,formulas");
      return { ws, u };
    });
    await ctx.sync();
    const cells = [];
    for (const { ws, u } of useds) {
      if (u.isNullObject) continue;
      const tl = topLeftOf(u.address);
      u.formulas.forEach((row, r) =>
        row.forEach((f, c) => {
          if (isFormula(f)) {
            cells.push({
              address: `${quoteSheet(ws.name)}!${colToLetters(tl.col + c)}${tl.row + r + 1}`,
              refs: extractRefs(f, ws.name),
            });
          }
        })
      );
    }
    return cells;
  }

  async function fallbackDependents(ctx, scan, address) {
    const { sheetName, ref } = splitAddress(address);
    let sName = sheetName;
    if (!sName) {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      ws.load("name");
      await ctx.sync();
      sName = ws.name;
    }
    const target = boundsOf(ref);
    const key = sName.toLowerCase();
    return scan
      .filter((cell) => cell.refs.some((x) => x.sheet.toLowerCase() === key && intersects(x.b, target)))
      .map((cell) => cell.address);
  }

  // Ambil nilai & rumus untuk daftar alamat (range besar hanya dilaporkan ukurannya).
  async function describeAddresses(ctx, addresses) {
    const ranges = addresses.map((a) => {
      const { sheetName, ref } = splitAddress(a);
      const r = getSheet(ctx, sheetName).getRange(ref);
      r.load("address,rowCount,columnCount");
      return r;
    });
    await ctx.sync();
    const small = ranges.map((r) => {
      if (cellCount(r.rowCount, r.columnCount) > 20) return null;
      r.load("values,formulas");
      return r;
    });
    await ctx.sync();
    return ranges.map((r, i) => {
      if (!small[i]) return { address: r.address, cells: r.rowCount * r.columnCount };
      if (r.rowCount === 1 && r.columnCount === 1) {
        const item = { address: r.address, value: r.values[0][0] };
        if (isFormula(r.formulas[0][0])) item.formula = r.formulas[0][0];
        return item;
      }
      const item = { address: r.address, values: r.values };
      if (r.formulas.some((row) => row.some(isFormula))) item.formulas = r.formulas;
      return item;
    });
  }

  function resolveColumnIndex(spec, rangeAddress, headerRow) {
    // spec: { column: 'C' } atau { header: 'Nama' } -> indeks kolom relatif terhadap range
    if (spec.header !== undefined && spec.header !== null && spec.header !== "") {
      const idx = (headerRow || []).findIndex((h) => String(h).trim().toLowerCase() === String(spec.header).trim().toLowerCase());
      if (idx < 0) throw new Error(`Header "${spec.header}" tidak ditemukan. Header yang ada: ${(headerRow || []).join(", ")}`);
      return idx;
    }
    if (!spec.column) throw new Error("Sebutkan 'column' (huruf kolom) atau 'header'.");
    const idx = lettersToCol(String(spec.column).replace(/[^A-Za-z]/g, "")) - topLeftOf(rangeAddress).col;
    if (idx < 0) throw new Error(`Kolom ${spec.column} berada di luar range ${rangeAddress}.`);
    return idx;
  }

  const SNAP_PROPS = "formulas,valueTypes,numberFormat";

  const WHOLE_ROWS = /^\$?\d+:\$?\d+$/;
  const WHOLE_COLS = /^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$/;

  // ---------- rumus & tautan yang bisa mengirim data ke luar ----------
  // Isi sel atau lampiran bisa berisi perintah titipan untuk AI, jadi hal-hal ini selalu disetujui pengguna.
  const RE_FUNGSI_LUAR = /\b(WEBSERVICE|IMAGE|HYPERLINK|RTD|IMPORTCSV|IMPORTTEXT|STOCKHISTORY|CALL|REGISTER\.ID)\b/i;
  const RE_ALAMAT_LUAR = /\b(https?|ftp|file|mailto):|\\\\[^\\]/i;

  function rumusKeLuar(teks) {
    const f = String(teks);
    const tanpaTeks = f.replace(/"(?:[^"]|"")*"/g, '""');
    return RE_FUNGSI_LUAR.test(tanpaTeks) || RE_ALAMAT_LUAR.test(f) || /^\s*[=+\-@]\s*[A-Za-z]+\|/.test(f); // terakhir: DDE
  }
  // Excel membaca teks yang diawali = + - @ sebagai rumus.
  const sepertiRumus = (v) => typeof v === "string" && /^\s*[=+\-@]/.test(v);

  const CEK_PERSETUJUAN = {
    write_range: (a) => [a.values].flat(2).find((v) => sepertiRumus(v) && rumusKeLuar(v)),
    modify_table: (a) => [a.add_column_formula].find((v) => v && rumusKeLuar(v)),
    manage_named_range: (a) => (a.action === "add" ? [a.refers_to].find((v) => v && rumusKeLuar(v)) : null),
    conditional_format: (a) => [a.formula, a.value1, a.value2].find((v) => v && rumusKeLuar(v)),
    data_validation: (a) =>
      [a.formula, a.value1, a.value2, a.list_source, Array.isArray(a.list_items) && a.list_items.join(",")].find((v) => v && rumusKeLuar(v)),
    set_hyperlink: (a) => (a.remove ? null : a.url),
    import_attachment: (a) => {
      const att = window.Attachments && window.Attachments.get(a.name);
      // Sheet Excel disisipkan beserta rumus dan tautannya, yang tidak bisa diperiksa semuanya dari sini.
      return att && att.kind === "workbook" ? `File Excel ${att.name} diimpor beserta rumus dan tautannya.` : null;
    },
  };

  // Mengembalikan alasan (teks) bila perubahan wajib disetujui, walaupun persetujuan umum dimatikan.
  async function approvalReason(name, args) {
    if (!Object.hasOwn(CEK_PERSETUJUAN, name)) return null;
    try {
      const temuan = await CEK_PERSETUJUAN[name](args || {});
      return temuan ? String(temuan).slice(0, 300) : null;
    } catch (e) {
      return "Perubahan ini tidak bisa diperiksa: " + errMsg(e);
    }
  }

  // ---------- definisi alat ----------
  const defs = [
    {
      name: "get_workbook_overview",
      description:
        "Get an overview of the workbook: every sheet with its used range, the first rows (headers), tables, charts, pivot tables, named ranges, the active sheet and the current selection. Call this first when you don't know the workbook structure.",
      parameters: { type: "object", properties: {} },
    },
    {
      name: "read_range",
      description:
        "Read values (and formulas, if any) of a range. Use A1 notation like 'B2:F20' or 'Sheet1!A1:C10'. Omit address to read the whole used range of the sheet. Large ranges are truncated; read them in parts.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "A1 range, optionally with sheet prefix. Empty = used range." },
          sheet: { type: "string", description: "Sheet name. Default: active sheet." },
        },
      },
    },
    {
      name: "write_range",
      description:
        "Write a 2D array into the sheet starting at the top-left cell of 'address'. The range is resized to fit the array. Strings that start with '=' are written as formulas (use English function names and comma separators, e.g. =SUM(A1:A10)). Prefer formulas over hardcoded computed numbers. Overwrites existing content.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Top-left cell or range, e.g. 'D2' or 'Sheet2!A1'." },
          sheet: { type: "string" },
          values: {
            type: "array",
            description:
              "2D array of rows, e.g. [[\"Name\",\"Total\"],[\"A\",\"=SUM(B2:B5)\"]]. Numbers may be given as numbers or numeric strings.",
            items: { type: "array", items: { type: "string" } },
          },
        },
        required: ["address", "values"],
      },
    },
    {
      name: "clear_range",
      description: "Clear contents, formats, or both from a range.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          what: { type: "string", enum: ["contents", "formats", "all"], description: "Default: contents" },
        },
        required: ["address"],
      },
    },
    {
      name: "format_range",
      description: "Apply formatting to a range. Only the properties you pass are changed.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          bold: { type: "boolean" },
          italic: { type: "boolean" },
          font_size: { type: "number" },
          font_color: { type: "string", description: "Hex color like #1F4E78" },
          fill_color: { type: "string", description: "Hex color, or 'none' to remove fill" },
          number_format: { type: "string", description: "Excel number format, e.g. '#,##0', '0.00%', 'dd/mm/yyyy', '\"Rp\" #,##0'" },
          font_name: { type: "string", description: "e.g. Calibri, Arial, Times New Roman" },
          underline: { type: "boolean" },
          strikethrough: { type: "boolean" },
          horizontal_alignment: { type: "string", enum: ["General", "Left", "Center", "Right"] },
          vertical_alignment: { type: "string", enum: ["Top", "Center", "Bottom"] },
          indent_level: { type: "integer" },
          wrap_text: { type: "boolean" },
          borders: { type: "boolean", description: "Shortcut: true = thin borders around and inside the range" },
          border_sides: {
            type: "array",
            description: "Which borders to set. 'outline' = 4 outer edges, 'all' = outline + inside, 'none' removes borders.",
            items: {
              type: "string",
              enum: ["all", "outline", "top", "bottom", "left", "right", "inside_horizontal", "inside_vertical", "none"],
            },
          },
          border_style: { type: "string", enum: ["Continuous", "Dash", "Dot", "DashDot", "Double"], description: "Default Continuous" },
          border_weight: { type: "string", enum: ["Hairline", "Thin", "Medium", "Thick"], description: "Default Thin" },
          border_color: { type: "string", description: "Hex color, default black" },
          text_orientation: { type: "integer", description: "Text rotation in degrees, -90 to 90 (e.g. 45 for slanted headers, 90 = vertical up)" },
          shrink_to_fit: { type: "boolean" },
          cell_style: {
            type: "string",
            description: "Built-in Excel cell style, e.g. 'Normal', 'Title', 'Heading 1'..'Heading 4', 'Total', 'Good', 'Bad', 'Neutral', 'Input', 'Output', 'Calculation', 'Note', 'Comma', 'Currency', 'Percent'. Applied before the other properties.",
          },
          locked: { type: "boolean", description: "Cell protection: false = cells stay editable when the sheet is protected" },
          formula_hidden: { type: "boolean", description: "Hide formulas when the sheet is protected" },
          autofit_columns: { type: "boolean" },
          autofit_rows: { type: "boolean" },
          column_width: { type: "number", description: "Width in points for every column of the range (1 px ≈ 0.75 pt; default column ≈ 48 pt)" },
          row_height: { type: "number", description: "Height in points for every row of the range (default ≈ 15 pt)" },
        },
        required: ["address"],
      },
    },
    {
      name: "merge_cells",
      description:
        "Merge a range into one cell (or merge each row separately with across=true), or unmerge it. Only the top-left value is kept, so write the text into the top-left cell. Commonly used for titles and grouped headers.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          across: { type: "boolean", description: "Merge each row separately. Default false." },
          unmerge: { type: "boolean" },
          center: { type: "boolean", description: "Center the text horizontally and vertically. Default true." },
        },
        required: ["address"],
      },
    },
    {
      name: "set_sheet_layout",
      description:
        "Set sheet layout in one call: individual column widths and row heights (points; 1 px ≈ 0.75 pt), gridlines on/off, and frozen header rows/columns. Useful to reproduce the look of a screenshot.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Default: active sheet" },
          column_widths: {
            type: "array",
            items: {
              type: "object",
              properties: { column: { type: "string", description: "Letter, e.g. 'B' or range 'B:D'" }, width: { type: "number" } },
              required: ["column", "width"],
            },
          },
          row_heights: {
            type: "array",
            items: {
              type: "object",
              properties: { row: { type: "string", description: "Row number, e.g. '1' or range '2:5'" }, height: { type: "number" } },
              required: ["row", "height"],
            },
          },
          show_gridlines: { type: "boolean" },
          freeze_rows: { type: "integer", description: "Number of top rows to freeze; 0 unfreezes" },
          freeze_columns: { type: "integer", description: "Number of left columns to freeze" },
        },
      },
    },
    {
      name: "create_sheet",
      description: "Add a new worksheet.",
      parameters: {
        type: "object",
        properties: {
          name: { type: "string" },
          activate: { type: "boolean", description: "Switch to the new sheet. Default true." },
        },
        required: ["name"],
      },
    },
    {
      name: "create_table",
      description: "Convert a range into an Excel table (ListObject) with filter buttons and styling.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          has_headers: { type: "boolean", description: "Default true" },
          name: { type: "string", description: "Table name without spaces" },
          style: { type: "string", description: "e.g. TableStyleMedium2" },
        },
        required: ["address"],
      },
    },
    {
      name: "create_chart",
      description:
        "Create a chart from a data range (first row/column used as labels). Placed next to the data unless 'position' is given.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Data range including headers" },
          sheet: { type: "string" },
          chart_type: {
            type: "string",
            enum: ["ColumnClustered", "ColumnStacked", "BarClustered", "BarStacked", "Line", "LineMarkers", "Pie", "Doughnut", "Area", "XYScatter"],
          },
          title: { type: "string" },
          position: { type: "string", description: "Top-left cell for the chart, e.g. 'H2'" },
        },
        required: ["address", "chart_type"],
      },
    },
    {
      name: "create_pivot_table",
      description:
        "Create a PivotTable from a source range with headers. Field names must match header names exactly.",
      parameters: {
        type: "object",
        properties: {
          source_address: { type: "string", description: "Source range incl. headers, e.g. 'Data!A1:F500'" },
          source_sheet: { type: "string" },
          destination: { type: "string", description: "e.g. 'Pivot!A3'. A missing sheet is created. Default: new sheet." },
          name: { type: "string" },
          rows: { type: "array", items: { type: "string" } },
          columns: { type: "array", items: { type: "string" } },
          values: {
            type: "array",
            items: {
              type: "object",
              properties: {
                field: { type: "string" },
                function: { type: "string", enum: ["Sum", "Count", "Average", "Max", "Min"] },
              },
              required: ["field"],
            },
          },
        },
        required: ["source_address", "values"],
      },
    },
    {
      name: "find_values",
      description: "Search cell values containing the given text across the workbook or one sheet. Returns up to 50 matches.",
      parameters: {
        type: "object",
        properties: {
          query: { type: "string" },
          sheet: { type: "string", description: "Limit to this sheet" },
          match_case: { type: "boolean" },
        },
        required: ["query"],
      },
    },
    {
      name: "select_range",
      description: "Activate a sheet and select a range so the user can see it.",
      parameters: {
        type: "object",
        properties: { address: { type: "string" }, sheet: { type: "string" } },
        required: ["address"],
      },
    },
    {
      name: "trace_formula",
      description:
        "Trace formula dependencies. 'precedents' = cells this cell's formula uses (its inputs). 'dependents' = cells whose formulas use this cell (what would change if it changes). Use this before changing assumptions/inputs in a model, and when explaining how a number is calculated. Returns the cells level by level with their values and formulas.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Cell or small range, e.g. 'Model!C12'" },
          sheet: { type: "string" },
          direction: { type: "string", enum: ["precedents", "dependents", "both"], description: "Default: precedents" },
          depth: { type: "integer", description: "How many levels to follow, 1-3. Default 1." },
        },
        required: ["address"],
      },
    },
    {
      name: "sort_range",
      description:
        "Sort a range by one or more columns. Identify each key column by its column letter (e.g. 'C') or by its header text.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "The whole data range, including the header row if any" },
          sheet: { type: "string" },
          keys: {
            type: "array",
            items: {
              type: "object",
              properties: {
                column: { type: "string", description: "Column letter, e.g. 'C'" },
                header: { type: "string", description: "Header text, used instead of column" },
                ascending: { type: "boolean", description: "Default true" },
              },
            },
          },
          has_headers: { type: "boolean", description: "Default true" },
        },
        required: ["address", "keys"],
      },
    },
    {
      name: "set_filter",
      description:
        "Filter rows of a data range or Excel table on one column (AutoFilter). Use 'values' to show only those values, or 'condition' like '>100', '<=0', '=Jakarta', '<>*test*'. Use clear=true to remove filters.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Data range including headers (or any cell inside a table)" },
          sheet: { type: "string" },
          column: { type: "string", description: "Column letter to filter on" },
          header: { type: "string", description: "Header text, used instead of column" },
          values: { type: "array", items: { type: "string" } },
          condition: { type: "string" },
          condition2: { type: "string" },
          operator: { type: "string", enum: ["And", "Or"], description: "How condition and condition2 combine" },
          clear: { type: "boolean" },
        },
        required: ["address"],
      },
    },
    {
      name: "insert_cells",
      description:
        "Insert blank cells. Use whole-row addresses like '5:7' to insert rows, whole-column addresses like 'C:D' to insert columns, or a normal range with shift 'down'/'right'. Excel adjusts formulas automatically.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          shift: { type: "string", enum: ["down", "right"] },
        },
        required: ["address"],
      },
    },
    {
      name: "delete_cells",
      description:
        "Delete cells, rows ('5:7') or columns ('C:D') and shift the rest up/left. Formulas referring to deleted cells become #REF!. The user is always asked to approve this. Check dependents with trace_formula first when deleting data used by formulas.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          shift: { type: "string", enum: ["up", "left"] },
        },
        required: ["address"],
      },
    },
    {
      name: "conditional_format",
      description:
        "Add conditional formatting to a range, or remove all of it with type 'clear'. Types: cell_value (operator + value1/value2), text_contains (text), top_bottom (rank + top_bottom_type), color_scale, data_bar, custom_formula (formula relative to the top-left cell, e.g. '=$D2>1000000').",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          type: {
            type: "string",
            enum: ["cell_value", "text_contains", "top_bottom", "color_scale", "data_bar", "custom_formula", "clear"],
          },
          operator: {
            type: "string",
            enum: ["GreaterThan", "GreaterThanOrEqual", "LessThan", "LessThanOrEqual", "EqualTo", "NotEqualTo", "Between", "NotBetween"],
          },
          value1: { type: "string", description: "Number, text in quotes, or formula like =AVERAGE($B$2:$B$50)" },
          value2: { type: "string" },
          text: { type: "string" },
          rank: { type: "integer" },
          top_bottom_type: { type: "string", enum: ["TopItems", "BottomItems", "TopPercent", "BottomPercent"] },
          formula: { type: "string" },
          fill_color: { type: "string", description: "Hex color. Default light red." },
          font_color: { type: "string" },
          bold: { type: "boolean" },
          min_color: { type: "string", description: "color_scale: color for the lowest value" },
          mid_color: { type: "string", description: "color_scale: optional middle color" },
          max_color: { type: "string", description: "color_scale: color for the highest value" },
        },
        required: ["address", "type"],
      },
    },
    {
      name: "data_validation",
      description:
        "Set data validation on a range (replaces any existing rule), or remove it with type 'clear'. list: dropdown from 'list_items' or 'list_source' range. whole_number/decimal/date/text_length: operator + value1/value2 (for dates use formulas like =DATE(2026,1,1)). custom: formula that must be TRUE.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          type: { type: "string", enum: ["list", "whole_number", "decimal", "date", "text_length", "custom", "clear"] },
          list_items: { type: "array", items: { type: "string" } },
          list_source: { type: "string", description: "Range for the list, e.g. '=Master!$A$2:$A$20'" },
          operator: {
            type: "string",
            enum: ["Between", "NotBetween", "EqualTo", "NotEqualTo", "GreaterThan", "GreaterThanOrEqual", "LessThan", "LessThanOrEqual"],
          },
          value1: { type: "string" },
          value2: { type: "string" },
          formula: { type: "string" },
          allow_blank: { type: "boolean", description: "Default true" },
          error_message: { type: "string", description: "Shown when invalid input is entered" },
          input_message: { type: "string", description: "Hint shown when the cell is selected" },
        },
        required: ["address", "type"],
      },
    },
    {
      name: "read_attachment",
      description:
        "Read more of a file the user attached to the chat (only the beginning is included in the message). Use offset/length in characters.",
      parameters: {
        type: "object",
        properties: {
          name: { type: "string", description: "Attachment file name" },
          offset: { type: "integer", description: "Default 0" },
          length: { type: "integer", description: "Default 20000, max 50000" },
        },
        required: ["name"],
      },
    },
    {
      name: "import_attachment",
      description:
        "Put an attached CSV/TSV file or Excel workbook into this workbook. CSV goes into a new sheet (or at 'destination'). For Excel files, choose 'source_sheet' or omit to import all sheets.",
      parameters: {
        type: "object",
        properties: {
          name: { type: "string", description: "Attachment file name" },
          source_sheet: { type: "string", description: "Excel attachments: which sheet to import" },
          new_sheet_name: { type: "string", description: "CSV: name of the new sheet" },
          destination: { type: "string", description: "CSV: write here instead of a new sheet, e.g. 'Data!A1'" },
        },
        required: ["name"],
      },
    },
  ];

  const MUTATING = new Set([
    "write_range",
    "clear_range",
    "format_range",
    "merge_cells",
    "set_sheet_layout",
    "create_sheet",
    "create_table",
    "create_chart",
    "create_pivot_table",
    "sort_range",
    "set_filter",
    "insert_cells",
    "delete_cells",
    "conditional_format",
    "data_validation",
    "import_attachment",
  ]);
  // Selalu minta persetujuan, apa pun pengaturannya.
  const ALWAYS_APPROVE = new Set(["delete_cells"]);

  // ---------- implementasi ----------
  const impl = {
    async get_workbook_overview() {
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name,items/visibility");
        const active = sheets.getActiveWorksheet();
        active.load("name");
        const names = ctx.workbook.names;
        names.load("items/name,items/formula");
        await ctx.sync();

        const info = sheets.items.map((ws) => {
          const used = ws.getUsedRangeOrNullObject(true);
          used.load("address,rowCount,columnCount");
          ws.tables.load("items/name");
          ws.charts.load("items/name");
          ws.pivotTables.load("items/name");
          return { ws, used };
        });
        await ctx.sync();

        const previews = info.map(({ used }) => {
          if (used.isNullObject) return null;
          const p = used
            .getCell(0, 0)
            .getResizedRange(Math.min(3, used.rowCount) - 1, Math.min(26, used.columnCount) - 1);
          p.load("values");
          return p;
        });
        await ctx.sync();

        let selection = null;
        try {
          const sel = ctx.workbook.getSelectedRange();
          sel.load("address");
          await ctx.sync();
          selection = sel.address;
        } catch (e) {
          selection = null;
        }

        return {
          active_sheet: active.name,
          selection,
          sheets: info.map(({ ws, used }, i) => ({
            name: ws.name,
            hidden: ws.visibility !== "Visible",
            used_range: used.isNullObject ? null : used.address,
            rows: used.isNullObject ? 0 : used.rowCount,
            columns: used.isNullObject ? 0 : used.columnCount,
            first_rows: previews[i] ? previews[i].values : [],
            tables: ws.tables.items.map((t) => t.name),
            charts: ws.charts.items.map((c) => c.name),
            pivot_tables: ws.pivotTables.items.map((p) => p.name),
          })),
          named_ranges: names.items.map((n) => ({ name: n.name, refers_to: n.formula })),
        };
      });
    },

    async read_range({ address, sheet }) {
      return Excel.run(async (ctx) => {
        let range = getRange(ctx, address, sheet);
        range.load("address,rowCount,columnCount");
        await ctx.sync();
        const original = range.address;
        let rows = range.rowCount;
        let cols = range.columnCount;
        let truncated = false;
        if (rows * cols > MAX_CELLS) {
          cols = Math.min(cols, 50);
          rows = Math.max(1, Math.min(rows, Math.floor(MAX_CELLS / cols)));
          range = range.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
          truncated = true;
        }
        range.load("address,values,formulas,numberFormat,text");
        await ctx.sync();

        const out = { address: range.address, rows, columns: cols, values: range.values };
        if (range.formulas.some((r) => r.some(isFormula))) {
          out.formulas = range.formulas.map((r) => r.map((f) => (isFormula(f) ? f : null)));
        }
        if (range.numberFormat.some((r) => r.some((f) => f && f !== "General"))) {
          out.displayed_text = range.text;
        }
        if (truncated) {
          out.note = `Range asli ${original} terlalu besar; hanya ${range.address} yang dikembalikan. Baca sisanya per bagian.`;
        }
        return out;
      });
    },

    async write_range({ address, sheet, values }) {
      if (!Array.isArray(values) || !values.length) throw new Error("values harus array 2D yang tidak kosong.");
      const rowsIn = values.map((r) => (Array.isArray(r) ? r : [r]));
      const cols = Math.max(...rowsIn.map((r) => r.length));
      const data = rowsIn.map((r) => {
        const row = r.map((v) => (v === null || v === undefined ? "" : typeof v === "object" ? JSON.stringify(v) : v));
        while (row.length < cols) row.push("");
        return row;
      });
      return Excel.run(async (ctx) => {
        const target = getRange(ctx, address, sheet).getCell(0, 0).getResizedRange(data.length - 1, cols - 1);
        target.load("address," + SNAP_PROPS);
        await ctx.sync();
        const before = snapshotOf(target);
        const addr = target.address;
        // Nomor telepon, kode "001", NIK: tetap teks, jangan jadi angka.
        target.formulas = data.map((row, r) =>
          row.map((v, c) => (typeof v === "string" && /^(0\d+|\d{16,}|\+\d{10,})$/.test(v) && before.numberFormat[r][c] !== "@" ? "'" + v : v))
        );
        await ctx.sync();
        return {
          result: { written: addr, rows: data.length, columns: cols },
          summary: `Menulis ${data.length}×${cols} sel ke ${addr}`,
          undo: () => restoreFormulas(addr, before),
        };
      });
    },

    async clear_range({ address, sheet, what }) {
      const applyTo = { contents: "Contents", formats: "Formats", all: "All" }[what || "contents"] || "Contents";
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        range.load("address," + SNAP_PROPS);
        await ctx.sync();
        const before = snapshotOf(range);
        const addr = range.address;
        range.clear(applyTo);
        await ctx.sync();
        return {
          result: { cleared: addr, what: applyTo },
          summary: `Menghapus ${applyTo === "Contents" ? "isi" : applyTo === "Formats" ? "format" : "isi & format"} ${addr}`,
          undo: applyTo === "Formats" ? null : () => restoreFormulas(addr, before),
        };
      });
    },

    async format_range(a) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, a.address, a.sheet);
        range.load("address,rowCount,columnCount");
        await ctx.sync();
        const f = range.format;
        if (a.cell_style) range.style = a.cell_style;
        if (a.bold !== undefined) f.font.bold = !!a.bold;
        if (a.italic !== undefined) f.font.italic = !!a.italic;
        if (a.font_size) f.font.size = a.font_size;
        if (a.font_color) f.font.color = a.font_color;
        if (a.fill_color) {
          if (String(a.fill_color).toLowerCase() === "none") f.fill.clear();
          else f.fill.color = a.fill_color;
        }
        if (a.font_name) f.font.name = a.font_name;
        if (a.underline !== undefined) f.font.underline = a.underline ? "Single" : "None";
        if (a.strikethrough !== undefined) f.font.strikethrough = !!a.strikethrough;
        if (a.number_format) range.numberFormat = fill2D(range.rowCount, range.columnCount, a.number_format);
        if (a.horizontal_alignment) f.horizontalAlignment = a.horizontal_alignment;
        if (a.vertical_alignment) f.verticalAlignment = a.vertical_alignment;
        if (a.indent_level !== undefined) f.indentLevel = a.indent_level;
        if (a.wrap_text !== undefined) f.wrapText = !!a.wrap_text;
        if (a.text_orientation !== undefined) f.textOrientation = Math.max(-90, Math.min(90, Number(a.text_orientation) || 0));
        if (a.shrink_to_fit !== undefined) f.shrinkToFit = !!a.shrink_to_fit;
        if (a.locked !== undefined) f.protection.locked = !!a.locked;
        if (a.formula_hidden !== undefined) f.protection.formulaHidden = !!a.formula_hidden;

        let sides = Array.isArray(a.border_sides) ? a.border_sides : a.borders ? ["all"] : [];
        if (sides.length) {
          const multiCol = range.columnCount > 1;
          const multiRow = range.rowCount > 1;
          const map = {
            top: ["EdgeTop"],
            bottom: ["EdgeBottom"],
            left: ["EdgeLeft"],
            right: ["EdgeRight"],
            inside_horizontal: multiRow ? ["InsideHorizontal"] : [],
            inside_vertical: multiCol ? ["InsideVertical"] : [],
          };
          map.outline = [...map.top, ...map.bottom, ...map.left, ...map.right];
          map.all = [...map.outline, ...map.inside_horizontal, ...map.inside_vertical];
          map.none = map.all;
          const remove = sides.includes("none");
          const edges = new Set(sides.flatMap((s) => map[s] || []));
          for (const e of edges) {
            const b = f.borders.getItem(e);
            if (remove) {
              b.style = "None";
            } else {
              b.style = a.border_style || "Continuous";
              b.weight = a.border_weight || "Thin";
              if (a.border_color) b.color = a.border_color;
            }
          }
        }
        if (a.column_width) f.columnWidth = a.column_width;
        if (a.row_height) f.rowHeight = a.row_height;
        if (a.autofit_columns) f.autofitColumns();
        if (a.autofit_rows) f.autofitRows();
        await ctx.sync();
        return { result: { formatted: range.address }, summary: `Memformat ${range.address}` };
      });
    },

    async merge_cells({ address, sheet, across, unmerge, center }) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        range.load("address");
        await ctx.sync();
        const addr = range.address;
        if (unmerge) {
          range.unmerge();
          await ctx.sync();
          return { result: { unmerged: addr }, summary: `Memisahkan sel gabungan ${addr}` };
        }
        range.merge(!!across);
        if (center !== false) {
          range.format.horizontalAlignment = "Center";
          range.format.verticalAlignment = "Center";
        }
        await ctx.sync();
        return {
          result: { merged: addr, across: !!across },
          summary: `Menggabungkan sel ${addr}`,
          undo: () =>
            Excel.run(async (c) => {
              const { sheetName, ref } = splitAddress(addr);
              c.workbook.worksheets.getItem(sheetName).getRange(ref).unmerge();
              await c.sync();
            }),
        };
      });
    },

    async set_sheet_layout(a) {
      return Excel.run(async (ctx) => {
        const ws = getSheet(ctx, a.sheet);
        ws.load("name,showGridlines");
        const cols = (a.column_widths || []).map((c) => {
          const ref = String(c.column).replace(/[^A-Za-z:]/g, "");
          const r = ws.getRange(ref.includes(":") ? ref : `${ref}:${ref}`);
          r.format.load("columnWidth");
          return { ref: ref.includes(":") ? ref : `${ref}:${ref}`, r, width: Number(c.width) };
        });
        const rows = (a.row_heights || []).map((x) => {
          const ref = String(x.row).replace(/[^0-9:]/g, "");
          const full = ref.includes(":") ? ref : `${ref}:${ref}`;
          const r = ws.getRange(full);
          r.format.load("rowHeight");
          return { ref: full, r, height: Number(x.height) };
        });
        await ctx.sync();
        const wsName = ws.name;
        const prevGrid = ws.showGridlines;
        const before = {
          cols: cols.map((c) => ({ ref: c.ref, width: c.r.format.columnWidth })),
          rows: rows.map((x) => ({ ref: x.ref, height: x.r.format.rowHeight })),
        };
        for (const c of cols) if (c.width > 0) c.r.format.columnWidth = c.width;
        for (const x of rows) if (x.height > 0) x.r.format.rowHeight = x.height;
        if (a.show_gridlines !== undefined) ws.showGridlines = !!a.show_gridlines;
        if (a.freeze_rows !== undefined || a.freeze_columns !== undefined) {
          ws.freezePanes.unfreeze();
          const fr = Number(a.freeze_rows) || 0;
          const fc = Number(a.freeze_columns) || 0;
          if (fr && fc) ws.freezePanes.freezeAt(ws.getRange("A1").getResizedRange(fr - 1, fc - 1));
          else if (fr) ws.freezePanes.freezeRows(fr);
          else if (fc) ws.freezePanes.freezeColumns(fc);
        }
        await ctx.sync();
        const parts = [];
        if (cols.length) parts.push(`${cols.length} lebar kolom`);
        if (rows.length) parts.push(`${rows.length} tinggi baris`);
        if (a.show_gridlines !== undefined) parts.push(a.show_gridlines ? "gridline tampil" : "gridline disembunyikan");
        if (a.freeze_rows || a.freeze_columns) parts.push("freeze panes");
        return {
          result: { sheet: wsName, columns: cols.length, rows: rows.length },
          summary: `Mengatur tata letak sheet "${wsName}": ${parts.join(", ") || "tidak ada perubahan"}`,
          undo: () =>
            Excel.run(async (c) => {
              const w = c.workbook.worksheets.getItem(wsName);
              before.cols.forEach((x) => (w.getRange(x.ref).format.columnWidth = x.width));
              before.rows.forEach((x) => (w.getRange(x.ref).format.rowHeight = x.height));
              if (a.show_gridlines !== undefined) w.showGridlines = prevGrid;
              await c.sync();
            }),
        };
      });
    },

    async create_sheet({ name, activate }) {
      return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.add(name);
        if (activate !== false) ws.activate();
        ws.load("name");
        await ctx.sync();
        const created = ws.name;
        return {
          result: { created_sheet: created },
          summary: `Membuat sheet "${created}"`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(created).delete();
              await c.sync();
            }),
        };
      });
    },

    async create_table({ address, sheet, has_headers, name, style }) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        const ws = range.worksheet;
        const table = ws.tables.add(range, has_headers !== false);
        if (name) table.name = name;
        if (style) table.style = style;
        table.load("name");
        range.load("address");
        await ctx.sync();
        const tName = table.name;
        return {
          result: { table: tName, range: range.address },
          summary: `Membuat tabel ${tName} di ${range.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.tables.getItem(tName).convertToRange();
              await c.sync();
            }),
        };
      });
    },

    async create_chart({ address, sheet, chart_type, title, position }) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        const ws = range.worksheet;
        const chart = ws.charts.add(chart_type || "ColumnClustered", range, "Auto");
        if (title) chart.title.text = title;
        if (position) chart.setPosition(splitAddress(position).ref);
        else chart.setPosition(range.getLastColumn().getCell(0, 0).getOffsetRange(0, 2));
        chart.load("name");
        ws.load("name");
        range.load("address");
        await ctx.sync();
        const cName = chart.name;
        const wsName = ws.name;
        return {
          result: { chart: cName, sheet: wsName, data: range.address },
          summary: `Membuat grafik ${chart_type} dari ${range.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).charts.getItem(cName).delete();
              await c.sync();
            }),
        };
      });
    },

    async create_pivot_table(a) {
      return Excel.run(async (ctx) => {
        const src = getRange(ctx, a.source_address, a.source_sheet);
        src.load("address");
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();

        const dest = splitAddress(a.destination || "");
        let destName = dest.sheetName;
        let createdSheet = null;
        const existing = new Set(sheets.items.map((s) => s.name));
        if (!destName) {
          destName = "Pivot";
          let n = 2;
          while (existing.has(destName)) destName = "Pivot" + n++;
        }
        let destWs;
        if (existing.has(destName)) {
          destWs = sheets.getItem(destName);
        } else {
          destWs = sheets.add(destName);
          createdSheet = destName;
        }
        const ptName = a.name || "PivotAI" + Date.now().toString().slice(-6);
        const pt = destWs.pivotTables.add(ptName, src, destWs.getRange(dest.ref || "A3"));
        for (const f of a.rows || []) pt.rowHierarchies.add(pt.hierarchies.getItem(f));
        for (const f of a.columns || []) pt.columnHierarchies.add(pt.hierarchies.getItem(f));
        for (const v of a.values || []) {
          const dh = pt.dataHierarchies.add(pt.hierarchies.getItem(v.field));
          if (v.function) dh.summarizeBy = v.function;
        }
        destWs.activate();
        await ctx.sync();
        return {
          result: { pivot_table: ptName, sheet: destName, source: src.address },
          summary: `Membuat pivot table ${ptName} di sheet "${destName}"`,
          undo: () =>
            Excel.run(async (c) => {
              if (createdSheet) c.workbook.worksheets.getItem(createdSheet).delete();
              else c.workbook.worksheets.getItem(destName).pivotTables.getItem(ptName).delete();
              await c.sync();
            }),
        };
      });
    },

    async find_values({ query, sheet, match_case }) {
      const q = match_case ? String(query) : String(query).toLowerCase();
      return Excel.run(async (ctx) => {
        let wsList;
        if (sheet) {
          wsList = [ctx.workbook.worksheets.getItem(sheet)];
        } else {
          const s = ctx.workbook.worksheets;
          s.load("items/name");
          await ctx.sync();
          wsList = s.items;
        }
        const useds = wsList.map((ws) => {
          ws.load("name");
          const u = ws.getUsedRangeOrNullObject(true);
          u.load("address,values");
          return { ws, u };
        });
        await ctx.sync();
        const matches = [];
        for (const { ws, u } of useds) {
          if (u.isNullObject) continue;
          const tl = topLeftOf(u.address);
          u.values.forEach((row, r) =>
            row.forEach((v, c) => {
              if (matches.length >= 50) return;
              const s = match_case ? String(v) : String(v).toLowerCase();
              if (v !== "" && s.includes(q)) {
                matches.push({ address: `${ws.name}!${colToLetters(tl.col + c)}${tl.row + r + 1}`, value: v });
              }
            })
          );
        }
        return { query, count: matches.length, matches, limited: matches.length >= 50 };
      });
    },

    async select_range({ address, sheet }) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        range.worksheet.activate();
        range.select();
        range.load("address");
        await ctx.sync();
        return { selected: range.address };
      });
    },

    async trace_formula({ address, sheet, direction, depth }) {
      const dirs = direction === "both" ? ["precedents", "dependents"] : [direction === "dependents" ? "dependents" : "precedents"];
      const maxDepth = Math.min(3, Math.max(1, Number(depth) || 1));
      const MAX_PER_LEVEL = 40;
      return Excel.run(async (ctx) => {
        const start = getRange(ctx, address, sheet);
        start.load("address,rowCount,columnCount");
        await ctx.sync();
        if (start.rowCount * start.columnCount > 500) {
          throw new Error("Range terlalu besar untuk dilacak. Pilih satu sel atau range kecil.");
        }
        let method = "native";
        let scan = null;
        const result = { cell: start.address };
        for (const dir of dirs) {
          const seen = new Set([normAddr(start.address)]);
          const levels = [];
          let frontier = [start.address];
          for (let d = 0; d < maxDepth && frontier.length; d++) {
            const next = [];
            for (const a of frontier) {
              let found = null;
              if (method === "native") {
                try {
                  found = await nativeDirect(ctx, a, dir);
                } catch (e) {
                  method = "fallback"; // API tidak tersedia -> pakai pengurai rumus
                }
              }
              if (method === "fallback") {
                if (dir === "precedents") found = await fallbackPrecedents(ctx, a);
                else {
                  scan = scan || (await scanFormulas(ctx));
                  found = await fallbackDependents(ctx, scan, a);
                }
              }
              for (const f of found) {
                const k = normAddr(f);
                if (!seen.has(k)) {
                  seen.add(k);
                  next.push(f);
                }
              }
              if (next.length >= MAX_PER_LEVEL) break;
            }
            const level = next.slice(0, MAX_PER_LEVEL);
            if (level.length) levels.push({ level: d + 1, cells: await describeAddresses(ctx, level) });
            frontier = level;
          }
          result[dir] = levels;
          if (!levels.length) result[dir + "_note"] = dir === "precedents" ? "Tidak ada (sel berisi nilai, bukan rumus)." : "Tidak ada rumus yang memakai sel ini.";
        }
        result.method =
          method === "native"
            ? "Excel built-in dependency tracing"
            : "Formula text parsing (approximate: named ranges, table references and INDIRECT are not followed)";
        return result;
      });
    },

    async sort_range({ address, sheet, keys, has_headers }) {
      if (!Array.isArray(keys) || !keys.length) throw new Error("keys wajib diisi.");
      const headers = has_headers !== false;
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        range.load("address,values,columnCount," + SNAP_PROPS);
        await ctx.sync();
        const fields = keys.map((k) => {
          const key = resolveColumnIndex(k, range.address, range.values[0]);
          if (key >= range.columnCount) throw new Error(`Kolom ${k.column || k.header} berada di luar range ${range.address}.`);
          return { key, ascending: k.ascending !== false };
        });
        const before = snapshotOf(range);
        const addr = range.address;
        range.sort.apply(fields, false, headers);
        await ctx.sync();
        return {
          result: { sorted: addr, keys: fields },
          summary: `Mengurutkan ${addr}`,
          undo: () => restoreFormulas(addr, before),
        };
      });
    },

    async set_filter(a) {
      let criteria = null;
      if (!a.clear) {
        if (Array.isArray(a.values) && a.values.length) criteria = { filterOn: "Values", values: a.values.map(String) };
        else if (a.condition) {
          criteria = { filterOn: "Custom", criterion1: a.condition };
          if (a.condition2) {
            criteria.criterion2 = a.condition2;
            criteria.operator = a.operator || "And";
          }
        } else throw new Error("Isi 'values' atau 'condition', atau clear=true.");
      }
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, a.address, a.sheet);
        range.load("address,values");
        const ws = range.worksheet;
        ws.load("name");
        const tables = range.getTables(false);
        tables.load("items/name");
        await ctx.sync();
        const wsName = ws.name;

        if (tables.items.length) {
          const t = tables.items[0];
          const tName = t.name;
          if (a.clear) {
            t.clearFilters();
            await ctx.sync();
            return { result: { cleared_filters: tName }, summary: `Menghapus filter tabel ${tName}` };
          }
          const tr = t.getRange();
          tr.load("address");
          const hdr = t.getHeaderRowRange();
          hdr.load("values");
          await ctx.sync();
          const idx = resolveColumnIndex(a, tr.address, hdr.values[0]);
          t.columns.getItemAt(idx).filter.apply(criteria);
          await ctx.sync();
          return {
            result: { filtered_table: tName, column_index: idx, criteria },
            summary: `Memfilter tabel ${tName}`,
            undo: () =>
              Excel.run(async (c) => {
                c.workbook.tables.getItem(tName).clearFilters();
                await c.sync();
              }),
          };
        }

        if (a.clear) {
          ws.autoFilter.remove();
          await ctx.sync();
          return { result: { cleared_filters: wsName }, summary: `Menghapus filter di sheet ${wsName}` };
        }
        const idx = resolveColumnIndex(a, range.address, range.values[0]);
        ws.autoFilter.apply(range, idx, criteria);
        await ctx.sync();
        return {
          result: { filtered: range.address, column_index: idx, criteria },
          summary: `Memfilter ${range.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).autoFilter.remove();
              await c.sync();
            }),
        };
      });
    },

    async insert_cells({ address, sheet, shift }) {
      const { ref } = splitAddress(address, sheet);
      const dir = WHOLE_ROWS.test(ref) ? "Down" : WHOLE_COLS.test(ref) ? "Right" : shift === "right" ? "Right" : "Down";
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        const ws = range.worksheet;
        ws.load("name");
        const inserted = range.insert(dir);
        inserted.load("address");
        await ctx.sync();
        const wsName = ws.name;
        const insRef = splitAddress(inserted.address).ref;
        return {
          result: { inserted: inserted.address, shift: dir },
          summary: `Menyisipkan sel di ${inserted.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).getRange(insRef).delete(dir === "Down" ? "Up" : "Left");
              await c.sync();
            }),
        };
      });
    },

    async delete_cells({ address, sheet, shift }) {
      const { ref } = splitAddress(address, sheet);
      const dir = WHOLE_ROWS.test(ref) ? "Up" : WHOLE_COLS.test(ref) ? "Left" : shift === "left" ? "Left" : "Up";
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, address, sheet);
        range.load("address");
        await ctx.sync();
        const addr = range.address;
        range.delete(dir);
        await ctx.sync();
        return {
          result: { deleted: addr, shift: dir },
          summary: `Menghapus sel ${addr} (geser ${dir === "Up" ? "ke atas" : "ke kiri"})`,
        };
      });
    },

    async conditional_format(a) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, a.address, a.sheet);
        range.load("address");
        if (a.type === "clear") {
          range.conditionalFormats.clearAll();
          await ctx.sync();
          return { result: { cleared_conditional_formats: range.address }, summary: `Menghapus conditional formatting ${range.address}` };
        }
        const T = {
          cell_value: "CellValue",
          text_contains: "ContainsText",
          top_bottom: "TopBottom",
          color_scale: "ColorScale",
          data_bar: "DataBar",
          custom_formula: "Custom",
        }[a.type];
        if (!T) throw new Error("Tipe conditional format tidak dikenal: " + a.type);
        const cf = range.conditionalFormats.add(T);
        const noColor = !a.fill_color && !a.font_color && !a.bold;
        const setFill = (fmt) => {
          if (a.fill_color || noColor) fmt.fill.color = a.fill_color || "#FFC7CE";
          if (noColor) fmt.font.color = "#9C0006";
          if (a.font_color) fmt.font.color = a.font_color;
          if (a.bold) fmt.font.bold = true;
        };
        switch (T) {
          case "CellValue": {
            if (a.value1 === undefined || a.value1 === null) throw new Error("value1 wajib untuk cell_value.");
            const rule = { formula1: String(a.value1), operator: a.operator || "GreaterThan" };
            if (a.value2 !== undefined && a.value2 !== null && a.value2 !== "") rule.formula2 = String(a.value2);
            cf.cellValue.rule = rule;
            setFill(cf.cellValue.format);
            break;
          }
          case "ContainsText":
            if (!a.text) throw new Error("text wajib untuk text_contains.");
            cf.textComparison.rule = { operator: "Contains", text: String(a.text) };
            setFill(cf.textComparison.format);
            break;
          case "TopBottom":
            cf.topBottom.rule = { rank: Number(a.rank) || 10, type: a.top_bottom_type || "TopItems" };
            setFill(cf.topBottom.format);
            break;
          case "Custom":
            if (!a.formula) throw new Error("formula wajib untuk custom_formula.");
            cf.custom.rule.formula = a.formula.startsWith("=") ? a.formula : "=" + a.formula;
            setFill(cf.custom.format);
            break;
          case "ColorScale": {
            const criteria = {
              minimum: { formula: null, type: "LowestValue", color: a.min_color || "#F8696B" },
              maximum: { formula: null, type: "HighestValue", color: a.max_color || "#63BE7B" },
            };
            if (a.mid_color || (!a.min_color && !a.max_color)) {
              criteria.midpoint = { formula: "50", type: "Percentile", color: a.mid_color || "#FFEB84" };
            }
            cf.colorScale.criteria = criteria;
            break;
          }
          case "DataBar":
            cf.dataBar.positiveFormat.fillColor = a.fill_color || "#638EC6";
            break;
        }
        cf.load("id");
        await ctx.sync();
        const cfId = cf.id;
        const addr = range.address;
        return {
          result: { conditional_format: a.type, range: addr },
          summary: `Menambah conditional formatting (${a.type}) di ${addr}`,
          undo: () =>
            Excel.run(async (c) => {
              const { sheetName, ref } = splitAddress(addr);
              c.workbook.worksheets.getItem(sheetName).getRange(ref).conditionalFormats.getItem(cfId).delete();
              await c.sync();
            }),
        };
      });
    },

    async data_validation(a) {
      return Excel.run(async (ctx) => {
        const range = getRange(ctx, a.address, a.sheet);
        range.load("address");
        const dv = range.dataValidation;
        dv.clear();
        if (a.type === "clear") {
          await ctx.sync();
          return { result: { cleared_validation: range.address }, summary: `Menghapus validasi data ${range.address}` };
        }
        const cmp = () => {
          const op = a.operator || "Between";
          if (a.value1 === undefined || a.value1 === null || a.value1 === "") throw new Error("value1 wajib diisi.");
          const o = { operator: op, formula1: String(a.value1) };
          if (op === "Between" || op === "NotBetween") {
            if (a.value2 === undefined || a.value2 === null || a.value2 === "") throw new Error("value2 wajib untuk Between.");
            o.formula2 = String(a.value2);
          }
          return o;
        };
        let rule;
        switch (a.type) {
          case "list": {
            let source = a.list_source;
            if (!source && Array.isArray(a.list_items)) source = a.list_items.map(String).join(",");
            if (!source) throw new Error("Isi list_items atau list_source.");
            rule = { list: { inCellDropDown: true, source } };
            break;
          }
          case "whole_number": rule = { wholeNumber: cmp() }; break;
          case "decimal": rule = { decimal: cmp() }; break;
          case "date": rule = { date: cmp() }; break;
          case "text_length": rule = { textLength: cmp() }; break;
          case "custom":
            if (!a.formula) throw new Error("formula wajib untuk custom.");
            rule = { custom: { formula: a.formula.startsWith("=") ? a.formula : "=" + a.formula } };
            break;
          default:
            throw new Error("Tipe validasi tidak dikenal: " + a.type);
        }
        dv.rule = rule;
        dv.ignoreBlanks = a.allow_blank !== false;
        if (a.error_message) dv.errorAlert = { showAlert: true, style: "Stop", title: "Input tidak valid", message: a.error_message };
        if (a.input_message) dv.prompt = { showPrompt: true, title: "Petunjuk", message: a.input_message };
        await ctx.sync();
        const addr = range.address;
        return {
          result: { validation: a.type, range: addr },
          summary: `Memasang validasi data (${a.type}) di ${addr}`,
          undo: () =>
            Excel.run(async (c) => {
              const { sheetName, ref } = splitAddress(addr);
              c.workbook.worksheets.getItem(sheetName).getRange(ref).dataValidation.clear();
              await c.sync();
            }),
        };
      });
    },

    async read_attachment({ name, offset, length }) {
      const att = window.Attachments && window.Attachments.get(name);
      if (!att) throw new Error(`Lampiran "${name}" tidak ada. Lampiran yang tersedia: ${window.Attachments ? window.Attachments.names().join(", ") || "(tidak ada)" : "(tidak ada)"}`);
      if (att.kind === "image") throw new Error(`${att.name} adalah gambar; gambar sudah terlampir langsung di pesan pengguna.`);
      const start = Math.max(0, Number(offset) || 0);
      const len = Math.min(50000, Math.max(1, Number(length) || 20000));
      const text = att.text.slice(start, start + len);
      return {
        name: att.name,
        offset: start,
        returned_chars: text.length,
        total_chars: att.text.length,
        has_more: start + len < att.text.length,
        text,
      };
    },

    async import_attachment({ name, source_sheet, new_sheet_name, destination }) {
      const att = window.Attachments && window.Attachments.get(name);
      if (!att) throw new Error(`Lampiran "${name}" tidak ada.`);
      if (att.kind === "image") {
        throw new Error("Gambar tidak bisa diimpor langsung. Baca isinya dari gambar, lalu tulis dengan write_range dan format_range.");
      }

      // File Excel: sisipkan sheet aslinya (dengan format & rumus) bila API tersedia.
      if (att.kind === "workbook" && att.base64) {
        try {
          return await Excel.run(async (ctx) => {
            const opts = { positionType: "End" };
            if (source_sheet) opts.sheetNamesToInsert = [source_sheet];
            const ids = ctx.workbook.insertWorksheetsFromBase64(att.base64, opts);
            await ctx.sync();
            const idList = ids.value;
            const sheets = idList.map((id) => {
              const ws = ctx.workbook.worksheets.getItem(id);
              ws.load("name");
              return ws;
            });
            await ctx.sync();
            const names = sheets.map((s) => s.name);
            return {
              result: { inserted_sheets: names },
              summary: `Mengimpor sheet ${names.join(", ")} dari ${att.name}`,
              undo: () =>
                Excel.run(async (c) => {
                  idList.forEach((id) => c.workbook.worksheets.getItem(id).delete());
                  await c.sync();
                }),
            };
          });
        } catch (e) {
          if (!att.sheets) throw e;
          // lanjut ke cara cadangan: tulis nilainya saja
        }
      }

      let rows;
      let baseName = att.name.replace(/\.[^.]+$/, "");
      if (att.kind === "workbook") {
        const sName = source_sheet || Object.keys(att.sheets || {})[0];
        rows = att.sheets && att.sheets[sName];
        if (!rows) throw new Error(`Sheet "${source_sheet}" tidak ada di ${att.name}.`);
        baseName = sName;
      } else {
        rows = att.rows;
        if (!rows) throw new Error(`${att.name} bukan file tabel (CSV/TSV). Gunakan read_attachment lalu write_range.`);
      }
      if (!rows.length) throw new Error("File kosong.");
      const cols = Math.max(...rows.map((r) => r.length));
      const data = rows.map((r) => {
        const row = r.map((v) => {
          if (v === null || v === undefined) return "";
          if (typeof v !== "string") return v;
          // cegah teks dibaca sebagai rumus, dan jaga nol di depan (mis. 0812...)
          if ((/^[=+\-@]/.test(v) && isNaN(Number(v))) || /^0\d+$/.test(v.trim())) return "'" + v;
          return v;
        });
        while (row.length < cols) row.push("");
        return row;
      });

      return Excel.run(async (ctx) => {
        let ws;
        let startRef = "A1";
        let createdSheet = null;
        if (destination) {
          const d = splitAddress(destination);
          ws = getSheet(ctx, d.sheetName);
          startRef = d.ref.split(":")[0] || "A1";
        } else {
          const all = ctx.workbook.worksheets;
          all.load("items/name");
          await ctx.sync();
          const existing = new Set(all.items.map((s) => s.name.toLowerCase()));
          let nm = (new_sheet_name || baseName).replace(/[\\/?*[\]:]/g, " ").slice(0, 31).trim() || "Impor";
          const root = nm.slice(0, 27);
          let n = 2;
          while (existing.has(nm.toLowerCase())) nm = `${root} (${n++})`;
          ws = all.add(nm);
          createdSheet = nm;
        }
        ws.load("name");
        const start = ws.getRange(startRef);
        const chunk = Math.max(1, Math.floor(20000 / cols));
        for (let i = 0; i < data.length; i += chunk) {
          const part = data.slice(i, i + chunk);
          start.getOffsetRange(i, 0).getResizedRange(part.length - 1, cols - 1).values = part;
          await ctx.sync();
        }
        const full = start.getResizedRange(data.length - 1, cols - 1);
        full.load("address");
        if (createdSheet) {
          ws.activate();
          start.getResizedRange(0, cols - 1).format.font.bold = true;
          full.format.autofitColumns();
        }
        await ctx.sync();
        const addr = full.address;
        const wsName = ws.name;
        return {
          result: { imported: addr, rows: data.length, columns: cols, new_sheet: createdSheet },
          summary: `Mengimpor ${data.length} baris dari ${att.name} ke ${addr}`,
          undo: () =>
            Excel.run(async (c) => {
              if (createdSheet) c.workbook.worksheets.getItem(wsName).delete();
              else c.workbook.worksheets.getItem(wsName).getRange(splitAddress(addr).ref).clear("Contents");
              await c.sync();
            }),
        };
      });
    },
  };

  // Keadaan sel untuk Batalkan. Perlu properti SNAP_PROPS yang sudah di-load.
  // Teks diberi awalan ' supaya Excel tidak mengubah "001" menjadi 1 atau "1.1" menjadi tanggal.
  function snapshotOf(range) {
    const numberFormat = range.numberFormat;
    const formulas = range.formulas.map((row, r) =>
      row.map((f, c) => (range.valueTypes[r][c] === "String" && !isFormula(f) && numberFormat[r][c] !== "@" ? "'" + f : f))
    );
    return { formulas, numberFormat };
  }

  function writeSnapshot(range, snap) {
    range.numberFormat = snap.numberFormat; // lebih dulu, supaya sel berformat Teks tetap teks
    range.formulas = snap.formulas;
  }

  function restoreFormulas(address, snap) {
    return Excel.run(async (ctx) => {
      const { sheetName, ref } = splitAddress(address);
      writeSnapshot(ctx.workbook.worksheets.getItem(sheetName).getRange(ref), snap);
      await ctx.sync();
    });
  }

  function describe(name, args) {
    const a = args || {};
    const where = a.address ? (a.sheet && !String(a.address).includes("!") ? `${a.sheet}!${a.address}` : a.address) : a.sheet || "";
    switch (name) {
      case "get_workbook_overview": return "Melihat struktur workbook";
      case "read_range": return `Membaca ${where || "range terpakai"}`;
      case "write_range": return `Menulis ke ${where}`;
      case "clear_range": return `Menghapus ${where}`;
      case "format_range": return `Memformat ${where}`;
      case "create_sheet": return `Membuat sheet "${a.name}"`;
      case "create_table": return `Membuat tabel di ${where}`;
      case "create_chart": return `Membuat grafik dari ${where}`;
      case "create_pivot_table": return `Membuat pivot table dari ${a.source_address}`;
      case "find_values": return `Mencari "${a.query}"`;
      case "select_range": return `Memilih ${where}`;
      case "trace_formula":
        return `Melacak ${a.direction === "dependents" ? "sel yang bergantung pada" : a.direction === "both" ? "hubungan rumus" : "input rumus"} ${where}`;
      case "merge_cells": return a.unmerge ? `Memisahkan sel gabungan ${where}` : `Menggabungkan sel ${where}`;
      case "set_sheet_layout": return `Mengatur tata letak sheet${a.sheet ? ` "${a.sheet}"` : ""}`;
      case "sort_range": return `Mengurutkan ${where}`;
      case "set_filter": return a.clear ? `Menghapus filter ${where}` : `Memfilter ${where}`;
      case "insert_cells": return `Menyisipkan sel di ${where}`;
      case "delete_cells": return `Menghapus sel ${where}`;
      case "conditional_format": return `Conditional formatting di ${where}`;
      case "data_validation": return `Validasi data di ${where}`;
      case "read_attachment": return `Membaca lampiran ${a.name}`;
      case "import_attachment": return `Mengimpor lampiran ${a.name}`;
      default: return name;
    }
  }

  // run: selalu mengembalikan { ok, result, summary, undo }
  async function run(name, args) {
    const fn = impl[name];
    if (!fn) return { ok: false, result: { error: `Alat tidak dikenal: ${name}` } };
    try {
      const out = await fn(args || {});
      if (out && typeof out === "object" && "result" in out && ("summary" in out || "undo" in out)) {
        return { ok: true, result: out.result, summary: out.summary, undo: out.undo || null };
      }
      return { ok: true, result: out };
    } catch (e) {
      return { ok: false, result: { error: errMsg(e) } };
    }
  }

  async function getContext() {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      ws.load("name");
      await ctx.sync();
      let selection = null;
      try {
        const sel = ctx.workbook.getSelectedRange();
        sel.load("address");
        await ctx.sync();
        selection = sel.address;
      } catch (e) {
        /* seleksi bukan range (mis. grafik) */
      }
      return { sheet: ws.name, selection };
    });
  }

  // Pendaftaran alat dari file lain (tools-extra.js).
  const extraDescribe = {};
  function register(def, fn, opts) {
    const o = opts || {};
    defs.push(def);
    impl[def.name] = fn;
    if (o.mutating) MUTATING.add(def.name);
    if (o.alwaysApprove) ALWAYS_APPROVE.add(def.name);
    if (o.approvalCheck) CEK_PERSETUJUAN[def.name] = o.approvalCheck;
    if (o.describe) extraDescribe[def.name] = o.describe;
  }

  function describeAny(name, args) {
    if (extraDescribe[name]) {
      try {
        return extraDescribe[name](args || {});
      } catch (e) {
        return name;
      }
    }
    return describe(name, args);
  }

  window.ExcelTools = {
    get definitions() {
      return defs.map((d) => ({ type: "function", function: d }));
    },
    isMutating: (n) => MUTATING.has(n),
    alwaysApprove: (n) => ALWAYS_APPROVE.has(n),
    approvalReason,
    register,
    helpers: {
      splitAddress,
      getSheet,
      getRange,
      restoreFormulas,
      snapshotOf,
      writeSnapshot,
      SNAP_PROPS,
      rumusKeLuar,
      resolveColumnIndex,
      lettersToCol,
      colToLetters,
      topLeftOf,
      isFormula,
      fill2D,
      quoteSheet,
      WHOLE_ROWS,
      WHOLE_COLS,
    },
    // untuk pengujian
    _internal: { extractRefs, boundsOf, boundsToRef, splitAddress, resolveColumnIndex },
    describe: describeAny,
    run,
    getContext,
  };
})();
