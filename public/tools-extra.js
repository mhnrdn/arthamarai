// Alat tambahan: pengaturan cetak, kelola sheet, hide/group, salin, hyperlink, named range,
// proteksi, komentar, cari-ganti, hapus duplikat, autofill, kalkulasi, tabel, grafik, gambar.
/* global Excel, ExcelTools */
(function () {
  const { register } = ExcelTools;
  const H = ExcelTools.helpers;
  const CM = 28.3465; // poin per cm

  const r1 = (n) => Math.round(n * 100) / 100;
  const toCm = (pt) => r1(pt / CM);

  // Cakupan range untuk alat yang bekerja per sheet / seluruh workbook.
  async function scopeRanges(ctx, address, sheet) {
    if (address) return [H.getRange(ctx, address, sheet)];
    let sheets;
    if (sheet) sheets = [ctx.workbook.worksheets.getItem(sheet)];
    else {
      const all = ctx.workbook.worksheets;
      all.load("items/name");
      await ctx.sync();
      sheets = all.items;
    }
    const useds = sheets.map((ws) => {
      const u = ws.getUsedRangeOrNullObject();
      u.load("address");
      return u;
    });
    await ctx.sync();
    return useds.filter((u) => !u.isNullObject);
  }

  async function snapshot(ctx, ranges) {
    ranges.forEach((r) => r.load("address,rowCount,columnCount," + H.SNAP_PROPS));
    await ctx.sync();
    const cells = ranges.reduce((s, r) => s + r.rowCount * r.columnCount, 0);
    if (cells > 300000) return null; // terlalu besar untuk disimpan
    return ranges.map((r) => ({ address: r.address, snap: H.snapshotOf(r) }));
  }

  function restoreAll(snaps) {
    if (!snaps) return null;
    return () => Promise.all(snaps.map((s) => H.restoreFormulas(s.address, s.snap)));
  }

  // =====================================================================
  // 1. Pengaturan halaman & cetak
  // =====================================================================
  const PL_PROPS =
    "orientation,paperSize,leftMargin,rightMargin,topMargin,bottomMargin,headerMargin,footerMargin," +
    "centerHorizontally,centerVertically,printGridlines,printHeadings,blackAndWhite,zoom,printOrder,firstPageNumber";

  register(
    {
      name: "page_setup",
      description:
        "Page layout & print settings of a sheet (like Page Layout > Page Setup). Margins are in centimeters. Header/footer codes: &P page number, &N total pages, &D date, &T time, &F file name, &A sheet name. Call with only 'sheet' to read the current settings.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Default: active sheet" },
          orientation: { type: "string", enum: ["Portrait", "Landscape"] },
          paper_size: {
            type: "string",
            enum: ["A4", "A3", "A5", "B4", "B5", "Letter", "Legal", "Folio", "Executive", "Tabloid"],
            description: "Folio = 8.5×13 in (F4)",
          },
          margin_top_cm: { type: "number" },
          margin_bottom_cm: { type: "number" },
          margin_left_cm: { type: "number" },
          margin_right_cm: { type: "number" },
          header_margin_cm: { type: "number" },
          footer_margin_cm: { type: "number" },
          center_horizontally: { type: "boolean" },
          center_vertically: { type: "boolean" },
          fit_to_pages_wide: { type: "integer", description: "Fit width to N pages (0 = automatic)" },
          fit_to_pages_tall: { type: "integer", description: "Fit height to N pages (0 = automatic). Use wide=1, tall=0 for 'all columns on one page'." },
          scale_percent: { type: "integer", description: "Print scale 10-400 (instead of fit_to_pages)" },
          print_area: { type: "string", description: "e.g. 'A1:H50'" },
          print_title_rows: { type: "string", description: "Rows repeated on every page, e.g. '1:3'" },
          print_title_columns: { type: "string", description: "Columns repeated on every page, e.g. 'A:B'" },
          print_gridlines: { type: "boolean" },
          print_headings: { type: "boolean", description: "Print row numbers and column letters" },
          black_and_white: { type: "boolean" },
          first_page_number: { type: "integer" },
          header_left: { type: "string" },
          header_center: { type: "string" },
          header_right: { type: "string" },
          footer_left: { type: "string" },
          footer_center: { type: "string" },
          footer_right: { type: "string" },
          page_breaks_before_rows: { type: "array", items: { type: "integer" }, description: "Insert a manual page break above these row numbers" },
          page_breaks_before_columns: { type: "array", items: { type: "string" }, description: "Insert a manual page break left of these column letters" },
          clear_page_breaks: { type: "boolean" },
        },
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const ws = H.getSheet(ctx, a.sheet);
        ws.load("name");
        const pl = ws.pageLayout;
        pl.load(PL_PROPS);
        await ctx.sync();
        const before = {};
        PL_PROPS.split(",").forEach((k) => (before[k] = pl[k]));
        let changed = 0;
        const set = (cond, fn) => {
          if (cond) {
            fn();
            changed++;
          }
        };
        const has = (v) => v !== undefined && v !== null && v !== "";

        set(has(a.orientation), () => (pl.orientation = a.orientation));
        set(has(a.paper_size), () => (pl.paperSize = a.paper_size));
        set(has(a.margin_top_cm), () => (pl.topMargin = a.margin_top_cm * CM));
        set(has(a.margin_bottom_cm), () => (pl.bottomMargin = a.margin_bottom_cm * CM));
        set(has(a.margin_left_cm), () => (pl.leftMargin = a.margin_left_cm * CM));
        set(has(a.margin_right_cm), () => (pl.rightMargin = a.margin_right_cm * CM));
        set(has(a.header_margin_cm), () => (pl.headerMargin = a.header_margin_cm * CM));
        set(has(a.footer_margin_cm), () => (pl.footerMargin = a.footer_margin_cm * CM));
        set(a.center_horizontally !== undefined, () => (pl.centerHorizontally = !!a.center_horizontally));
        set(a.center_vertically !== undefined, () => (pl.centerVertically = !!a.center_vertically));
        set(has(a.scale_percent), () => (pl.zoom = { scale: Number(a.scale_percent) }));
        set(has(a.fit_to_pages_wide) || has(a.fit_to_pages_tall), () => {
          pl.zoom = {
            horizontalFitToPages: Number(a.fit_to_pages_wide) || 0,
            verticalFitToPages: Number(a.fit_to_pages_tall) || 0,
          };
        });
        set(has(a.print_area), () => pl.setPrintArea(H.splitAddress(a.print_area).ref));
        set(has(a.print_title_rows), () => {
          const [x, y] = String(a.print_title_rows).replace(/\$/g, "").split(":");
          pl.setPrintTitleRows(`$${x}:$${y || x}`);
        });
        set(has(a.print_title_columns), () => {
          const [x, y] = String(a.print_title_columns).replace(/\$/g, "").toUpperCase().split(":");
          pl.setPrintTitleColumns(`$${x}:$${y || x}`);
        });
        set(a.print_gridlines !== undefined, () => (pl.printGridlines = !!a.print_gridlines));
        set(a.print_headings !== undefined, () => (pl.printHeadings = !!a.print_headings));
        set(a.black_and_white !== undefined, () => (pl.blackAndWhite = !!a.black_and_white));
        set(has(a.first_page_number), () => (pl.firstPageNumber = Number(a.first_page_number)));
        const hf = pl.headersFooters.defaultForAllPages;
        const hfMap = {
          header_left: "leftHeader",
          header_center: "centerHeader",
          header_right: "rightHeader",
          footer_left: "leftFooter",
          footer_center: "centerFooter",
          footer_right: "rightFooter",
        };
        for (const [k, prop] of Object.entries(hfMap)) set(a[k] !== undefined, () => (hf[prop] = String(a[k])));
        set(!!a.clear_page_breaks, () => {
          ws.horizontalPageBreaks.removePageBreaks();
          ws.verticalPageBreaks.removePageBreaks();
        });
        for (const row of a.page_breaks_before_rows || []) set(true, () => ws.horizontalPageBreaks.add(`A${row}`));
        for (const col of a.page_breaks_before_columns || []) set(true, () => ws.verticalPageBreaks.add(`${String(col).toUpperCase()}1`));
        await ctx.sync();

        pl.load(PL_PROPS);
        await ctx.sync();
        const current = {
          sheet: ws.name,
          orientation: pl.orientation,
          paper_size: pl.paperSize,
          margins_cm: {
            top: toCm(pl.topMargin),
            bottom: toCm(pl.bottomMargin),
            left: toCm(pl.leftMargin),
            right: toCm(pl.rightMargin),
            header: toCm(pl.headerMargin),
            footer: toCm(pl.footerMargin),
          },
          center_horizontally: pl.centerHorizontally,
          center_vertically: pl.centerVertically,
          zoom: pl.zoom,
          print_gridlines: pl.printGridlines,
          print_headings: pl.printHeadings,
        };
        if (!changed) return current;
        const wsName = ws.name;
        return {
          result: { updated: changed, current },
          summary: `Mengatur tata letak cetak sheet "${wsName}"`,
          undo: () =>
            Excel.run(async (c) => {
              const p = c.workbook.worksheets.getItem(wsName).pageLayout;
              for (const k of Object.keys(before)) {
                if (k === "zoom" || before[k] === undefined || before[k] === null) continue;
                p[k] = before[k];
              }
              if (before.zoom) p.zoom = before.zoom;
              await c.sync();
            }),
        };
      }),
    {
      mutating: true,
      describe: (a) => (Object.keys(a).filter((k) => k !== "sheet").length ? "Mengatur tata letak cetak" : "Membaca pengaturan cetak"),
    }
  );

  // =====================================================================
  // 2. Kelola sheet
  // =====================================================================
  const BAD_SHEET_CHARS = /[\\/?*[\]:]/;

  register(
    {
      name: "manage_sheet",
      description:
        "Rename, recolor the tab, hide/unhide, move, activate or copy a worksheet. Position is 1-based (1 = first tab).",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Current sheet name. Default: active sheet" },
          new_name: { type: "string", description: "Max 31 chars, no \\ / ? * [ ] :" },
          tab_color: { type: "string", description: "Hex color, or 'none' to remove" },
          visibility: { type: "string", enum: ["Visible", "Hidden", "VeryHidden"] },
          position: { type: "integer", description: "1-based tab position" },
          activate: { type: "boolean" },
          copy: { type: "boolean", description: "Make a copy of the sheet (placed at the end)" },
          copy_name: { type: "string", description: "Name for the copy" },
        },
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const ws = H.getSheet(ctx, a.sheet);
        ws.load("name,tabColor,visibility,position");
        await ctx.sync();
        const before = { name: ws.name, tabColor: ws.tabColor, visibility: ws.visibility, position: ws.position };

        if (a.copy) {
          const cp = ws.copy("End");
          if (a.copy_name) cp.name = a.copy_name;
          cp.load("name,id");
          await ctx.sync();
          const id = cp.id;
          return {
            result: { copied_from: before.name, new_sheet: cp.name },
            summary: `Menyalin sheet "${before.name}" menjadi "${cp.name}"`,
            undo: () =>
              Excel.run(async (c) => {
                c.workbook.worksheets.getItem(id).delete();
                await c.sync();
              }),
          };
        }

        const changes = [];
        if (a.new_name) {
          const nn = String(a.new_name).trim();
          if (nn.length > 31 || BAD_SHEET_CHARS.test(nn) || !nn) throw new Error("Nama sheet maks. 31 karakter dan tidak boleh berisi \\ / ? * [ ] :");
          ws.name = nn;
          changes.push(`nama → "${nn}"`);
        }
        if (a.tab_color !== undefined) {
          ws.tabColor = String(a.tab_color).toLowerCase() === "none" ? "" : a.tab_color;
          changes.push("warna tab");
        }
        if (a.visibility) {
          ws.visibility = a.visibility;
          changes.push(a.visibility === "Visible" ? "ditampilkan" : "disembunyikan");
        }
        if (a.position) {
          ws.position = Math.max(0, Number(a.position) - 1);
          changes.push(`posisi → ${a.position}`);
        }
        if (a.activate) {
          ws.activate();
          changes.push("diaktifkan");
        }
        ws.load("name,id");
        await ctx.sync();
        const id = ws.id;
        return {
          result: { sheet: ws.name, changes },
          summary: `Sheet "${before.name}": ${changes.join(", ") || "tidak ada perubahan"}`,
          undo: () =>
            Excel.run(async (c) => {
              const w = c.workbook.worksheets.getItem(id);
              if (a.new_name) w.name = before.name;
              if (a.tab_color !== undefined) w.tabColor = before.tabColor || "";
              if (a.visibility) w.visibility = before.visibility;
              if (a.position) w.position = before.position;
              await c.sync();
            }),
        };
      }),
    {
      mutating: true,
      describe: (a) =>
        a.copy ? `Menyalin sheet ${a.sheet || "aktif"}` : a.new_name ? `Mengganti nama sheet menjadi "${a.new_name}"` : `Mengatur sheet ${a.sheet || "aktif"}`,
    }
  );

  register(
    {
      name: "delete_sheet",
      description: "Delete a worksheet permanently. The user is always asked to approve. Check with trace_formula/find_values first if other sheets may refer to it.",
      parameters: { type: "object", properties: { sheet: { type: "string" } }, required: ["sheet"] },
    },
    async ({ sheet }) =>
      Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(sheet);
        ws.load("name");
        await ctx.sync();
        const n = ws.name;
        ws.delete();
        await ctx.sync();
        return { result: { deleted_sheet: n }, summary: `Menghapus sheet "${n}"` };
      }),
    { mutating: true, alwaysApprove: true, describe: (a) => `Menghapus sheet "${a.sheet}"` }
  );

  // =====================================================================
  // 3. Sembunyikan / kelompokkan baris & kolom
  // =====================================================================
  register(
    {
      name: "hide_or_group",
      description:
        "Hide/unhide rows or columns, or group/ungroup them (outline) and collapse/expand groups. Use row addresses like '5:10' or column addresses like 'C:F'.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          action: { type: "string", enum: ["hide", "unhide", "group", "ungroup", "collapse", "expand"] },
        },
        required: ["address", "action"],
      },
    },
    async ({ address, sheet, action }) => {
      const { ref } = H.splitAddress(address, sheet);
      const byCols = H.WHOLE_COLS.test(ref);
      const byRows = !byCols;
      const groupBy = byRows ? "ByRows" : "ByColumns";
      const apply = (range, act) => {
        switch (act) {
          case "hide":
          case "unhide":
            if (byRows) range.rowHidden = act === "hide";
            else range.columnHidden = act === "hide";
            break;
          case "group": range.group(groupBy); break;
          case "ungroup": range.ungroup(groupBy); break;
          case "collapse": range.hideGroupDetails(groupBy); break;
          case "expand": range.showGroupDetails(groupBy); break;
          default: throw new Error("action tidak dikenal: " + act);
        }
      };
      const inverse = { hide: "unhide", unhide: "hide", group: "ungroup", ungroup: "group", collapse: "expand", expand: "collapse" }[action];
      return Excel.run(async (ctx) => {
        const range = H.getRange(ctx, address, sheet);
        range.load("address");
        apply(range, action);
        await ctx.sync();
        const addr = range.address;
        const label = { hide: "Menyembunyikan", unhide: "Menampilkan", group: "Mengelompokkan", ungroup: "Melepas kelompok", collapse: "Menciutkan", expand: "Membuka" }[action];
        return {
          result: { [action]: addr },
          summary: `${label} ${byRows ? "baris" : "kolom"} ${addr}`,
          undo: () =>
            Excel.run(async (c) => {
              const s = H.splitAddress(addr);
              apply(c.workbook.worksheets.getItem(s.sheetName).getRange(s.ref), inverse);
              await c.sync();
            }),
        };
      });
    },
    {
      mutating: true,
      describe: (a) =>
        `${{ hide: "Menyembunyikan", unhide: "Menampilkan", group: "Mengelompokkan", ungroup: "Melepas kelompok", collapse: "Menciutkan", expand: "Membuka" }[a.action] || a.action} ${a.address}`,
    }
  );

  // =====================================================================
  // 4. Salin / pindah range
  // =====================================================================
  register(
    {
      name: "copy_range",
      description:
        "Copy a range to another place (like Copy + Paste Special): everything, only values, only formats (format painter) or only formulas; optionally transpose. With move=true the cells are cut and moved instead.",
      parameters: {
        type: "object",
        properties: {
          source: { type: "string", description: "e.g. 'Sheet1!A1:D10'" },
          destination: { type: "string", description: "Top-left cell of the destination, e.g. 'Sheet2!B2'" },
          sheet: { type: "string", description: "Sheet for addresses without a sheet name" },
          what: { type: "string", enum: ["all", "values", "formats", "formulas"], description: "Default all" },
          skip_blanks: { type: "boolean" },
          transpose: { type: "boolean" },
          move: { type: "boolean" },
        },
        required: ["source", "destination"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const src = H.getRange(ctx, a.source, a.sheet);
        src.load("address,rowCount,columnCount");
        if (a.move) src.load(H.SNAP_PROPS);
        await ctx.sync();
        const rows = a.transpose ? src.columnCount : src.rowCount;
        const cols = a.transpose ? src.rowCount : src.columnCount;
        const target = H.getRange(ctx, a.destination, a.sheet).getCell(0, 0).getResizedRange(rows - 1, cols - 1);
        target.load("address," + H.SNAP_PROPS);
        await ctx.sync();
        const before = H.snapshotOf(target);
        const srcBefore = a.move ? H.snapshotOf(src) : null;
        const tAddr = target.address;
        const sAddr = src.address;
        if (a.move) {
          src.moveTo(target.getCell(0, 0));
          await ctx.sync();
          return {
            result: { moved: sAddr, to: tAddr },
            summary: `Memindahkan ${sAddr} ke ${tAddr}`,
            undo: () =>
              Excel.run(async (c) => {
                const t = H.splitAddress(tAddr);
                const s = H.splitAddress(sAddr);
                c.workbook.worksheets
                  .getItem(t.sheetName)
                  .getRange(t.ref)
                  .moveTo(c.workbook.worksheets.getItem(s.sheetName).getRange(s.ref.split(":")[0]));
                // Isi tujuan yang tertimpa dikembalikan; sumber ditulis terakhir bila keduanya bertumpuk.
                H.writeSnapshot(c.workbook.worksheets.getItem(t.sheetName).getRange(t.ref), before);
                H.writeSnapshot(c.workbook.worksheets.getItem(s.sheetName).getRange(s.ref), srcBefore);
                await c.sync();
              }),
          };
        }
        const type = { all: "All", values: "Values", formats: "Formats", formulas: "Formulas" }[a.what || "all"] || "All";
        target.copyFrom(src, type, !!a.skip_blanks, !!a.transpose);
        await ctx.sync();
        return {
          result: { copied: sAddr, to: tAddr, what: type },
          summary: `Menyalin ${type === "All" ? "" : type.toLowerCase() + " "}${sAddr} ke ${tAddr}`,
          undo: type === "Formats" ? null : () => H.restoreFormulas(tAddr, before),
        };
      }),
    { mutating: true, describe: (a) => `${a.move ? "Memindahkan" : "Menyalin"} ${a.source} ke ${a.destination}` }
  );

  // =====================================================================
  // 5. Hyperlink
  // =====================================================================
  register(
    {
      name: "set_hyperlink",
      description: "Add a hyperlink to a cell (web URL, email 'mailto:', or a place in this workbook via document_reference like 'Sheet2!A1'), or remove hyperlinks.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          url: { type: "string" },
          document_reference: { type: "string" },
          text: { type: "string", description: "Text to display" },
          tooltip: { type: "string" },
          remove: { type: "boolean" },
        },
        required: ["address"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const range = H.getRange(ctx, a.address, a.sheet);
        range.load("address," + H.SNAP_PROPS);
        await ctx.sync();
        const addr = range.address;
        const before = H.snapshotOf(range);
        if (a.remove) {
          range.clear("RemoveHyperlinks");
          await ctx.sync();
          return { result: { removed_hyperlinks: addr }, summary: `Menghapus hyperlink di ${addr}` };
        }
        if (!a.url && !a.document_reference) throw new Error("Isi url atau document_reference.");
        const link = {};
        if (a.url) link.address = a.url;
        if (a.document_reference) link.documentReference = a.document_reference;
        if (a.text) link.textToDisplay = a.text;
        if (a.tooltip) link.screenTip = a.tooltip;
        range.getCell(0, 0).hyperlink = link;
        await ctx.sync();
        return {
          result: { hyperlink: addr, target: a.url || a.document_reference },
          summary: `Menambah hyperlink di ${addr}`,
          undo: () =>
            Excel.run(async (c) => {
              const s = H.splitAddress(addr);
              const r = c.workbook.worksheets.getItem(s.sheetName).getRange(s.ref);
              r.clear("RemoveHyperlinks");
              H.writeSnapshot(r, before);
              await c.sync();
            }),
        };
      }),
    { mutating: true, describe: (a) => (a.remove ? `Menghapus hyperlink ${a.address}` : `Menambah hyperlink di ${a.address}`) }
  );

  // =====================================================================
  // 6. Named range
  // =====================================================================
  register(
    {
      name: "manage_named_range",
      description: "List, add or delete workbook-level named ranges (Name Manager). refers_to like '=Data!$A$2:$A$100' or a constant/formula.",
      parameters: {
        type: "object",
        properties: {
          action: { type: "string", enum: ["list", "add", "delete"] },
          name: { type: "string", description: "No spaces; must not look like a cell address" },
          refers_to: { type: "string" },
          comment: { type: "string" },
        },
        required: ["action"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const names = ctx.workbook.names;
        if (a.action === "list") {
          names.load("items/name,items/formula,items/comment,items/visible");
          await ctx.sync();
          return { names: names.items.map((n) => ({ name: n.name, refers_to: n.formula, comment: n.comment })) };
        }
        if (!a.name) throw new Error("name wajib diisi.");
        if (a.action === "add") {
          if (!a.refers_to) throw new Error("refers_to wajib diisi.");
          const ref = String(a.refers_to).startsWith("=") ? a.refers_to : "=" + a.refers_to;
          names.add(a.name, ref, a.comment || "");
          await ctx.sync();
          return {
            result: { added_name: a.name, refers_to: ref },
            summary: `Membuat named range ${a.name} = ${ref}`,
            undo: () =>
              Excel.run(async (c) => {
                c.workbook.names.getItem(a.name).delete();
                await c.sync();
              }),
          };
        }
        if (a.action === "delete") {
          const item = names.getItem(a.name);
          item.load("formula,comment");
          await ctx.sync();
          const f = item.formula;
          const cm = item.comment;
          item.delete();
          await ctx.sync();
          return {
            result: { deleted_name: a.name },
            summary: `Menghapus named range ${a.name}`,
            undo: () =>
              Excel.run(async (c) => {
                c.workbook.names.add(a.name, f, cm || "");
                await c.sync();
              }),
          };
        }
        throw new Error("action tidak dikenal.");
      }),
    {
      mutating: true,
      describe: (a) => (a.action === "list" ? "Melihat daftar named range" : a.action === "add" ? `Membuat named range ${a.name}` : `Menghapus named range ${a.name}`),
    }
  );

  // =====================================================================
  // 7. Proteksi sheet (tanpa password)
  // =====================================================================
  register(
    {
      name: "protect_sheet",
      description:
        "Protect or unprotect a sheet WITHOUT a password (the user can add a password manually in Excel: Review > Protect Sheet). Before protecting, use format_range locked=false on input cells that must stay editable.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          protect: { type: "boolean", description: "true = protect, false = unprotect" },
          allow_format_cells: { type: "boolean" },
          allow_format_columns: { type: "boolean" },
          allow_format_rows: { type: "boolean" },
          allow_insert_rows: { type: "boolean" },
          allow_delete_rows: { type: "boolean" },
          allow_sort: { type: "boolean" },
          allow_autofilter: { type: "boolean" },
          allow_pivot_tables: { type: "boolean" },
          allow_select_locked_cells: { type: "boolean", description: "Default true" },
        },
        required: ["protect"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const ws = H.getSheet(ctx, a.sheet);
        ws.load("name");
        ws.protection.load("protected");
        await ctx.sync();
        const wsName = ws.name;
        if (!a.protect) {
          if (!ws.protection.protected) return { result: { sheet: wsName, note: "Sheet memang tidak diproteksi." }, summary: `Sheet "${wsName}" tidak diproteksi` };
          try {
            ws.protection.unprotect();
            await ctx.sync();
          } catch (e) {
            throw new Error("Sheet diproteksi dengan password. Buka proteksinya manual di Excel: Review > Unprotect Sheet.");
          }
          return { result: { unprotected: wsName }, summary: `Membuka proteksi sheet "${wsName}"` };
        }
        if (ws.protection.protected) return { result: { sheet: wsName, note: "Sheet sudah diproteksi." }, summary: `Sheet "${wsName}" sudah diproteksi` };
        const opt = {
          allowFormatCells: !!a.allow_format_cells,
          allowFormatColumns: !!a.allow_format_columns,
          allowFormatRows: !!a.allow_format_rows,
          allowInsertRows: !!a.allow_insert_rows,
          allowDeleteRows: !!a.allow_delete_rows,
          allowSort: !!a.allow_sort,
          allowAutoFilter: !!a.allow_autofilter,
          allowPivotTables: !!a.allow_pivot_tables,
          selectionMode: a.allow_select_locked_cells === false ? "Unlocked" : "Normal",
        };
        ws.protection.protect(opt);
        await ctx.sync();
        return {
          result: { protected: wsName, options: opt },
          summary: `Memproteksi sheet "${wsName}" (tanpa password)`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).protection.unprotect();
              await c.sync();
            }),
        };
      }),
    { mutating: true, describe: (a) => `${a.protect ? "Memproteksi" : "Membuka proteksi"} sheet ${a.sheet || "aktif"}` }
  );

  // =====================================================================
  // 8. Komentar
  // =====================================================================
  register(
    {
      name: "comments",
      description: "List all comments in the workbook, add a comment to a cell, or delete the comment of a cell.",
      parameters: {
        type: "object",
        properties: {
          action: { type: "string", enum: ["list", "add", "delete"] },
          address: { type: "string", description: "Cell, for add/delete" },
          sheet: { type: "string" },
          text: { type: "string" },
        },
        required: ["action"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const comments = ctx.workbook.comments;
        if (a.action === "list") {
          comments.load("items/content,items/authorName,items/resolved");
          await ctx.sync();
          const locs = comments.items.map((c) => {
            const l = c.getLocation();
            l.load("address");
            return l;
          });
          await ctx.sync();
          return {
            count: comments.items.length,
            comments: comments.items.slice(0, 200).map((c, i) => ({ cell: locs[i].address, text: c.content, author: c.authorName, resolved: c.resolved })),
          };
        }
        if (!a.address) throw new Error("address wajib diisi.");
        const cell = H.getRange(ctx, a.address, a.sheet).getCell(0, 0);
        cell.load("address");
        await ctx.sync();
        const addr = cell.address;
        if (a.action === "add") {
          if (!a.text) throw new Error("text wajib diisi.");
          comments.add(cell, a.text);
          await ctx.sync();
          return {
            result: { comment_added: addr },
            summary: `Menambah komentar di ${addr}`,
            undo: () =>
              Excel.run(async (c) => {
                const s = H.splitAddress(addr);
                c.workbook.comments.getItemByCell(c.workbook.worksheets.getItem(s.sheetName).getRange(s.ref)).delete();
                await c.sync();
              }),
          };
        }
        if (a.action === "delete") {
          const item = comments.getItemByCell(cell);
          item.load("content");
          await ctx.sync();
          const old = item.content;
          item.delete();
          await ctx.sync();
          return {
            result: { comment_deleted: addr },
            summary: `Menghapus komentar di ${addr}`,
            undo: () =>
              Excel.run(async (c) => {
                const s = H.splitAddress(addr);
                c.workbook.comments.add(c.workbook.worksheets.getItem(s.sheetName).getRange(s.ref), old);
                await c.sync();
              }),
          };
        }
        throw new Error("action tidak dikenal.");
      }),
    {
      mutating: true,
      describe: (a) => (a.action === "list" ? "Membaca komentar" : a.action === "add" ? `Menambah komentar di ${a.address}` : `Menghapus komentar di ${a.address}`),
    }
  );

  // =====================================================================
  // 9. Cari & ganti
  // =====================================================================
  // Cari & ganti bisa merakit rumus sepotong demi sepotong, jadi setiap perubahan pada rumus
  // (atau teks yang berubah menjadi rumus) wajib disetujui.
  async function cekGanti(a) {
    // Wildcard Excel: * dan ? ; ~ membuat karakter berikutnya harfiah.
    const harfiah = (ch) => ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const pola = String(a.find).replace(/~([*?~])|([*?])|([\s\S])/g, (_, lepas, liar, biasa) => (lepas ? harfiah(lepas) : liar === "*" ? "[\\s\\S]*" : liar ? "[\\s\\S]" : harfiah(biasa)));
    const re = new RegExp(a.whole_cell ? `^(?:${pola})$` : pola, a.match_case ? "g" : "gi");
    return Excel.run(async (ctx) => {
      const ranges = await scopeRanges(ctx, a.address, a.sheet);
      ranges.forEach((r) => r.load("formulas"));
      await ctx.sync();
      for (const r of ranges) {
        for (const isi of r.formulas.flat()) {
          const lama = String(isi);
          const baru = lama.replace(re, () => String(a.replace ?? ""));
          if (baru === lama) continue;
          if (H.isFormula(lama) || /^\s*[=+@]/.test(baru) || (/^\s*-/.test(baru) && H.rumusKeLuar(baru))) return `"${lama}" menjadi "${baru}"`;
        }
      }
      return null;
    });
  }

  register(
    {
      name: "find_replace",
      description: "Find and replace text in cells (values and formulas), like Ctrl+H. Scope: a range, one sheet, or the whole workbook (default).",
      parameters: {
        type: "object",
        properties: {
          find: { type: "string" },
          replace: { type: "string" },
          address: { type: "string" },
          sheet: { type: "string" },
          match_case: { type: "boolean" },
          whole_cell: { type: "boolean", description: "Only cells whose entire content matches" },
        },
        required: ["find", "replace"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const ranges = await scopeRanges(ctx, a.address, a.sheet);
        const snaps = await snapshot(ctx, ranges);
        const results = ranges.map((r) => r.replaceAll(a.find, a.replace ?? "", { completeMatch: !!a.whole_cell, matchCase: !!a.match_case }));
        await ctx.sync();
        const total = results.reduce((s, x) => s + (x.value || 0), 0);
        return {
          result: { replaced: total, find: a.find, replace: a.replace },
          summary: `Mengganti "${a.find}" → "${a.replace}" (${total} sel)`,
          undo: total ? restoreAll(snaps) : null,
        };
      }),
    { mutating: true, approvalCheck: cekGanti, describe: (a) => `Mengganti "${a.find}" dengan "${a.replace}"` }
  );

  // =====================================================================
  // 10. Hapus duplikat
  // =====================================================================
  register(
    {
      name: "remove_duplicates",
      description: "Remove duplicate rows from a range, comparing the given columns (letters or header names; default all columns).",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          columns: { type: "array", items: { type: "string" }, description: "Column letters or header names" },
          has_headers: { type: "boolean", description: "Default true" },
        },
        required: ["address"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const range = H.getRange(ctx, a.address, a.sheet);
        range.load("address,values,columnCount," + H.SNAP_PROPS);
        await ctx.sync();
        const headers = a.has_headers !== false;
        let idx = [];
        if (Array.isArray(a.columns) && a.columns.length) {
          idx = a.columns.map((c) =>
            /^[A-Za-z]{1,3}$/.test(c) && !(headers && range.values[0].some((h) => String(h).toLowerCase() === String(c).toLowerCase()))
              ? H.resolveColumnIndex({ column: c }, range.address, range.values[0])
              : H.resolveColumnIndex({ header: c }, range.address, range.values[0])
          );
        } else idx = Array.from({ length: range.columnCount }, (_, i) => i);
        const before = H.snapshotOf(range);
        const addr = range.address;
        const res = range.removeDuplicates(idx, headers);
        res.load("removed,uniqueRemaining");
        await ctx.sync();
        return {
          result: { range: addr, removed: res.removed, unique_remaining: res.uniqueRemaining },
          summary: `Menghapus ${res.removed} baris duplikat di ${addr}`,
          undo: res.removed ? () => H.restoreFormulas(addr, before) : null,
        };
      }),
    { mutating: true, describe: (a) => `Menghapus duplikat di ${a.address}` }
  );

  // =====================================================================
  // 11. Autofill
  // =====================================================================
  register(
    {
      name: "autofill",
      description:
        "Fill down/right like dragging the fill handle: copies formulas (adjusting references) or continues series (numbers, dates, months, weekdays). destination must include the source.",
      parameters: {
        type: "object",
        properties: {
          source: { type: "string", description: "e.g. 'D2' or 'A2:A3' (pattern)" },
          destination: { type: "string", description: "e.g. 'D2:D100'" },
          sheet: { type: "string" },
          type: {
            type: "string",
            enum: ["FillDefault", "FillCopy", "FillSeries", "FillFormats", "FillValues", "FillDays", "FillWeekdays", "FillMonths", "FillYears", "LinearTrend", "GrowthTrend", "FlashFill"],
            description: "Default FillDefault",
          },
        },
        required: ["source", "destination"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const src = H.getRange(ctx, a.source, a.sheet);
        const dst = H.getRange(ctx, a.destination, a.sheet);
        dst.load("address," + H.SNAP_PROPS);
        await ctx.sync();
        const before = H.snapshotOf(dst);
        const addr = dst.address;
        src.autoFill(dst, a.type || "FillDefault");
        await ctx.sync();
        return {
          result: { filled: addr, type: a.type || "FillDefault" },
          summary: `Autofill ${a.source} → ${addr}`,
          undo: () => H.restoreFormulas(addr, before),
        };
      }),
    { mutating: true, describe: (a) => `Autofill ${a.source} ke ${a.destination}` }
  );

  // =====================================================================
  // 12. Kalkulasi
  // =====================================================================
  register(
    {
      name: "calculation",
      description: "Read or change the calculation mode (Automatic/Manual) and/or recalculate the workbook now.",
      parameters: {
        type: "object",
        properties: {
          mode: { type: "string", enum: ["Automatic", "AutomaticExceptTables", "Manual"] },
          recalculate: { type: "string", enum: ["Recalculate", "Full"], description: "Full = recalculate everything" },
        },
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const app = ctx.workbook.application;
        app.load("calculationMode");
        await ctx.sync();
        const before = app.calculationMode;
        if (a.mode) app.calculationMode = a.mode;
        if (a.recalculate) app.calculate(a.recalculate);
        await ctx.sync();
        app.load("calculationMode");
        await ctx.sync();
        if (!a.mode && !a.recalculate) return { calculation_mode: before };
        return {
          result: { calculation_mode: app.calculationMode, recalculated: !!a.recalculate },
          summary: a.mode ? `Mode kalkulasi: ${app.calculationMode}` : "Menghitung ulang workbook",
          undo: a.mode
            ? () =>
                Excel.run(async (c) => {
                  c.workbook.application.calculationMode = before;
                  await c.sync();
                })
            : null,
        };
      }),
    { mutating: true, describe: (a) => (a.mode ? `Mode kalkulasi ${a.mode}` : a.recalculate ? "Menghitung ulang" : "Membaca mode kalkulasi") }
  );

  // =====================================================================
  // 13. Ubah tabel Excel
  // =====================================================================
  register(
    {
      name: "modify_table",
      description:
        "Change an existing Excel table: rename, style, total row, banded rows/columns, filter buttons, highlight first/last column, add a calculated column (structured references like =[@Qty]*[@Harga]), resize, or convert back to a normal range.",
      parameters: {
        type: "object",
        properties: {
          table: { type: "string", description: "Table name" },
          new_name: { type: "string" },
          style: { type: "string", description: "e.g. TableStyleMedium2, TableStyleLight9" },
          show_totals: { type: "boolean" },
          show_banded_rows: { type: "boolean" },
          show_banded_columns: { type: "boolean" },
          show_filter_button: { type: "boolean" },
          highlight_first_column: { type: "boolean" },
          highlight_last_column: { type: "boolean" },
          add_column_name: { type: "string" },
          add_column_formula: { type: "string" },
          resize_to: { type: "string", description: "New full table range incl. header, e.g. 'A1:F200'" },
          convert_to_range: { type: "boolean" },
        },
        required: ["table"],
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem(a.table);
        t.load("name,style,showTotals,showBandedRows,showBandedColumns,showFilterButton,highlightFirstColumn,highlightLastColumn");
        await ctx.sync();
        const before = {
          name: t.name,
          style: t.style,
          showTotals: t.showTotals,
          showBandedRows: t.showBandedRows,
          showBandedColumns: t.showBandedColumns,
          showFilterButton: t.showFilterButton,
          highlightFirstColumn: t.highlightFirstColumn,
          highlightLastColumn: t.highlightLastColumn,
        };
        if (a.convert_to_range) {
          t.convertToRange();
          await ctx.sync();
          return { result: { converted_to_range: before.name }, summary: `Mengubah tabel ${before.name} menjadi range biasa` };
        }
        const map = {
          style: "style",
          show_totals: "showTotals",
          show_banded_rows: "showBandedRows",
          show_banded_columns: "showBandedColumns",
          show_filter_button: "showFilterButton",
          highlight_first_column: "highlightFirstColumn",
          highlight_last_column: "highlightLastColumn",
        };
        const changes = [];
        for (const [k, p] of Object.entries(map)) {
          if (a[k] !== undefined) {
            t[p] = a[k];
            changes.push(k);
          }
        }
        if (a.resize_to) {
          t.resize(H.splitAddress(a.resize_to).ref);
          changes.push("resize");
        }
        let addedCol = null;
        if (a.add_column_name) {
          const col = t.columns.add(null, null, a.add_column_name);
          col.load("name");
          if (a.add_column_formula) {
            const body = col.getDataBodyRange();
            body.load("rowCount");
            await ctx.sync();
            const f = a.add_column_formula.startsWith("=") ? a.add_column_formula : "=" + a.add_column_formula;
            body.formulas = Array.from({ length: body.rowCount }, () => [f]);
          }
          await ctx.sync();
          addedCol = col.name;
          changes.push(`kolom "${addedCol}"`);
        }
        if (a.new_name) {
          t.name = a.new_name;
          changes.push(`nama → ${a.new_name}`);
        }
        t.load("name");
        await ctx.sync();
        const finalName = t.name;
        return {
          result: { table: finalName, changes },
          summary: `Mengubah tabel ${before.name}: ${changes.join(", ") || "tidak ada perubahan"}`,
          undo: () =>
            Excel.run(async (c) => {
              const tb = c.workbook.tables.getItem(finalName);
              if (addedCol) tb.columns.getItem(addedCol).delete();
              for (const p of Object.values(map)) tb[p] = before[p];
              tb.name = before.name;
              await c.sync();
            }),
        };
      }),
    { mutating: true, describe: (a) => (a.convert_to_range ? `Mengubah tabel ${a.table} menjadi range` : `Mengubah tabel ${a.table}`) }
  );

  // =====================================================================
  // 14. Ubah grafik
  // =====================================================================
  register(
    {
      name: "modify_chart",
      description:
        "Change an existing chart: title, chart type, legend position, data labels, axis titles, size (points), position, series colors, or delete it. If 'chart' is omitted, the first chart on the sheet is used.",
      parameters: {
        type: "object",
        properties: {
          chart: { type: "string", description: "Chart name (see get_workbook_overview)" },
          sheet: { type: "string" },
          title: { type: "string" },
          chart_type: {
            type: "string",
            enum: ["ColumnClustered", "ColumnStacked", "BarClustered", "BarStacked", "Line", "LineMarkers", "Pie", "Doughnut", "Area", "XYScatter"],
          },
          legend_position: { type: "string", enum: ["Top", "Bottom", "Left", "Right", "None"] },
          data_labels: { type: "boolean" },
          x_axis_title: { type: "string" },
          y_axis_title: { type: "string" },
          width: { type: "number" },
          height: { type: "number" },
          position: { type: "string", description: "Top-left cell, e.g. 'H2'" },
          series_colors: { type: "array", items: { type: "string" }, description: "Hex colors, in series order" },
          delete: { type: "boolean" },
        },
      },
    },
    async (a) =>
      Excel.run(async (ctx) => {
        const ws = H.getSheet(ctx, a.sheet);
        const ch = a.chart ? ws.charts.getItem(a.chart) : ws.charts.getItemAt(0);
        ch.load("name");
        await ctx.sync();
        const cName = ch.name;
        if (a.delete) {
          ch.delete();
          await ctx.sync();
          return { result: { deleted_chart: cName }, summary: `Menghapus grafik ${cName}` };
        }
        const changes = [];
        if (a.title !== undefined) {
          ch.title.text = a.title;
          ch.title.visible = !!a.title;
          changes.push("judul");
        }
        if (a.chart_type) {
          ch.chartType = a.chart_type;
          changes.push("jenis");
        }
        if (a.legend_position) {
          if (a.legend_position === "None") ch.legend.visible = false;
          else {
            ch.legend.visible = true;
            ch.legend.position = a.legend_position;
          }
          changes.push("legenda");
        }
        if (a.data_labels !== undefined) {
          ch.dataLabels.showValue = !!a.data_labels;
          changes.push("label data");
        }
        if (a.x_axis_title !== undefined) {
          ch.axes.categoryAxis.title.text = a.x_axis_title;
          changes.push("judul sumbu X");
        }
        if (a.y_axis_title !== undefined) {
          ch.axes.valueAxis.title.text = a.y_axis_title;
          changes.push("judul sumbu Y");
        }
        if (a.width) ch.width = a.width;
        if (a.height) ch.height = a.height;
        if (a.width || a.height) changes.push("ukuran");
        if (a.position) {
          ch.setPosition(H.splitAddress(a.position).ref);
          changes.push("posisi");
        }
        if (Array.isArray(a.series_colors) && a.series_colors.length) {
          ch.series.load("items");
          await ctx.sync();
          a.series_colors.forEach((col, i) => {
            if (ch.series.items[i]) ch.series.items[i].format.fill.setSolidColor(col);
          });
          changes.push("warna seri");
        }
        await ctx.sync();
        return { result: { chart: cName, changes }, summary: `Mengubah grafik ${cName}: ${changes.join(", ")}` };
      }),
    { mutating: true, describe: (a) => (a.delete ? `Menghapus grafik ${a.chart || ""}` : `Mengubah grafik ${a.chart || ""}`) }
  );

  // =====================================================================
  // 15. Sisipkan gambar lampiran ke sheet (mis. logo)
  // =====================================================================
  register(
    {
      name: "insert_image",
      description: "Insert an image the user attached (e.g. a logo or stamp) into the sheet, placed at a cell. Size in points keeps the aspect ratio if only width or height is given.",
      parameters: {
        type: "object",
        properties: {
          name: { type: "string", description: "Attachment name of the image" },
          address: { type: "string", description: "Top-left cell, e.g. 'A1'" },
          sheet: { type: "string" },
          width: { type: "number" },
          height: { type: "number" },
        },
        required: ["name", "address"],
      },
    },
    async (a) => {
      const att = window.Attachments && window.Attachments.get(a.name);
      if (!att || att.kind !== "image") throw new Error(`Gambar "${a.name}" tidak ada di lampiran.`);
      const base64 = att.dataUrl.slice(att.dataUrl.indexOf(",") + 1);
      return Excel.run(async (ctx) => {
        const cell = H.getRange(ctx, a.address, a.sheet).getCell(0, 0);
        cell.load("left,top,address");
        const ws = cell.worksheet;
        ws.load("name");
        await ctx.sync();
        const shape = ws.shapes.addImage(base64);
        shape.left = cell.left;
        shape.top = cell.top;
        shape.lockAspectRatio = true;
        if (a.width) shape.width = a.width;
        else if (a.height) shape.height = a.height;
        shape.load("id,width,height");
        await ctx.sync();
        const id = shape.id;
        const wsName = ws.name;
        return {
          result: { image: a.name, at: cell.address, width: r1(shape.width), height: r1(shape.height) },
          summary: `Menyisipkan gambar ${a.name} di ${cell.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).shapes.getItem(id).delete();
              await c.sync();
            }),
        };
      });
    },
    { mutating: true, describe: (a) => `Menyisipkan gambar ${a.name} di ${a.address}` }
  );
})();
