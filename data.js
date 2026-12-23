"use strict";

// Pure spreadsheet operations. No document, network or storage access here.
const CleanSheet = (() => {
  const limits = { bytes: 10000000, rows: 50000, columns: 200, cells: 500000, history: 8 };
  const number = n => n.toLocaleString("en-US");
  const count = (n, noun) => number(n) + " " + noun + (n === 1 ? "" : "s");
  const pad = n => String(n).padStart(2, "0");

  function requireLibrary(kind) {
    const missing = kind === "csv" ? !globalThis.Papa?.parse || !globalThis.Papa?.unparse
      : !globalThis.XLSX?.read || !globalThis.XLSX?.write;
    if (missing) {
      throw new Error((kind === "csv" ? "Papa Parse" : "SheetJS") +
        " could not load. Reload the page or restore the vendor folder beside index.html.");
    }
  }

  function checkShape(height, width) {
    if (height > limits.rows + 1 || width > limits.columns || height * width > limits.cells) {
      throw new Error("This table is too large. Split it into sheets of at most 50,000 data rows, 200 columns and 500,000 cells including headers.");
    }
  }

  function tableFromRows(rows, dates = null) {
    if (!rows.length || rows.every(row => row.every(value => value === ""))) {
      throw new Error("This sheet is empty. Choose a sheet with headers and data.");
    }
    if (rows.length === 1) {
      throw new Error("Only a header row was found. Add a data row or choose another sheet.");
    }
    const width = rows.reduce((n, row) => Math.max(n, row.length), 0);
    checkShape(rows.length, width);
    // Keep extra cells, even those beyond the last named header.
    for (const row of rows) while (row.length < width) row.push("");
    return { headers: rows[0], rows: rows.slice(1), dates };
  }

  // Count separators outside quoted fields over the first 24 records.
  // Header voting helps when one record has a different number of cells.
  function dialect(text) {
    const choices = [",", ";", "\t"];
    const records = [];
    let fields = [0, 0, 0], quoted = false, newline = "";
    for (let i = 0; i < text.length && records.length < 24; i++) {
      const ch = text[i];
      if (ch === '"') {
        if (quoted && text[i + 1] === '"') i++;
        else quoted = !quoted;
      } else if (!quoted) {
        if (ch === "\r" || ch === "\n") {
          const pair = ch === "\r" && text[i + 1] === "\n";
          if (!newline) newline = pair ? "\r\n" : ch;
          if (pair) i++;
          records.push(fields);
          fields = [0, 0, 0];
        } else {
          const column = choices.indexOf(ch);
          if (column !== -1) fields[column]++;
        }
      }
    }
    if (fields.some(Boolean)) records.push(fields);
    const scores = choices.map((_, i) => {
      const header = records[0]?.[i] || 0;
      return (header ? 4 : 0) + records.reduce((n, r) =>
        n + (r[i] ? 2 + (r[i] === header ? 1 : 0) : 0), 0);
    });
    return { delimiter: choices[scores.indexOf(Math.max(...scores))], newline: newline || "\n" };
  }

  function readCsv(bytes) {
    requireLibrary("csv");
    if (bytes.includes(0)) throw new Error("This file may be binary or UTF-16. Save it as a UTF-8 CSV and try again.");
    let text;
    const warnings = [];
    try {
      text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch {
      text = new TextDecoder().decode(bytes);
      warnings.push("Some bytes are not UTF-8. Re-export the original as UTF-8 CSV before relying on these values.");
    }
    if (!warnings.length && /\uFFFD|Ã[\u0080-\u00bf]|â€|Â /.test(text)) {
      warnings.push("Some characters look incorrectly encoded. Check the preview or re-export as UTF-8 CSV.");
    }
    if (!text.trim()) throw new Error("This CSV is empty. Choose a file with a header and data.");
    const { delimiter, newline } = dialect(text);
    const rows = [];
    let width = 0, cursor = -1;
    Papa.parse(text, {
      delimiter, newline, header: false, dynamicTyping: false, skipEmptyLines: false,
      step(result) {
        if (result.errors.length) {
          throw new Error("Broken CSV quotes near record " + (rows.length + 1) +
            ". Close each quoted field or export a fresh CSV.");
        }
        const row = result.data;
        // Papa emits one extra empty record for a final line ending.
        if (result.meta.cursor === cursor && cursor === text.length && text.endsWith(newline)) return;
        cursor = result.meta.cursor;
        width = Math.max(width, row.length);
        checkShape(rows.length + 1, width);
        rows.push(row);
      }
    });
    checkShape(rows.length, width);
    const uneven = rows.some(row => row.length !== width && row.some(Boolean));
    if (uneven) warnings.push("Row lengths differ. All extra values were kept and missing cells are shown as blanks.");
    return { table: tableFromRows(rows), warnings, delimiter };
  }

  // Check the ZIP directory before allowing an XLSX to expand in memory.
  function checkArchive(bytes) {
    const protectedFile = "This workbook may be password-protected or in an older format. Save an unprotected .xlsx copy and try again.";
    const damaged = "This XLSX looks damaged. Open the original in Excel and save a fresh .xlsx copy.";
    if ([208,207,17,224,161,177,26,225].every((b, i) => bytes[i] === b)) throw new Error(protectedFile);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const u16 = i => view.getUint16(i, true);
    const u32 = i => view.getUint32(i, true);
    let end = bytes.length - 22;
    if (end < 0 || u32(0) !== 0x04034b50) throw new Error(damaged);
    while (end >= Math.max(0, bytes.length - 65557) && u32(end) !== 0x06054b50) end--;
    if (end < 0 || u32(end) !== 0x06054b50) throw new Error(damaged);
    let offset = u32(end + 16), size = 0;
    const entries = u16(end + 10);
    if (entries > 4096) throw new Error("This workbook has too many parts. Export one sheet as a CSV.");
    for (let n = 0; n < entries; n++) {
      if (offset + 46 > end || u32(offset) !== 0x02014b50) throw new Error(damaged);
      if (u16(offset + 8) & 1) throw new Error(protectedFile);
      size += u32(offset + 24);
      if (size > 32000000) throw new Error("This workbook expands beyond 32 MB. Save a smaller workbook or export a single sheet as CSV.");
      offset += 46 + u16(offset + 28) + u16(offset + 30) + u16(offset + 32);
    }
  }

  function readBook(bytes, index) {
    requireLibrary("xlsx");
    try {
      return XLSX.read(bytes, index === undefined
        ? { type: "array", bookSheets: true }
        : { type: "array", sheets: index, cellDates: false, cellNF: true,
            cellText: true, cellHTML: false, cellFormula: true, WTF: false });
    } catch (error) {
      if (/password|encrypt|protected/i.test(error.message)) {
        throw new Error("This workbook is protected. Save an unprotected copy in Excel and try again.");
      }
      throw new Error("Cannot read this workbook. Save the original as a new XLSX or UTF-8 CSV.");
    }
  }

  function sheetNames(bytes) {
    checkArchive(bytes);
    const names = readBook(bytes).SheetNames;
    if (!names?.length) throw new Error("This workbook has no sheets. Choose another XLSX.");
    return names;
  }

  function readSheet(bytes, index) {
    const book = readBook(bytes, index);
    const name = book.SheetNames[index];
    const sheet = book.Sheets?.[name];
    if (!sheet?.["!ref"]) throw new Error("This sheet is empty. Choose a different sheet or workbook.");
    const range = XLSX.utils.decode_range(sheet["!ref"]);
    const height = range.e.r + 1, width = range.e.c + 1;
    checkShape(height, width);
    const rows = [], dates = [], warnings = ["Long numbers already rounded by Excel cannot be recovered."];
    const use1904 = !!book.Workbook?.WBProps?.date1904;
    let formulas = false, literal = false;
    for (let r = 0; r < height; r++) {
      const row = [], serialDates = {};
      for (let c = 0; c < width; c++) {
        const cell = sheet[XLSX.utils.encode_cell({ r, c })];
        if (cell?.f) formulas = true;
        if (cell?.f && cell.v == null) {
          row.push("=" + cell.f);
          literal = true;
        } else {
          // Excel's General display often shortens intact IDs to scientific
          // notation. Keep the underlying digits, but respect custom zero masks.
          const general = cell?.t === "n" && (!cell.z || /^(general|@)$/i.test(cell.z));
          const text = general ? String(cell.v) : (cell?.w ?? String(cell?.v ?? ""));
          row.push(text);
        }
        if (r > 0 && cell?.t === "n" && cell.z && XLSX.SSF.is_date(cell.z) &&
            /[dy]/i.test(cell.z.replace(/"[^"]*"/g, ""))) {
          const parts = XLSX.SSF.parse_date_code(cell.v, { date1904: use1904 });
          if (parts) serialDates[c] = parts.y + "-" + pad(parts.m) + "-" + pad(parts.d);
        }
      }
      if (r > 0) dates.push(Object.keys(serialDates).length ? serialDates : null);
      rows.push(row);
    }
    if (formulas) warnings.push("Formulas are never run. Saved results are shown where available.");
    if (literal) warnings.push("Formulas without saved results are displayed as text.");
    return { table: tableFromRows(rows, dates), warnings };
  }

  // A change creates a new table, sharing all untouched rows with its parent.
  function mapCells(table, transform) {
    let changes = 0;
    const rows = table.rows.map((row, r) => {
      let next = row;
      row.forEach((value, c) => {
        const result = transform(value, r, c);
        if (result === value) return;
        if (next === row) next = row.slice();
        next[c] = result;
        changes++;
      });
      return next;
    });
    return { rows, changes };
  }

  function trim(table) {
    // Never match newline characters, even inside quoted multi-line fields.
    const clean = value => value.replace(/[^\S\r\n]+/g, (space, offset, text) => {
      const atEdge = !offset || offset + space.length === text.length ||
        /[\r\n]/.test(text[offset - 1]) || /[\r\n]/.test(text[offset + space.length]);
      return atEdge ? "" : space.length > 1 ? " " : space;
    });
    const { rows, changes } = mapCells(table, clean);
    const headers = table.headers.map(clean);
    const total = changes + headers.filter((name, i) => name !== table.headers[i]).length;
    return { table: { ...table, headers, rows }, changed: total > 0, trimmed: total,
      message: total ? "Trimmed " + count(total, "cell") + "." : "No extra spaces found. Nothing changed." };
  }

  function selectRows(table, keep) {
    const rows = [], dates = table.dates ? [] : null;
    table.rows.forEach((row, r) => {
      if (!keep(row)) return;
      rows.push(row);
      if (dates) dates.push(table.dates[r]);
    });
    return { ...table, rows, dates };
  }

  function duplicates(table) {
    const seen = new Set();
    const next = selectRows(table, row => {
      const key = JSON.stringify(row);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    const removed = table.rows.length - next.rows.length;
    return { table: next, changed: removed > 0, removed, message: removed
      ? "Removed " + count(removed, "duplicate row") + ". Kept the first copy."
      : "No duplicate rows found. Nothing changed." };
  }

  function empty(table) {
    const next = selectRows(table, row => row.some(value => value !== ""));
    const kept = [];
    table.headers.forEach((header, c) => {
      if (header !== "" || next.rows.some(row => row[c] !== "")) kept.push(c);
    });
    if (!kept.length) throw new Error("Every cell is blank. Nothing was removed.");
    const removedRows = table.rows.length - next.rows.length;
    const removedColumns = table.headers.length - kept.length;
    if (removedColumns) {
      const project = row => kept.map(c => row[c]);
      next.headers = project(table.headers);
      next.rows = next.rows.map(project);
      if (next.dates) next.dates = next.dates.map(row => row && project(row));
    }
    const changed = removedRows + removedColumns > 0;
    return { table: next, changed, removedRows, removedColumns, message: changed
      ? "Removed " + count(removedRows, "empty row") + " and " + count(removedColumns, "empty column") + "."
      : "No empty rows or unnamed empty columns found. Nothing changed." };
  }

  // Removing empty rows first keeps blank rows out of the duplicate count.
  // Return a single result so the whole operation takes one Undo.
  function quick(table) {
    const spaced = trim(table);
    const blanks = empty(spaced.table);
    const unique = duplicates(blanks.table);
    const { trimmed } = spaced;
    const { removedRows, removedColumns } = blanks;
    const repeated = unique.removed;
    const changed = spaced.changed || blanks.changed || unique.changed;
    const changes = [];
    if (trimmed) changes.push(count(trimmed, "cell") + " trimmed");
    if (repeated) changes.push(count(repeated, "duplicate row") + " removed");
    if (removedRows) changes.push(count(removedRows, "blank row") + " removed");
    if (removedColumns) changes.push(count(removedColumns, "empty column") + " removed");
    return {
      table: changed ? unique.table : table, changed,
      trimmed, repeated, removedRows, removedColumns,
      message: changed ? changes.join(" · ") + "." : "No extra spaces, duplicate rows or empty data found."
    };
  }

  function names(table) {
    const used = new Set();
    const headers = table.headers.map((name, c) => {
      const base = name.normalize("NFC").toLowerCase().replace(/[^\p{L}\p{M}\p{N}]+/gu, "_")
        .replace(/^_+|_+$/g, "") || "column_" + (c + 1);
      let result = base;
      for (let k = 2; used.has(result); k++) result = base + "_" + k;
      used.add(result);
      return result;
    });
    const total = headers.filter((value, c) => value !== table.headers[c]).length;
    return { table: { ...table, headers }, changed: total > 0, message: total
      ? "Renamed " + count(total, "column") + "." : "Column names are already clean. Nothing changed." };
  }

  // Calendar arithmetic only. No Date parsing, UTC offsets or locale guesses.
  function dateValue(value, order) {
    const input = value.trim();
    const iso = /^(\d{4})([-/.])(\d{1,2})\2(\d{1,2})$/.exec(input);
    const local = /^(\d{1,2})([-/.])(\d{1,2})\2(\d{4})$/.exec(input);
    let year, month, day;
    if (iso) {
      year = +iso[1]; month = +iso[3]; day = +iso[4];
    } else if (local) {
      year = +local[4];
      const first = +local[1], second = +local[3];
      if (!first || !second || !year || (first > 12 && second > 12)) return null;
      if (first <= 12 && second <= 12 && first !== second && !order) return "ambiguous";
      const dayFirst = first > 12 || (second <= 12 && order === "day");
      day = dayFirst ? first : second;
      month = dayFirst ? second : first;
    } else return null;
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const days = [0,31,leap ? 29 : 28,31,30,31,30,31,31,30,31,30,31];
    if (year < 1 || month < 1 || month > 12 || day < 1 || day > days[month]) return null;
    return String(year).padStart(4, "0") + "-" + pad(month) + "-" + pad(day);
  }

  function ambiguousExample(table, columns) {
    for (let r = 0; r < table.rows.length; r++) {
      for (const c of columns) {
        if (!table.dates?.[r]?.[c] && dateValue(table.rows[r][c]) === "ambiguous") return table.rows[r][c].trim();
      }
    }
    return "";
  }

  function dates(table, columns, order) {
    if (!columns.length) throw new Error("Select at least one date column.");
    const selected = new Set(columns);
    const invalid = new Set();
    const { rows, changes } = mapCells(table, (value, r, c) => {
      if (!selected.has(c) || !value.trim()) return value;
      const date = dateValue(table.dates?.[r]?.[c] ?? value, order);
      if (date === "ambiguous") throw new Error("Choose day-first or month-first for ambiguous dates.");
      if (!date) invalid.add(r + 2);
      return date || value;
    });
    return { table: { ...table, rows }, changed: changes > 0, invalid: [...invalid],
      message: (changes ? "Formatted " + count(changes, "date") + "." : "No dates changed.") +
        (invalid.size ? " Invalid dates were left unchanged in " + count(invalid.size, "row") + "." : "") };
  }

  function session(original) {
    let current = original;
    const history = [];
    return {
      get table() { return current; },
      get canUndo() { return history.length > 0; },
      get changed() { return current !== original; },
      apply(result) {
        if (!result.changed) return;
        if (history.length >= limits.history) history.shift();
        history.push(current);
        current = result.table;
      },
      undo() { if (history.length) current = history.pop(); },
      reset() { current = original; history.length = 0; }
    };
  }

  // Treat signed decimal/scientific numbers as numbers, never as expressions.
  function protectCsv(value) {
    if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value)) return value;
    const unsafe = /^[\s\u0000-\u001f\u007f\u200b-\u200f\ufeff]*[=+@\-＝＋＠－]/u.test(value)
      || /^[\t\r\n]/.test(value);
    return unsafe ? "'" + value : value;
  }

  function csvOutput(table) {
    requireLibrary("csv");
    let protectedCount = 0;
    const safe = row => row.map(value => {
      const result = protectCsv(value);
      if (result !== value) protectedCount++;
      return result;
    });
    const text = Papa.unparse([safe(table.headers), ...table.rows.map(safe)], {
      quotes: true, newline: "\r\n", delimiter: ",", escapeFormulae: false
    });
    return { data: "\uFEFF" + text, protectedCount };
  }

  function xlsxOutput(table) {
    requireLibrary("xlsx");
    // Supplying only strings makes even an initial "=" a literal Excel text cell.
    for (const row of [table.headers, ...table.rows]) {
      if (row.some(v => v.length > 32767)) {
        throw new Error("A cell exceeds Excel’s 32,767 character limit. Download CSV to keep the full text.");
      }
    }
    const sheet = XLSX.utils.aoa_to_sheet([table.headers, ...table.rows], { dense: true });
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "Cleaned");
    return XLSX.write(book, { type: "array", bookType: "xlsx", compression: true });
  }

  return { limits, number, count, readCsv, sheetNames, readSheet, quick, trim, duplicates,
    empty, names, dates, previewDate: dateValue, ambiguousExample, session, protectCsv, csvOutput, xlsxOutput };
})();
if (typeof window !== "undefined") window.CleanSheetCore = CleanSheet;
if (typeof module !== "undefined" && module.exports) module.exports = CleanSheet;
