// CSV / TSV reading and writing with delimiter and encoding detection.
import { Sheet, Workbook, newSheet, key, updateExtent, Value, Cell, CsvOptions } from "./model";
import { parseInput, locale, Locale } from "./numfmt";
import { Package } from "../docx/zip";
import { emptyStyles } from "./xlsx-read";
import { StyleResolver } from "./render-style";

export type { CsvOptions };

export function decodeBytes(bytes: Uint8Array): { text: string; encoding: string; bom: boolean } {
  const bom = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
  if (bom) return { text: new TextDecoder("utf-8").decode(bytes.subarray(3)), encoding: "utf-8", bom: true };
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return { text: new TextDecoder("utf-16le").decode(bytes.subarray(2)), encoding: "utf-16le", bom: true };
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return { text: new TextDecoder("utf-16be").decode(bytes.subarray(2)), encoding: "utf-16be", bom: true };
  try {
    return { text: new TextDecoder("utf-8", { fatal: true }).decode(bytes), encoding: "utf-8", bom: false };
  } catch {
    // Not valid UTF-8: Turkish Windows exports are usually Windows-1254.
    return { text: new TextDecoder("windows-1254").decode(bytes), encoding: "windows-1254", bom: false };
  }
}

/** Pick the delimiter whose field count is most consistent over the first lines (title lines and decimal commas tolerated). */
export function detectDelimiter(text: string): string {
  const lines: string[] = [];
  let pos = 0;
  while (lines.length < 40 && pos < text.length) { let nl = text.indexOf("\n", pos); if (nl < 0) nl = text.length; const line = text.slice(pos, nl).replace(/\r$/, ""); pos = nl + 1; if (line.trim()) lines.push(line); }
  const dec = locale().decimal;
  let best = dec === "," ? ";" : ",", bestScore = -1;
  for (const d of [",", ";", "\t", "|"]) {
    const counts = lines.map((l) => countOutsideQuotes(l, d)).filter((n) => n > 0);
    if (!counts.length) continue;
    const freq = new Map<number, number>();
    for (const n of counts) freq.set(n, (freq.get(n) || 0) + 1);
    let mode = 0, modeN = 0;
    for (const [n, f] of freq) if (f > modeN || (f === modeN && n > mode)) { mode = n; modeN = f; }
    let score = modeN * 10 + Math.min(mode, 9) + counts.length;
    if (d === dec) score -= 8; // splitting on the locale's decimal separator is unlikely to be right
    if (score > bestScore) { bestScore = score; best = d; }
  }
  return best;
}

let cp1254: Map<string, number> | null = null;
/** Encode CSV text in the encoding the file was read with (Windows-1254 stays Windows-1254); falls back to UTF-8 when a character does not fit. */
export function encodeCsv(text: string, encoding: string, bom: boolean): Uint8Array {
  if (encoding === "windows-1254") {
    if (!cp1254) { cp1254 = new Map(); const dec = new TextDecoder("windows-1254"); for (let b = 0; b < 256; b++) cp1254.set(dec.decode(new Uint8Array([b])), b); }
    const out = new Uint8Array(text.length);
    let n = 0, lossy = false;
    for (const ch of text) { const b = cp1254.get(ch); if (b === undefined) { lossy = true; break; } out[n++] = b; }
    if (!lossy) return out.subarray(0, n);
    bom = true;   // Excel takes a file without a mark for Windows-1254, which this no longer is
  }
  if (encoding === "utf-16le") { const buf = new Uint8Array(2 + text.length * 2); buf[0] = 0xff; buf[1] = 0xfe; for (let i = 0; i < text.length; i++) { const code = text.charCodeAt(i); buf[2 + i * 2] = code & 0xff; buf[3 + i * 2] = code >> 8; } return buf; }
  const enc = new TextEncoder().encode(text);
  if (!bom) return enc;
  const out = new Uint8Array(enc.length + 3); out.set([0xef, 0xbb, 0xbf]); out.set(enc, 3);
  return out;
}

function countOutsideQuotes(line: string, d: string): number {
  let n = 0, q = false;
  for (const ch of line) { if (ch === '"') q = !q; else if (ch === d && !q) n++; }
  return n;
}

/**
 * RFC 4180 parser (quotes, doubled quotes, embedded newlines). A quote only opens a field at its
 * start, and only if it is closed again: a stray inch mark must not swallow the rows after it.
 */
export function parseCsv(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let i = 0, q = false, start = true, opened = 0;
  const lastQuote = text.lastIndexOf('"');
  const n = text.length;
  for (;;) {
    if (i >= n) {
      if (!q) break;
      q = false; field = '"'; i = opened + 1; continue;   // never closed: the quote was part of the text
    }
    const ch = text[i];
    if (q) {
      let j = text.indexOf('"', i);
      if (j < 0) j = n;
      if (j > i) { field += text.slice(i, j); i = j; continue; }
      if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
      q = false; i++; continue;
    }
    if (ch === '"' && start && i < lastQuote) { q = true; opened = i; start = false; i++; continue; }
    if (ch === delimiter) { row.push(field); field = ""; start = true; i++; continue; }
    if (ch === "\r") { if (text[i + 1] !== "\n") { row.push(field); rows.push(row); row = []; field = ""; start = true; } i++; continue; } // CRLF or classic Mac CR
    if (ch === "\n") { row.push(field); rows.push(row); row = []; field = ""; start = true; i++; continue; }
    // fast path: consume a run of plain characters
    start = false;
    let j = i + 1;
    while (j < n) { const c = text[j]; if (c === delimiter || c === "\n" || c === "\r") break; j++; }
    field += text.slice(i, j);
    i = j;
  }
  if (field !== "" || row.length) { row.push(field); rows.push(row); }
  return rows;
}

/** Digits that are a name rather than an amount: leading zeros (phone numbers, codes) and barcodes. */
export function isIdText(s: string): boolean { return /^(0\d+|\d{13,})$/.test(s); }

/** Convert a text field to a typed value; numbers keep a format when they carry separators/dates. */
function typedValue(s: string, loc: Locale, formats: Map<string, number>, wb: Workbook): { v: Value; s: number } {
  if (s === "") return { v: null, s: 0 };
  // Keep leading zeros / identifiers as text (barcodes, IDs)
  if (isIdText(s)) return { v: s, s: 0 };
  if ((/^[\d.,\s+%₺$€£-]+$/.test(s) || /^[\d.,\s+-]+\s*(TL|TRY|USD|EUR|GBP)$/i.test(s)) && /\d/.test(s)) {
    const p = parseInput(s, loc);
    if (typeof p.value === "number") return { v: p.value, s: p.format ? styleFor(p.format, formats, wb) : 0 };
    return { v: s, s: 0 };
  }
  if (/^\d{4}-\d{2}-\d{2}/.test(s) || /^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}/.test(s)) {
    const p = parseInput(s, loc);
    if (typeof p.value === "number") return { v: p.value, s: p.format ? styleFor(p.format, formats, wb) : 0 };
  }
  if (/^(true|false)$/i.test(s)) return { v: s.toLowerCase() === "true", s: 0 };
  return { v: s, s: 0 };
}

function styleFor(code: string, cache: Map<string, number>, wb: Workbook): number {
  let idx = cache.get(code);
  if (idx !== undefined) return idx;
  // add a numFmt + xf
  let fmtId = 0;
  for (const [id, c] of wb.styles.numFmts) if (c === code) fmtId = id;
  if (!fmtId) {
    const builtin = Object.entries({ "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "h:mm": 20, "h:mm:ss": 21, "@": 49 }).find(([c]) => c === code);
    if (builtin) fmtId = builtin[1];
    else { fmtId = 164; for (const id of wb.styles.numFmts.keys()) fmtId = Math.max(fmtId, id + 1); wb.styles.numFmts.set(fmtId, code); }
  }
  idx = wb.styles.xfs.length;
  wb.styles.xfs.push({ numFmtId: fmtId, fontId: 0, fillId: 0, borderId: 0, xfId: 0, alignment: null, protection: null, applyNumberFormat: true });
  cache.set(code, idx);
  return idx;
}

/** Build a one-sheet workbook from CSV bytes. */
export function csvToWorkbook(bytes: Uint8Array, name: string): Workbook {
  const { text, encoding, bom } = decodeBytes(bytes);
  const delimiter = detectDelimiter(text);
  const rows = parseCsv(text, delimiter);
  // a file name may hold characters, or a length, that a sheet name may not
  const wb = blankWorkbook(name.replace(/\.(csv|tsv|txt)$/i, "").replace(/[\[\]:*?/\\]+/g, " ").slice(0, 31).replace(/^[\s']+|[\s']+$/g, "") || "Sheet1");
  wb.kind = "csv";
  wb.csvOptions = { delimiter, encoding, bom, ...layoutOf(text, rows, delimiter) };
  const sheet = wb.sheets[0];
  const loc = locale();
  const fmtCache = new Map<string, number>();
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    for (let c = 0; c < row.length; c++) {
      const s = row[c];
      if (s === "") continue;
      const tv = typedValue(s, loc, fmtCache, wb);
      if (tv.v === null) continue;
      const cell: Cell = { v: tv.v, s: tv.s };
      // 1.50, true or 2024-1-5 would come out as 1,5, TRUE and 2024-01-05: remember how the file wrote it
      const plain = typeof tv.v === "boolean" ? s === String(tv.v).toUpperCase() : Number.isInteger(tv.v) && String(tv.v) === s;
      if (typeof tv.v !== "string" && !plain) cell.csv = { v: tv.v, s: tv.s, text: s };
      sheet.cells.set(key(r, c), cell);
      updateExtent(sheet, r, c);
    }
  }
  wb.csvOptions.trailing = Math.max(0, rows.reduce((m, row) => Math.max(m, row.length), 0) - (sheet.maxCol + 1));
  // Header row frozen by default for viewing.
  if (sheet.maxRow > 0) { sheet.freeze = { rows: 1, cols: 0 }; sheet.autoFreeze = true; }
  return wb;
}

export function blankWorkbook(sheetName = "Sheet1"): Workbook {
  const pkg = Package.empty();
  const sheet = newSheet(sheetName, 1, "rId1", "xl/worksheets/sheet1.xml");
  sheet.view.tabSelected = true;
  sheet.dirty = true;
  return {
    sheets: [sheet], active: 0, date1904: false, definedNames: [], styles: emptyStyles(), sst: [], sstRaw: [], sstIndex: new Map(),
    themeColors: ["000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"],
    pkg, workbookPart: "xl/workbook.xml", workbookXml: "", workbookRels: "", calcChainPart: null, stylesPart: "xl/styles.xml", sstPart: null, path: null, kind: "xlsx",
  };
}

/** How the file was laid out, so saving it changes only what was edited. */
function layoutOf(text: string, rows: string[][], delimiter: string): Partial<CsvOptions> {
  const nl = /\r\n|\n|\r/.exec(text);
  const blank = (row: string[]) => row.length === 1 && row[0] === "";
  const full = rows.filter((r) => !blank(r));
  // Quoted fields that did not need it, by kind: \u0001 needed it, \u0002 has a space, \u0003 neither, \u0004 is empty
  const part = text.length > 400_000 ? text.slice(0, text.lastIndexOf("\n", 400_000) + 1) : text;
  const kinds = part.replace(/"(?:[^"]|"")*"/g, (f) => { const s = f.slice(1, -1); return !s ? "\u0004" : /["\r\n]/.test(s) || s.includes(delimiter) ? "\u0001" : s.includes(" ") ? "\u0002" : "\u0003"; });
  const cut = part.length < text.length && kinds.includes('"') ? kinds.slice(0, kinds.indexOf('"')) : kinds;   // stopped inside a field
  const bare = cut.split(delimiter).join("").replace(/[\u0001-\u0004\r\n]/g, "");   // what stands outside quotes
  return {
    quoteEmpty: kinds.includes("\u0004"), quoteSpaces: kinds.includes("\u0002") && !/[\u0003 ]/.test(kinds),
    eol: nl ? nl[0] : "\r\n", finalEol: /[\r\n]$/.test(text) || !text, pad: full.length > 0 && full.every((r) => r.length === full[0].length),
    blankLines: rows.some(blank), quoteAll: !bare && /[\u0002\u0003]/.test(cut),
  };
}

/** Text of a cell in a CSV file: as the file had it while nobody has changed it, otherwise as displayed. */
export function csvCellText(cell: Cell | undefined, styles: StyleResolver): string {
  if (!cell) return "";
  if (cell.csv && cell.f === undefined && cell.v === cell.csv.v && cell.s === cell.csv.s) return cell.csv.text;
  if (typeof cell.v === "string") return cell.v;
  return styles.render(cell, styles.get(cell.s)).text;
}

/** Serialize a sheet to CSV text. `layout` is the original file's; without it, blank cells at the end of a row are left out. */
export function sheetToCsv(sheet: Sheet, delimiter: string, render: (r: number, c: number) => string, layout?: CsvOptions): string {
  const lines: string[] = [];
  const all = !!layout?.quoteAll, spaces = !!layout?.quoteSpaces, blank = all && layout?.quoteEmpty ? '""' : "";
  const needsQuote = (s: string) => all || (spaces && s.includes(" ")) || s.includes(delimiter) || s.includes('"') || s.includes("\n") || s.includes("\r");
  const width = layout?.pad ? sheet.maxCol + 1 + (layout.trailing || 0) : 0;
  for (let r = 0; r <= sheet.maxRow; r++) {
    const fields: string[] = [];
    let last = -1;
    for (let c = 0; c <= sheet.maxCol; c++) {
      const cell = sheet.cells.get(key(r, c));
      const s = cell ? render(r, c) : "";
      fields.push(s === "" ? blank : needsQuote(s) ? '"' + s.replace(/"/g, '""') + '"' : s);
      if (s !== "") last = c;
    }
    if (last < 0 && (!width || layout?.blankLines)) { lines.push(""); continue; }
    while (fields.length < width) fields.push(blank);
    lines.push((width ? fields : fields.slice(0, last + 1)).join(delimiter));
  }
  const eol = layout?.eol || "\r\n";
  return lines.join(eol) + (layout?.finalEol === false ? "" : eol);
}
