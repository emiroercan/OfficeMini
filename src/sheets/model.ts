// Workbook model for the Sheets editor. Cells are stored sparsely per sheet in a
// Map keyed by row*MAXC+col (0-based); everything the editor does not model is
// kept as raw XML blocks so the file round-trips.
import type { Package } from "../docx/zip";

export const MAXC = 16384;      // Excel column limit (XFD)
export const MAXR = 1048576;    // Excel row limit

export interface CellError { e: string; }
export type Value = number | string | boolean | CellError | null;

export interface Cell {
  v: Value;                 // value or, for formulas, the cached/computed result
  f?: string;               // formula text without the leading "="
  s: number;                // style index into Styles.xfs (0 = default)
  sh?: { si: number; ref?: string; master?: boolean }; // shared formula group (only from files)
  arr?: string;             // array formula range (preserved, not evaluated)
  rich?: string;            // raw <is>/<si> rich-text XML when the string had formatting runs (written only while it still says what `v` says)
  rawF?: string;            // <f> element we do not model (what-if data tables), written back as it was
  vm?: number;              // entry in the value metadata: what the value stands for, such as a picture in the cell
  cm?: number;              // entry in the cell metadata: the formula fills as many cells as it needs
  /** CSV: the field as the file had it. Written back while the value and format are still these, so an untouched cell never changes. */
  csv?: { v: Value; s: number; text: string };
}

export interface RowInfo { height?: number; hidden?: boolean; style?: number; customHeight?: boolean; level?: number; }
export interface ColInfo { min: number; max: number; width?: number; hidden?: boolean; style?: number; customWidth?: boolean; bestFit?: boolean; level?: number; }

export interface Range { r1: number; c1: number; r2: number; c2: number; }

export interface Hyperlink { ref: string; rId?: string; target?: string; location?: string; display?: string; tooltip?: string; }

export interface RawBlock { name: string; xml: string; }

export interface SheetView {
  showGridLines: boolean;
  zoom: number;              // percent
  tabSelected: boolean;
  topLeft?: string;          // topLeftCell
  active?: string;           // active cell
  selection?: string;        // sqref
  rightToLeft?: boolean;
  extra?: string;            // other <sheetView> attributes from the file (showZeros, view, ...), kept as they were
}

export interface Sheet {
  name: string;
  sheetId: number;
  rId: string;
  part: string;              // "xl/worksheets/sheet1.xml"
  state: "visible" | "hidden" | "veryHidden";
  cells: Map<number, Cell>;
  rows: Map<number, RowInfo>;
  cols: ColInfo[];
  merges: Range[];
  freeze: { rows: number; cols: number } | null;
  autoFreeze: boolean;       // freeze added by us for viewing only (not saved)
  view: SheetView;
  defaultRowHeight: number;  // points
  defaultColWidth: number;   // character units
  autoFilter: Range | null;
  hyperlinks: Hyperlink[];
  tabColor: string | null;
  maxRow: number;            // 0-based, -1 when empty
  maxCol: number;
  rawBlocks: RawBlock[];     // unmodelled worksheet children, in document order
  rawRootAttrs: string;      // original <worksheet ...> attributes
  relsXml: string | null;    // original sheet rels part text
  dirty: boolean;            // needs regeneration on save
  hiddenRowsByFilter: Set<number>; // rows hidden by the in-app filter (not persisted as hidden)
  dirtyRows: Set<number>;    // rows whose cells changed since the grid last measured automatic heights
  formulaKeys?: Set<number>; // keys of formula cells (maintained by applyCellChanges; undefined = rebuild on next recalc)
  tabColorChanged?: boolean; // the user picked a tab colour (otherwise the original <tabColor>, theme or indexed, is kept)
}

// ---- styles -----------------------------------------------------------------

export interface Color { rgb?: string; theme?: number; tint?: number; indexed?: number; auto?: boolean; }
export interface Font { name: string; size: number; bold: boolean; italic: boolean; underline: string | null; strike: boolean; color: Color | null; family?: number; scheme?: string; charset?: number; raw?: string; }
export interface Fill { patternType: string; fg: Color | null; bg: Color | null; raw?: string; }
export interface BorderSide { style: string; color: Color | null; }
export interface Border { left: BorderSide | null; right: BorderSide | null; top: BorderSide | null; bottom: BorderSide | null; diagonal: BorderSide | null; diagonalUp?: boolean; diagonalDown?: boolean; raw?: string; }
export interface Alignment { horizontal?: string; vertical?: string; wrapText?: boolean; indent?: number; textRotation?: number; shrinkToFit?: boolean; readingOrder?: number; }
export interface Xf {
  numFmtId: number; fontId: number; fillId: number; borderId: number; xfId: number;
  alignment: Alignment | null;
  protection: { locked?: boolean; hidden?: boolean } | null;
  applyNumberFormat?: boolean; applyFont?: boolean; applyFill?: boolean; applyBorder?: boolean; applyAlignment?: boolean; applyProtection?: boolean;
  quotePrefix?: boolean;
}

export interface Styles {
  numFmts: Map<number, string>;
  fonts: Font[];
  fills: Fill[];
  borders: Border[];
  cellStyleXfs: Xf[];
  xfs: Xf[];
  rawTail: RawBlock[];       // cellStyles, dxfs, tableStyles, colors, extLst kept verbatim
  rootAttrs: string;
}

export const DEFAULT_FONT: Font = { name: "Calibri", size: 11, bold: false, italic: false, underline: null, strike: false, color: null };

/** `ref` is in file notation: English function names, "," separators, _xlfn. prefixes. */
export interface DefinedName { name: string; ref: string; localSheetId: number | null; hidden: boolean; raw: string; sheet?: Sheet | null; }

export interface CsvOptions {
  delimiter: string; encoding: string; bom: boolean;
  eol?: string;              // line ending of the file (CRLF for a new one)
  finalEol?: boolean;        // the last line ended with a line ending
  pad?: boolean;             // every line had the same number of fields: write them all, empty ones too
  trailing?: number;         // empty columns to the right of the data
  blankLines?: boolean;      // the file had fully blank lines (written blank, not as a row of delimiters)
  quoteAll?: boolean;        // every field was in quotes
  quoteEmpty?: boolean;      // ... the empty ones too
  quoteSpaces?: boolean;     // fields with a space in them were in quotes
}

export interface Workbook {
  sheets: Sheet[];
  active: number;
  date1904: boolean;
  definedNames: DefinedName[];
  styles: Styles;
  sst: string[];             // plain text of shared strings
  sstRaw: string[];          // original <si> XML (for rich text round trip)
  sstIndex: Map<string, number>;
  themeColors: string[];     // 12 scheme colours RRGGBB (dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink)
  pkg: Package;
  workbookPart: string;
  workbookXml: string;
  workbookRels: string;
  calcChainPart: string | null;
  stylesPart: string;
  sstPart: string | null;
  path: string | null;
  kind: "xlsx" | "csv";
  csvOptions?: CsvOptions;
  removed?: { part: string; rId: string }[];   // sheets deleted in this session (parts to drop on save)
}

// ---- A1 helpers -------------------------------------------------------------

export function key(r: number, c: number): number { return r * MAXC + c; }
export function rowOf(k: number): number { return Math.floor(k / MAXC); }
export function colOf(k: number): number { return k % MAXC; }

export function colName(c: number): string {
  let s = "";
  c += 1;
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s;
}
export function colIndex(name: string): number {
  let n = 0;
  for (let i = 0; i < name.length; i++) n = n * 26 + (name.charCodeAt(i) - 64);
  return n - 1;
}

export interface RefParts { sheet: string | null; r1: number; c1: number; r2: number; c2: number; absR1: boolean; absC1: boolean; absR2: boolean; absC2: boolean; isRange: boolean; colOnly?: boolean; rowOnly?: boolean; }

const REF_RE = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.À-￿]+))!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?$/i;
const COL_RANGE_RE = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.À-￿]+))!)?(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})$/i;
const ROW_RANGE_RE = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.À-￿]+))!)?(\$?)(\d+):(\$?)(\d+)$/;

/** Put the corners of a reference in order; each "$" stays with its own coordinate. */
export function normRef(r: RefParts): RefParts {
  if (r.r1 > r.r2) { [r.r1, r.r2] = [r.r2, r.r1]; [r.absR1, r.absR2] = [r.absR2, r.absR1]; }
  if (r.c1 > r.c2) { [r.c1, r.c2] = [r.c2, r.c1]; [r.absC1, r.absC2] = [r.absC2, r.absC1]; }
  return r;
}
/** Parse "A1", "$A$1:B2", "A:C", "2:5", each with an optional sheet prefix. Null when it is not a cell that exists (A0, XFE1). */
export function parseRef(text: string): RefParts | null {
  const sheetOf = (m: RegExpExecArray) => (m[1] ? m[1].replace(/''/g, "'") : m[2] || null);
  const ok = (r: RefParts): RefParts | null => (r.r1 >= 0 && r.r2 < MAXR && r.c1 >= 0 && r.c2 < MAXC ? r : null);
  let m = REF_RE.exec(text);
  if (m) {
    const sheet = sheetOf(m);
    const c1 = colIndex(m[4].toUpperCase()), r1 = parseInt(m[6], 10) - 1;
    if (m[8]) return ok(normRef({ sheet, r1, c1, r2: parseInt(m[10], 10) - 1, c2: colIndex(m[8].toUpperCase()), absC1: !!m[3], absR1: !!m[5], absC2: !!m[7], absR2: !!m[9], isRange: true }));
    return ok({ sheet, r1, c1, r2: r1, c2: c1, absC1: !!m[3], absR1: !!m[5], absC2: !!m[3], absR2: !!m[5], isRange: false });
  }
  m = COL_RANGE_RE.exec(text);
  if (m) return ok(normRef({ sheet: sheetOf(m), r1: 0, c1: colIndex(m[4].toUpperCase()), r2: MAXR - 1, c2: colIndex(m[6].toUpperCase()), absC1: !!m[3], absR1: true, absC2: !!m[5], absR2: true, isRange: true, colOnly: true }));
  m = ROW_RANGE_RE.exec(text);
  if (m) return ok(normRef({ sheet: sheetOf(m), r1: parseInt(m[4], 10) - 1, c1: 0, r2: parseInt(m[6], 10) - 1, c2: MAXC - 1, absC1: true, absR1: !!m[3], absC2: true, absR2: !!m[5], isRange: true, rowOnly: true }));
  return null;
}

export function cellRef(r: number, c: number, absR = false, absC = false): string {
  return (absC ? "$" : "") + colName(c) + (absR ? "$" : "") + (r + 1);
}
export function rangeRef(rg: Range): string {
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return cellRef(rg.r1, rg.c1);
  return cellRef(rg.r1, rg.c1) + ":" + cellRef(rg.r2, rg.c2);
}
/**
 * Display form of a range: a whole column reads A:A, a whole row 2:5. Excel writes these
 * in formulas too, and they beat A1:A1048576 anywhere a person has to read them.
 */
export function rangeRefShort(rg: Range): string {
  const allRows = rg.r1 === 0 && rg.r2 >= MAXR - 1;
  const allCols = rg.c1 === 0 && rg.c2 >= MAXC - 1;
  if (allRows && !allCols) return colName(rg.c1) + ":" + colName(rg.c2);
  if (allCols) return (rg.r1 + 1) + ":" + (rg.r2 + 1);
  return rangeRef(rg);
}

export function quoteSheet(name: string): string {
  // names that read as a cell (Q1), an R1C1 reference or a constant need quotes too
  const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^([A-Za-z]{1,3}\d+|[Rr]\d*([Cc]\d*)?|[Cc]\d*|true|false)$/i.test(name);
  return plain ? name : "'" + name.replace(/'/g, "''") + "'";
}
export function normRange(a: { r: number; c: number }, b: { r: number; c: number }): Range {
  return { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
}
export function inRange(rg: Range, r: number, c: number): boolean { return r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2; }
export function rangesIntersect(a: Range, b: Range): boolean { return !(a.r2 < b.r1 || b.r2 < a.r1 || a.c2 < b.c1 || b.c2 < a.c1); }

export function isError(v: Value): v is CellError { return !!v && typeof v === "object" && "e" in v; }

// ---- sheet helpers ----------------------------------------------------------

export function newSheet(name: string, sheetId: number, rId: string, part: string): Sheet {
  return {
    name, sheetId, rId, part, state: "visible",
    cells: new Map(), rows: new Map(), cols: [], merges: [], freeze: null, autoFreeze: false,
    view: { showGridLines: true, zoom: 100, tabSelected: false },
    defaultRowHeight: 15, defaultColWidth: 8.43, autoFilter: null, hyperlinks: [], tabColor: null,
    maxRow: -1, maxCol: -1, rawBlocks: [], rawRootAttrs: "", relsXml: null, dirty: false, hiddenRowsByFilter: new Set(), dirtyRows: new Set(),
  };
}

export function getCell(sheet: Sheet, r: number, c: number): Cell | undefined { return sheet.cells.get(key(r, c)); }

/** Column width in character units for column c (0-based). */
export function colWidthChars(sheet: Sheet, c: number): number {
  for (const ci of sheet.cols) if (c >= ci.min && c <= ci.max && ci.width !== undefined) return ci.width;
  return sheet.defaultColWidth;
}
export function colHidden(sheet: Sheet, c: number): boolean {
  for (const ci of sheet.cols) if (c >= ci.min && c <= ci.max && ci.hidden) return true;
  return false;
}
// ---- visibility ------------------------------------------------------------------
// A hidden row or column - filtered out, or hidden by hand - is out of reach: nothing that acts
// on a selection (typing, pasting, filling, formatting, clearing, find and replace, deleting)
// may touch it, and the cursor never lands on it. Only the row numbers and column letters show
// that something is there. Everything that walks a range goes through these helpers.

/** Is the row hidden, by the filter or by hand? */
export function rowHidden(sheet: Sheet, r: number): boolean {
  return (sheet.hiddenRowsByFilter.size > 0 && sheet.hiddenRowsByFilter.has(r)) || !!sheet.rows.get(r)?.hidden;
}
/** Does the sheet hide any row at all? Lets a per-cell loop skip the row test. */
export function hidesRows(sheet: Sheet): boolean {
  if (sheet.hiddenRowsByFilter.size) return true;
  for (const info of sheet.rows.values()) if (info.hidden) return true;
  return false;
}
/** Test for hidden columns, built once per operation (colHidden() scans the column list on every call). */
export function colHiddenTest(sheet: Sheet): (c: number) => boolean {
  const spans = sheet.cols.filter((ci) => ci.hidden).map((ci) => [ci.min, ci.max] as const);
  if (!spans.length) return () => false;
  return (c) => { for (const [a, b] of spans) if (c >= a && c <= b) return true; return false; };
}
/** The rows of r1..r2 that can be seen, in order. */
export function visibleRows(sheet: Sheet, r1: number, r2: number): number[] {
  const out: number[] = [];
  if (!hidesRows(sheet)) { for (let r = r1; r <= r2; r++) out.push(r); return out; }
  for (let r = r1; r <= r2; r++) if (!rowHidden(sheet, r)) out.push(r);
  return out;
}
/** The columns of c1..c2 that can be seen, in order. */
export function visibleCols(sheet: Sheet, c1: number, c2: number): number[] {
  const hid = colHiddenTest(sheet);
  const out: number[] = [];
  for (let c = c1; c <= c2; c++) if (!hid(c)) out.push(c);
  return out;
}
/** `count` visible rows starting at `from`, running past the used area if need be. */
export function visibleRowsFrom(sheet: Sheet, from: number, count: number): number[] {
  const out: number[] = [];
  const any = hidesRows(sheet);
  for (let r = from; out.length < count && r < MAXR; r++) if (!any || !rowHidden(sheet, r)) out.push(r);
  return out;
}
/** `count` visible columns starting at `from`. */
export function visibleColsFrom(sheet: Sheet, from: number, count: number): number[] {
  const hid = colHiddenTest(sheet);
  const out: number[] = [];
  for (let c = from; out.length < count && c < MAXC; c++) if (!hid(c)) out.push(c);
  return out;
}
/** Consecutive runs of a sorted index list: [3,4,5,9,10] -> [[3,5],[9,10]]. */
export function runsOf(list: number[]): [number, number][] {
  const out: [number, number][] = [];
  for (const v of list) { const last = out[out.length - 1]; if (last && last[1] === v - 1) last[1] = v; else out.push([v, v]); }
  return out;
}
/**
 * The visible part of a range, as rectangles: the range itself when nothing in it is hidden,
 * otherwise one rectangle per run of visible rows and run of visible columns.
 */
export function visibleParts(sheet: Sheet, rg: Range): Range[] {
  const anyRows = hidesRows(sheet);
  const hid = colHiddenTest(sheet);
  let anyCols = false;
  for (const ci of sheet.cols) if (ci.hidden && ci.max >= rg.c1 && ci.min <= rg.c2) { anyCols = true; break; }
  if (!anyRows && !anyCols) return [rg];
  const rowRuns: [number, number][] = [];
  if (!anyRows) rowRuns.push([rg.r1, rg.r2]);
  else for (let r = rg.r1; r <= rg.r2; r++) { if (rowHidden(sheet, r)) continue; const last = rowRuns[rowRuns.length - 1]; if (last && last[1] === r - 1) last[1] = r; else rowRuns.push([r, r]); }
  const colRuns: [number, number][] = [];
  if (!anyCols) colRuns.push([rg.c1, rg.c2]);
  else for (let c = rg.c1; c <= rg.c2; c++) { if (hid(c)) continue; const last = colRuns[colRuns.length - 1]; if (last && last[1] === c - 1) last[1] = c; else colRuns.push([c, c]); }
  const out: Range[] = [];
  for (const [r1, r2] of rowRuns) for (const [c1, c2] of colRuns) out.push({ r1, c1, r2, c2 });
  return out;
}

/** Convert Excel character-width units to pixels (Calibri 11: max digit width 7 px). */
export function charsToPx(w: number, mdw = 7): number { return Math.round(((w * mdw + 5) / mdw) * mdw); }
export function pxToChars(px: number, mdw = 7): number { return Math.round(((px - 5) / mdw) * 100) / 100; }

export function rowHeightPx(sheet: Sheet, r: number): number {
  const ri = sheet.rows.get(r);
  if (ri?.hidden || sheet.hiddenRowsByFilter.has(r)) return 0;
  const pt = ri?.height ?? sheet.defaultRowHeight;
  return Math.round(pt * 96 / 72);
}

/** Set a column width (character units), splitting existing <col> ranges as needed. */
export function setColWidth(sheet: Sheet, c: number, width: number | undefined, hidden?: boolean) {
  const out: ColInfo[] = [];
  let found = false;
  for (const ci of sheet.cols) {
    if (c < ci.min || c > ci.max) { out.push(ci); continue; }
    if (ci.min < c) out.push({ ...ci, max: c - 1 });
    out.push({ ...ci, min: c, max: c, width: width ?? ci.width, customWidth: width !== undefined ? true : ci.customWidth, hidden: hidden ?? ci.hidden });
    if (ci.max > c) out.push({ ...ci, min: c + 1 });
    found = true;
  }
  if (!found) out.push({ min: c, max: c, width, customWidth: width !== undefined, hidden });
  out.sort((a, b) => a.min - b.min);
  sheet.cols = out;
  sheet.dirty = true;
}

export function setRowHeight(sheet: Sheet, r: number, height: number | undefined, hidden?: boolean) {
  const ri = { ...(sheet.rows.get(r) || {}) };
  if (height !== undefined) { ri.height = height; ri.customHeight = true; }
  if (hidden !== undefined) ri.hidden = hidden;
  sheet.rows.set(r, ri);
  sheet.dirty = true;
}

export function updateExtent(sheet: Sheet, r: number, c: number) {
  if (r > sheet.maxRow) sheet.maxRow = r;
  if (c > sheet.maxCol) sheet.maxCol = c;
}

export function recomputeExtent(sheet: Sheet) {
  let mr = -1, mc = -1;
  for (const k of sheet.cells.keys()) { const r = rowOf(k), c = colOf(k); if (r > mr) mr = r; if (c > mc) mc = c; }
  sheet.maxRow = mr; sheet.maxCol = mc;
}

/** Merged range containing (r,c), if any. */
export function mergeAt(sheet: Sheet, r: number, c: number): Range | null {
  for (const m of sheet.merges) if (inRange(m, r, c)) return m;
  return null;
}
