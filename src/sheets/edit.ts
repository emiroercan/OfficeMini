// Editing operations on the workbook model with undo/redo. Every operation
// returns an Entry that can be reverted; structural operations snapshot the
// sheet they touch.
import {
  Workbook, Sheet, Cell, Range, Font, Fill, Border, BorderSide, Xf, Styles, ColInfo, RowInfo, Value, RawBlock, DefinedName,
  key, rowOf, colOf, updateExtent, recomputeExtent, MAXR, MAXC, inRange, cellRef, rangeRef, parseRef, DEFAULT_FONT, Hyperlink, newSheet,
  rowHidden, hidesRows, visibleRows, visibleCols, visibleParts, runsOf, mergeAt,
} from "./model";
import { shiftFormula, renameSheetInFormula, dropSheetRefs, moveRefs, normalizeFormula, mapFormula, mapRange, LineMap, insertLines, deleteLines, moveLines } from "./formula/tokens";
import { rewriteRefs, moveAttached } from "./blocks";
import { parseInput, isDateFormat, locale, serialToDate, dateToSerial, formatCodeFor } from "./numfmt";
import { isIdText } from "./csv";
import { copyDrawing } from "./drawings";
import { copyNotes } from "./notes";

/** `sheet` is the sheet itself: its place among the tabs may have changed by the time of an undo. */
export interface SelSnapshot { sheet: Sheet; ranges: Range[]; active: { r: number; c: number }; }
/** `refilter`: rows moved under the filter, so its hidden rows are recomputed after undo / redo as well. */
export interface Entry { label: string; undo(): void; redo(): void; before?: SelSnapshot; after?: SelSnapshot; refilter?: boolean; }

export class History {
  private entries: Entry[] = [];
  private index = 0;
  onChange: (() => void) | null = null;
  push(e: Entry) { this.entries.length = this.index; this.entries.push(e); this.index++; if (this.entries.length > 500) { this.entries.shift(); this.index--; } this.onChange?.(); }
  canUndo() { return this.index > 0; }
  canRedo() { return this.index < this.entries.length; }
  undo(): Entry | null { if (!this.canUndo()) return null; const e = this.entries[--this.index]; e.undo(); this.onChange?.(); return e; }
  redo(): Entry | null { if (!this.canRedo()) return null; const e = this.entries[this.index++]; e.redo(); this.onChange?.(); return e; }
  clear() { this.entries = []; this.index = 0; this.onChange?.(); }
  undoLabel() { return this.canUndo() ? this.entries[this.index - 1].label : ""; }
  redoLabel() { return this.canRedo() ? this.entries[this.index].label : ""; }
}

export type CellChange = { r: number; c: number; cell: Cell | null };

/** Apply cell replacements; returns the inverse changes. */
export function applyCellChanges(sheet: Sheet, changes: CellChange[]): CellChange[] {
  const inverse: CellChange[] = [];
  let needExtent = false;
  for (const ch of changes) {
    const k = key(ch.r, ch.c);
    const old = sheet.cells.get(k) || null;
    inverse.push({ r: ch.r, c: ch.c, cell: old });
    sheet.dirtyRows.add(ch.r);
    if (sheet.formulaKeys) { if (ch.cell && ch.cell.f !== undefined) sheet.formulaKeys.add(k); else sheet.formulaKeys.delete(k); }
    if (ch.cell) { sheet.cells.set(k, ch.cell); updateExtent(sheet, ch.r, ch.c); }
    else { sheet.cells.delete(k); if (ch.r === sheet.maxRow || ch.c === sheet.maxCol) needExtent = true; }
  }
  if (needExtent) recomputeExtent(sheet);
  sheet.dirty = true;
  // Newest first: when a cell is changed twice (cleared, then written: a block dragged onto part of
  // itself), going back in the same order would end on the state in between and lose what was there.
  return inverse.reverse();
}

// ---- styles ------------------------------------------------------------------

export interface StylePatch {
  font?: { name?: string; size?: number; bold?: boolean; italic?: boolean; strike?: boolean; underline?: string | null; color?: string | null };
  fill?: string | null;                     // RRGGBB or null to clear
  border?: { top?: BorderSide | null; bottom?: BorderSide | null; left?: BorderSide | null; right?: BorderSide | null };
  numFmt?: string;
  halign?: string | null; valign?: string | null; wrap?: boolean; indent?: number; rotation?: number;
  reset?: boolean;                          // clear all formatting
}

const fontSig = (f: Font) => JSON.stringify([f.name, f.size, f.bold, f.italic, f.underline, f.strike, f.color, f.scheme]);
const fillSig = (f: Fill) => JSON.stringify([f.patternType, f.fg, f.bg]);
const borderSig = (b: Border) => JSON.stringify([b.left, b.right, b.top, b.bottom, b.diagonal, b.diagonalUp, b.diagonalDown]);
const xfSig = (x: Xf) => JSON.stringify([x.numFmtId, x.fontId, x.fillId, x.borderId, x.xfId, x.alignment, x.protection, x.quotePrefix]);

function findOrAdd<T>(list: T[], item: T, sig: (t: T) => string, start = 0): number {
  const s = sig(item);
  for (let i = start; i < list.length; i++) if (sig(list[i]) === s) return i;
  list.push(item);
  return list.length - 1;
}

export function numFmtIdFor(styles: Styles, code: string): number {
  for (const [id, c] of Object.entries({ General: 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "0.00E+00": 11, "d-mmm-yy": 15, "d-mmm": 16, "mmm-yy": 17, "h:mm AM/PM": 18, "h:mm:ss AM/PM": 19, "h:mm": 20, "h:mm:ss": 21, "mm:ss": 45, "[h]:mm:ss": 46, "@": 49 })) if (id === code) return c;
  // id 14 is "the system's short date", so it only means m/d/yyyy where that is the short date
  if (locale().dateOrder === "mdy" && code === "m/d/yyyy") return 14;
  for (const [id, c] of styles.numFmts) if (c === code) return id;
  let id = 164;
  for (const k of styles.numFmts.keys()) id = Math.max(id, k + 1);
  styles.numFmts.set(id, code);
  return id;
}

/** Style index derived from `base` with the patch applied (de-duplicated). */
export function xfWith(styles: Styles, base: number, patch: StylePatch): number {
  const bx = styles.xfs[base] || styles.xfs[0];
  if (patch.reset) return 0;
  const xf: Xf = { ...bx, alignment: bx.alignment ? { ...bx.alignment } : null, protection: bx.protection ? { ...bx.protection } : null };
  if (patch.font) {
    const bf = styles.fonts[bx.fontId] || styles.fonts[0];
    const f: Font = { ...bf, raw: undefined };
    const p = patch.font;
    if (p.name !== undefined) { f.name = p.name; delete f.scheme; }
    if (p.size !== undefined) f.size = p.size;
    if (p.bold !== undefined) f.bold = p.bold;
    if (p.italic !== undefined) f.italic = p.italic;
    if (p.strike !== undefined) f.strike = p.strike;
    if (p.underline !== undefined) f.underline = p.underline;
    if (p.color !== undefined) f.color = p.color ? { rgb: "FF" + p.color.replace("#", "").toUpperCase() } : null;
    xf.fontId = findOrAdd(styles.fonts, f, fontSig);
    xf.applyFont = true;
  }
  if (patch.fill !== undefined) {
    const fill: Fill = patch.fill ? { patternType: "solid", fg: { rgb: "FF" + patch.fill.replace("#", "").toUpperCase() }, bg: { indexed: 64 } } : { patternType: "none", fg: null, bg: null };
    xf.fillId = findOrAdd(styles.fills, fill, fillSig, 2);
    if (!patch.fill) xf.fillId = 0;
    xf.applyFill = true;
  }
  if (patch.border) {
    const bb = styles.borders[bx.borderId] || styles.borders[0];
    const b: Border = { left: bb.left, right: bb.right, top: bb.top, bottom: bb.bottom, diagonal: bb.diagonal, diagonalUp: bb.diagonalUp, diagonalDown: bb.diagonalDown };
    for (const side of ["top", "bottom", "left", "right"] as const) if (patch.border[side] !== undefined) b[side] = patch.border[side]!;
    xf.borderId = findOrAdd(styles.borders, b, borderSig);
    xf.applyBorder = true;
  }
  if (patch.numFmt !== undefined) { xf.numFmtId = numFmtIdFor(styles, patch.numFmt); xf.applyNumberFormat = true; }
  if (patch.halign !== undefined || patch.valign !== undefined || patch.wrap !== undefined || patch.indent !== undefined || patch.rotation !== undefined) {
    const al = { ...(xf.alignment || {}) };
    if (patch.halign !== undefined) { if (patch.halign) al.horizontal = patch.halign; else delete al.horizontal; }
    if (patch.valign !== undefined) { if (patch.valign) al.vertical = patch.valign; else delete al.vertical; }
    if (patch.wrap !== undefined) { if (patch.wrap) al.wrapText = true; else delete al.wrapText; }
    if (patch.indent !== undefined) { if (patch.indent > 0) al.indent = patch.indent; else delete al.indent; }
    if (patch.rotation !== undefined) { if (patch.rotation) al.textRotation = patch.rotation; else delete al.textRotation; }
    xf.alignment = Object.keys(al).length ? al : null;
    xf.applyAlignment = true;
  }
  return findOrAdd(styles.xfs, xf, xfSig);
}

// ---- entries -------------------------------------------------------------------

export function cellsEntry(sheet: Sheet, changes: CellChange[], label: string): Entry {
  let inverse = applyCellChanges(sheet, changes);
  const fwd = changes.map((c) => ({ ...c }));
  return {
    label,
    undo() { applyCellChanges(sheet, inverse); },
    redo() { inverse = applyCellChanges(sheet, fwd); },
  };
}

/**
 * Stop a selection that runs to the edge of the sheet (whole columns, Ctrl+Shift+Down) at the used
 * area. A range picked cell by cell is taken as it is, empty cells included - unless it is so large
 * that walking it would hang.
 */
export function boundRange(sheet: Sheet, rg: Range, extra = 0): Range {
  const usedR = Math.max(sheet.maxRow + extra, rg.r1), usedC = Math.max(sheet.maxCol + extra, rg.c1);
  const r2 = rg.r2 >= MAXR - 1 ? Math.min(rg.r2, usedR) : rg.r2, c2 = rg.c2 >= MAXC - 1 ? Math.min(rg.c2, usedC) : rg.c2;
  const huge = (r2 - rg.r1 + 1) * (c2 - rg.c1 + 1) > 2_000_000;
  return { r1: rg.r1, c1: rg.c1, r2: huge ? Math.min(r2, usedR) : r2, c2: huge ? Math.min(c2, usedC) : c2 };
}

/** Style an empty cell shows: its row's, else its column's. */
export function emptyStyle(sheet: Sheet, r: number, c: number): number {
  return sheet.rows.get(r)?.style ?? sheet.cols.find((x) => c >= x.min && c <= x.max)?.style ?? 0;
}

/**
 * Optional re-typing of a cell's value when the format changes (number -> text and back).
 * Returns the replacement cell, or null to keep the value as it is.
 */
export type ValueConverter = (cell: Cell) => Cell | null;

export function styleEntry(wb: Workbook, sheet: Sheet, ranges: Range[], patch: StylePatch, label = "Format", convert?: ValueConverter): Entry {
  const changes: CellChange[] = [];
  const colStyles: { c: number; before: ColInfo[]; }[] = [];
  const rowStyles: { r: number; before: RowInfo | undefined }[] = [];
  const xfCache = new Map<number, number>();
  const map = (base: number) => { let v = xfCache.get(base); if (v === undefined) { v = xfWith(wb.styles, base, patch); xfCache.set(base, v); } return v; };
  const seen = new Set<number>();
  for (const rg0 of ranges) {
    const wholeCols = rg0.r1 === 0 && rg0.r2 >= MAXR - 1;
    const wholeRows = rg0.c1 === 0 && rg0.c2 >= MAXC - 1;
    // existing cells inside the (bounded) range; hidden rows and columns keep their format
    for (const rg of visibleParts(sheet, boundRange(sheet, rg0))) for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
      const k = key(r, c);
      if (seen.has(k)) continue; seen.add(k);
      const cell = sheet.cells.get(k);
      if (cell) { const conv = convert ? convert(cell) : null; changes.push({ r, c, cell: { ...(conv || cell), s: map(cell.s) } }); }
      else if (!wholeCols && !wholeRows) changes.push({ r, c, cell: { v: null, s: map(emptyStyle(sheet, r, c)) } });
    }
    if (wholeCols) {
      if (!colStyles.length) colStyles.push({ c: rg0.c1, before: sheet.cols.map((x) => ({ ...x })) });
      for (const [a, b] of runsOf(visibleCols(sheet, rg0.c1, Math.min(rg0.c2, MAXC - 1)))) setColStyleRange(sheet, a, b, map);
    }
    // row styles only matter for cells typed later: stop a little past the used area (Ctrl+Shift+Down selects a million rows)
    const anyHiddenRows = wholeRows && !wholeCols && hidesRows(sheet);
    if (wholeRows && !wholeCols) for (let r = rg0.r1; r <= Math.min(rg0.r2, MAXR - 1, Math.max(sheet.maxRow, 0) + 500); r++) {
      if (anyHiddenRows && rowHidden(sheet, r)) continue;
      const before = sheet.rows.get(r);
      rowStyles.push({ r, before: before ? { ...before } : undefined });
      sheet.rows.set(r, { ...(before || {}), style: map(before?.style || 0) });
    }
  }
  const inverse = applyCellChanges(sheet, changes);
  const fwd = changes.map((c) => ({ ...c }));
  const colsAfter = sheet.cols.map((x) => ({ ...x }));
  const rowsAfter = rowStyles.map((rs) => ({ r: rs.r, after: { ...(sheet.rows.get(rs.r) || {}) } }));
  return {
    label,
    undo() {
      applyCellChanges(sheet, inverse);
      if (colStyles.length) sheet.cols = colStyles[0].before;
      for (const rs of rowStyles) { if (rs.before) sheet.rows.set(rs.r, rs.before); else sheet.rows.delete(rs.r); }
      sheet.dirty = true;
    },
    redo() {
      applyCellChanges(sheet, fwd);
      if (colStyles.length) sheet.cols = colsAfter.map((x) => ({ ...x }));
      for (const rs of rowsAfter) sheet.rows.set(rs.r, { ...rs.after });
      sheet.dirty = true;
    },
  };
}

/** Apply a style mapping to every column in [c1, c2], splitting existing <col> ranges only at the two boundaries. */
function setColStyleRange(sheet: Sheet, c1: number, c2: number, map: (base: number) => number) {
  const out: ColInfo[] = [];
  const covered: [number, number][] = [];
  for (const ci of sheet.cols) {
    if (ci.max < c1 || ci.min > c2) { out.push(ci); continue; }
    if (ci.min < c1) out.push({ ...ci, max: c1 - 1 });
    const lo = Math.max(ci.min, c1), hi = Math.min(ci.max, c2);
    out.push({ ...ci, min: lo, max: hi, style: map(ci.style || 0) });
    covered.push([lo, hi]);
    if (ci.max > c2) out.push({ ...ci, min: c2 + 1 });
  }
  covered.sort((a, b) => a[0] - b[0]);
  let cur = c1;
  const gapStyle = map(0);
  for (const [lo, hi] of covered) { if (lo > cur) out.push({ min: cur, max: lo - 1, style: gapStyle, width: sheet.defaultColWidth }); cur = Math.max(cur, hi + 1); }
  if (cur <= c2) out.push({ min: cur, max: c2, style: gapStyle, width: sheet.defaultColWidth });
  out.sort((a, b) => a.min - b.min);
  sheet.cols = out;
}

/** Set a value typed by the user; picks up formats for dates/percent/currency like Excel. */
export function inputCell(wb: Workbook, sheet: Sheet, r: number, c: number, text: string): Cell | null {
  const old = sheet.cells.get(key(r, c));
  const base = old ? old.s : emptyStyle(sheet, r, c);
  if (text === "") return old && old.s ? { v: null, s: old.s } : null;
  if (text.startsWith("=") && text.length > 1) { const f = normalizeFormula(text.slice(1)); return { v: old?.f === f ? old.v : null, f, s: base }; }
  const currentFmt = formatCodeFor((wb.styles.xfs[base] || wb.styles.xfs[0]).numFmtId, wb.styles.numFmts);
  if (currentFmt === "@" || text.startsWith("'")) return { v: text.startsWith("'") ? text.slice(1) : text, s: base };
  // A phone number or barcode kept as text stays text when it is edited, and a CSV reads leading zeros as text to begin with
  if (isIdText(text.trim()) && (wb.kind === "csv" || (old && old.f === undefined && typeof old.v === "string" && isIdText(old.v)))) return { v: text.trim(), s: base };
  const p = parseInput(text, locale(), wb.date1904);
  let s = base;
  if (p.format && typeof p.value === "number") {
    // keep an existing numeric/date format when it already fits; otherwise adopt the detected one
    const keep = currentFmt !== "General" && (isDateFormat(currentFmt) === isDateFormat(p.format));
    if (!keep) s = xfWith(wb.styles, base, { numFmt: p.format });
  }
  return { v: p.value, s };
}

// ---- structural ------------------------------------------------------------------

interface SheetSnapshot { cells: Map<number, Cell> | null; rows: Map<number, RowInfo>; cols: ColInfo[]; merges: Range[]; autoFilter: Range | null; hyperlinks: Hyperlink[]; freeze: Sheet["freeze"]; autoFreeze: boolean; rawBlocks: RawBlock[]; maxRow: number; maxCol: number; }
/**
 * `cells`: "copy" for a change made cell by cell in the live map, "keep" when the change replaces the
 * map (then the old one is simply held on to), "none" when no cell changes. On a sheet with hundreds
 * of thousands of cells every copy costs tens of megabytes per undo step.
 */
function snapshot(sheet: Sheet, cells: "copy" | "keep" | "none"): SheetSnapshot {
  return { cells: cells === "none" ? null : cells === "keep" ? sheet.cells : new Map(sheet.cells), rows: new Map(sheet.rows), cols: sheet.cols.map((c) => ({ ...c })), merges: sheet.merges.map((m) => ({ ...m })), autoFilter: sheet.autoFilter ? { ...sheet.autoFilter } : null, hyperlinks: sheet.hyperlinks.map((h) => ({ ...h })), freeze: sheet.freeze ? { ...sheet.freeze } : null, autoFreeze: sheet.autoFreeze, rawBlocks: sheet.rawBlocks, maxRow: sheet.maxRow, maxCol: sheet.maxCol };
}
function restore(sheet: Sheet, s: SheetSnapshot, keep: boolean) {
  if (s.cells) { sheet.formulaKeys = undefined; sheet.cells = keep ? s.cells : new Map(s.cells); sheet.maxRow = s.maxRow; sheet.maxCol = s.maxCol; }
  sheet.rows = new Map(s.rows); sheet.cols = s.cols.map((c) => ({ ...c })); sheet.merges = s.merges.map((m) => ({ ...m }));
  sheet.autoFilter = s.autoFilter ? { ...s.autoFilter } : null; sheet.hyperlinks = s.hyperlinks.map((h) => ({ ...h })); sheet.freeze = s.freeze ? { ...s.freeze } : null; sheet.autoFreeze = s.autoFreeze; sheet.rawBlocks = s.rawBlocks;
  sheet.dirty = true;
}

/** Everything that can hold a reference, by identity: rewriteRefs() and moveAttached() replace what they change. */
interface RefState { cells: Map<Sheet, Map<number, Cell>>; blocks: Map<Sheet, RawBlock[]>; names: Map<DefinedName, string>; parts: Map<string, Uint8Array>; }
function refState(wb: Workbook): RefState {
  return { cells: new Map(wb.sheets.map((s) => [s, s.cells])), blocks: new Map(wb.sheets.map((s) => [s, s.rawBlocks])), names: new Map(wb.definedNames.map((d) => [d, d.ref])), parts: new Map(wb.pkg.parts) };
}
/** Go from one state to the other, touching only what differs between the two. */
function applyRefState(wb: Workbook, from: RefState, to: RefState) {
  for (const [s, cells] of to.cells) if (from.cells.get(s) !== cells) { s.cells = cells; s.formulaKeys = undefined; s.dirty = true; recomputeExtent(s); }
  for (const [s, blocks] of to.blocks) if (from.blocks.get(s) !== blocks) { s.rawBlocks = blocks; s.dirty = true; }
  for (const [d, ref] of to.names) if (from.names.get(d) !== ref) d.ref = ref;
  for (const [name, data] of to.parts) if (from.parts.has(name) && from.parts.get(name) !== data) wb.pkg.parts.set(name, data);
}

/**
 * Wrap a mutation of one sheet into an entry. `refs`: the mutation goes through insertDelete,
 * deleteRuns or moveColsRows, which also rewrite references on other sheets, in names, charts and
 * tables; those are restored with it.
 */
export function structuralEntry(wb: Workbook, sheetIdx: number, label: string, mutate: () => void, refs = false): Entry {
  const sheet = wb.sheets[sheetIdx];
  const mode = refs ? "keep" : "copy";
  const before = snapshot(sheet, mode), refsBefore = refs ? refState(wb) : null;
  mutate();
  const after = snapshot(sheet, mode), refsAfter = refs ? refState(wb) : null;
  return {
    label,
    undo() { if (refsBefore) applyRefState(wb, refsAfter!, refsBefore); restore(sheet, before, refs); },
    redo() { if (refsAfter) applyRefState(wb, refsBefore!, refsAfter); restore(sheet, after, refs); },
  };
}

/** Several entries as one undo step (they have been applied, in this order). */
export function combine(label: string, entries: Entry[]): Entry {
  return { label, undo() { for (const e of [...entries].reverse()) e.undo(); }, redo() { for (const e of entries) e.redo(); } };
}

/** Wrap a change of sizes, visibility or panes: nothing that touches a cell. */
export function layoutEntry(sheet: Sheet, label: string, mutate: () => void): Entry {
  const before = snapshot(sheet, "none");
  mutate();
  const after = snapshot(sheet, "none");
  return { label, undo() { restore(sheet, before, false); }, redo() { restore(sheet, after, false); } };
}

const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
const refOf = (rg: Range) => rangeRef(rg);

/** Send a whole sheet, and every reference to it, through a map of its rows or columns. */
function applyLines(wb: Workbook, sheet: Sheet, axis: "row" | "col", map: LineMap) {
  const max = axis === "row" ? MAXR : MAXC;
  // merges first: a merge that a move would tear apart is dropped, and the value of one whose first line moves stays in its corner
  const corners: [number, number][] = [];
  const merges: Range[] = [];
  for (const m of sheet.merges) {
    const n = mapRange(m, axis, map);
    if (!n || (n.r1 === n.r2 && n.c1 === n.c2)) continue;
    if (map.kind === "move") {
      if (n.r2 - n.r1 !== m.r2 - m.r1 || n.c2 - n.c1 !== m.c2 - m.c1) continue;
      const at = axis === "row" ? key(map.to(m.r1)!, m.c1) : key(m.r1, map.to(m.c1)!);
      if (at !== key(n.r1, n.c1)) corners.push([at, key(n.r1, n.c1)]);
    }
    merges.push(n);
  }
  sheet.merges = merges;
  const cells = new Map<number, Cell>();
  for (const [k, cell] of sheet.cells) {
    const r = rowOf(k), c = colOf(k);
    const at = map.to(axis === "row" ? r : c);
    if (at === null || at >= max) continue;
    let ncell = cell;
    if (cell.arr) { const ar = parseRef(cell.arr), n = ar && mapRange(ar as Range, axis, map); ncell = { ...cell }; if (n) ncell.arr = refOf({ r1: n.r1, c1: n.c1, r2: n.r2, c2: n.c2 }); else delete ncell.arr; }
    if (cell.rawF) {   // a what-if table names its input cells in attributes
      let whole = true;
      const rawF = cell.rawF.replace(/(\s(?:ref|r1|r2)=")([^"]*)"/g, (m, p, v) => { const q = parseRef(v), n = q && mapRange(q as Range, axis, map); if (q && !n) whole = false; return n ? p + refOf({ r1: n.r1, c1: n.c1, r2: n.r2, c2: n.c2 }) + '"' : m; });
      ncell = { ...ncell, rawF }; if (!whole) delete ncell.rawF;
    }
    cells.set(axis === "row" ? key(at, c) : key(r, at), ncell);
  }
  for (const [from, to] of corners) { const a = cells.get(from), b = cells.get(to); if (a) cells.set(to, a); else cells.delete(to); if (b) cells.set(from, b); else cells.delete(from); }
  sheet.cells = cells;
  sheet.formulaKeys = undefined;
  if (axis === "row") {
    const rows = new Map<number, RowInfo>();
    for (const [r, info] of sheet.rows) { const at = map.to(r); if (at !== null && at < max) rows.set(at, info); }
    sheet.rows = rows;
    sheet.hiddenRowsByFilter = new Set();   // row numbers: the caller filters again
  } else sheet.cols = mapCols(sheet.cols, map);
  if (sheet.autoFilter) sheet.autoFilter = mapRange(sheet.autoFilter, axis, map);
  sheet.hyperlinks = sheet.hyperlinks.map((h) => { const p = parseRef(h.ref); if (!p) return h; const n = mapRange({ r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }, axis, map); return n ? { ...h, ref: refOf(n) } : null; }).filter((h): h is Hyperlink => !!h);
  if (sheet.freeze && map.kind !== "move") { const f = { ...sheet.freeze }; const n = axis === "row" ? f.rows : f.cols; if (n) { const left = map.range(0, n - 1); if (axis === "row") f.rows = left ? left[1] + 1 : 0; else f.cols = left ? left[1] + 1 : 0; } sheet.freeze = f; }
  recomputeExtent(sheet);
  sheet.dirty = true;
  rewriteRefs(wb, (f, on) => mapFormula(f, on, sheet.name, axis, map));
  moveAttached(wb, sheet, axis, map);
}

function mapCols(cols: ColInfo[], map: LineMap): ColInfo[] {
  const breaks = [...map.breaks].sort((a, b) => a - b);
  const parts: ColInfo[] = [];
  for (const ci of cols) {
    let lo = ci.min;
    for (const b of [...breaks.filter((x) => x > ci.min && x <= ci.max), ci.max + 1]) {
      if (b <= lo) continue;
      const at = map.to(lo);
      if (at !== null && at < MAXC) parts.push({ ...ci, min: at, max: Math.min(at + (b - 1 - lo), MAXC - 1) });
      lo = b;
    }
  }
  parts.sort((a, b) => a.min - b.min);
  const out: ColInfo[] = [];
  for (const ci of parts) {
    const last = out[out.length - 1];
    if (last && last.max === ci.min - 1 && last.width === ci.width && last.hidden === ci.hidden && last.style === ci.style && last.customWidth === ci.customWidth && last.bestFit === ci.bestFit && last.level === ci.level) last.max = ci.max;
    else out.push(ci);
  }
  return out;
}

/** Insert (count>0) or delete (count<0) rows/columns at index `at`. */
export function insertDelete(wb: Workbook, sheetIdx: number, axis: "row" | "col", at: number, count: number) {
  if (count) applyLines(wb, wb.sheets[sheetIdx], axis, count > 0 ? insertLines(at, count) : deleteLines([[at, at - count - 1]]));
}
/** Delete several stretches of rows or columns (inclusive, in order) in one pass: a filtered list can hold thousands. */
export function deleteRuns(wb: Workbook, sheetIdx: number, axis: "row" | "col", runs: [number, number][]) {
  if (runs.length) applyLines(wb, wb.sheets[sheetIdx], axis, deleteLines(runs));
}
/**
 * Reorder columns or rows: move the block [from1..from2] so it lands immediately before the
 * index `before` (in the coordinates before the move), sliding the lines it passes over across -
 * Google Sheets' drag-a-header-to-reorder, which inserts rather than swaps. References to a moved
 * line follow it.
 */
export function moveColsRows(wb: Workbook, sheetIdx: number, axis: "row" | "col", from1: number, from2: number, before: number) {
  const a = Math.min(from1, from2), b = Math.max(from1, from2);
  if (before >= a && before <= b + 1) return; // dropped back onto itself
  applyLines(wb, wb.sheets[sheetIdx], axis, moveLines(a, b, before));
}

/**
 * Cells were cut from `src` and put down (dr, dc) away: point the formulas that referred to them, here
 * or on any sheet, at where they are now. Null when nothing did.
 */
export function moveCellRefs(wb: Workbook, from: Sheet, src: Range, to: Sheet, dr: number, dc: number): Entry | null {
  const before = refState(wb);
  rewriteRefs(wb, (f, on) => moveRefs(f, on, from.name, src, to.name, dr, dc));
  const after = refState(wb);
  const changed = [...after.cells].some(([s, c]) => before.cells.get(s) !== c) || [...after.blocks].some(([s, b]) => before.blocks.get(s) !== b) || [...after.names].some(([d, r]) => before.names.get(d) !== r) || [...after.parts].some(([n, p]) => before.parts.get(n) !== p);
  return changed ? { label: "Move", undo() { applyRefState(wb, after, before); }, redo() { applyRefState(wb, before, after); } } : null;
}

// ---- sheets ------------------------------------------------------------------------

export function renameSheet(wb: Workbook, sheet: Sheet, name: string) {
  const old = sheet.name;
  rewriteRefs(wb, (f) => renameSheetInFormula(f, old, name));
  for (const part of Array.from(wb.pkg.parts.keys())) {
    if (!/\/pivotCacheDefinition[^/]*\.xml$/.test(part)) continue;
    const xml = wb.pkg.text(part)!;
    const out = xml.replace(/(<(?:\w+:)?worksheetSource\b[^>]*\ssheet=")([^"]*)"/, (m, p, n) => (same(n, escapeAttr(old)) ? p + escapeAttr(name) + '"' : m));
    if (out !== xml) wb.pkg.setText(part, out);
  }
  sheet.name = name;
  sheet.dirty = true;
}
const escapeAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Take a sheet out of the workbook. References to it become #REF!, as in Excel; the caller recalculates. */
export function removeSheet(wb: Workbook, idx: number) {
  const [s] = wb.sheets.splice(idx, 1);
  if (s.rId) (wb.removed ||= []).push({ part: s.part, rId: s.rId });
  wb.definedNames = wb.definedNames.filter((d) => d.sheet !== s);
  rewriteRefs(wb, (f) => dropSheetRefs(f, s.name));
  if (wb.active >= wb.sheets.length) wb.active = wb.sheets.length - 1;
}

/** Copy a sheet to the place right after it, with its pictures and notes. Other parts of its own (charts, tables) are not copied. */
export function duplicateSheet(wb: Workbook, idx: number, name: string): Sheet {
  const src = wb.sheets[idx];
  const copy = newSheet(name, Math.max(0, ...wb.sheets.map((s) => s.sheetId)) + 1, "", "");
  copy.cells = new Map(Array.from(src.cells, ([k, c]) => [k, { ...c }]));
  copy.rows = new Map(Array.from(src.rows, ([k, v]) => [k, { ...v }]));
  copy.cols = src.cols.map((c) => ({ ...c }));
  copy.merges = src.merges.map((m) => ({ ...m }));
  copy.freeze = src.freeze ? { ...src.freeze } : null; copy.autoFreeze = src.autoFreeze;
  copy.view = { ...src.view, tabSelected: false };
  copy.defaultRowHeight = src.defaultRowHeight; copy.defaultColWidth = src.defaultColWidth;
  copy.autoFilter = src.autoFilter ? { ...src.autoFilter } : null;
  copy.hyperlinks = src.hyperlinks.map((h) => ({ ...h, rId: undefined }));   // the writer gives web links a relationship of their own
  copy.tabColor = src.tabColor; copy.tabColorChanged = src.tabColorChanged;
  copy.maxRow = src.maxRow; copy.maxCol = src.maxCol;
  const keep = new Set(["sheetPr", "sheetFormatPr", "printOptions", "pageMargins", "pageSetup", "headerFooter", "sheetProtection", "conditionalFormatting", "dataValidations", "rowBreaks", "colBreaks"]);
  copy.rawBlocks = src.rawBlocks.filter((b) => keep.has(b.name)).map((b) => ({ name: b.name, xml: (b.name === "sheetPr" ? b.xml.replace(/\s+codeName="[^"]*"/, "") : b.xml).replace(/\s+r:id="[^"]*"/g, "") }));
  copy.rawRootAttrs = src.rawRootAttrs.replace(/\s+xr:uid="[^"]*"/, "");
  copy.dirty = true;
  wb.sheets.splice(idx + 1, 0, copy);
  copyDrawing(wb, src, copy); copyNotes(wb, src, copy);
  return copy;
}

// ---- fill series ---------------------------------------------------------------------

/** Values for filling `dst` from `src` (Google Sheets rules: copy, linear series, dates, "Item 1", weekday/month names, formulas shift). */
export function fillChanges(wb: Workbook, sheet: Sheet, src: Range, dst: Range): CellChange[] {
  const changes: CellChange[] = [];
  const vertical = dst.r2 - dst.r1 > src.r2 - src.r1 || dst.r1 !== src.r1;
  const horizontal = dst.c2 - dst.c1 > src.c2 - src.c1 || dst.c1 !== src.c1;
  const axis: "row" | "col" = vertical && !horizontal ? "row" : horizontal && !vertical ? "col" : (dst.r2 - dst.r1) >= (dst.c2 - dst.c1) ? "row" : "col";
  const down = axis === "row" ? dst.r2 > src.r2 : dst.c2 > src.c2;
  // Hidden rows and columns take no part: they are neither read as the pattern nor written to,
  // and a series counts only the cells that can be seen (1, 2, 3 down a filtered list).
  const along = (a: number, b: number) => (axis === "row" ? visibleRows(sheet, a, b) : visibleCols(sheet, a, b));
  const across = axis === "row" ? visibleCols(sheet, src.c1, src.c2) : visibleRows(sheet, src.r1, src.r2);
  const srcPos = axis === "row" ? along(src.r1, src.r2) : along(src.c1, src.c2);
  const srcLen = srcPos.length;
  if (!srcLen) return changes;
  const srcStart = axis === "row" ? src.r1 : src.c1, srcEnd = axis === "row" ? src.r2 : src.c2;
  const dstPos = down ? along(srcEnd + 1, axis === "row" ? dst.r2 : dst.c2) : along(axis === "row" ? dst.r1 : dst.c1, srcStart - 1).reverse();
  for (const lane of across) {
    const at = (p: number) => (axis === "row" ? { r: p, c: lane } : { r: lane, c: p });
    const srcCells: (Cell | undefined)[] = srcPos.map((p) => { const q = at(p); return sheet.cells.get(key(q.r, q.c)); });
    const series = detectSeries(wb, srcCells);
    dstPos.forEach((p, i) => {
      const idx = down ? srcLen + i : -1 - i;
      const t = at(p);
      const si = ((idx % srcLen) + srcLen) % srcLen;
      const proto = srcCells[si];
      const cell = series.next(idx, si, proto);
      if (cell && proto?.f) {
        const from = at(srcPos[si]);
        cell.f = shiftFormula(proto.f, t.r - from.r, t.c - from.c);
        cell.v = null;
      }
      changes.push({ r: t.r, c: t.c, cell });
    });
  }
  return changes;
}

interface Series { next(idx: number, srcIdx: number, proto: Cell | undefined): Cell | null; }

/** A new value in the format of another cell; rich text, array and shared-formula data stay behind with the old value. */
const valued = (proto: Cell | undefined, v: Value): Cell => ({ v, s: proto?.s ?? 0 });

function detectSeries(wb: Workbook, src: (Cell | undefined)[]): Series {
  const copy: Series = { next: (_i, _si, proto) => { if (!proto) return null; const c: Cell = { v: proto.v, s: proto.s }; if (proto.f !== undefined) c.f = proto.f; else if (proto.rich) c.rich = proto.rich; return c; } };
  if (!src.length || src.some((c) => c?.f)) return copy;
  const vals = src.map((c) => c?.v ?? null);
  const like = (proto: Cell | undefined) => proto || src[0];
  if (vals.every((v) => typeof v === "number")) {
    const ys = vals as number[], n = ys.length;
    const isDate = src.every((c) => c && isDateFormat(formatCodeFor((wb.styles.xfs[c.s] || wb.styles.xfs[0]).numFmtId, wb.styles.numFmts)));
    if (n === 1) return isDate ? { next: (i, _si, proto) => valued(like(proto), ys[0] + i) } : copy;
    if (isDate && ys.every(Number.isInteger)) {
      // 31.01, 28.02 or 15.01, 15.02: months, not 28 or 31 days
      const d = ys.map((y) => serialToDate(y, wb.date1904));
      const month = (x: Date) => x.getUTCFullYear() * 12 + x.getUTCMonth(), last = (m: number) => new Date(Date.UTC(Math.floor(m / 12), (m % 12) + 1, 0)).getUTCDate();
      const day = Math.max(...d.map((x) => x.getUTCDate())), step = month(d[1]) - month(d[0]);
      if (step && d.every((x, i) => month(x) === month(d[0]) + step * i && x.getUTCDate() === Math.min(day, last(month(x)))))
        return { next: (i, _si, proto) => { const m = month(d[0]) + step * i; return valued(like(proto), dateToSerial(new Date(Date.UTC(Math.floor(m / 12), m % 12, Math.min(day, last(m)))), wb.date1904)); } };
    }
    // linear series (least squares like Excel's fill)
    const mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n;
    let num = 0, den = 0;
    for (let i = 0; i < n; i++) { num += (i - mx) * (ys[i] - my); den += (i - mx) ** 2; }
    const slope = num / den, intercept = my - slope * mx;
    return { next: (i, _si, proto) => valued(like(proto), round(intercept + slope * i)) };
  }
  if (vals.every((v) => typeof v === "string")) {
    const strs = vals as string[];
    // month / weekday names
    const loc = locale();
    for (const list of [loc.months, loc.monthsShort, loc.days, loc.daysShort]) {
      const idxs = strs.map((s) => list.findIndex((x) => x.toLowerCase() === s.toLowerCase()));
      if (idxs.every((i) => i >= 0)) {
        const step = idxs.length > 1 ? idxs[1] - idxs[0] || 1 : 1;
        const upper = strs[0] === strs[0].toUpperCase();
        return { next: (i, _si, proto) => { const name = list[(((idxs[0] + step * i) % list.length) + list.length) % list.length]; return valued(like(proto), upper ? name.toLocaleUpperCase(loc.id === "tr" ? "tr" : "en") : name); } };
      }
    }
    // trailing number: "Item 1" -> "Item 2"
    const m = strs.map((s) => /^(.*?)(\d+)(\D*)$/s.exec(s));
    if (m.every((x) => x)) {
      const parts = m.map((x) => ({ pre: x![1], n: BigInt(x![2]), width: x![2].startsWith("0") ? x![2].length : 0, post: x![3] }));
      const text = (p: typeof parts[number], v: bigint) => p.pre + String(v < 0n ? 0n : v).padStart(p.width, "0") + p.post;
      const oneKind = parts.every((p) => p.pre === parts[0].pre && p.post === parts[0].post);
      if (oneKind) { const step = parts.length > 1 ? parts[1].n - parts[0].n : 1n; return { next: (i, _si, proto) => valued(like(proto), text(parts[0], parts[0].n + step * BigInt(i))) }; }
      // "A1", "B1": each counts on its own
      return { next: (i, si, proto) => valued(like(proto), text(parts[si], parts[si].n + BigInt(Math.floor(i / parts.length)))) };
    }
  }
  return copy;
}
function round(v: number): number { return Number(v.toPrecision(12)) === 0 && Math.abs(v) < 1e-12 ? 0 : Number(v.toPrecision(14)); }

// ---- sorting -----------------------------------------------------------------------

/** A cell relocated by (dr, dc): relative references shift like a copy, shared/array formula info is dropped. */
export function movedCell(cell: Cell, dr: number, dc = 0): Cell {
  const out: Cell = { ...cell };
  delete out.sh; delete out.arr; delete out.rawF;
  if (out.f !== undefined && (dr || dc)) { out.f = shiftFormula(out.f, dr, dc); out.v = null; }
  return out;
}

/** Where each row of the range goes when sorted by a column. Rows filtered out or hidden keep their place. */
export function sortOrder(sheet: Sheet, range: Range, col: number, ascending: boolean, hasHeader: boolean): { from: number; to: number }[] {
  const slots = visibleRows(sheet, range.r1 + (hasHeader ? 1 : 0), range.r2);
  const collator = new Intl.Collator(locale().id === "tr" ? "tr" : "en", { numeric: true, sensitivity: "base" });
  const rank = (v: Value) => (v === null || v === "" ? 9 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : typeof v === "boolean" ? 2 : 3);
  const rows = slots.map((r) => { const v = sheet.cells.get(key(r, col))?.v ?? null; return { r, v, rank: rank(v) }; });
  rows.sort((a, b) => {
    if (a.rank === 9 || b.rank === 9) return a.rank - b.rank;   // blanks last, whichever way
    let cmp = a.rank - b.rank;
    if (!cmp) {
      if (typeof a.v === "number") cmp = a.v - (b.v as number);
      else if (typeof a.v === "string") cmp = collator.compare(a.v, b.v as string);
      else if (typeof a.v === "boolean") cmp = Number(a.v) - Number(b.v);
    }
    return ascending ? cmp : -cmp;
  });
  return rows.map((row, i) => ({ from: row.r, to: slots[i] }));
}

/** Sort the rows of a range. A row always moves whole, hidden columns included. */
export function sortChanges(sheet: Sheet, range: Range, col: number, ascending: boolean, hasHeader: boolean): CellChange[] {
  const changes: CellChange[] = [];
  for (const { from, to } of sortOrder(sheet, range, col, ascending, hasHeader)) {
    if (from === to) continue;
    for (let c = range.c1; c <= range.c2; c++) { const src = sheet.cells.get(key(from, c)); if (src || sheet.cells.has(key(to, c))) changes.push({ r: to, c, cell: src ? movedCell(src, to - from) : null }); }
  }
  return changes;
}

/** The sheet's links after rows of the range changed places. */
export function movedLinks(sheet: Sheet, range: Range, order: { from: number; to: number }[]): Hyperlink[] {
  const to = new Map(order.map((o) => [o.from, o.to]));
  return sheet.hyperlinks.map((h) => { const p = parseRef(h.ref); if (!p || p.r1 !== p.r2 || p.c1 < range.c1 || p.c2 > range.c2) return h; const r = to.get(p.r1); return r === undefined || r === p.r1 ? h : { ...h, ref: refOf({ r1: r, r2: r, c1: p.c1, c2: p.c2 }) }; });
}
/** Replace the sheet's links. */
export function linksEntry(sheet: Sheet, links: Hyperlink[]): Entry {
  const before = sheet.hyperlinks;
  const set = (l: Hyperlink[]) => { sheet.hyperlinks = l; sheet.dirty = true; };
  set(links);
  return { label: "Links", undo() { set(before); }, redo() { set(links); } };
}
/** Is any cell of the range merged with another? (Sorting would pull the pieces apart.) */
export function hasMerges(sheet: Sheet, rg: Range): boolean { return sheet.merges.some((m) => !(m.r2 < rg.r1 || m.r1 > rg.r2 || m.c2 < rg.c1 || m.c1 > rg.c2)); }

// ---- clear -----------------------------------------------------------------------------

export function clearChanges(sheet: Sheet, ranges: Range[], what: "contents" | "formats" | "all"): CellChange[] {
  const changes: CellChange[] = [];
  const seen = new Set<number>();
  for (const rg0 of ranges) {
    // hidden rows and columns are left alone
    for (const rg of visibleParts(sheet, boundRange(sheet, rg0))) for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
      const k = key(r, c);
      if (seen.has(k)) continue; seen.add(k);
      const cell = sheet.cells.get(k);
      if (!cell) continue;
      if (what === "all") changes.push({ r, c, cell: null });
      else if (what === "contents") changes.push({ r, c, cell: cell.s ? { v: null, s: cell.s } : null });
      else changes.push({ r, c, cell: cell.v === null && !cell.f ? null : cell.f !== undefined ? { v: cell.v, f: cell.f, s: 0 } : { v: cell.v, s: 0 } });
    }
  }
  return changes;
}

export { DEFAULT_FONT, serialToDate, dateToSerial, inRange, cellRef, mergeAt };
