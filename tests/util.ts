// Small helpers shared by the Sheets tests.
import { blankWorkbook } from "../src/sheets/csv";
import { Engine } from "../src/sheets/formula/engine";
import { Workbook, Sheet, Value, key, parseRef, newSheet, updateExtent } from "../src/sheets/model";

type Input = string | number | boolean | null;

/** Put a value (or "=formula") in a cell by its A1 name. */
export function put(s: Sheet, ref: string, v: Input, style = 0) {
  const p = parseRef(ref)!;
  s.cells.set(key(p.r1, p.c1), typeof v === "string" && v.startsWith("=") ? { v: null, f: v.slice(1), s: style } : { v, s: style });
  s.formulaKeys = undefined;
  updateExtent(s, p.r1, p.c1);
}
export function val(s: Sheet, ref: string): Value { const p = parseRef(ref)!; return s.cells.get(key(p.r1, p.c1))?.v ?? null; }
export function fml(s: Sheet, ref: string): string | undefined { const p = parseRef(ref)!; return s.cells.get(key(p.r1, p.c1))?.f; }
/** Error code of a cell, or its value when it is not an error. */
export function err(s: Sheet, ref: string): unknown { const v = val(s, ref); return v && typeof v === "object" ? v.e : v; }

/** Workbook with one sheet filled from a grid (rows of values). */
export function book(rows: Input[][] = [], name = "Sheet1"): { wb: Workbook; s: Sheet; engine: Engine } {
  const wb = blankWorkbook(name);
  fill(wb.sheets[0], rows);
  return { wb, s: wb.sheets[0], engine: new Engine(wb) };
}
export function fill(s: Sheet, rows: Input[][]) {
  rows.forEach((row, r) => row.forEach((v, c) => {
    if (v === null) return;
    s.cells.set(key(r, c), typeof v === "string" && v.startsWith("=") ? { v: null, f: v.slice(1), s: 0 } : { v, s: 0 });
    updateExtent(s, r, c);
  }));
  s.formulaKeys = undefined;
}
export function addSheet(wb: Workbook, name: string, rows: Input[][] = []): Sheet {
  const s = newSheet(name, wb.sheets.length + 1, "", "");
  s.dirty = true;
  wb.sheets.push(s);
  fill(s, rows);
  return s;
}
/** Evaluate one formula against a grid of values. */
export function calc(formula: string, rows: Input[][] = []): unknown {
  const { s, engine } = book(rows);
  const v = engine.evaluateFormula(formula.replace(/^=/, ""), s, 500, 50);
  return v && typeof v === "object" ? v.e : v;
}
/** The sheet as rows of values, for comparing. */
export function grid(s: Sheet): Value[][] {
  const out: Value[][] = [];
  for (let r = 0; r <= s.maxRow; r++) { const row: Value[] = []; for (let c = 0; c <= s.maxCol; c++) row.push(s.cells.get(key(r, c))?.v ?? null); out.push(row); }
  return out;
}
