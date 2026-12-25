// Formula parser and evaluator with a practical Excel function set. Unknown
// functions leave the cell's cached value untouched (Excel recalculates on
// open because the writer sets fullCalcOnLoad).
import { Workbook, Sheet, Cell, Value, CellError, key, isError, MAXR, MAXC, RefParts, parseRef, colName, quoteSheet } from "../model";
import { tokenize, Token, formulaFromFile, functionName, TURKISH_FUNCTIONS } from "./tokens";
import { formatValue, parseInput, todaySerial, nowSerial, serialToDate, dateToSerial, locale } from "../numfmt";

export type Val = number | string | boolean | CellError | null;
/** `full`: the size as written, when a range was cut down to the part of the sheet in use (what is beyond is blank). */
export interface Arr { rows: number; cols: number; get(i: number, j: number): Val; full?: { rows: number; cols: number }; }
type Any = Val | Arr;

const ERR = (e: string): CellError => ({ e });
const NA = ERR("#N/A"), VALUE = ERR("#VALUE!"), DIV0 = ERR("#DIV/0!"), REF = ERR("#REF!"), NAME = ERR("#NAME?"), NUM = ERR("#NUM!");
const isArr = (v: Any): v is Arr => !!v && typeof v === "object" && "rows" in v;

// ---- AST ---------------------------------------------------------------------

type Node =
  | { t: "num"; v: number } | { t: "str"; v: string } | { t: "bool"; v: boolean } | { t: "err"; v: string }
  | { t: "ref"; ref: RefParts } | { t: "name"; name: string }
  | { t: "func"; name: string; args: Node[] }
  | { t: "bin"; op: string; l: Node; r: Node } | { t: "un"; op: string; x: Node } | { t: "pct"; x: Node }
  | { t: "array"; rows: Node[][] };

const astCache = new Map<string, Node | CellError>();

class Parser {
  private i = 0;
  private toks: Token[];
  constructor(src: string) { this.toks = tokenize(src).filter((t) => t.type !== "ws"); }
  private peek(): Token | undefined { return this.toks[this.i]; }
  private next(): Token { return this.toks[this.i++]; }
  private isOp(text: string): boolean { const t = this.peek(); return !!t && t.type === "op" && t.text === text; }
  parse(): Node {
    const n = this.comparison();
    if (this.i < this.toks.length) throw new Error("Unexpected " + this.toks[this.i].text);
    return n;
  }
  private comparison(): Node {
    let l = this.concat();
    while (this.peek()?.type === "op" && ["=", "<>", "<", ">", "<=", ">="].includes(this.peek()!.text)) { const op = this.next().text; l = { t: "bin", op, l, r: this.concat() }; }
    return l;
  }
  private concat(): Node { let l = this.additive(); while (this.isOp("&")) { this.next(); l = { t: "bin", op: "&", l, r: this.additive() }; } return l; }
  private additive(): Node { let l = this.term(); while (this.isOp("+") || this.isOp("-")) { const op = this.next().text; l = { t: "bin", op, l, r: this.term() }; } return l; }
  private term(): Node { let l = this.power(); while (this.isOp("*") || this.isOp("/")) { const op = this.next().text; l = { t: "bin", op, l, r: this.power() }; } return l; }
  private power(): Node { let l = this.unary(); while (this.isOp("^")) { this.next(); l = { t: "bin", op: "^", l, r: this.unary() }; } return l; }
  private unary(): Node {
    if (this.isOp("-")) { this.next(); return { t: "un", op: "-", x: this.unary() }; }
    if (this.isOp("+")) { this.next(); return this.unary(); }
    return this.postfix();
  }
  private postfix(): Node { let x = this.primary(); while (this.isOp("%")) { this.next(); x = { t: "pct", x }; } return x; }
  private primary(): Node {
    const t = this.next();
    if (!t) throw new Error("Unexpected end");
    switch (t.type) {
      case "num": return { t: "num", v: t.value };
      case "str": return { t: "str", v: t.value };
      case "bool": return { t: "bool", v: t.value };
      case "err": return { t: "err", v: t.value };
      case "ref": {
        // range operator between two refs: A1:B2 already tokenized; support "A1:" "INDEX(...)"? keep simple
        return { t: "ref", ref: t.ref };
      }
      case "name": return { t: "name", name: t.text };
      case "func": {
        const lp = this.next(); if (!lp || lp.type !== "lparen") throw new Error("Expected (");
        const args: Node[] = [];
        if (this.peek()?.type !== "rparen") {
          for (;;) {
            if (this.peek()?.type === "sep") { args.push({ t: "err", v: "#EMPTY" }); this.next(); continue; }
            args.push(this.comparison());
            if (this.peek()?.type === "sep") { this.next(); if (this.peek()?.type === "rparen") { args.push({ t: "err", v: "#EMPTY" }); break; } continue; }
            break;
          }
        }
        const rp = this.next(); if (!rp || rp.type !== "rparen") throw new Error("Expected )");
        return { t: "func", name: t.name, args };
      }
      case "lparen": { const n = this.comparison(); const rp = this.next(); if (!rp || rp.type !== "rparen") throw new Error("Expected )"); return n; }
      case "lbrace": {
        const rows: Node[][] = [[]];
        while (this.peek() && this.peek()!.type !== "rbrace") {
          const tk = this.peek()!;
          if (tk.type === "sep") { this.next(); if (tk.text === ";") rows.push([]); continue; }
          rows[rows.length - 1].push(this.comparison());
        }
        this.next();
        return { t: "array", rows };
      }
      default: throw new Error("Unexpected " + t.text);
    }
  }
}

export function parseFormula(f: string): Node | CellError {
  let n = astCache.get(f);
  if (n) return n;
  try { n = new Parser(f).parse(); } catch { n = ERR("#ERROR!"); }
  astCache.set(f, n);
  return n;
}

// ---- helpers -----------------------------------------------------------------

function toNum(v: Val): number | CellError {
  if (typeof v === "number") return v;
  if (v === null) return 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (isError(v)) return v;
  const p = parseInput(v, locale());
  if (typeof p.value === "number") return p.value;
  return VALUE;
}
function toStr(v: Val): string {
  if (v === null) return "";
  if (typeof v === "string") return v;
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (isError(v)) return v.e;
  return numToText(v);
}
/** Excel's number-to-text coercion: up to 15 significant digits, no grouping, scientific only for extreme magnitudes. */
function numToText(v: number): string {
  if (!isFinite(v)) return "#NUM!";
  if (v === 0) return "0";
  const a = Math.abs(v);
  if (a >= 1e21 || a < 1e-9) return v.toExponential(14).replace(/\.?0+e/, "e").replace("e+", "E+").replace("e-", "E-");
  let s = Number(v.toPrecision(15)).toString();
  if (/e/i.test(s)) s = v.toLocaleString("en-US", { useGrouping: false, maximumFractionDigits: 15 });
  return s;
}
function mapAny(v: Any, f: (x: Val) => Val): Any { if (!isArr(v)) return f(v); const a = v; return { rows: a.rows, cols: a.cols, full: a.full, get: (i, j) => f(a.get(i, j)) }; }
/** Element (i, j) of an operand stretched to the size of the others. */
function pick(v: Any, i: number, j: number): Val {
  if (!isArr(v)) return v;
  const fr = v.full?.rows ?? v.rows, fc = v.full?.cols ?? v.cols;
  const ii = fr === 1 ? 0 : i, jj = fc === 1 ? 0 : j;
  if (ii >= fr || jj >= fc) return NA;
  return ii < v.rows && jj < v.cols ? v.get(ii, jj) : null;
}
/** Element-wise binary operation with Excel broadcasting: single row/column/cell operands stretch, other size mismatches give #N/A. */
function zipAny(l: Any, r: Any, f: (a: Val, b: Val) => Val): Any {
  if (!isArr(l) && !isArr(r)) return f(l, r);
  const la = isArr(l) ? l : null, ra = isArr(r) ? r : null;
  const rows = Math.max(la ? la.rows : 1, ra ? ra.rows : 1), cols = Math.max(la ? la.cols : 1, ra ? ra.cols : 1);
  const full = (la && la.full) || (ra && ra.full) ? { rows: Math.max(la ? sizeOf(la).rows : 1, ra ? sizeOf(ra).rows : 1), cols: Math.max(la ? sizeOf(la).cols : 1, ra ? sizeOf(ra).cols : 1) } : undefined;
  const reader = (v: Any): ((i: number, j: number) => Val) => {
    if (!isArr(v)) return () => v;
    const z = sizeOf(v);
    return z.rows === v.rows && z.cols === v.cols && v.rows >= rows && v.cols >= cols ? v.get : (i, j) => pick(v, i, j);   // same size: nothing to stretch
  };
  const left = reader(l), right = reader(r);
  return { rows, cols, full, get: (i, j) => { const a = left(i, j), b = right(i, j); if (a !== null && typeof a === "object") return a; if (b !== null && typeof b === "object") return b; return f(a, b); } };
}
function toBool(v: Val): boolean | CellError {
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (v === null) return false;
  if (isError(v)) return v;
  const u = v.toUpperCase(); if (u === "TRUE") return true; if (u === "FALSE") return false;
  return VALUE;
}
function first(v: Any): Val { return isArr(v) ? v.get(0, 0) : v; }
function isErrObj(x: unknown): x is CellError { return !!x && typeof x === "object" && typeof (x as any).e === "string" && !("t" in (x as any)); }
function* iterate(v: Any): Generator<Val> {
  if (isArr(v)) { for (let i = 0; i < v.rows; i++) for (let j = 0; j < v.cols; j++) yield v.get(i, j); }
  else yield v;
}

/** Fifteen significant digits is what Excel compares: 0.1+0.2 equals 0.3. */
const sig15 = (v: number) => (Number.isInteger(v) ? v : Number(v.toPrecision(15)));
/** Lower case for matching; "İ" becomes a plain "i" (one character, so positions in the text hold). */
function lower(s: string): string { const l = s.replace(/İ/g, "i").toLowerCase(); return l; }

export function compare(a: Val, b: Val): number {
  const rank = (v: Val) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : typeof v === "boolean" ? 2 : 0);
  if (a === null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b === null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === "number" && typeof b === "number") { const d = a - b; return d === 0 || Math.abs(d) > 1e-9 * Math.abs(a) ? d : sig15(a) - sig15(b); }
  if (typeof a === "string" && typeof b === "string") { const x = lower(a), y = lower(b); return x < y ? -1 : x > y ? 1 : 0; }
  return (a ? 1 : 0) - (b ? 1 : 0);
}

/** Excel wildcards as a test on text: "*", "?", and "~" to mean the character itself. */
function wildcard(pattern: string): (s: string) => boolean { const re = new RegExp("^" + wildcardSource(lower(pattern)) + "$", "s"); return (s) => re.test(lower(s)); }
function wildcardSource(p: string): string {
  return p.replace(/~([*?~])|([*?])|([.+^${}()|[\]\\])/g, (_m, lit, wild, special) => (lit ? "\\" + lit : wild ? (wild === "*" ? ".*" : ".") : "\\" + special));
}
const hasWildcard = (v: Val): v is string => typeof v === "string" && /[*?]/.test(v);

/** Excel criteria: ">10", ">=01.09.2026", "<>x", "*ab?", "=", "5", "text" */
function makeCriteria(crit: Val): (v: Val) => boolean {
  // Numeric / boolean criteria compare directly (a text round trip would lose digits of barcodes and IDs); a number kept as text counts too
  if (typeof crit === "number") { const n = sig15(crit), t = String(crit); return (v) => (typeof v === "number" ? sig15(v) === n : typeof v === "string" && v === t); }
  if (typeof crit === "boolean") { const b = crit; return (v) => v === b; }
  let s = crit === null ? "" : typeof crit === "string" ? crit : toStr(crit);
  let op = "=";
  const m = /^(<>|>=|<=|=|<|>)(.*)$/s.exec(s);
  if (m) { op = m[1]; s = m[2]; }
  const typed = /\d/.test(s) ? parseInput(s, locale()).value : null;   // a number, a percentage or a date as the user would type it
  const numCrit = typeof typed === "number" ? sig15(typed) : /^\s*[+-]?\d+(\.\d+)?\s*$/.test(s) && s.trim().length < 16 ? parseFloat(s) : null;
  if (op === "=" || op === "<>") {
    const neg = op === "<>";
    if (/[*?~]/.test(s)) { const match = wildcard(s); return (v) => (typeof v === "string" && match(v)) !== neg; }
    const want = lower(s);
    return (v) => {
      let r: boolean;
      if (numCrit !== null && typeof v === "number") r = sig15(v) === numCrit;
      else if (s === "") r = v === null || v === "";
      else r = typeof v !== "number" && v !== null && lower(toStr(v)) === want;
      return r !== neg;
    };
  }
  return (v) => {
    if (numCrit !== null) { if (typeof v !== "number") return false; const c = compare(v, numCrit); return op === ">" ? c > 0 : op === "<" ? c < 0 : op === ">=" ? c >= 0 : c <= 0; }
    if (v === null || typeof v === "number") return false;
    const c = compare(v, s);
    return op === ">" ? c > 0 : op === "<" ? c < 0 : op === ">=" ? c >= 0 : c <= 0;
  };
}

/** Thrown when formulas are nested too deep in each other to go on: this cell has to be calculated first. */
class Deferred { constructor(public sheet: Sheet, public r: number, public c: number) {} }
const MAX_DEPTH = 120;
const VOLATILE = /(^|[^\p{L}\d_.])(TODAY|NOW|RAND|RANDBETWEEN|OFFSET|INDIRECT|CELL|INFO)\s*\(/iu;

// ---- engine ------------------------------------------------------------------

/** An array formula that fills several cells keeps the results of the file; one for a single cell is worked out like any other. */
const isBlock = (cell: Cell): boolean => !!cell.arr && cell.arr.includes(":");

export class Engine {
  private values = new Map<string, Val>();     // sheet|r|c -> value in the current pass
  private computing = new Set<string>();
  unsupported = new Set<string>();
  private pass = 0;
  private lookupIndex = new Map<string, Map<string, number>>();
  /** Results of functions worked out over a whole range in this pass: a report asks for YEAR(A:A) in every one of its totals. */
  private mapped = new Map<string, Arr>();
  private mappedCells = 0;
  private inRecalc = false;

  constructor(public wb: Workbook) {}

  /** Normalised key for exact matching: case-insensitive for strings, type-exact otherwise. */
  keyOf(v: Val): string { return typeof v + "\u0000" + (typeof v === "string" ? lower(v) : typeof v === "number" ? String(sig15(v)) : String(v)); }

  /**
   * value -> first-index map for a lookup vector, memoised for the whole recalc pass. N exact
   * lookups over the same range then cost O(N) to build once plus O(1) each, instead of O(N)
   * apiece - the XLOOKUP/VLOOKUP/MATCH O(N^2) freeze on large sheets. Returns null when the
   * argument is not a plain cell range (so it has no stable key); the caller scans linearly then.
   */
  exactIndex(node: Node | undefined, arr: Arr, sheet: Sheet, byRow: boolean, colOffset = 0, last = false): Map<string, number> | null {
    if (!node || node.t !== "ref") return null;
    const rf = node.ref; const sh = this.sheetByName(rf.sheet, sheet); if (!sh) return null;
    const key = sh.name + "|" + rf.r1 + "," + rf.c1 + "," + rf.r2 + "," + rf.c2 + "|" + (byRow ? "R" : "C") + colOffset + (last ? "L" : "");
    let m = this.lookupIndex.get(key);
    if (m) return m;
    m = new Map<string, number>();
    const n = byRow ? arr.rows : arr.cols;
    for (let i = 0; i < n; i++) { const v = (byRow ? arr.get(i, colOffset) : arr.get(colOffset, i)) as Val; const k = this.keyOf(v); if (last || !m.has(k)) m.set(k, i); }
    this.lookupIndex.set(key, m);
    return m;
  }

  private sheetByName(name: string | null, current: Sheet): Sheet | null {
    if (!name) return current;
    const lower = name.toLowerCase();
    return this.wb.sheets.find((s) => s.name.toLowerCase() === lower) || null;
  }

  private depth = 0;
  private foreign = false;     // the formula being evaluated uses something we do not support

  /** Value of a cell, evaluating its formula when needed (memoised per pass). */
  cellValue(sheet: Sheet, r: number, c: number): Val {
    const cell = sheet.cells.get(key(r, c));
    if (!cell) return null;
    if (!cell.f || isBlock(cell)) return cell.v as Val;
    const k = sheet.name + "|" + r + "|" + c;
    if (this.values.has(k)) return this.values.get(k)!;
    if (this.computing.has(k)) return ERR("#CIRC!");
    // Every formula on the way to this one is a pile of stack frames. A column where each cell needs the one below
    // it would run out of stack, so past a limit the outermost cell is put aside until this one has a value.
    if (this.depth >= MAX_DEPTH) throw new Deferred(sheet, r, c);
    this.computing.add(k);
    this.depth++;
    const outer = this.foreign; this.foreign = false;
    let v: Val;
    try { v = this.run(cell.f, sheet, r, c, !!cell.arr); }
    catch (e) { if (e instanceof Deferred) throw e; v = VALUE; }
    finally { this.computing.delete(k); this.depth--; }
    // Functions we do not have, links to other workbooks, table references: the value the file came with stands
    if ((this.foreign || (isError(v) && (v.e === "#NAME?" || v.e === "#ERROR!"))) && cell.v !== null) v = cell.v as Val;
    this.foreign = outer;
    this.values.set(k, v);
    return v;
  }

  /** Evaluate with nothing pending, working through the cells that had to be put aside. */
  private settle<T>(run: () => T, home: string): T | CellError {
    const waiting: { key: string; run: () => unknown }[] = [{ key: home, run }];
    const queued = new Set([home]);
    for (;;) {
      const top = waiting[waiting.length - 1];
      try {
        const v = top.run();
        waiting.pop(); queued.delete(top.key);
        if (!waiting.length) return v as T;
      } catch (e) {
        if (!(e instanceof Deferred)) throw e;
        const k = e.sheet.name + "|" + e.r + "|" + e.c;
        if (queued.has(k)) { this.values.set(k, ERR("#CIRC!")); if (waiting.length === 1) return ERR("#CIRC!"); while (waiting.length && waiting[waiting.length - 1].key !== k && waiting.length > 1) queued.delete(waiting.pop()!.key); continue; }
        queued.add(k);
        waiting.push({ key: k, run: () => this.cellValue(e.sheet, e.r, e.c) });
      }
    }
  }

  evaluateFormula(f: string, sheet: Sheet, r: number, c: number): Val {
    if (!this.inRecalc) this.lookupIndex.clear();   // a standalone eval (editing/F9) starts fresh
    return this.settle(() => this.run(f, sheet, r, c), "*");
  }
  /** Every value a formula gives, with the style of the cell each comes from: the choices of a drop-down list. */
  evaluateList(f: string, sheet: Sheet, r: number, c: number): { v: Val; s: number }[] {
    const ast = parseFormula(f), out: { v: Val; s: number }[] = [];
    if (isErrObj(ast)) return out;
    if (!this.inRecalc) this.lookupIndex.clear();
    const rf = this.rangeNode(ast, sheet), sh = rf ? this.sheetByName(rf.sheet, sheet) : null;
    if (rf && sh) {
      for (let i = rf.r1; i <= Math.min(rf.r2, sh.maxRow); i++) for (let j = rf.c1; j <= Math.min(rf.c2, sh.maxCol); j++) out.push({ v: this.settle(() => this.cellValue(sh, i, j), "*"), s: sh.cells.get(key(i, j))?.s || 0 });
      return out;
    }
    const v = this.settle(() => this.ev(ast, sheet, r, c), "*");
    if (!isArr(v)) return [{ v: v as Val, s: 0 }];
    for (let i = 0; i < Math.min(v.rows, 5000); i++) for (let j = 0; j < v.cols; j++) out.push({ v: this.settle(() => v.get(i, j), "*"), s: 0 });
    return out;
  }
  private run(f: string, sheet: Sheet, r: number, c: number, whole = false): Val {
    const ast = parseFormula(f);
    if (isErrObj(ast)) { this.foreign = true; return ast; }
    const outer = this.whole; this.whole = whole;
    try {
      const v = first(this.one(ast, sheet, r, c));
      return typeof v === "number" && !isFinite(v) ? NUM : v;
    } finally { this.whole = outer; }
  }

  /**
   * Are ranges being worked through cell by cell? They are inside SUM, SUMPRODUCT and the like, and in
   * array formulas. Elsewhere a range where one value belongs stands for its cell in the row (or
   * column) of the formula: =A:A*2 in C5 is A5*2, and VLOOKUP(A:A, ...) looks up A5.
   */
  private whole = false;
  /** Evaluate something used as a single value. */
  private one(n: Node, sheet: Sheet, r: number, c: number): Any {
    const v = this.ev(n, sheet, r, c);
    if (this.whole || !isArr(v)) return v;
    const rf = this.rangeNode(n, sheet);
    if (!rf) return v;
    if (rf.r1 === rf.r2 && rf.c1 === rf.c2) return v.get(0, 0);
    if (rf.c1 === rf.c2) return r >= rf.r1 && r <= rf.r2 ? pick(v, r - rf.r1, 0) : VALUE;
    if (rf.r1 === rf.r2) return c >= rf.c1 && c <= rf.c2 ? pick(v, 0, c - rf.c1) : VALUE;
    return VALUE;
  }
  /** The reference an expression consists of, written out or through a name. */
  private rangeNode(n: Node | null, sheet: Sheet): RefParts | null {
    if (n?.t === "ref") return n.ref;
    return n?.t === "name" && this.lookupScope(n.name) === undefined ? this.rangeNode(this.nameAst(n.name, sheet), sheet) : null;
  }

  /**
   * Must a formula be saved as an array formula? Excel works through a range cell by cell only in
   * those and inside SUMPRODUCT; =SUM(LEN(A1:A9)) saved as a plain formula would give another result there.
   */
  needsArray(f: string, sheet: Sheet): boolean {
    const ast = parseFormula(f);
    if (isErrObj(ast)) return false;
    const many = (n: Node) => { const rf = this.rangeNode(n, sheet); return !!rf && (rf.r1 !== rf.r2 || rf.c1 !== rf.c2); };
    const walk = (n: Node, whole: boolean, own: boolean): boolean => {
      const single = (x: Node) => (whole && !own && many(x)) || walk(x, whole, own);
      switch (n.t) {
        case "un": case "pct": return single(n.x);
        case "bin": return single(n.l) || single(n.r);
        case "func": {
          if (n.name === "LET") return n.args.some((x) => many(x) || walk(x, true, false));
          const each = EACH[n.name], branch = BRANCHES.has(n.name);
          if (branch && own) own = false;   // IF looks at one value even inside SUMPRODUCT
          return n.args.some((x, i) => (each?.(i) ? single(x) : branch ? walk(x, whole, own) : walk(x, true, own || n.name === "SUMPRODUCT" || (n.name === "INDEX" && i === 0))));
        }
      }
      return false;
    };
    return walk(ast, false, false);
  }

  /** Does the workbook need calculating before it is shown? (no stored results, or results that depend on today) */
  needsCalcOnOpen(): boolean {
    let need = false;
    for (const sheet of this.wb.sheets) {
      const fk = new Set<number>();
      for (const [k, cell] of sheet.cells) if (cell.f !== undefined) { fk.add(k); if (!need && !isBlock(cell) && (cell.v === null || VOLATILE.test(cell.f))) need = true; }
      sheet.formulaKeys = fk;
    }
    return need;
  }

  /** Recalculate every formula cell; returns the number of cells whose cached value changed. */
  recalcAll(): number {
    this.values.clear();
    this.computing.clear();
    this.unsupported.clear();
    this.lookupIndex.clear();
    this.mapped.clear(); this.mappedCells = 0;
    this.inRecalc = true;
    this.pass++;
    let changed = 0;
    for (const sheet of this.wb.sheets) {
      // The set of formula cells is cached per sheet (applyCellChanges keeps it current; structural edits reset it),
      // so a plain-value edit on an 800k-cell sheet does not walk every cell.
      if (!sheet.formulaKeys) { const fk = new Set<number>(); for (const [k, cell] of sheet.cells) if (cell.f !== undefined) fk.add(k); sheet.formulaKeys = fk; }
      for (const k of sheet.formulaKeys) {
        const cell = sheet.cells.get(k);
        if (!cell || cell.f === undefined) { sheet.formulaKeys.delete(k); continue; }
        if (isBlock(cell)) continue;
        const r = Math.floor(k / MAXC), c = k % MAXC;
        const v = this.settle(() => this.cellValue(sheet, r, c), sheet.name + "|" + r + "|" + c);
        if (!sameVal(v, cell.v as Val)) { sheet.cells.set(k, { ...cell, v: v as Value }); changed++; sheet.dirty = true; }
      }
    }
    this.inRecalc = false;
    this.mapped.clear();
    return changed;
  }

  private rangeArr(ref: RefParts, sheet: Sheet): Arr | CellError {
    const sh = this.sheetByName(ref.sheet, sheet);
    if (!sh) return REF;
    // Everything below and to the right of the data is blank: a range that runs to the edge of the sheet (A:A, or
    // A1:A1048576 written out) stops there
    const r1 = ref.r1, c1 = ref.c1;
    const r2 = ref.r2 >= MAXR - 1 ? Math.min(ref.r2, Math.max(sh.maxRow, r1)) : ref.r2, c2 = ref.c2 >= MAXC - 1 ? Math.min(ref.c2, Math.max(sh.maxCol, c1)) : ref.c2;
    const self = this;
    const rows = r2 - r1 + 1, cols = c2 - c1 + 1;
    const full = { rows: ref.r2 - r1 + 1, cols: ref.c2 - c1 + 1 };
    return { rows, cols, full, get: (i, j) => (i < 0 || j < 0 || i >= full.rows || j >= full.cols ? REF : i >= rows || j >= cols ? null : self.cellValue(sh, r1 + i, c1 + j)) };
  }
  /** Public helpers for functions that work on references (SUBTOTAL, OFFSET, INDIRECT, SUMIF sum_range). */
  sheetFor(name: string | null, current: Sheet): Sheet | null { return this.sheetByName(name, current); }
  rangeOf(ref: RefParts, sheet: Sheet): Arr | CellError { return this.rangeArr(ref, sheet); }
  /** Range of the given size anchored at the top-left of a reference argument (SUMIF's sum_range rule). */
  anchoredArr(node: Node | undefined, rows: number, cols: number, sheet: Sheet): Arr | null {
    if (!node || node.t !== "ref") return null;
    const sh = this.sheetByName(node.ref.sheet, sheet); if (!sh) return null;
    const r1 = node.ref.r1, c1 = node.ref.c1; const self = this;
    return { rows, cols, get: (i, j) => self.cellValue(sh, r1 + i, c1 + j) };
  }

  private ev(n: Node, sheet: Sheet, r: number, c: number): Any {
    switch (n.t) {
      case "num": return n.v;
      case "str": return n.v;
      case "bool": return n.v;
      case "err": return n.v === "#EMPTY" ? null : ERR(n.v);
      case "ref": {
        if (!n.ref.isRange) { const sh = this.sheetByName(n.ref.sheet, sheet); if (!sh) return REF; return this.cellValue(sh, n.ref.r1, n.ref.c1); }
        return this.rangeArr(n.ref, sheet);
      }
      case "name": {
        if (this.scopes.length) { const bound = this.lookupScope(n.name); if (bound !== undefined) return bound; }
        const ast = this.nameAst(n.name, sheet);
        if (!ast) { this.foreign = true; return NAME; }
        if (this.nameDepth > 20) return NAME;   // a name defined through itself
        this.nameDepth++;
        try { return this.ev(ast, sheet, r, c); } finally { this.nameDepth--; }
      }
      case "array": {
        const rows = n.rows.map((row) => row.map((x) => first(this.ev(x, sheet, r, c))));
        return { rows: rows.length, cols: rows[0]?.length || 0, get: (i, j) => rows[i]?.[j] ?? null };
      }
      case "un": return mapAny(this.one(n.x, sheet, r, c), (x) => { const v = toNum(x); return isError(v) ? v : -v; });
      case "pct": return mapAny(this.one(n.x, sheet, r, c), (x) => { const v = toNum(x); return isError(v) ? v : v / 100; });
      case "bin": { const l = this.one(n.l, sheet, r, c), rr = this.one(n.r, sheet, r, c); return zipAny(l, rr, (a, b) => this.binary(n.op, a, b)); }
      case "func": return this.call(n.name, n.args, sheet, r, c);
    }
  }

  private nameDepth = 0;
  /** What a defined name stands for: a range, a constant or a formula. A sheet's own name comes before the workbook's. */
  nameAst(name: string, sheet: Sheet): Node | null {
    const all = this.wb.definedNames.filter((d) => d.name.toLowerCase() === name.toLowerCase());
    const dn = all.find((d) => d.sheet === sheet) || all.find((d) => !d.sheet) || null;
    if (!dn) return null;
    const ast = parseFormula(formulaFromFile(dn.ref.replace(/^=/, "")));
    return isErrObj(ast) ? null : ast;
  }

  private binary(op: string, a: Val, b: Val): Val {
    if (isError(a)) return a;
    if (isError(b)) return b;
    switch (op) {
      case "&": return toStr(a) + toStr(b);
      case "=": return compare(a, b) === 0;
      case "<>": return compare(a, b) !== 0;
      case "<": return compare(a, b) < 0;
      case ">": return compare(a, b) > 0;
      case "<=": return compare(a, b) <= 0;
      case ">=": return compare(a, b) >= 0;
    }
    const x = toNum(a), y = toNum(b);
    if (isError(x)) return x; if (isError(y)) return y;
    switch (op) {
      case "+": return x + y;
      case "-": return x - y;
      case "*": return x * y;
      case "/": return y === 0 ? DIV0 : x / y;
      case "^": { const p = Math.pow(x, y); return isFinite(p) ? p : NUM; }
    }
    return VALUE;
  }

  /** LET() bindings, innermost last. */
  private scopes: Map<string, Any>[] = [];
  private lookupScope(name: string): Any | undefined {
    const k = name.toUpperCase();
    for (let i = this.scopes.length - 1; i >= 0; i--) { const s = this.scopes[i]; if (s.has(k)) return s.get(k); }
    return undefined;
  }

  private call(name: string, args: Node[], sheet: Sheet, r: number, c: number): Any {
    if (name === "LET") {
      // LET(name1, value1, [name2, value2, ...], expression) — names are visible to later values and the expression
      if (args.length < 3 || args.length % 2 === 0) return VALUE;
      const scope = new Map<string, Any>();
      this.scopes.push(scope);
      try {
        for (let i = 0; i + 1 < args.length - 1; i += 2) {
          const nm = args[i];
          if (nm.t !== "name") return VALUE; // names that look like cell references (x1) are not valid LET names
          scope.set(nm.name.toUpperCase(), this.all(args[i + 1], sheet, r, c));
        }
        return this.ev(args[args.length - 1], sheet, r, c);
      } finally { this.scopes.pop(); }
    }
    const fn = FUNCS[name];
    if (!fn) { this.unsupported.add(name); this.foreign = true; return NAME; }
    const each = EACH[name], branch = BRANCHES.has(name);
    // Every argument is evaluated once, when it is first asked for: IF leaves the other branch alone
    const got: (Any | undefined)[] = [];
    const arg = (i: number): Any | undefined => {
      if (i >= args.length) return undefined;
      if (got[i] === undefined) got[i] = each?.(i) ? this.one(args[i], sheet, r, c) : branch ? this.ev(args[i], sheet, r, c) : this.all(args[i], sheet, r, c);
      return got[i];
    };
    /** A cell passed by reference: SUM(A1) skips text in A1, SUM("x") does not. */
    const byRef = (n: Node | null | undefined): boolean => !!n && (n.t === "ref" || (n.t === "name" && this.lookupScope(n.name) === undefined && byRef(this.nameAst(n.name, sheet))) || (n.t === "func" && (n.name === "INDEX" || n.name === "OFFSET" || n.name === "INDIRECT")));
    let ei = -1, ej = -1;   // the element being worked out, when an argument that should be one value is a range
    const ev = (i: number) => { const v = arg(i); return ei >= 0 && v !== undefined && isArr(v) && (branch || each!(i)) ? pick(v, ei, ej) : v; };
    const ctx: Ctx = {
      eval: ev, node: (i) => args[i], n: args.length, sheet, r, c, engine: this,
      arr: (i) => { const v = ev(i) ?? null; return isArr(v) ? v : { rows: 1, cols: 1, get: () => v }; },
      agg: (i) => { const v = ev(i) ?? null; return isArr(v) || !byRef(args[i]) ? v : { rows: 1, cols: 1, get: () => v }; },
    };
    const run = (): Any => {
      try { const v = fn(ctx); return typeof v === "number" && !isFinite(v) ? NUM : v; }
      catch (e) { if (e instanceof Deferred) throw e; return e && typeof e === "object" && "e" in (e as any) ? (e as CellError) : VALUE; }
    };
    if (!each) return run();
    const lists: Arr[] = [];
    for (let i = 0; i < args.length; i++) if (each(i)) { const v = arg(i)!; if (isArr(v)) lists.push(v); }
    if (!lists.length) return run();
    if (branch) for (let i = 0; i < args.length; i++) { const v = arg(i)!; if (isArr(v) && !lists.includes(v)) lists.push(v); }
    // plain ranges and constants only: the result does not depend on the cell the formula is in
    const id = this.inRecalc && name !== "RANDBETWEEN" && args.every((a) => a.t === "ref" || a.t === "num" || a.t === "str" || a.t === "bool")
      ? name + "|" + args.map((a) => (a.t === "ref" ? `${(this.sheetByName(a.ref.sheet, sheet) || sheet).name}!${a.ref.r1},${a.ref.c1},${a.ref.r2},${a.ref.c2}` : a.t + ":" + (a as { v: unknown }).v)).join("|") : "";
    const known = id && this.mapped.get(id);
    if (known) return known;
    const rows = Math.max(...lists.map((a) => a.rows)), cols = Math.max(...lists.map((a) => a.cols));
    const full = { rows: Math.max(...lists.map((a) => sizeOf(a).rows)), cols: Math.max(...lists.map((a) => sizeOf(a).cols)) };
    const out: Val[] = new Array(rows * cols);
    for (ei = 0; ei < rows; ei++) for (ej = 0; ej < cols; ej++) out[ei * cols + ej] = first(run());
    ei = ej = -1;
    const res: Arr = { rows, cols, full, get: (i, j) => out[i * cols + j] ?? null };
    if (id && this.mappedCells + out.length < 4e6) { this.mapped.set(id, res); this.mappedCells += out.length; }
    return res;
  }
  /** Evaluate the argument of a function that takes ranges. */
  private all(n: Node, sheet: Sheet, r: number, c: number): Any {
    const outer = this.whole; this.whole = true;
    try { return this.ev(n, sheet, r, c); } finally { this.whole = outer; }
  }
}

function sameVal(a: Val, b: Val): boolean {
  if (isError(a) || isError(b)) return isError(a) && isError(b) && a.e === b.e;
  return a === b;
}

// ---- functions ----------------------------------------------------------------

interface Ctx {
  eval(i: number): Any | undefined; node(i: number): Node | undefined; n: number; sheet: Sheet; r: number; c: number; engine: Engine;
  /** Argument i as a range, a single value being one cell. */
  arr(i: number): Arr;
  /** Argument i for a total: single cells count as ranges, so text in them is skipped. */
  agg(i: number): Any;
}
type Fn = (ctx: Ctx) => Any;

/**
 * Which arguments of a function are single values. Given a range there, the function is worked out
 * for each of its cells (see Engine.whole). All other arguments take ranges as they are.
 */
const EACH: Record<string, (i: number) => boolean> = {};
for (const n of ("ABS SQRT POWER MOD INT TRUNC ROUND ROUNDUP ROUNDDOWN CEILING FLOOR CEILING.MATH FLOOR.MATH EXP LN LOG LOG10 SIGN EVEN ODD RANDBETWEEN SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH RADIANS DEGREES FACT COMBIN PERMUT QUOTIENT MROUND "
  + "NOT ISBLANK ISNUMBER ISTEXT ISNONTEXT ISERROR ISERR ISNA ISLOGICAL ISEVEN ISODD N T LEN LEFT RIGHT MID TRIM UPPER LOWER PROPER CONCATENATE SUBSTITUTE REPLACE FIND SEARCH EXACT REPT CHAR CODE UNICHAR UNICODE CLEAN TEXT VALUE NUMBERVALUE FIXED ROMAN BASE DECIMAL "
  + "HEX2DEC DEC2HEX BIN2DEC DEC2BIN OCT2DEC DEC2OCT TEXTBEFORE TEXTAFTER ADDRESS HYPERLINK DATE YEAR MONTH DAY HOUR MINUTE SECOND TIME TIMEVALUE DATEVALUE DAYS DAYS360 YEARFRAC WEEKDAY WEEKNUM ISOWEEKNUM EDATE EOMONTH DATEDIF PMT IPMT PPMT FV PV NPER RATE SLN").split(" ")) EACH[n] = () => true;
const only = (...at: number[]) => (i: number) => at.includes(i);
for (const n of ["IF", "IFERROR", "IFNA", "IFS", "SWITCH", "CHOOSE", "MATCH", "XMATCH", "XLOOKUP", "RANK", "RANK.EQ", "RANK.AVG", "NPV"]) EACH[n] = only(0);
for (const n of ["SUMIF", "COUNTIF", "AVERAGEIF", "LARGE", "SMALL", "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC"]) EACH[n] = only(1);
for (const n of ["VLOOKUP", "HLOOKUP"]) EACH[n] = only(0, 2, 3);
for (const n of ["NETWORKDAYS", "WORKDAY", "NETWORKDAYS.INTL", "WORKDAY.INTL"]) EACH[n] = only(0, 1);
EACH.INDEX = only(1, 2);
EACH.COUNTIFS = (i) => i % 2 === 1;
for (const n of ["SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"]) EACH[n] = (i) => i > 0 && i % 2 === 0;
/** Functions that hand one of their arguments on as it is. */
const BRANCHES = new Set(["IF", "IFERROR", "IFNA", "IFS", "SWITCH", "CHOOSE"]);

const argVals = (ctx: Ctx, from = 0): Any[] => { const out: Any[] = []; for (let i = from; i < ctx.n; i++) out.push(ctx.agg(i)); return out; };
/** Feed every number among the arguments to f; the first error found is returned. */
const eachNum = (vals: Any[], f: (n: number) => void): CellError | null => {
  for (const v of vals) {
    if (isArr(v)) { for (let i = 0; i < v.rows; i++) for (let j = 0; j < v.cols; j++) { const x = v.get(i, j); if (typeof x === "number") f(x); else if (isError(x)) return x; } }
    else if (isError(v)) return v;
    else if (typeof v === "number") f(v);
    else if (typeof v === "boolean") f(v ? 1 : 0);
    else if (typeof v === "string") { const n = parseInput(v, locale()).value; if (typeof n === "number") f(n); else if (v !== "") return VALUE; }
  }
  return null;
};
const numsOf = (vals: Any[]): number[] | CellError => { const out: number[] = []; return eachNum(vals, (n) => out.push(n)) || out; };
/** Size of a range argument as written (A:A has 1048576 rows, however few hold data). */
const sizeOf = (a: Arr) => a.full ?? { rows: a.rows, cols: a.cols };
const need = (ctx: Ctx, i: number): Val => first(ctx.eval(i) ?? null);
const numArg = (ctx: Ctx, i: number, def?: number): number | CellError => { const v = ctx.eval(i); if (v === undefined || v === null) return def !== undefined ? def : 0; return toNum(first(v)); };
const strArg = (ctx: Ctx, i: number, def = ""): string | CellError => { const v = ctx.eval(i); if (v === undefined) return def; const f = first(v); return isError(f) ? f : toStr(f); };
const chk = <T>(v: T | CellError, f: (x: T) => Any): Any => (isError(v as any) ? (v as CellError) : f(v as T));

/** Round on the decimal digits, as Excel does: 1.005 is a little less than that in binary, but rounds to 1.01. */
function round(n: number, d: number, mode: "round" | "up" | "down"): number {
  d = Math.max(-20, Math.min(20, Math.trunc(d)));
  const shift = (x: number, by: number) => { const [m, e = "0"] = String(x).split("e"); return Number(m + "e" + (Number(e) + by)); };
  const x = shift(sig15(Math.abs(n)), d);
  if (!isFinite(x)) return n;
  const r = shift(mode === "round" ? Math.round(x) : mode === "up" ? Math.ceil(x) : Math.floor(x), -d);
  return n < 0 && r ? -r : r;
}
/** Nearest multiple of s; the quotient is taken on 15 digits so 0.7/0.1 is 7, not 6.999. */
const multiple = (x: number, s: number, f: (q: number) => number) => sig15(f(sig15(x / s)) * s);
/** Turkish Excel stores TEXT's format in its own letters: "gg.aa.yyyy" is dd.mm.yyyy. */
function englishFormat(f: string): string {
  if (!/(^|[^\p{L}])(g{1,4}|a{1,5})(?!\p{L})/iu.test(f.replace(/"[^"]*"/g, ""))) return f;
  const map: Record<string, string> = { g: "d", a: "m", y: "y", s: "h", d: "m", n: "s" };
  return f.replace(/"[^"]*"|\\.|([gaysdn])\1*/gi, (m, l?: string) => (l ? map[l.toLowerCase()].repeat(m.length) : m));
}

const dateParts = (serial: number, c?: Ctx) => { const d = serialToDate(Math.floor(serial), !!c?.engine.wb.date1904); return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate(), wd: d.getUTCDay() }; };
const makeDate = (y: number, m: number, d: number, c?: Ctx) => dateToSerial(new Date(Date.UTC(y, m, d)), !!c?.engine.wb.date1904);
function holidaySet(c: Ctx, i: number): Set<number> { const out = new Set<number>(); const v = c.eval(i); if (v === undefined) return out; for (const x of iterate(v)) if (typeof x === "number") out.add(Math.floor(x)); return out; }
function subtotalOf(code: number, vals: number[], cnta: number): Val {
  const n = vals.length, sum = vals.reduce((a, b) => a + b, 0);
  const mean = n ? sum / n : 0;
  const varS = n > 1 ? vals.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1) : NaN;
  const varP = n ? vals.reduce((a, b) => a + (b - mean) ** 2, 0) / n : NaN;
  switch (code) {
    case 1: return n ? mean : DIV0; case 2: return n; case 3: return cnta; case 4: return n ? vals.reduce((a, b) => Math.max(a, b)) : 0; case 5: return n ? vals.reduce((a, b) => Math.min(a, b)) : 0;
    case 6: return vals.reduce((a, b) => a * b, 1); case 7: return n > 1 ? Math.sqrt(varS) : DIV0; case 8: return n ? Math.sqrt(varP) : DIV0; case 9: return sum;
    case 10: return n > 1 ? varS : DIV0; case 11: return n ? varP : DIV0;
  }
  return VALUE;
}

/** Position of a value in a row or column. mode: 0 exact, 2 wildcards, -1 / 1 exact or the next smaller / larger. */
function lookupExact(needle: Val, arr: Arr, mode: number, last = false): number {
  const n = arr.rows === 1 ? arr.cols : arr.rows;
  const get = (i: number) => (arr.rows === 1 ? arr.get(0, i) : arr.get(i, 0));
  const match = mode === 2 && typeof needle === "string" ? wildcard(needle) : null;
  for (let q = 0; q < n; q++) {
    const i = last ? n - 1 - q : q;
    const v = get(i);
    if (match) { if (typeof v === "string" && match(v)) return i; }
    else if (typeof v === typeof needle && !isError(v) && (v === null ? needle === null : compare(v, needle) === 0)) return i;
  }
  if (mode !== -1 && mode !== 1) return -1;
  let best = -1;
  for (let i = 0; i < n; i++) {
    const v = get(i);
    if (typeof v !== typeof needle || isError(v) || v === null) continue;   // a heading above the numbers is not a candidate
    const cmp = compare(v, needle);
    if (mode === -1 && cmp < 0 && (best < 0 || compare(v, get(best)) > 0)) best = i;
    if (mode === 1 && cmp > 0 && (best < 0 || compare(v, get(best)) < 0)) best = i;
  }
  return best;
}
function lookupApprox(needle: Val, arr: Arr, colIdx: number, byRow: boolean): number {
  // last value <= needle (assumes sorted ascending); values of another type, such as the heading, are passed over
  const n = byRow ? arr.rows : arr.cols;
  let best = -1;
  for (let i = 0; i < n; i++) {
    const v = byRow ? arr.get(i, colIdx) : arr.get(colIdx, i);
    if (v === null || isError(v) || typeof v !== typeof needle) continue;
    if (compare(v, needle) <= 0) best = i; else break;
  }
  return best;
}
/** Exact match of `v` in one row or column of argument `i`, through the index when the argument is a plain range. */
function findExact(c: Ctx, i: number, arr: Arr, byRow: boolean, v: Val, last = false): number {
  const idx = c.engine.exactIndex(c.node(i), arr, c.sheet, byRow, 0, last);
  if (!idx) return lookupExact(v, byRow ? { rows: arr.rows, cols: 1, get: (r) => arr.get(r, 0) } : { rows: 1, cols: arr.cols, get: (_r, cc) => arr.get(0, cc) }, 0, last);
  return idx.get(c.engine.keyOf(v)) ?? -1;
}
/** XLOOKUP and XMATCH: argument m is the match mode, m + 1 the search mode. */
function findX(c: Ctx, v: Val, arr: Arr, m: number): number | CellError {
  const mode = numArg(c, m, 0), search = numArg(c, m + 1, 1);
  if (isError(mode)) return mode; if (isError(search)) return search;
  return mode === 0 ? findExact(c, 1, arr, arr.rows !== 1, v, search < 0) : lookupExact(v, arr, mode, search < 0);
}
/** VLOOKUP (down the first column) and HLOOKUP (along the first row). */
function tableLookup(c: Ctx, byRow: boolean): Any {
  const v = need(c, 0) ?? 0, tbl = c.arr(1), at = numArg(c, 2);
  if (isError(v)) return v; if (isError(at)) return at;
  const approx = c.n > 3 ? toBool(need(c, 3)) : true;
  if (isError(approx)) return approx;
  const k = Math.trunc(at);
  if (k < 1) return VALUE; if (k > (byRow ? sizeOf(tbl).cols : sizeOf(tbl).rows)) return REF;
  const firstLine: Arr = byRow ? { rows: tbl.rows, cols: 1, get: (r) => tbl.get(r, 0) } : { rows: 1, cols: tbl.cols, get: (_r, cc) => tbl.get(0, cc) };
  const i = approx ? lookupApprox(v, tbl, 0, byRow) : hasWildcard(v) ? lookupExact(v, firstLine, 2) : findExact(c, 1, tbl, byRow, v);
  return i < 0 ? NA : byRow ? tbl.get(i, k - 1) : tbl.get(k - 1, i);
}
const deviation = (a: number[], sample: boolean): number | CellError => { if (a.length < (sample ? 2 : 1)) return DIV0; const m = a.reduce((x, y) => x + y, 0) / a.length; return a.reduce((x, y) => x + (y - m) ** 2, 0) / (a.length - (sample ? 1 : 0)); };

/** Whole seconds since midnight, rounded as Excel shows them. */
const clock = (c: Ctx, f: (t: number) => number): Any => chk(numArg(c, 0), (s) => (s < 0 ? NUM : f(Math.round((s % 1) * 86400) % 86400)));

/** Totals skip the subtotals above them, or every group would count twice. */
const isSubtotal = (f: string | undefined) => !!f && /(SUBTOTAL|ALTTOPLAM|AGGREGATE)\s*\(/i.test(f);

const FUNCS: Record<string, Fn> = {
  SUM: (c) => { let t = 0; return eachNum(argVals(c), (n) => { t += n; }) || t; },
  AVERAGE: (c) => { let t = 0, k = 0; return eachNum(argVals(c), (n) => { t += n; k++; }) || (k ? t / k : DIV0); },
  MIN: (c) => { let m = Infinity; return eachNum(argVals(c), (n) => { if (n < m) m = n; }) || (m === Infinity ? 0 : m); },
  MAX: (c) => { let m = -Infinity; return eachNum(argVals(c), (n) => { if (n > m) m = n; }) || (m === -Infinity ? 0 : m); },
  COUNT: (c) => { let n = 0; for (const v of argVals(c)) for (const x of iterate(v)) if (typeof x === "number") n++; return n; },
  COUNTA: (c) => { let n = 0; for (const v of argVals(c)) for (const x of iterate(v)) if (x !== null && x !== "") n++; return n; },
  COUNTBLANK: (c) => { const a = c.arr(0), full = sizeOf(a); let n = full.rows * full.cols - a.rows * a.cols; for (const x of iterate(a)) if (x === null || x === "") n++; return n; },
  PRODUCT: (c) => chk(numsOf(argVals(c)), (a) => a.reduce((x, y) => x * y, 1)),
  ABS: (c) => chk(numArg(c, 0), Math.abs), SQRT: (c) => chk(numArg(c, 0), (x) => (x < 0 ? NUM : Math.sqrt(x))),
  POWER: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1), (y) => Math.pow(x, y))),
  MOD: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1), (y) => (y === 0 ? DIV0 : x - y * Math.floor(x / y)))),
  INT: (c) => chk(numArg(c, 0), Math.floor), TRUNC: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 0), (d) => round(x, d, "down"))),
  ROUND: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 0), (d) => round(x, d, "round"))),
  ROUNDUP: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 0), (d) => round(x, d, "up"))),
  ROUNDDOWN: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 0), (d) => round(x, d, "down"))),
  CEILING: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 1), (s) => (s === 0 ? 0 : x > 0 && s < 0 ? NUM : multiple(x, s, Math.ceil)))),
  FLOOR: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 1), (s) => (s === 0 ? DIV0 : x > 0 && s < 0 ? NUM : multiple(x, s, Math.floor)))),
  EXP: (c) => chk(numArg(c, 0), Math.exp), LN: (c) => chk(numArg(c, 0), (x) => (x <= 0 ? NUM : Math.log(x))), LOG10: (c) => chk(numArg(c, 0), (x) => (x <= 0 ? NUM : Math.log10(x))),
  LOG: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 10), (b) => (x <= 0 || b <= 0 ? NUM : Math.log(x) / Math.log(b)))),
  PI: () => Math.PI, RAND: () => Math.random(), RANDBETWEEN: (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (b) => Math.floor(Math.random() * (b - a + 1)) + a)),
  SIGN: (c) => chk(numArg(c, 0), Math.sign), EVEN: (c) => chk(numArg(c, 0), (x) => Math.sign(x) * Math.ceil(Math.abs(x) / 2) * 2), ODD: (c) => chk(numArg(c, 0), (x) => { const a = Math.ceil(Math.abs(x)); return Math.sign(x || 1) * (a % 2 ? a : a + 1); }),
  SUMPRODUCT: (c) => {
    const arrs: Arr[] = []; for (let i = 0; i < c.n; i++) arrs.push(c.arr(i));
    if (!arrs.length) return VALUE;
    const f0 = sizeOf(arrs[0]);
    for (const a of arrs) { const f = sizeOf(a); if (f.rows !== f0.rows || f.cols !== f0.cols) return VALUE; }
    // past the end of the shortest range there is a blank in every product
    const rows = Math.min(...arrs.map((a) => a.rows)), cols = Math.min(...arrs.map((a) => a.cols));
    let s = 0;
    for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) { let p = 1; for (const a of arrs) { const v = a.get(i, j); if (isError(v)) return v; p *= typeof v === "number" ? v : 0; } s += p; }
    return s;
  },
  SUMIF: (c) => { const rng = c.arr(0), test = makeCriteria(need(c, 1)); const from = c.n > 2 ? (c.engine.anchoredArr(c.node(2), rng.rows, rng.cols, c.sheet) ?? c.arr(2)) : rng; let s = 0, n = 0; for (let i = 0; i < rng.rows; i++) for (let j = 0; j < rng.cols; j++) if (test(rng.get(i, j))) { const v = from.get(i, j); if (isError(v)) return v; if (typeof v === "number") { s += v; n++; } } return s; },
  AVERAGEIF: (c) => { const rng = c.arr(0), test = makeCriteria(need(c, 1)); const from = c.n > 2 ? (c.engine.anchoredArr(c.node(2), rng.rows, rng.cols, c.sheet) ?? c.arr(2)) : rng; let s = 0, n = 0; for (let i = 0; i < rng.rows; i++) for (let j = 0; j < rng.cols; j++) if (test(rng.get(i, j))) { const v = from.get(i, j); if (isError(v)) return v; if (typeof v === "number") { s += v; n++; } } return n ? s / n : DIV0; },
  COUNTIF: (c) => { const rng = c.arr(0), test = makeCriteria(need(c, 1)); let n = 0; for (let i = 0; i < rng.rows; i++) for (let j = 0; j < rng.cols; j++) if (test(rng.get(i, j))) n++; return n; },
  SUMIFS: (c) => multiIf(c, "sum"), COUNTIFS: (c) => multiIf(c, "count"), AVERAGEIFS: (c) => multiIf(c, "avg"), MAXIFS: (c) => multiIf(c, "max"), MINIFS: (c) => multiIf(c, "min"),
  IF: (c) => { const t = toBool(need(c, 0)); if (isError(t)) return t; return t ? (c.n > 1 ? c.eval(1)! : true) : (c.n > 2 ? c.eval(2)! : false); },
  IFS: (c) => { for (let i = 0; i + 1 < c.n; i += 2) { const t = toBool(need(c, i)); if (isError(t)) return t; if (t) return c.eval(i + 1)!; } return NA; },
  IFERROR: (c) => { const v = c.eval(0)!; return isError(first(v)) ? c.eval(1)! : v; },
  IFNA: (c) => { const v = c.eval(0)!; const f = first(v); return isError(f) && f.e === "#N/A" ? c.eval(1)! : v; },
  AND: (c) => { let any = false; for (const v of argVals(c)) for (const x of iterate(v)) { if (x === null || x === "" || (isArr(v) && typeof x === "string")) continue; const b = toBool(x); if (isError(b)) return b; any = true; if (!b) return false; } return any ? true : VALUE; },
  OR: (c) => { let any = false; for (const v of argVals(c)) for (const x of iterate(v)) { if (x === null || x === "" || (isArr(v) && typeof x === "string")) continue; const b = toBool(x); if (isError(b)) return b; any = true; if (b) return true; } return any ? false : VALUE; },
  NOT: (c) => chk(toBool(need(c, 0)), (b) => !b), TRUE: () => true, FALSE: () => false,
  ISBLANK: (c) => { const v = need(c, 0); return v === null; }, ISNUMBER: (c) => typeof need(c, 0) === "number", ISTEXT: (c) => typeof need(c, 0) === "string", ISERROR: (c) => isError(need(c, 0)), ISNA: (c) => { const v = need(c, 0); return isError(v) && v.e === "#N/A"; }, ISLOGICAL: (c) => typeof need(c, 0) === "boolean", ISEVEN: (c) => chk(numArg(c, 0), (x) => Math.floor(x) % 2 === 0), ISODD: (c) => chk(numArg(c, 0), (x) => Math.floor(x) % 2 !== 0),
  NA: () => NA, N: (c) => { const v = need(c, 0); return typeof v === "number" ? v : typeof v === "boolean" ? (v ? 1 : 0) : 0; },
  LEN: (c) => chk(strArg(c, 0), (s) => s.length), LEFT: (c) => chk(strArg(c, 0), (s) => chk(numArg(c, 1, 1), (n) => s.slice(0, Math.max(0, n)))),
  RIGHT: (c) => chk(strArg(c, 0), (s) => chk(numArg(c, 1, 1), (n) => (n <= 0 ? "" : s.slice(-n)))),
  MID: (c) => chk(strArg(c, 0), (s) => chk(numArg(c, 1), (st) => chk(numArg(c, 2), (n) => (st < 1 || n < 0 ? VALUE : s.substr(st - 1, n))))),
  TRIM: (c) => chk(strArg(c, 0), (s) => s.replace(/ +/g, " ").replace(/^ | $/g, "")), UPPER: (c) => chk(strArg(c, 0), (s) => s.toLocaleUpperCase(locale().id === "tr" ? "tr" : "en")), LOWER: (c) => chk(strArg(c, 0), (s) => s.toLocaleLowerCase(locale().id === "tr" ? "tr" : "en")),
  PROPER: (c) => chk(strArg(c, 0), (s) => { const l = locale().id === "tr" ? "tr" : "en"; return s.toLocaleLowerCase(l).replace(/(^|[^\p{L}])(\p{L})/gu, (_m, a, b) => a + b.toLocaleUpperCase(l)); }),
  CONCAT: (c) => { let s = ""; for (const v of argVals(c)) for (const x of iterate(v)) { if (isError(x)) return x; s += toStr(x); } return s; },
  CONCATENATE: (c) => { let s = ""; for (const v of argVals(c)) { const x = first(v); if (isError(x)) return x; s += toStr(x); } return s; },
  TEXTJOIN: (c) => { const d = strArg(c, 0); if (isError(d)) return d; const skip = toBool(need(c, 1)); const parts: string[] = []; for (const v of argVals(c, 2)) for (const x of iterate(v)) { if (isError(x)) return x; if (skip === true && (x === null || x === "")) continue; parts.push(toStr(x)); } return parts.join(d); },
  SUBSTITUTE: (c) => chk(strArg(c, 0), (s) => chk(strArg(c, 1), (o) => chk(strArg(c, 2), (n) => { const inst = c.n > 3 ? numArg(c, 3) : null; if (inst !== null && !isError(inst)) { if (!o) return s; let idx = -o.length; for (let k = 0; k < inst; k++) { idx = s.indexOf(o, idx + o.length); if (idx < 0) return s; } return s.slice(0, idx) + n + s.slice(idx + o.length); } return o ? s.split(o).join(n) : s; }))),
  REPLACE: (c) => chk(strArg(c, 0), (s) => chk(numArg(c, 1), (st) => chk(numArg(c, 2), (n) => chk(strArg(c, 3), (nw) => s.slice(0, st - 1) + nw + s.slice(st - 1 + n))))),
  FIND: (c) => chk(strArg(c, 0), (f) => chk(strArg(c, 1), (s) => chk(numArg(c, 2, 1), (st) => { const i = s.indexOf(f, st - 1); return i < 0 ? VALUE : i + 1; }))),
  SEARCH: (c) => chk(strArg(c, 0), (f) => chk(strArg(c, 1), (s) => chk(numArg(c, 2, 1), (st) => { if (st < 1) return VALUE; const m = new RegExp(wildcardSource(lower(f)), "s").exec(lower(s).slice(st - 1)); return m ? m.index + st : VALUE; }))),
  EXACT: (c) => chk(strArg(c, 0), (a) => chk(strArg(c, 1), (b) => a === b)), REPT: (c) => chk(strArg(c, 0), (s) => chk(numArg(c, 1), (n) => s.repeat(Math.max(0, n)))),
  CHAR: (c) => chk(numArg(c, 0), (n) => String.fromCharCode(n)), CODE: (c) => chk(strArg(c, 0), (s) => (s ? s.charCodeAt(0) : VALUE)), CLEAN: (c) => chk(strArg(c, 0), (s) => s.replace(/[\x00-\x1f]/g, "")),
  TEXT: (c) => { const v = need(c, 0); const f = strArg(c, 1); if (isError(f)) return f; if (isError(v)) return v; return formatValue(v as Value, locale().id === "tr" ? englishFormat(f) : f, !!c.engine.wb.date1904).text; },
  VALUE: (c) => chk(strArg(c, 0), (s) => { const p = parseInput(s, locale()); return typeof p.value === "number" ? p.value : VALUE; }),
  NUMBERVALUE: (c) => chk(strArg(c, 0), (s) => chk(strArg(c, 1, locale().decimal), (dec) => chk(strArg(c, 2, locale().thousands), (grp) => {
    const [, body, pct] = /^(.*?)(%*)$/s.exec(s.replace(/\s/g, ""))!, at = body.indexOf(dec[0]);
    const n = (at < 0 ? body : body.slice(0, at)).split(grp[0]).join("") + (at < 0 ? "" : "." + body.slice(at + 1));
    return n === "" ? 0 : /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(n) ? Number(n) / 100 ** pct.length : VALUE;
  }))),
  T: (c) => { const v = need(c, 0); return typeof v === "string" ? v : ""; },
  TODAY: (c) => todaySerial(!!c.engine.wb.date1904), NOW: (c) => nowSerial(!!c.engine.wb.date1904),
  DATE: (c) => chk(numArg(c, 0), (y) => chk(numArg(c, 1), (m) => chk(numArg(c, 2), (d) => makeDate(y < 1900 ? y + 1900 : y, m - 1, d, c)))),
  YEAR: (c) => chk(numArg(c, 0), (s) => dateParts(s, c).y), MONTH: (c) => chk(numArg(c, 0), (s) => dateParts(s, c).m + 1), DAY: (c) => chk(numArg(c, 0), (s) => dateParts(s, c).d),
  HOUR: (c) => clock(c, (t) => Math.floor(t / 3600)), MINUTE: (c) => clock(c, (t) => Math.floor(t / 60) % 60), SECOND: (c) => clock(c, (t) => t % 60),
  TIME: (c) => chk(numArg(c, 0), (h) => chk(numArg(c, 1), (m) => chk(numArg(c, 2), (s) => { const t = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s); return t < 0 ? NUM : (t % 86400) / 86400; }))),
  DAYS: (c) => chk(numArg(c, 0), (e) => chk(numArg(c, 1), (s) => Math.floor(e) - Math.floor(s))),
  WEEKDAY: (c) => chk(numArg(c, 0), (s) => chk(numArg(c, 1, 1), (t) => { const wd = dateParts(s, c).wd; if (t === 1 || t === 17) return wd + 1; if (t === 2 || t === 11) return ((wd + 6) % 7) + 1; if (t === 3) return (wd + 6) % 7; if (t >= 12 && t <= 16) { const start = t - 10; return ((wd - start + 7) % 7) + 1; } return NUM; })),
  EDATE: (c) => chk(numArg(c, 0), (s) => chk(numArg(c, 1), (m) => { const p = dateParts(s, c); const d = new Date(Date.UTC(p.y, p.m + m, 1)); const last = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate(); return makeDate(d.getUTCFullYear(), d.getUTCMonth(), Math.min(p.d, last), c); })),
  EOMONTH: (c) => chk(numArg(c, 0), (s) => chk(numArg(c, 1), (m) => { const p = dateParts(s, c); const d = new Date(Date.UTC(p.y, p.m + m + 1, 0)); return makeDate(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), c); })),
  DATEVALUE: (c) => chk(strArg(c, 0), (s) => { const p = parseInput(s, locale()); return typeof p.value === "number" ? Math.floor(p.value) : VALUE; }),
  DATEDIF: (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (b) => chk(strArg(c, 2), (u) => { const pa = dateParts(a, c), pb = dateParts(b, c); if (b < a) return NUM; const U = u.toUpperCase(); if (U === "D") return Math.floor(b) - Math.floor(a); let months = (pb.y - pa.y) * 12 + (pb.m - pa.m); if (pb.d < pa.d) months--; if (U === "M") return months; if (U === "Y") return Math.floor(months / 12); if (U === "YM") return months % 12; if (U === "MD") return pb.d >= pa.d ? pb.d - pa.d : pb.d - pa.d + new Date(Date.UTC(pb.y, pb.m, 0)).getUTCDate(); if (U === "YD") { const at = (y: number) => makeDate(y, pa.m, pa.d, c); return Math.floor(b) - (at(pb.y) <= Math.floor(b) ? at(pb.y) : at(pb.y - 1)); } return NUM; }))),
  NETWORKDAYS: (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (b) => { const hol = holidaySet(c, 2); let n = 0; const lo = Math.floor(Math.min(a, b)), hi = Math.floor(Math.max(a, b)); for (let s = lo; s <= hi; s++) { const wd = dateParts(s, c).wd; if (wd !== 0 && wd !== 6 && !hol.has(s)) n++; } return a <= b ? n : -n; })),
  WORKDAY: (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (days) => { const hol = holidaySet(c, 2); let s = Math.floor(a); const step = days < 0 ? -1 : 1; let left = Math.abs(Math.trunc(days)); while (left > 0) { s += step; const wd = dateParts(s, c).wd; if (wd !== 0 && wd !== 6 && !hol.has(s)) left--; } return s; })),
  VLOOKUP: (c) => tableLookup(c, true),
  HLOOKUP: (c) => tableLookup(c, false),
  XLOOKUP: (c) => {
    const v = need(c, 0), la = c.arr(1), ra = c.arr(2);
    if (isError(v)) return v;
    const i = findX(c, v, la, 4);
    if (isError(i)) return i;
    if (i < 0) { const none = c.n > 3 ? c.eval(3) : undefined; return none !== undefined && first(none) !== null ? none : NA; }
    if (la.rows === 1 && la.cols > 1) { if (ra.rows > 1 && sizeOf(ra).cols === sizeOf(la).cols) return { rows: ra.rows, cols: 1, get: (r) => ra.get(r, i) }; return ra.get(0, i); }
    if (ra.cols > 1) return { rows: 1, cols: ra.cols, get: (_r, cc) => ra.get(i, cc) };
    return ra.get(i, 0);
  },
  INDEX: (c) => {
    const arr = c.eval(0)!, r = numArg(c, 1, 0), cc = numArg(c, 2, 0);
    if (isError(r)) return r; if (isError(cc)) return cc;
    if (r < 0 || cc < 0) return VALUE;
    if (!isArr(arr)) return r <= 1 && cc <= 1 ? arr : REF;
    const f = sizeOf(arr), row = Math.trunc(r), col = Math.trunc(cc);
    if (!row && !col) return arr;
    if (!row) return col > f.cols ? REF : { rows: arr.rows, cols: 1, get: (i) => arr.get(i, col - 1) };
    if (!col) { if (f.rows === 1) return row > f.cols ? REF : arr.get(0, row - 1); if (row > f.rows) return REF; return f.cols === 1 ? arr.get(row - 1, 0) : { rows: 1, cols: arr.cols, get: (_i, j) => arr.get(row - 1, j) }; }
    return row > f.rows || col > f.cols ? REF : arr.get(row - 1, col - 1);
  },
  MATCH: (c) => { const v = need(c, 0) ?? 0, arr = c.arr(1), type = numArg(c, 2, 1); if (isError(v)) return v; if (isError(type)) return type; const i = type === 0 ? (hasWildcard(v) ? lookupExact(v, arr, 2) : findExact(c, 1, arr, arr.rows !== 1, v)) : type > 0 ? lookupApprox(v, arr, 0, arr.rows > 1) : lookupExact(v, arr, 1); return i < 0 ? NA : i + 1; },
  CHOOSE: (c) => chk(numArg(c, 0), (i) => (i >= 1 && i < c.n ? c.eval(i)! : VALUE)),
  ROW: (c) => { const nd = c.node(0); if (!nd) return c.r + 1; if (nd.t !== "ref") return VALUE; const rf = nd.ref; return rf.r1 === rf.r2 ? rf.r1 + 1 : { rows: rf.r2 - rf.r1 + 1, cols: 1, get: (i) => rf.r1 + 1 + i }; },
  COLUMN: (c) => { const nd = c.node(0); if (!nd) return c.c + 1; if (nd.t !== "ref") return VALUE; const rf = nd.ref; return rf.c1 === rf.c2 ? rf.c1 + 1 : { rows: 1, cols: rf.c2 - rf.c1 + 1, get: (_i, j) => rf.c1 + 1 + j }; },
  ROWS: (c) => sizeOf(c.arr(0)).rows, COLUMNS: (c) => sizeOf(c.arr(0)).cols,
  LARGE: (c) => { const a = numsOf([c.eval(0)!]); if (isErrObj(a)) return a; const k = numArg(c, 1); if (isError(k)) return k; const s = [...a].sort((x, y) => y - x); return k >= 1 && k <= s.length ? s[k - 1] : NUM; },
  SMALL: (c) => { const a = numsOf([c.eval(0)!]); if (isErrObj(a)) return a; const k = numArg(c, 1); if (isError(k)) return k; const s = [...a].sort((x, y) => x - y); return k >= 1 && k <= s.length ? s[k - 1] : NUM; },
  MEDIAN: (c) => chk(numsOf(argVals(c)), (a) => { if (!a.length) return NUM; const s = [...a].sort((x, y) => x - y); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }),
  STDEV: (c) => chk(numsOf(argVals(c)), (a) => chk(deviation(a, true), Math.sqrt)), STDEVP: (c) => chk(numsOf(argVals(c)), (a) => chk(deviation(a, false), Math.sqrt)),
  "STDEV.S": (c) => FUNCS.STDEV(c), "STDEV.P": (c) => FUNCS.STDEVP(c),
  VAR: (c) => chk(numsOf(argVals(c)), (a) => deviation(a, true)), VARP: (c) => chk(numsOf(argVals(c)), (a) => deviation(a, false)), "VAR.S": (c) => FUNCS.VAR(c), "VAR.P": (c) => FUNCS.VARP(c),
  RANK: (c) => chk(numArg(c, 0), (v) => { const a = numsOf([c.eval(1)!]); if (isErrObj(a)) return a; const desc = c.n > 2 ? numArg(c, 2, 0) === 0 : true; const s = [...a].sort((x, y) => (desc ? y - x : x - y)); const i = s.indexOf(v); return i < 0 ? NA : i + 1; }),
  "RANK.EQ": (c) => FUNCS.RANK(c),
  UNIQUE: (c) => { const a = c.eval(0)!; if (!isArr(a)) return a; const seen = new Set<string>(); const rows: Val[][] = []; for (let i = 0; i < a.rows; i++) { const row: Val[] = []; for (let j = 0; j < a.cols; j++) row.push(a.get(i, j)); const k = JSON.stringify(row); if (!seen.has(k)) { seen.add(k); rows.push(row); } } return { rows: rows.length, cols: a.cols, get: (i, j) => rows[i]?.[j] ?? null }; },
  COUNTUNIQUE: (c) => { const seen = new Set<string>(); for (const v of argVals(c)) for (const x of iterate(v)) if (x !== null && x !== "") seen.add(typeof x === "string" ? x.toLowerCase() : JSON.stringify(x)); return seen.size; },
  ISFORMULA: (c) => { const nd = c.node(0); if (!nd || nd.t !== "ref") return VALUE; return c.engine.sheetFor(nd.ref.sheet, c.sheet)?.cells.get(key(nd.ref.r1, nd.ref.c1))?.f !== undefined; },
  HYPERLINK: (c) => (c.n > 1 ? c.eval(1)! : c.eval(0)!),
  TRANSPOSE: (c) => { const a = c.eval(0)!; if (!isArr(a)) return a; return { rows: a.cols, cols: a.rows, get: (i, j) => a.get(j, i) }; },
  ARRAYFORMULA: (c) => c.eval(0)!,
  SPLIT: (c) => chk(strArg(c, 0), (s) => chk(strArg(c, 1, ","), (d) => { const parts = s.split(d); return { rows: 1, cols: parts.length, get: (_i, j) => parts[j] ?? null }; })),
  LET: (c) => c.eval(c.n - 1)!,
  SUBTOTAL: (c) => { const fn = numArg(c, 0); if (isError(fn)) return fn; const ignoreHidden = fn > 100; const code = fn > 100 ? fn - 100 : fn; const vals: number[] = []; let cnta = 0; for (let i = 1; i < c.n; i++) { const nd = c.node(i); if (nd && nd.t === "ref") { const sh = c.engine.sheetFor(nd.ref.sheet, c.sheet); if (!sh) return REF; const r2 = Math.min(nd.ref.r2, Math.max(sh.maxRow, nd.ref.r1)), c2 = Math.min(nd.ref.c2, Math.max(sh.maxCol, nd.ref.c1)); for (let r = nd.ref.r1; r <= r2; r++) { if (sh.hiddenRowsByFilter.has(r) || (ignoreHidden && sh.rows.get(r)?.hidden)) continue; for (let cc = nd.ref.c1; cc <= c2; cc++) { if (isSubtotal(sh.cells.get(key(r, cc))?.f)) continue; const x = c.engine.cellValue(sh, r, cc); if (isError(x)) return x; if (x !== null && x !== "") cnta++; if (typeof x === "number") vals.push(x); } } } else { const v = c.eval(i)!; for (const x of iterate(v)) { if (isError(x)) return x; if (x !== null && x !== "") cnta++; if (typeof x === "number") vals.push(x); } } } return subtotalOf(code, vals, cnta); },
  OFFSET: (c) => { const nd = c.node(0); if (!nd || nd.t !== "ref") return VALUE; const dr = numArg(c, 1, 0), dc = numArg(c, 2, 0); if (isError(dr)) return dr; if (isError(dc)) return dc; const rf = nd.ref; const hv = c.eval(3), wv = c.eval(4); const h = hv !== undefined && first(hv) !== null ? toNum(first(hv)) : rf.r2 - rf.r1 + 1; const w = wv !== undefined && first(wv) !== null ? toNum(first(wv)) : rf.c2 - rf.c1 + 1; if (isError(h)) return h; if (isError(w)) return w; const r1 = rf.r1 + Math.trunc(dr), c1 = rf.c1 + Math.trunc(dc); if (r1 < 0 || c1 < 0 || h < 1 || w < 1 || r1 + h > MAXR || c1 + w > MAXC) return REF; const sh = c.engine.sheetFor(rf.sheet, c.sheet); if (!sh) return REF; if (h === 1 && w === 1) return c.engine.cellValue(sh, r1, c1); return { rows: h, cols: w, get: (i, j) => c.engine.cellValue(sh, r1 + i, c1 + j) }; },
  INDIRECT: (c) => chk(strArg(c, 0), (s) => { const rf = parseRef(s.trim().replace(/\$/g, "")); if (!rf) return REF; const sh = c.engine.sheetFor(rf.sheet, c.sheet); if (!sh) return REF; if (!rf.isRange) return c.engine.cellValue(sh, rf.r1, rf.c1); return c.engine.rangeOf(rf, c.sheet); }),
  SWITCH: (c) => { const v = need(c, 0); for (let i = 1; i + 1 < c.n; i += 2) { const k = need(c, i); if (typeof v === typeof k && compare(v, k) === 0) return c.eval(i + 1)!; } return c.n % 2 === 0 ? c.eval(c.n - 1)! : NA; },
  ISERR: (c) => { const v = need(c, 0); return isError(v) && v.e !== "#N/A"; },
  XMATCH: (c) => { const v = need(c, 0); if (isError(v)) return v; const i = findX(c, v, c.arr(1), 2); return isError(i) ? i : i < 0 ? NA : i + 1; },
  SEQUENCE: (c) => chk(numArg(c, 0), (rows) => chk(numArg(c, 1, 1), (cols) => chk(numArg(c, 2, 1), (start) => chk(numArg(c, 3, 1), (step) => ({ rows: Math.max(1, rows), cols: Math.max(1, cols), get: (i, j) => start + (i * Math.max(1, cols) + j) * step }))))),
};
function multiIf(c: Ctx, kind: "sum" | "count" | "avg" | "max" | "min"): Any {
  const start = kind === "count" ? 0 : 1;
  const target = kind === "count" ? null : c.arr(0);
  const pairs: { rng: Arr; test: (v: Val) => boolean }[] = [];
  for (let i = start; i + 1 < c.n; i += 2) pairs.push({ rng: c.arr(i), test: makeCriteria(need(c, i + 1)) });
  if (!pairs.length) return VALUE;
  // Sizes are compared as written; the ranges may have been cut to different amounts of data
  const full = sizeOf(pairs[0].rng);
  for (const a of [...pairs.map((p) => p.rng), ...(target ? [target] : [])]) { const f = sizeOf(a); if (f.rows !== full.rows || f.cols !== full.cols) return VALUE; }
  const rows = Math.max(...pairs.map((p) => p.rng.rows)), cols = Math.max(...pairs.map((p) => p.rng.cols));
  let s = 0, n = 0, mx = -Infinity, mn = Infinity;
  for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) {
    let ok = true;
    for (const p of pairs) if (!p.test(p.rng.get(i, j))) { ok = false; break; }
    if (!ok) continue;
    if (kind === "count") { n++; continue; }
    const v = target!.get(i, j);
    if (isError(v)) return v;
    if (typeof v !== "number") continue;
    s += v; n++; mx = Math.max(mx, v); mn = Math.min(mn, v);
  }
  if (kind === "count") return n;
  if (kind === "sum") return s;
  if (kind === "avg") return n ? s / n : DIV0;
  if (kind === "max") return n ? mx : 0;
  return n ? mn : 0;
}

// ---- mathematics, statistics, finance, dates and text beyond the everyday set --------------------

/** A function of numbers; arguments left out take their default. */
const numeric = (f: (...a: number[]) => Val, ...defaults: number[]): Fn => (c) => {
  const a: number[] = [];
  for (let i = 0; i < Math.max(c.n, defaults.length); i++) { const x = numArg(c, i, defaults[i]); if (isError(x)) return x; a.push(x); }
  return f(...a);
};
/** A function of all the numbers in its arguments. */
const ofAll = (f: (a: number[]) => Val, least = 1): Fn => (c) => chk(numsOf(argVals(c)), (a) => (a.length < least ? NUM : f(a)));
/** A function of two lists of the same size; pairs where one is not a number are left out. */
const ofPairs = (f: (x: number[], y: number[]) => Val, from = 0): Fn => (c) => {
  const a = c.arr(from), b = c.arr(from + 1), fa = sizeOf(a), fb = sizeOf(b);
  if (fa.rows * fa.cols !== fb.rows * fb.cols) return NA;
  const x: number[] = [], y: number[] = [], n = Math.min(a.rows * a.cols, b.rows * b.cols);
  for (let i = 0; i < n; i++) {
    const p = a.get(Math.floor(i / a.cols), i % a.cols), q = b.get(Math.floor(i / b.cols), i % b.cols);
    if (isError(p)) return p; if (isError(q)) return q;
    if (typeof p === "number" && typeof q === "number") { x.push(p); y.push(q); }
  }
  return f(x, y);
};
const mean = (a: number[]) => a.reduce((x, y) => x + y, 0) / a.length;
/** Sums of the squared and mixed deviations from the mean. */
const spread = (x: number[], y: number[]) => { const mx = mean(x), my = mean(y); let xx = 0, yy = 0, xy = 0; for (let i = 0; i < x.length; i++) { const p = x[i] - mx, q = y[i] - my; xx += p * p; yy += q * q; xy += p * q; } return { mx, my, xx, yy, xy }; };
const gcd = (a: number, b: number): number => (b ? gcd(b, a % b) : a);
const factorial = (n: number): Val => { n = Math.trunc(n); if (n < 0 || n > 170) return NUM; let p = 1; for (let i = 2; i <= n; i++) p *= i; return p; };
/** n * (n-1) * ... taken k at a time, divided by k! when the order does not count. */
const choose = (n: number, k: number, ordered: boolean): Val => { n = Math.trunc(n); k = Math.trunc(k); if (n < 0 || k < 0 || k > n) return NUM; if (!ordered) k = Math.min(k, n - k); let p = 1; for (let i = 1; i <= k; i++) p = ordered ? p * (n - i + 1) : Math.round((p * (n - k + i)) / i); return p; };
/** Value at a fraction of the way through the sorted numbers; `ends`: do 0 and 1 stand for the first and the last? */
const percentile = (scale: number, ends: boolean): Fn => (c) => chk(numsOf([c.agg(0)]), (a) => chk(numArg(c, 1), (k) => {
  const p = (scale === 4 ? Math.trunc(k) : k) / scale, at = ends ? p * (a.length - 1) : p * (a.length + 1) - 1;
  if (!a.length || p < 0 || p > 1 || at < 0 || at > a.length - 1) return NUM;
  const s = [...a].sort((x, y) => x - y), i = Math.floor(at);
  return i + 1 < s.length ? s[i] + (at - i) * (s[i + 1] - s[i]) : s[i];
}));
const mode = (a: number[]): Val => { const n = new Map<number, number>(); for (const x of a) n.set(x, (n.get(x) || 0) + 1); let best: number | null = null; for (const [x, k] of n) if (k > 1 && (best === null || k > n.get(best)!)) best = x; return best ?? NA; };

/** Payments: `due` is 1 when they are made at the start of each period. */
const fv = (r: number, n: number, pmt: number, pv: number, due: number) => (r === 0 ? -(pv + pmt * n) : -(pv * (1 + r) ** n + (pmt * (1 + r * due) * ((1 + r) ** n - 1)) / r));
const pmt = (r: number, n: number, pv: number, f: number, due: number) => (r === 0 ? -(pv + f) / n : -(r * (f + pv * (1 + r) ** n)) / ((1 + r * due) * ((1 + r) ** n - 1)));
const interest = (r: number, k: number, n: number, pv: number, f: number, due: number): number => { if (due && k === 1) return 0; const v = fv(r, k - 1, pmt(r, n, pv, f, due), pv, due) * r; return due ? v / (1 + r) : v; };
/** Where f crosses zero, by Newton's method from a guess, then by halving an interval. */
function solve(f: (x: number) => number, guess: number): Val {
  let x = guess;
  for (let i = 0; i < 60; i++) {
    const y = f(x), h = 1e-6 * Math.max(1, Math.abs(x)), d = (f(x + h) - f(x - h)) / (2 * h), next = x - y / d;
    if (!isFinite(next) || next <= -1) break;
    if (Math.abs(next - x) < 1e-13 * Math.max(1, Math.abs(next))) return next;
    x = next;
  }
  if (isFinite(x) && x > -1 && Math.abs(f(x)) < 1e-7) return x;
  for (let lo = -0.99, step = 0.01; lo < 10; lo += step, step *= 1.1) {
    let a = lo, b = lo + step, fa = f(a);
    if (!isFinite(fa) || !(fa * f(b) <= 0)) continue;
    for (let i = 0; i < 100; i++) { const m = (a + b) / 2, fm = f(m); if (fa * fm <= 0) b = m; else { a = m; fa = fm; } }
    return (a + b) / 2;
  }
  return NUM;
}
/** Amounts and dates of XNPV and XIRR, as years since the first. */
function flows(c: Ctx, i: number): { v: number[]; t: number[] } | CellError {
  const v = numsOf([c.agg(i)]), d = numsOf([c.agg(i + 1)]);
  if (isErrObj(v)) return v; if (isErrObj(d)) return d;
  return v.length !== d.length || !v.length ? NUM : { v, t: d.map((x) => (Math.floor(x) - Math.floor(d[0])) / 365) };
}

/** First day of the week for the "type" argument of WEEKNUM: 1 and 17 Sunday, 2 and 11 Monday ... 16 Saturday. */
const weekStart = (t: number): number => (t === 1 || t === 17 ? 0 : t === 2 ? 1 : t >= 11 && t <= 16 ? t - 10 : -1);
function isoWeek(serial: number, c: Ctx): number {
  const p = dateParts(serial, c), thursday = Math.floor(serial) + 4 - (p.wd || 7);
  return Math.floor((thursday - makeDate(dateParts(thursday, c).y, 0, 1, c)) / 7) + 1;
}
const leap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
/** Days between two dates in a year of twelve 30-day months, the American or the European way. */
function days360(a: number, b: number, european: boolean, c: Ctx): number {
  const p = dateParts(a, c), q = dateParts(b, c), last = (x: typeof p) => x.d === new Date(Date.UTC(x.y, x.m + 1, 0)).getUTCDate();
  let d1 = p.d, d2 = q.d;
  if (european) { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); }
  else { if (last(p)) d1 = 30; if (d2 === 31) { if (d1 >= 30) d2 = 30; else { d2 = 1; q.m++; } } }
  return (q.y - p.y) * 360 + (q.m - p.m) * 30 + d2 - d1;
}
function yearFrac(a: number, b: number, basis: number, c: Ctx): Val {
  a = Math.floor(a); b = Math.floor(b); if (a > b) [a, b] = [b, a];
  const p = dateParts(a, c), q = dateParts(b, c);
  switch (Math.trunc(basis)) {
    case 0: {
      const endOfFeb = (x: typeof p) => x.m === 1 && x.d === (leap(x.y) ? 29 : 28);
      let d1 = p.d, d2 = q.d;
      if (endOfFeb(p) && endOfFeb(q)) d2 = 30;
      if (endOfFeb(p)) d1 = 30;
      if (d2 === 31 && d1 >= 30) d2 = 30;
      if (d1 === 31) d1 = 30;
      return ((q.y - p.y) * 360 + (q.m - p.m) * 30 + d2 - d1) / 360;
    }
    case 1: {
      if (q.y === p.y) return (b - a) / (leap(p.y) ? 366 : 365);
      if (q.y === p.y + 1 && (q.m < p.m || (q.m === p.m && q.d <= p.d))) {
        const feb29 = leap(p.y) ? makeDate(p.y, 1, 29, c) : leap(q.y) ? makeDate(q.y, 1, 29, c) : -1;
        return (b - a) / (feb29 >= a && feb29 <= b ? 366 : 365);
      }
      return (b - a) / ((makeDate(q.y + 1, 0, 1, c) - makeDate(p.y, 0, 1, c)) / (q.y - p.y + 1));
    }
    case 2: return (b - a) / 360; case 3: return (b - a) / 365; case 4: return days360(a, b, true, c) / 360;
  }
  return NUM;
}
/** The days off of NETWORKDAYS.INTL and WORKDAY.INTL, by day of the week (0 Sunday). */
function daysOff(c: Ctx, i: number): Set<number> | null {
  const v = c.eval(i) ?? null, x = first(v);
  if (typeof x === "string") return /^[01]{7}$/.test(x) && x !== "1111111" ? new Set([...x].flatMap((ch, k) => (ch === "1" ? [(k + 1) % 7] : []))) : null;
  const n = x === null ? 1 : typeof x === "number" ? Math.trunc(x) : 0;
  return n >= 1 && n <= 7 ? new Set([(n + 5) % 7, (n + 6) % 7]) : n >= 11 && n <= 17 ? new Set([n - 11]) : null;
}
/** Whole number written in another base; negative ones the way DEC2BIN and DEC2HEX do, as ten digits of two's complement. */
const toBase = (base: number): Fn => (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 0), (places) => {
  const n = Math.trunc(x), span = base ** 10;
  if (n < -span / 2 || n >= span / 2) return NUM;
  const s = (n < 0 ? n + span : n).toString(base).toUpperCase();
  return places && n >= 0 && s.length > places ? NUM : n < 0 ? s : s.padStart(places, "0");
}));
const fromBase = (base: number): Fn => (c) => chk(strArg(c, 0), (s) => {
  if (!s) return 0;
  const digits = "0123456789ABCDEF".slice(0, base), n = [...s.toUpperCase()].reduce((t, ch) => (digits.includes(ch) ? t * base + digits.indexOf(ch) : NaN), 0);
  return isNaN(n) || s.length > 10 ? NUM : n >= base ** 10 / 2 ? n - base ** 10 : n;
});
/** Text before or after the n-th delimiter, counted from the end when n is negative. */
const around = (after: boolean): Fn => (c) => chk(strArg(c, 0), (s) => chk(strArg(c, 1), (d) => chk(numArg(c, 2, 1), (n) => {
  n = Math.trunc(n); if (!n) return VALUE;
  let at = n > 0 ? -d.length : s.length;
  for (let k = 0; k < Math.abs(n); k++) { at = n > 0 ? s.indexOf(d, at + d.length) : at <= 0 ? -1 : s.lastIndexOf(d, at - 1); if (at < 0) return NA; }
  return after ? s.slice(at + d.length) : s.slice(0, at);
})));

Object.assign(FUNCS, {
  SIN: numeric(Math.sin), COS: numeric(Math.cos), TAN: numeric(Math.tan), ASIN: numeric((x) => (Math.abs(x) > 1 ? NUM : Math.asin(x))), ACOS: numeric((x) => (Math.abs(x) > 1 ? NUM : Math.acos(x))), ATAN: numeric(Math.atan),
  ATAN2: numeric((x, y) => (x === 0 && y === 0 ? DIV0 : Math.atan2(y, x)), 0, 0), SINH: numeric(Math.sinh), COSH: numeric(Math.cosh), TANH: numeric(Math.tanh),
  RADIANS: numeric((x) => (x * Math.PI) / 180), DEGREES: numeric((x) => (x * 180) / Math.PI),
  FACT: numeric(factorial), COMBIN: numeric((n, k) => choose(n, k, false), 0, 0), PERMUT: numeric((n, k) => choose(n, k, true), 0, 0),
  GCD: ofAll((a) => (a.some((x) => x < 0) ? NUM : a.map(Math.trunc).reduce(gcd))), LCM: ofAll((a) => (a.some((x) => x < 0) ? NUM : a.map(Math.trunc).reduce((x, y) => (x && y ? (x / gcd(x, y)) * y : 0)))),
  QUOTIENT: numeric((a, b) => (b === 0 ? DIV0 : Math.trunc(a / b)), 0, 0), MROUND: numeric((x, m) => (x * m < 0 ? NUM : m === 0 ? 0 : multiple(Math.abs(x), Math.abs(m), Math.round) * Math.sign(x)), 0, 0),
  "CEILING.MATH": numeric((x, m, away) => (m === 0 ? 0 : multiple(x, Math.abs(m), x < 0 && away ? Math.floor : Math.ceil)), 0, 1, 0), "FLOOR.MATH": numeric((x, m, toward) => (m === 0 ? 0 : multiple(x, Math.abs(m), x < 0 && toward ? Math.ceil : Math.floor)), 0, 1, 0),
  SUMSQ: ofAll((a) => a.reduce((t, x) => t + x * x, 0), 0),
  SUMX2MY2: ofPairs((x, y) => x.reduce((t, v, i) => t + v * v - y[i] * y[i], 0)), SUMX2PY2: ofPairs((x, y) => x.reduce((t, v, i) => t + v * v + y[i] * y[i], 0)), SUMXMY2: ofPairs((x, y) => x.reduce((t, v, i) => t + (v - y[i]) ** 2, 0)),

  PERCENTILE: percentile(1, true), "PERCENTILE.INC": percentile(1, true), "PERCENTILE.EXC": percentile(1, false), QUARTILE: percentile(4, true), "QUARTILE.INC": percentile(4, true), "QUARTILE.EXC": percentile(4, false),
  MODE: ofAll(mode), "MODE.SNGL": ofAll(mode), GEOMEAN: ofAll((a) => (a.some((x) => x <= 0) ? NUM : Math.exp(mean(a.map(Math.log))))), HARMEAN: ofAll((a) => (a.some((x) => x <= 0) ? NUM : a.length / a.reduce((t, x) => t + 1 / x, 0))),
  AVEDEV: ofAll((a) => { const m = mean(a); return mean(a.map((x) => Math.abs(x - m))); }), DEVSQ: ofAll((a) => { const m = mean(a); return a.reduce((t, x) => t + (x - m) ** 2, 0); }),
  "RANK.AVG": (c) => chk(FUNCS.RANK(c) as Val, (at) => chk(numArg(c, 0), (v) => chk(numsOf([c.eval(1)!]), (a) => (at as number) + (a.filter((x) => x === v).length - 1) / 2))),
  CORREL: ofPairs((x, y) => { const s = spread(x, y); return s.xx && s.yy ? s.xy / Math.sqrt(s.xx * s.yy) : DIV0; }), RSQ: ofPairs((y, x) => { const s = spread(x, y); return s.xx && s.yy ? (s.xy * s.xy) / (s.xx * s.yy) : DIV0; }),
  SLOPE: ofPairs((y, x) => { const s = spread(x, y); return s.xx ? s.xy / s.xx : DIV0; }), INTERCEPT: ofPairs((y, x) => { const s = spread(x, y); return s.xx ? s.my - (s.xy / s.xx) * s.mx : DIV0; }),
  FORECAST: (c) => chk(numArg(c, 0), (at) => ofPairs((y, x) => { const s = spread(x, y); return s.xx ? s.my + (s.xy / s.xx) * (at - s.mx) : DIV0; }, 1)(c)), "FORECAST.LINEAR": (c) => FUNCS.FORECAST(c),

  PMT: numeric((r, n, pv, f, due) => (n === 0 ? NUM : pmt(r, n, pv, f, due ? 1 : 0)), 0, 0, 0, 0, 0), FV: numeric((r, n, p, pv, due) => fv(r, n, p, pv, due ? 1 : 0), 0, 0, 0, 0, 0),
  PV: numeric((r, n, p, f, due) => (r === 0 ? -(f + p * n) : -(f + (p * (1 + r * (due ? 1 : 0)) * ((1 + r) ** n - 1)) / r) / (1 + r) ** n), 0, 0, 0, 0, 0),
  NPER: numeric((r, p, pv, f, due) => { const a = p * (1 + r * (due ? 1 : 0)); return r === 0 ? (p ? -(pv + f) / p : DIV0) : Math.log((a - f * r) / (a + pv * r)) / Math.log(1 + r); }, 0, 0, 0, 0, 0),
  IPMT: numeric((r, k, n, pv, f, due) => (k < 1 || k > n ? NUM : interest(r, k, n, pv, f, due ? 1 : 0)), 0, 0, 0, 0, 0, 0), PPMT: numeric((r, k, n, pv, f, due) => (k < 1 || k > n ? NUM : pmt(r, n, pv, f, due ? 1 : 0) - interest(r, k, n, pv, f, due ? 1 : 0)), 0, 0, 0, 0, 0, 0),
  RATE: numeric((n, p, pv, f, due, guess) => solve((r) => fv(r, n, p, pv, due ? 1 : 0) - f, guess), 0, 0, 0, 0, 0, 0.1), SLN: numeric((cost, salvage, life) => (life === 0 ? DIV0 : (cost - salvage) / life), 0, 0, 0),
  NPV: (c) => chk(numArg(c, 0), (r) => chk(numsOf(argVals(c, 1)), (a) => a.reduce((t, x, i) => t + x / (1 + r) ** (i + 1), 0))),
  IRR: (c) => chk(numsOf([c.agg(0)]), (a) => chk(numArg(c, 1, 0.1), (g) => (a.some((x) => x > 0) && a.some((x) => x < 0) ? solve((r) => a.reduce((t, x, i) => t + x / (1 + r) ** i, 0), g) : NUM))),
  XNPV: (c) => chk(numArg(c, 0), (r) => chk(flows(c, 1), ({ v, t }) => v.reduce((s, x, i) => s + x / (1 + r) ** t[i], 0))),
  XIRR: (c) => chk(flows(c, 0), ({ v, t }) => chk(numArg(c, 2, 0.1), (g) => (v.some((x) => x > 0) && v.some((x) => x < 0) ? solve((r) => v.reduce((s, x, i) => s + x / (1 + r) ** t[i], 0), g) : NUM))),

  WEEKNUM: (c) => chk(numArg(c, 0), (s) => chk(numArg(c, 1, 1), (t) => { if (t === 21) return isoWeek(s, c); const from = weekStart(t); if (from < 0 || s < 0) return NUM; const jan1 = makeDate(dateParts(s, c).y, 0, 1, c); return Math.floor((Math.floor(s) - jan1 + ((dateParts(jan1, c).wd - from + 7) % 7)) / 7) + 1; })),
  ISOWEEKNUM: (c) => chk(numArg(c, 0), (s) => (s < 0 ? NUM : isoWeek(s, c))),
  DAYS360: (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (b) => chk(toBool(need(c, 2)), (eu) => days360(a, b, eu, c)))), YEARFRAC: (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (b) => chk(numArg(c, 2, 0), (basis) => yearFrac(a, b, basis, c)))),
  TIMEVALUE: (c) => chk(strArg(c, 0), (s) => { const v = parseInput(s, locale()).value; return typeof v === "number" ? v % 1 : VALUE; }),
  "NETWORKDAYS.INTL": (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (b) => { const off = daysOff(c, 2), hol = holidaySet(c, 3); if (!off) return VALUE; let n = 0; for (let s = Math.floor(Math.min(a, b)); s <= Math.floor(Math.max(a, b)); s++) if (!off.has(dateParts(s, c).wd) && !hol.has(s)) n++; return a <= b ? n : -n; })),
  "WORKDAY.INTL": (c) => chk(numArg(c, 0), (a) => chk(numArg(c, 1), (days) => { const off = daysOff(c, 2), hol = holidaySet(c, 3); if (!off) return VALUE; let s = Math.floor(a), left = Math.abs(Math.trunc(days)); while (left > 0) { s += days < 0 ? -1 : 1; if (s < 0) return NUM; if (!off.has(dateParts(s, c).wd) && !hol.has(s)) left--; } return s; })),

  XOR: (c) => { let odd = false, any = false; for (const v of argVals(c)) for (const x of iterate(v)) { if (x === null || (isArr(v) && typeof x === "string")) continue; const b = toBool(x); if (isError(b)) return b; any = true; if (b) odd = !odd; } return any ? odd : VALUE; },
  ISNONTEXT: (c) => typeof need(c, 0) !== "string", TYPE: (c) => { const v = c.eval(0) ?? null; if (isArr(v) && c.node(0)?.t !== "ref") return 64; const x = first(v); return isError(x) ? 16 : typeof x === "string" ? 2 : typeof x === "boolean" ? 4 : 1; },
  ADDRESS: (c) => chk(numArg(c, 0), (r) => chk(numArg(c, 1), (cc) => chk(numArg(c, 2, 1), (kind) => chk(c.n > 3 ? toBool(need(c, 3)) : true, (a1) => chk(strArg(c, 4), (sheet) => {
    if (r < 1 || cc < 1 || cc > MAXC || r > MAXR || kind < 1 || kind > 4) return VALUE;
    const absR = kind === 1 || kind === 2, absC = kind === 1 || kind === 3, on = sheet ? quoteSheet(sheet) + "!" : "";
    return on + (a1 ? (absC ? "$" : "") + colName(cc - 1) + (absR ? "$" : "") + r : `R${absR ? r : `[${r}]`}C${absC ? cc : `[${cc}]`}`);
  }))))),
  UNICHAR: numeric((n) => (n >= 1 && n <= 0x10ffff ? String.fromCodePoint(Math.trunc(n)) : VALUE)), UNICODE: (c) => chk(strArg(c, 0), (s) => (s ? s.codePointAt(0)! : VALUE)),
  FIXED: (c) => chk(numArg(c, 0), (x) => chk(numArg(c, 1, 2), (d) => chk(c.n > 2 ? toBool(need(c, 2)) : false, (plain) => formatValue(round(x, d, "round"), (plain ? "0" : "#,##0") + (d >= 1 ? "." + "0".repeat(Math.min(127, Math.trunc(d))) : ""), false).text))),
  ROMAN: numeric((n) => { n = Math.trunc(n); if (n < 0 || n > 3999) return VALUE; let s = ""; for (const [v, t] of [[1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]] as [number, string][]) while (n >= v) { s += t; n -= v; } return s; }),
  BASE: numeric((n, base, least) => (n < 0 || base < 2 || base > 36 ? NUM : Math.trunc(n).toString(Math.trunc(base)).toUpperCase().padStart(least, "0")), 0, 10, 0),
  DECIMAL: (c) => chk(strArg(c, 0), (s) => chk(numArg(c, 1), (base) => { const t = s.trim().toLowerCase(); if (base < 2 || base > 36) return NUM; let n = 0; for (const ch of t) { const d = parseInt(ch, 36); if (isNaN(d) || d >= base) return NUM; n = n * Math.trunc(base) + d; } return n; })),
  HEX2DEC: fromBase(16), BIN2DEC: fromBase(2), OCT2DEC: fromBase(8), DEC2HEX: toBase(16), DEC2BIN: toBase(2), DEC2OCT: toBase(8),
  TEXTBEFORE: around(false), TEXTAFTER: around(true),
} satisfies Record<string, Fn>);

export const FUNCTION_NAMES = [...Object.keys(FUNCS), ...Object.keys(TURKISH_FUNCTIONS).filter((k) => !FUNCS[k] && FUNCS[functionName(k)])].sort();
export type { Node };
export { toStr as valueToText };
