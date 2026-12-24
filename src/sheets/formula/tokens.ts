// Formula tokenizer shared by the parser, reference shifting (copy/paste,
// fill, insert/delete rows) and the formula bar highlighter.
import { parseRef, normRef, RefParts, cellRef, colName, quoteSheet, Range, MAXR, MAXC } from "../model";
import { locale } from "../numfmt";

export type Token =
  | { type: "num"; text: string; value: number }
  | { type: "str"; text: string; value: string }
  | { type: "bool"; text: string; value: boolean }
  | { type: "err"; text: string; value: string }
  | { type: "ref"; text: string; ref: RefParts }
  | { type: "ext"; text: string }                    // [1]Sheet1!A1, Table[Column]: kept as written, never shifted or evaluated
  | { type: "name"; text: string }
  | { type: "func"; text: string; name: string }     // name: the English function, whatever language it was typed in
  | { type: "op"; text: string }
  | { type: "lparen"; text: string }
  | { type: "rparen"; text: string }
  | { type: "sep"; text: string }
  | { type: "lbrace"; text: string }
  | { type: "rbrace"; text: string }
  | { type: "ws"; text: string }
  | { type: "unknown"; text: string };

const ERRORS = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!"];

// ---- function names -----------------------------------------------------------

/** Turkish Excel's function names -> the English ones the engine and the file format use. */
export const TURKISH_FUNCTIONS: Record<string, string> = {
  TOPLA: "SUM", ORTALAMA: "AVERAGE", MİN: "MIN", MAK: "MAX", BAĞ_DEĞ_SAY: "COUNT", BAĞ_DEĞ_DOLU_SAY: "COUNTA", BOŞLUKSAY: "COUNTBLANK", ÇARPIM: "PRODUCT",
  MUTLAK: "ABS", KAREKÖK: "SQRT", KUVVET: "POWER", TAMSAYI: "INT", NSAT: "TRUNC", YUVARLA: "ROUND", YUKARIYUVARLA: "ROUNDUP", AŞAĞIYUVARLA: "ROUNDDOWN", TAVANAYUVARLA: "CEILING", TABANAYUVARLA: "FLOOR",
  RASTGELEARADA: "RANDBETWEEN", "TOPLA.ÇARPIM": "SUMPRODUCT", ETOPLA: "SUMIF", ÇOKETOPLA: "SUMIFS", EĞERSAY: "COUNTIF", ÇOKEĞERSAY: "COUNTIFS", EĞERORTALAMA: "AVERAGEIF", ÇOKEĞERORTALAMA: "AVERAGEIFS", ALTTOPLAM: "SUBTOTAL",
  EĞER: "IF", ÇOKEĞER: "IFS", EĞERHATA: "IFERROR", EĞERYOKSA: "IFNA", VE: "AND", YADA: "OR", DEĞİL: "NOT",
  EBOŞSA: "ISBLANK", ESAYIYSA: "ISNUMBER", EMETİNSE: "ISTEXT", EHATALIYSA: "ISERROR", EYOKSA: "ISNA", EHATA: "ISERR",
  UZUNLUK: "LEN", SOLDAN: "LEFT", SAĞDAN: "RIGHT", PARÇAAL: "MID", KIRP: "TRIM", BÜYÜKHARF: "UPPER", KÜÇÜKHARF: "LOWER", "YAZIM.DÜZENİ": "PROPER", BİRLEŞTİR: "CONCATENATE", METİNBİRLEŞTİR: "TEXTJOIN",
  YERİNEKOY: "SUBSTITUTE", DEĞİŞTİR: "REPLACE", BUL: "FIND", MBUL: "SEARCH", ÖZDEŞ: "EXACT", YİNELE: "REPT", DAMGA: "CHAR", KOD: "CODE", TEMİZ: "CLEAN", METNEÇEVİR: "TEXT", SAYIYAÇEVİR: "VALUE",
  BUGÜN: "TODAY", ŞİMDİ: "NOW", TARİH: "DATE", YIL: "YEAR", AY: "MONTH", GÜN: "DAY", SAAT: "HOUR", DAKİKA: "MINUTE", SANİYE: "SECOND", ZAMAN: "TIME", HAFTANINGÜNÜ: "WEEKDAY", SERİTARİH: "EDATE", SERİAY: "EOMONTH", TARİHSAYISI: "DATEVALUE", ETARİHLİ: "DATEDIF", TAMİŞGÜNÜ: "NETWORKDAYS", İŞGÜNÜ: "WORKDAY",
  DÜŞEYARA: "VLOOKUP", YATAYARA: "HLOOKUP", ÇAPRAZARA: "XLOOKUP", İNDİS: "INDEX", KAÇINCI: "MATCH", ELEMAN: "CHOOSE", SATIR: "ROW", SÜTUN: "COLUMN", SATIRSAY: "ROWS", SÜTUNSAY: "COLUMNS", KAYDIR: "OFFSET", DOLAYLI: "INDIRECT", KÖPRÜ: "HYPERLINK",
  BÜYÜK: "LARGE", KÜÇÜK: "SMALL", ORTANCA: "MEDIAN", STDSAPMA: "STDEV", BENZERSİZ: "UNIQUE",
  RADYAN: "RADIANS", DERECE: "DEGREES", ÇARPINIM: "FACT", KOMBİNASYON: "COMBIN", PERMÜTASYON: "PERMUT", OBEB: "GCD", OKEK: "LCM", BÖLÜM: "QUOTIENT", KYUVARLA: "MROUND", TOPKARE: "SUMSQ", İŞARET: "SIGN", ÜS: "EXP", ÇİFT: "EVEN", TEK: "ODD", S_SAYI_ÜRET: "RAND",
  DEVRESEL_ÖDEME: "PMT", FAİZTUTARI: "IPMT", ANA_PARA_ÖDEMESİ: "PPMT", GD: "FV", BD: "PV", NBD: "NPV", ANBD: "XNPV", İÇ_VERİM_ORANI: "IRR", AİÇVERİMORANI: "XIRR", FAİZ_ORANI: "RATE", TAKSİT_SAYISI: "NPER", DA: "SLN",
  YÜZDEBİRLİK: "PERCENTILE", DÖRTTEBİRLİK: "QUARTILE", ENÇOK_OLAN: "MODE", GEOORT: "GEOMEAN", HARORT: "HARMEAN", ORTSAP: "AVEDEV", SAPKARE: "DEVSQ", KORELASYON: "CORREL", EĞİM: "SLOPE", KESMENOKTASI: "INTERCEPT", TAHMİN: "FORECAST", RKARE: "RSQ", STDSAPMAS: "STDEVP", VARS: "VARP",
  HAFTASAY: "WEEKNUM", ISOHAFTASAY: "ISOWEEKNUM", YILORAN: "YEARFRAC", GÜNLER: "DAYS", GÜN360: "DAYS360", ZAMANSAYISI: "TIMEVALUE", "TAMİŞGÜNÜ.INTL": "NETWORKDAYS.INTL", "İŞGÜNÜ.INTL": "WORKDAY.INTL",
  ÖZELVEYA: "XOR", İLKEŞLEŞEN: "SWITCH", ÇOKEĞERMAK: "MAXIFS", ÇOKEĞERMİN: "MINIFS", ÇİFTMİ: "ISEVEN", TEKMİ: "ISODD", EMANTIKSALSA: "ISLOGICAL", EMETİNDEĞİLSE: "ISNONTEXT", EFORMÜLSE: "ISFORMULA",
  ADRES: "ADDRESS", DEVRİK_DÖNÜŞÜM: "TRANSPOSE", ÇAPRAZEŞLEŞTİR: "XMATCH", SIRALI: "SEQUENCE", ARALIKBİRLEŞTİR: "CONCAT", ROMEN: "ROMAN", TABAN: "BASE", UNICODEKARAKTERİ: "UNICHAR", SAYIDEĞERİ: "NUMBERVALUE", ÖNCEKİMETİN: "TEXTBEFORE", SONRAKİMETİN: "TEXTAFTER",
};
/** Upper case without the Turkish diacritics: "değil", "DEĞİL" and "DEGIL" are one name, whatever the i's went through. */
export function foldName(s: string): string {
  return s.replace(/[ıİ]/g, "I").toUpperCase().replace(/Ç/g, "C").replace(/Ğ/g, "G").replace(/Ö/g, "O").replace(/Ş/g, "S").replace(/Ü/g, "U");
}
const TURKISH_FOLDED = new Map(Object.entries(TURKISH_FUNCTIONS).map(([tr, en]) => [foldName(tr), en]));
/** The English name of a function as typed or as stored ("topla", "_xlfn.XLOOKUP"). */
export function functionName(typed: string): string {
  const plain = typed.replace(/^_xlfn\.(_xlws\.)?/i, "");
  return TURKISH_FOLDED.get(foldName(plain)) || foldName(plain);
}

/**
 * Functions newer than the file format: Excel stores them with a prefix and reports the file as
 * damaged (or shows #NAME?) without it.
 */
const PREFIXED = new Map<string, string>([
  ..."ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMAGE ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST"
    .split(" ").map((n) => [n, "_xlfn." + n] as [string, string]),
  ["FILTER", "_xlfn._xlws.FILTER"], ["SORT", "_xlfn._xlws.SORT"],
]);

// ---- tokenizer -----------------------------------------------------------------

const BODY = /[A-Za-z0-9_.$À-￿]/;

export function tokenize(src: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  const n = src.length;
  while (i < n) {
    const ch = src[i];
    if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
      let j = i; while (j < n && /\s/.test(src[j])) j++;
      out.push({ type: "ws", text: src.slice(i, j) }); i = j; continue;
    }
    if (ch === '"') {
      let j = i + 1, s = "";
      while (j < n) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j]; j++; }
      out.push({ type: "str", text: src.slice(i, j + 1), value: s }); i = j + 1; continue;
    }
    if (ch === "#") {
      const err = ERRORS.find((e) => src.startsWith(e, i));
      if (err) { out.push({ type: "err", text: err, value: err }); i += err.length; continue; }
    }
    if (ch === "[") {
      // Table[Column] or [1]Sheet1!A1: a column called Q1 is not cell Q1, and another workbook's rows are not ours to shift
      let depth = 0, j = i;
      while (j < n) { const c = src[j]; if (c === "'" && depth && j + 1 < n) { j += 2; continue; } if (c === "[") depth++; else if (c === "]" && --depth === 0) { j++; break; } j++; }
      let k = j; while (k < n && BODY.test(src[k])) k++;
      if (src[k] === "!") { k++; while (k < n && (BODY.test(src[k]) || (src[k] === ":" && BODY.test(src[k + 1] || "")))) k++; j = k; }
      out.push({ type: "ext", text: src.slice(i, j) }); i = j; continue;
    }
    if (/[0-9]/.test(ch)) {
      // whole-row range "1:1", "2:10"
      const rm = /^\d+:\$?\d+(?![\d.:])/.exec(src.slice(i, i + 24));
      if (rm) { const ref = parseRef(rm[0]); if (ref) { out.push({ type: "ref", text: rm[0], ref }); i += rm[0].length; continue; } }
    }
    if (/[0-9]/.test(ch) || (ch === "." && /[0-9]/.test(src[i + 1] || ""))) {
      const m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(src.slice(i))!;
      out.push({ type: "num", text: m[0], value: parseFloat(m[0]) }); i += m[0].length; continue;
    }
    if (ch === "(") { out.push({ type: "lparen", text: ch }); i++; continue; }
    if (ch === ")") { out.push({ type: "rparen", text: ch }); i++; continue; }
    if (ch === "{") { out.push({ type: "lbrace", text: ch }); i++; continue; }
    if (ch === "}") { out.push({ type: "rbrace", text: ch }); i++; continue; }
    if (ch === "," || ch === ";") { out.push({ type: "sep", text: ch }); i++; continue; }
    if (ch === "<" || ch === ">") {
      const two = src.slice(i, i + 2);
      if (two === "<=" || two === ">=" || two === "<>") { out.push({ type: "op", text: two }); i += 2; continue; }
      out.push({ type: "op", text: ch }); i++; continue;
    }
    if ("+-*/^&=%:".includes(ch)) { out.push({ type: "op", text: ch }); i++; continue; }
    // sheet-qualified or plain reference / name / function
    if (ch === "'" || /[A-Za-z_\\À-￿$]/.test(ch)) {
      let j = i;
      let bang = -1;   // where the reference starts, after "Sheet!"
      if (ch === "'") {
        j++;
        while (j < n) { if (src[j] === "'") { if (src[j + 1] === "'") { j += 2; continue; } break; } j++; }
        j++;
        if (src[j] !== "!") { out.push({ type: "unknown", text: src.slice(i, j) }); i = j; continue; }
        j++; bang = j;
      }
      // identifier body (allow $ and : for ranges)
      while (j < n && BODY.test(src[j])) j++;
      // unquoted sheet name: Sheet1!B2, Data.2026!A1:A9, Sheet1!2:5
      if (ch !== "'" && src[j] === "!" && /[A-Za-z0-9$#]/.test(src[j + 1] || "")) { j++; bang = j; while (j < n && BODY.test(src[j])) j++; }
      if (bang >= 0 && src.startsWith("#REF!", bang)) { out.push({ type: "err", text: src.slice(i, bang + 5), value: "#REF!" }); i = bang + 5; continue; }
      const external = ch === "'" && src.slice(i, bang).includes("[");
      // range "A1:B2", "A:A", "1:1"
      if (src[j] === ":" && /[A-Za-z$0-9]/.test(src[j + 1] || "")) {
        let k = j + 1;
        while (k < n && BODY.test(src[k])) k++;
        const candidate = src.slice(i, k);
        const ref = parseRef(candidate);
        if (ref) { out.push(external ? { type: "ext", text: candidate } : { type: "ref", text: candidate, ref }); i = k; continue; }
      }
      const text = src.slice(i, j);
      if (external) { out.push({ type: "ext", text }); i = j; continue; }
      if (src[j] === "(") { out.push({ type: "func", text, name: functionName(text) }); i = j; continue; }
      const upper = foldName(text);
      if (upper === "TRUE" || upper === "FALSE" || upper === "DOGRU" || upper === "YANLIS") { out.push({ type: "bool", text, value: upper === "TRUE" || upper === "DOGRU" }); i = j; continue; }
      const ref = parseRef(text);
      if (ref) { out.push({ type: "ref", text, ref }); i = j; continue; }
      out.push({ type: "name", text }); i = j; continue;
    }
    out.push({ type: "unknown", text: ch }); i++;
  }
  return out;
}

/** Render a reference back to text, keeping the original sheet prefix and $ markers. */
export function refText(ref: RefParts): string {
  const sheet = ref.sheet ? quoteSheet(ref.sheet) + "!" : "";
  if (ref.colOnly) return sheet + (ref.absC1 ? "$" : "") + colName(ref.c1) + ":" + (ref.absC2 ? "$" : "") + colName(ref.c2);
  if (ref.rowOnly) return sheet + (ref.absR1 ? "$" : "") + (ref.r1 + 1) + ":" + (ref.absR2 ? "$" : "") + (ref.r2 + 1);
  if (!ref.isRange) return sheet + cellRef(ref.r1, ref.c1, ref.absR1, ref.absC1);
  return sheet + cellRef(ref.r1, ref.c1, ref.absR1, ref.absC1) + ":" + cellRef(ref.r2, ref.c2, ref.absR2, ref.absC2);
}

/** Rewrite the references of a formula; `f` gets a copy and returns it changed, null to leave it, or a replacement text. */
function mapRefs(formula: string, f: (r: RefParts) => RefParts | string | null): string {
  let changed = false;
  const parts = tokenize(formula).map((t) => {
    if (t.type !== "ref") return t.text;
    const r = f({ ...t.ref });
    if (r === null) return t.text;
    const text = typeof r === "string" ? r : refText(r);
    if (text !== t.text) changed = true;
    return text;
  });
  return changed ? parts.join("") : formula;
}
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

/**
 * Shift relative references by (dr, dc) — what copy/paste and fill do.
 * Out-of-range results become #REF!.
 */
export function shiftFormula(formula: string, dr: number, dc: number): string {
  if (!dr && !dc) return formula;
  return mapRefs(formula, (r) => {
    if (!r.rowOnly) { if (!r.absC1) r.c1 += dc; if (!r.absC2) r.c2 += dc; }
    if (!r.colOnly) { if (!r.absR1) r.r1 += dr; if (!r.absR2) r.r2 += dr; }
    normRef(r);   // an anchored end can be overtaken by the moving one
    if (r.r1 < 0 || r.c1 < 0 || r.r2 >= MAXR || r.c2 >= MAXC) return "#REF!";
    return r;
  });
}

// ---- rows and columns that move -----------------------------------------------------

/**
 * What an insert, a delete or a drag does to the row (or column) numbers of a sheet. Cells, sizes,
 * merges, filters, links, formulas, names and tables all go through the same map, so they cannot
 * end up disagreeing with each other.
 */
export interface LineMap {
  /** New index of a line, or null when it is deleted. */
  to(v: number): number | null;
  /** Old index of the line now at v, or null when it is new. */
  from(v: number): number | null;
  /** New extent of a range, or null when nothing of it is left. */
  range(lo: number, hi: number): [number, number] | null;
  /** Old indices where a new stretch begins: between two of them every line moves by the same amount. */
  breaks: number[];
  /** Inserting or deleting (what an end of a range does differs from a move). */
  kind: "insert" | "delete" | "move";
}

export function insertLines(at: number, count: number): LineMap {
  const to = (v: number) => (v >= at ? v + count : v);
  return { kind: "insert", breaks: [at], to, from: (v) => (v < at ? v : v < at + count ? null : v - count), range: (lo, hi) => [to(lo), to(hi)] };
}

/** `runs`: the deleted stretches, inclusive, in order and not touching each other's lines. */
export function deleteLines(runs: [number, number][]): LineMap {
  const starts = runs.map((r) => r[0]);
  const before: number[] = [];   // lines deleted before each run
  let total = 0;
  for (const [a, b] of runs) { before.push(total); total += b - a + 1; }
  const runAt = (v: number) => { let lo = 0, hi = starts.length - 1, at = -1; while (lo <= hi) { const mid = (lo + hi) >> 1; if (starts[mid] <= v) { at = mid; lo = mid + 1; } else hi = mid - 1; } return at; };
  /** How many deleted lines lie before v. */
  const gone = (v: number) => { const i = runAt(v); return i < 0 ? 0 : before[i] + Math.min(v, runs[i][1] + 1) - runs[i][0]; };
  return {
    kind: "delete", breaks: runs.flatMap(([a, b]) => [a, b + 1]),
    to: (v) => { const i = runAt(v); return i >= 0 && v <= runs[i][1] ? null : v - gone(v); },
    from: (v) => { let old = v; for (const [a, b] of runs) { if (old < a) break; old += b - a + 1; } return old; },
    range: (lo, hi) => { const a = lo - gone(lo), b = hi - gone(hi + 1); return b < a ? null : [a, b]; },
  };
}

/** The block a..b dropped immediately before the line `before` (numbered as before the move). */
export function moveLines(a: number, b: number, before: number): LineMap {
  const n = b - a + 1;
  const to = (v: number): number => {
    if (v >= a && v <= b) return before < a ? before + (v - a) : (before - n) + (v - a);
    if (before < a) return v >= before && v < a ? v + n : v;
    return v > b && v < before ? v - n : v;
  };
  const at = before < a ? before : before - n;   // where the block starts now
  return {
    kind: "move", breaks: [a, b + 1, before], to,
    from: (v) => { if (v >= at && v < at + n) return a + (v - at); if (before < a) return v >= before + n && v <= b ? v - n : v; return v >= a && v < before - n ? v + n : v; },
    range(lo, hi) {
      const mlo = Math.max(lo, a), mhi = Math.min(hi, b);
      if (mlo > mhi || (mlo === lo && mhi === hi)) return [to(lo), to(hi)];
      // Part of the range is being moved: what stays keeps its extent (closing up, or opening for the block if it
      // lands inside), and the moved part still belongs when it lands right beside it.
      const x = to(lo < a ? lo : b + 1), y = to(hi > b ? hi : a - 1), p = to(mlo), q = to(mhi);
      return q === x - 1 ? [p, y] : p === y + 1 ? [x, q] : [x, y];
    },
  };
}

/** Move a rectangle through a map; null when nothing of it is left. */
export function mapRange<T extends Range>(rg: T, axis: "row" | "col", map: LineMap): T | null {
  const max = axis === "row" ? MAXR : MAXC;
  const m = axis === "row" ? map.range(rg.r1, rg.r2) : map.range(rg.c1, rg.c2);
  if (!m || m[0] >= max) return null;
  const hi = Math.min(m[1], max - 1);
  return axis === "row" ? { ...rg, r1: m[0], r2: hi } : { ...rg, c1: m[0], c2: hi };
}

/** Send the references to `targetSheet` through a map of its rows or columns. */
export function mapFormula(formula: string, currentSheet: string, targetSheet: string, axis: "row" | "col", map: LineMap): string {
  return mapRefs(formula, (r) => {
    if (!same(r.sheet || currentSheet, targetSheet) || (axis === "row" ? r.colOnly : r.rowOnly)) return null;
    return mapRange(r, axis, map) || "#REF!";
  });
}
export function adjustFormulaForInsertDelete(formula: string, currentSheet: string, targetSheet: string, axis: "row" | "col", at: number, count: number): string {
  return mapFormula(formula, currentSheet, targetSheet, axis, count > 0 ? insertLines(at, count) : deleteLines([[at, at - count - 1]]));
}

/**
 * Cells moved (cut and pasted, or dragged): references that lie wholly inside the moved block follow it,
 * "$" or not, to another sheet if need be.
 */
export function moveRefs(formula: string, currentSheet: string, srcSheet: string, src: Range, dstSheet: string, dr: number, dc: number): string {
  return mapRefs(formula, (r) => {
    if (!same(r.sheet || currentSheet, srcSheet)) return null;
    if (r.r1 < src.r1 || r.r2 > src.r2 || r.c1 < src.c1 || r.c2 > src.c2) return null;
    if (!r.colOnly) { r.r1 += dr; r.r2 += dr; }
    if (!r.rowOnly) { r.c1 += dc; r.c2 += dc; }
    if (r.r1 < 0 || r.c1 < 0 || r.r2 >= MAXR || r.c2 >= MAXC) return "#REF!";
    if (r.sheet || !same(currentSheet, dstSheet)) r.sheet = dstSheet;
    return r;
  });
}
/** Name the sheet in references that rely on being on it (a formula about to live on another sheet). */
export function qualifyRefs(formula: string, sheet: string): string {
  return mapRefs(formula, (r) => { if (r.sheet) return null; r.sheet = sheet; return r; });
}

/** Rename a sheet inside formulas. */
export function renameSheetInFormula(formula: string, oldName: string, newName: string): string {
  return mapRefs(formula, (r) => { if (!r.sheet || !same(r.sheet, oldName)) return null; r.sheet = newName; return r; });
}
/** References to a sheet that no longer exists. */
export function dropSheetRefs(formula: string, name: string): string {
  return mapRefs(formula, (r) => (r.sheet && same(r.sheet, name) ? "#REF!" : null));
}

/** All references used by a formula (for dependency tracking / highlighting). */
export function formulaRefs(formula: string): RefParts[] {
  const out: RefParts[] = [];
  for (const t of tokenize(formula)) if (t.type === "ref") out.push(t.ref);
  return out;
}

// ---- typed text <-> the file's notation ------------------------------------------------

/**
 * Decimal commas typed in a formula (Turkish and most of Europe): "A1*1,5" means 1.5. A comma also
 * separates arguments, so it only counts as decimal where it cannot be one: outside a function's
 * parentheses, or anywhere when the formula separates its arguments with ";".
 */
export function normalizeFormula(formula: string, decimal = locale().decimal): string {
  if (decimal !== "," || !/\d,\d/.test(formula)) return formula;
  const toks = tokenize(formula);
  let braces = 0;
  const semi = toks.some((t) => { if (t.type === "lbrace") braces++; else if (t.type === "rbrace") braces--; return t.type === "sep" && t.text === ";" && !braces; });
  const open: boolean[] = [];   // for every "(" or "{" we are inside: does it take a list?
  let out = "";
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.type === "lparen") open.push(toks[i - 1]?.type === "func");
    else if (t.type === "lbrace") open.push(true);
    else if (t.type === "rparen" || t.type === "rbrace") open.pop();
    const sep = toks[i + 1], frac = toks[i + 2];
    if (t.type === "num" && /^\d+$/.test(t.text) && sep?.type === "sep" && sep.text === "," && frac?.type === "num" && /^\d+$/.test(frac.text)
      && (!open.includes(true) || (semi && !toksInBraces(toks, i)))) { out += t.text + "." + frac.text; i += 2; continue; }
    out += t.text;
  }
  return out;
}
function toksInBraces(toks: Token[], i: number): boolean { let d = 0; for (let j = 0; j < i; j++) { if (toks[j].type === "lbrace") d++; else if (toks[j].type === "rbrace") d--; } return d > 0; }

/** Names bound by LET and LAMBDA in a formula (upper case): Excel marks them in the file. */
function boundNames(toks: Token[]): Set<string> {
  const out = new Set<string>();
  const frames: string[] = [];
  const solid = toks.filter((t) => t.type !== "ws");
  solid.forEach((t, i) => {
    if (t.type === "lparen") { const f = solid[i - 1]; frames.push(f?.type === "func" ? f.name : ""); }
    else if (t.type === "rparen") frames.pop();
    else if (t.type === "name" && solid[i + 1]?.type === "sep" && (solid[i - 1]?.type === "sep" || solid[i - 1]?.type === "lparen")) { const f = frames[frames.length - 1]; if (f === "LET" || f === "LAMBDA") out.add(t.text.toUpperCase()); }
  });
  return out;
}

/** A formula as Excel stores it: English upper-case functions, "," between arguments, prefixes on the newer functions. */
export function formulaToFile(formula: string): string {
  const toks = tokenize(formula);
  const bound = boundNames(toks);
  let braces = 0;
  return toks.map((t) => {
    switch (t.type) {
      case "lbrace": braces++; return t.text;
      case "rbrace": braces--; return t.text;
      case "sep": return braces ? t.text : ",";
      case "bool": return t.value ? "TRUE" : "FALSE";
      case "ref": { const at = t.text.lastIndexOf("!") + 1; return t.text.slice(0, at) + t.text.slice(at).toUpperCase(); }
      // a macro's own function keeps its spelling: only names we recognise are translated
      case "func": return /^_xl/i.test(t.text) ? t.text : PREFIXED.get(t.name) || (TURKISH_FOLDED.has(foldName(t.text)) ? t.name : /[^\x00-\x7f]/.test(t.text) ? t.text : t.text.toUpperCase());
      case "name": return bound.has(t.text.toUpperCase()) && !/^_xlpm\./i.test(t.text) ? "_xlpm." + t.text : t.text;
      default: return t.text;
    }
  }).join("");
}

/** The reverse: drop the prefixes we know how to put back. */
export function formulaFromFile(formula: string): string {
  if (!formula.includes("_xl")) return formula;
  const toks = tokenize(formula);
  const known = (t: Token) => t.type === "func" && /^_xlfn\./i.test(t.text) && PREFIXED.has(t.name);
  const strip = toks.map((t) => (known(t) ? (t as { name: string }).name : t.type === "name" && /^_xlpm\./i.test(t.text) ? t.text.slice(6) : t.text)).join("");
  // a parameter called like a cell (x1) or bound by something we do not recognise must keep its mark
  return formulaToFile(strip) === formula ? strip : toks.map((t) => (known(t) ? (t as { name: string }).name : t.text)).join("");
}

/**
 * Is the formula certainly not one ("=SUM(1", "=2*", "=1 2")? Excel reports a file that holds such a
 * formula as damaged. Syntax we merely do not evaluate (A1#, @A1, Sheet1:Sheet3!A1) is not broken.
 */
export function brokenFormula(formula: string): boolean {
  const toks = tokenize(formula).filter((t) => t.type !== "ws");
  const open: string[] = [];
  let value = false, constant = false;   // what the token before was: something with a value; a number or text
  for (const t of toks) {
    switch (t.type) {
      case "str": if (!/^"(?:[^"]|"")*"$/.test(t.text)) return true;   // falls through
      case "num": case "bool": if (value) return true; value = constant = true; break;
      case "err": case "ref": case "ext": case "name": case "func": if (constant) return true; value = true; break;
      case "lparen": case "lbrace": if (constant) return true; open.push(t.type); value = false; break;
      case "rparen": case "rbrace": if (open.pop() !== (t.type === "rparen" ? "lparen" : "lbrace")) return true; value = true; constant = false; continue;
      case "op": if (t.text === "%") { if (!value) return true; constant = true; continue; } if (!value && !/[+-]/.test(t.text)) return true; value = false; break;
      case "sep": if (!open.length) return true; value = false; break;
      default: return !/^[@#]$/.test(t.text);
    }
    if (!value) constant = false;
  }
  const last = toks[toks.length - 1];
  return open.length > 0 || !last || last.type === "op" && last.text !== "%";
}
