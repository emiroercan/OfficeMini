// The parts of a workbook we do not model but which point at cells: defined names, conditional
// formats, validation, tables, comments, charts and pictures. They are kept as the XML they came
// in, so when rows, columns or cells move, or a sheet is renamed or removed, the references inside
// them have to be rewritten - otherwise they end up on the wrong cells, or Excel repairs the file.
//
// Nothing here changes a map, array or part in place: each is replaced, so an undo step only has
// to remember which one was there before (see edit.ts).
import { Workbook, Sheet, Cell, Range, RawBlock, parseRef, rangeRef, colName, key, MAXR, MAXC, isError } from "./model";
import { LineMap, mapRange } from "./formula/tokens";
import { parseRels, resolveTarget, decodeXmlAttr } from "../docx/zip";
import { escapeXml, escapeXmlText } from "../docx/xml";

/** Rewrites one formula that stands on the given sheet. */
export type RefFn = (formula: string, sheet: string) => string;
type Axis = "row" | "col";
interface Lines { axis: Axis; map: LineMap; }

const decode = (s: string) => decodeXmlAttr(s.replace(/&#(x[0-9a-f]+|\d+);/gi, (_m, n: string) => String.fromCodePoint(n[0] === "x" ? parseInt(n.slice(1), 16) : parseInt(n, 10))));
const attrOf = (xml: string, name: string): string | null => { const m = new RegExp(`\\s${name}="([^"]*)"`).exec(xml); return m ? decode(m[1]) : null; };
const setAttr = (xml: string, name: string, value: string) => xml.replace(new RegExp(`(\\s${name}=")[^"]*"`), (_m, p) => p + escapeXml(value) + '"');

/** "A1:B2 D4" with every area moved; "" when nothing is left. */
function mapSqref(sqref: string, l: Lines): string {
  return sqref.trim().split(/\s+/).map((part) => {
    const p = parseRef(part);
    if (!p || (l.axis === "row" ? p.colOnly : p.rowOnly)) return part;
    const m = mapRange(p, l.axis, l.map);
    if (!m) return "";
    return p.colOnly ? `${colName(m.c1)}:${colName(m.c2)}` : p.rowOnly ? `${m.r1 + 1}:${m.r2 + 1}` : rangeRef(m);
  }).filter(Boolean).join(" ");
}
/** Rewrite the text of every element called one of `names` (any prefix). */
function mapTexts(xml: string, names: string, f: (text: string) => string): string {
  return xml.replace(new RegExp(`(<((?:\\w+:)?(?:${names}))(?:\\s[^>]*)?>)([^<]*)(</\\2>)`, "g"), (all, open, _n, text, close) => {
    if (!text) return all;
    const old = decode(text), next = f(old);
    return next === old ? all : open + escapeXmlText(next) + close;
  });
}
/** Every element called `name`, whole, replaced by f's result ("" removes it). */
function mapElements(xml: string, name: string, f: (el: string) => string): string {
  return xml.replace(new RegExp(`<(${name})\\b(?:[^>]*/>|[\\s\\S]*?</\\1>)`, "g"), (el) => f(el));
}
const recount = (xml: string, item: string) => (/^<[^>]*\scount="/.test(xml) ? setAttr(xml, "count", String((xml.match(new RegExp(`<(?:\\w+:)?${item}\\b`, "g")) || []).length)) : xml);

function mapBlock(b: RawBlock, sheet: string, refs: RefFn, l: Lines | null): RawBlock | null {
  let xml = b.xml;
  const f = (t: string) => refs(t, sheet);
  const area = (el: string) => { if (!l) return el; const s = attrOf(el, "sqref"); if (s === null) return el; const m = mapSqref(s, l); return m === s ? el : m ? setAttr(el, "sqref", m) : ""; };
  switch (b.name) {
    case "conditionalFormatting": xml = mapTexts(area(xml), "formula", f); break;
    case "dataValidations":
      xml = mapTexts(mapElements(xml, "(?:\\w+:)?dataValidation", area), "formula1|formula2", f);
      if (l) { if (!/<(\w+:)?dataValidation\b/.test(xml)) return null; xml = recount(xml, "dataValidation"); }
      break;
    case "ignoredErrors": case "protectedRanges": {
      const item = b.name.slice(0, -1);
      xml = mapElements(xml, `(?:\\w+:)?${item}`, area);
      if (!new RegExp(`<(\\w+:)?${item}\\b`).test(xml)) return null;
      break;
    }
    case "rowBreaks": case "colBreaks":
      if (l && l.axis === (b.name === "rowBreaks" ? "row" : "col")) xml = mapElements(xml, "(?:\\w+:)?brk", (el) => { const at = l.map.to(parseInt(attrOf(el, "id") || "0", 10)); return at === null ? "" : setAttr(el, "id", String(at)); });
      break;
    case "sortState": if (l) return null; break;
    case "extLst": {
      // newer conditional formats, validation lists on other sheets, sparklines
      for (const el of ["conditionalFormatting", "dataValidation", "sparkline"]) {
        xml = mapElements(xml, `\\w+:${el}`, (e) => {
          let gone = false;
          let out = mapTexts(e, "f", f);
          if (l) out = mapTexts(out, "sqref", (s) => { const m = mapSqref(s, l); if (!m) gone = true; return m || s; });
          return gone ? "" : out;
        });
      }
      if (l) {
        xml = mapElements(xml, "\\w+:sparklineGroup", (e) => (/<\w+:sparkline\b/.test(e) ? e : ""));
        xml = xml.replace(/<(\w+:)?ext\b[^>]*>\s*<(\w+:(?:conditionalFormattings|dataValidations|sparklineGroups))\b[^>]*>\s*<\/\2>\s*<\/(\w+:)?ext>/g, "");
        xml = mapElements(xml, "\\w+:dataValidations", (e) => recount(e, "dataValidation"));
        if (!/<(\w+:)?ext\b/.test(xml)) return null;
      }
      break;
    }
    default: return b;
  }
  return !xml ? null : xml === b.xml ? b : { ...b, xml };
}

/** The parts a sheet's relationships lead to, by kind ("table", "comments", "drawing", "vmlDrawing", ...). */
export function sheetParts(wb: Workbook, sheet: Sheet, kind: string): { id: string; part: string }[] {
  if (!sheet.part) return [];
  const xml = wb.pkg.text(relsPartOf(sheet.part));
  return Array.from(parseRels(xml).values()).filter((r) => r.mode !== "External" && r.type.endsWith("/" + kind)).map((r) => ({ id: r.id, part: resolveTarget(sheet.part, r.target) }));
}
export function relsPartOf(part: string): string { return part.replace(/([^/]+)$/, "_rels/$1.rels"); }

function editPart(wb: Workbook, part: string, f: (xml: string) => string) {
  const xml = wb.pkg.text(part);
  if (xml === undefined) return;
  const out = f(xml);
  if (out !== xml) wb.pkg.setText(part, out);
}

/** Rewrite the references in everything that can hold one: cells, names, formats, charts, tables. */
export function rewriteRefs(wb: Workbook, refs: RefFn) {
  for (const s of wb.sheets) {
    let cells: Map<number, Cell> | null = null;
    for (const [k, cell] of s.cells) {
      if (!cell.f) continue;
      const f = refs(cell.f, s.name);
      if (f !== cell.f) (cells ||= new Map(s.cells)).set(k, { ...cell, f });
    }
    if (cells) { s.cells = cells; s.formulaKeys = undefined; s.dirty = true; }
    mapBlocks(s, refs, null);
    for (const t of sheetParts(wb, s, "table")) editPart(wb, t.part, (xml) => mapTexts(xml, "calculatedColumnFormula|totalsRowFormula", (f) => refs(f, s.name)));
  }
  for (const d of wb.definedNames) d.ref = refs(d.ref, d.sheet?.name || "");
  for (const part of Array.from(wb.pkg.parts.keys())) if (/\/charts\/[^/]+\.xml$/.test(part)) editPart(wb, part, (xml) => mapTexts(xml, "f", (f) => refs(f, "")));
}

function mapBlocks(s: Sheet, refs: RefFn, l: Lines | null) {
  let changed = false;
  const out = s.rawBlocks.map((b) => { const n = mapBlock(b, s.name, refs, l); if (n !== b) changed = true; return n; }).filter((b): b is RawBlock => !!b);
  if (changed) { s.rawBlocks = out; s.dirty = true; }
}

/** Move what is attached to a sheet's rows or columns: areas of formats, comments, pictures, tables. (Formulas: rewriteRefs.) */
export function moveAttached(wb: Workbook, sheet: Sheet, axis: Axis, map: LineMap) {
  const l: Lines = { axis, map };
  mapBlocks(sheet, (f) => f, l);
  const byRef = (tag: string) => (xml: string) => mapElements(xml, `(?:\\w+:)?${tag}`, (el) => { const r = attrOf(el, "ref"); const m = r === null ? r : mapSqref(r, l); return m === null ? el : m ? setAttr(el, "ref", m) : ""; });
  for (const p of sheetParts(wb, sheet, "comments")) editPart(wb, p.part, byRef("comment"));
  for (const p of sheetParts(wb, sheet, "threadedComment")) editPart(wb, p.part, byRef("threadedComment"));
  for (const p of sheetParts(wb, sheet, "vmlDrawing")) editPart(wb, p.part, (xml) => mapElements(xml, "v:shape", (el) => mapNoteShape(el, l)));
  for (const p of sheetParts(wb, sheet, "drawing")) editPart(wb, p.part, (xml) => mapElements(xml, "(?:\\w+:)?(?:twoCellAnchor|oneCellAnchor)", (el) => mapAnchor(el, l)));
  for (const t of sheetParts(wb, sheet, "table")) mapTable(wb, sheet, t, l);
}

/** The box of a cell comment: which cell it belongs to, and where it is drawn. */
function mapNoteShape(el: string, l: Lines): string {
  const tag = l.axis === "row" ? "x:Row" : "x:Column";
  const m = new RegExp(`<${tag}>(\\d+)</${tag}>`).exec(el);
  if (!m) return el;
  const old = parseInt(m[1], 10), at = l.map.to(old);
  if (at === null) return "";
  if (at === old) return el;
  const d = at - old, first = l.axis === "row" ? 2 : 0;   // Anchor: col, dx, row, dy, col, dx, row, dy
  return el.replace(m[0], `<${tag}>${at}</${tag}>`).replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (all, s: string) => { const n = s.split(",").map((x) => parseInt(x, 10)); if (n.length !== 8 || n.some(isNaN)) return all; n[first] = Math.max(0, n[first] + d); n[first + 4] = Math.max(0, n[first + 4] + d); return `<x:Anchor>${n.join(", ")}</x:Anchor>`; });
}

/** A picture or chart: its corners stand on cells. */
function mapAnchor(el: string, l: Lines): string {
  const max = (l.axis === "row" ? MAXR : MAXC) - 1;
  const re = (end: string) => new RegExp(`(<(?:\\w+:)?${end}>[\\s\\S]*?<(?:\\w+:)?${l.axis}>)(\\d+)(<)`);
  const from = re("from").exec(el), to = re("to").exec(el);
  if (!from) return el;
  const place = (v: number) => l.map.to(v) ?? l.map.range(v, max)?.[0] ?? v;
  const a = parseInt(from[2], 10), a2 = place(a);
  let out = el.replace(re("from"), (_m, p, _v, q) => p + a2 + q);
  if (to) { const b = parseInt(to[2], 10); const b2 = /^<[^>]*\seditAs="oneCell"/.test(el) ? a2 + (b - a) : Math.max(a2, place(b)); out = out.replace(re("to"), (_m, p, _v, q) => p + b2 + q); }
  return out;
}

// ---- tables ------------------------------------------------------------------------

const TABLE_COLUMN = /<(?:\w+:)?tableColumn\b(?:[^>]*\/>|[\s\S]*?<\/(?:\w+:)?tableColumn>)/g;
/** Column names in a table part write a line break as _x000a_. */
const columnName = (el: string) => (attrOf(el, "name") || "").replace(/_x000([ad])_/gi, (_m, c: string) => (c.toLowerCase() === "a" ? "\n" : "\r"));
const setColumnName = (el: string, name: string) => setAttr(el, "name", name.replace(/\r/g, "_x000d_").replace(/\n/g, "_x000a_"));
const headerRows = (xml: string) => parseInt(attrOf(/<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] || "", "headerRowCount") ?? "1", 10);
function uniqueName(base: string, taken: Set<string>): string { let n = base, i = 2; while (taken.has(n.toLowerCase())) n = base + i++; taken.add(n.toLowerCase()); return n; }

function mapTable(wb: Workbook, sheet: Sheet, t: { id: string; part: string }, l: Lines) {
  const xml = wb.pkg.text(t.part);
  const root = xml && /<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0];
  const old = root ? parseRef(attrOf(root, "ref") || "") : null;
  if (!xml || !root || !old || !sheet.rawBlocks.some((b) => b.name === "tableParts" && b.xml.includes(`"${t.id}"`))) return;
  const now = mapRange(old as Range, l.axis, l.map);
  if (!now) {
    // the whole table went: the sheet lets go of it (the writer then leaves the part out of the file)
    sheet.rawBlocks = sheet.rawBlocks.map((b) => (b.name === "tableParts" ? { ...b, xml: recount(mapElements(b.xml, "(?:\\w+:)?tablePart", (el) => (el.includes(`"${t.id}"`) ? "" : el)), "tablePart") } : b)).filter((b) => b.name !== "tableParts" || /<(\w+:)?tablePart\b/.test(b.xml));
    return;
  }
  const head = headerRows(xml), totals = parseInt(attrOf(root, "totalsRowCount") || "0", 10);
  const least = head + totals + 1;   // a table keeps at least one row under its header
  if (now.r2 - now.r1 + 1 < least) now.r2 = now.r1 + least - 1;
  let out = xml.replace(root, setAttr(root, "ref", rangeRef(now)));
  out = mapElements(out, "(?:\\w+:)?sortState", () => "");
  out = mapElements(out, "(?:\\w+:)?autoFilter", (el) => {
    const ref = rangeRef({ ...now, r2: now.r2 - totals });
    if (attrOf(el, "ref") === ref) return el;
    return l.axis === "col" ? (/^<[^>]*/.exec(el)![0].replace(/\/$/, "").replace(/\sref="[^"]*"/, ` ref="${ref}"`)) + "/>" : setAttr(el, "ref", ref);
  });
  if (l.axis === "col") {
    const cols = out.match(TABLE_COLUMN) || [];
    const taken = new Set<string>(cols.map((c) => columnName(c).toLowerCase()));
    let id = Math.max(0, ...cols.map((c) => parseInt(attrOf(c, "id") || "0", 10)));
    const list: string[] = [];
    let cells: Map<number, Cell> | null = null;
    for (let c = now.c1; c <= now.c2; c++) {
      const from = l.map.from(c);
      if (from !== null && from >= old.c1 && from <= old.c2 && cols[from - old.c1]) { list.push(cols[from - old.c1]); continue; }
      const k = key(now.r1, c), there = head ? (cells || sheet.cells).get(k) : undefined;
      const name = uniqueName(typeof there?.v === "string" && there.v ? there.v : "Column" + (c - now.c1 + 1), taken);
      list.push(setColumnName(`<tableColumn id="${++id}" name=""/>`, name));
      if (head) (cells ||= new Map(sheet.cells)).set(k, { v: name, s: there?.s ?? (sheet.cells.get(key(now.r1, c - 1)) || sheet.cells.get(key(now.r1, c + 1)))?.s ?? 0 });   // the header cell must say the same
    }
    if (cells) { sheet.cells = cells; sheet.maxCol = Math.max(sheet.maxCol, now.c2); }
    out = out.replace(/(<(?:\w+:)?tableColumns\b[^>]*>)[\s\S]*?(<\/(?:\w+:)?tableColumns>)/, (_m, a: string, b: string) => setAttr(a, "count", String(list.length)) + list.join("") + b);
  }
  if (out !== xml) wb.pkg.setText(t.part, out);
}

/**
 * Before saving: a table's column names must be the text of its header cells, each different, or
 * Excel reports the file as damaged. Headers edited since are carried into the table part, and
 * formulas that name the column (Table1[Price]) follow.
 */
export function syncTables(wb: Workbook) {
  for (const sheet of wb.sheets) {
    if (!sheet.dirty) continue;
    for (const t of sheetParts(wb, sheet, "table")) {
      if (!sheet.rawBlocks.some((b) => b.name === "tableParts" && b.xml.includes(`"${t.id}"`))) continue;
      const xml = wb.pkg.text(t.part);
      const root = xml && /<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0];
      const ref = root ? parseRef(attrOf(root, "ref") || "") : null;
      if (!xml || !root || !ref || !headerRows(xml)) continue;
      const taken = new Set<string>();
      const renamed: [string, string][] = [];
      let c = ref.c1 - 1;
      const out = xml.replace(TABLE_COLUMN, (el) => {
        c++;
        const cell = sheet.cells.get(key(ref.r1, c)), was = columnName(el);
        const v = cell?.v ?? null;
        const text = v === null || v === "" ? "Column" + (c - ref.c1 + 1) : isError(v) ? v.e : typeof v === "string" ? v : typeof v === "number" ? String(v) : v ? "TRUE" : "FALSE";
        const name = uniqueName(text, taken);
        if (name !== v || cell?.f !== undefined) { const k = key(ref.r1, c); sheet.cells.set(k, { v: name, s: cell?.s ?? 0 }); sheet.formulaKeys?.delete(k); if (c > sheet.maxCol) sheet.maxCol = c; }
        if (name === was) return el;
        renamed.push([was, name]);
        return setColumnName(el, name);
      });
      if (!renamed.length) continue;
      wb.pkg.setText(t.part, out);
      renameColumns(wb, attrOf(root, "displayName") || attrOf(root, "name") || "", renamed);
    }
  }
}
function renameColumns(wb: Workbook, table: string, renamed: [string, string][]) {
  const quote = (s: string) => s.replace(/['#[\]]/g, "'$&");
  const at = table.toLowerCase() + "[";
  const to = new Map(renamed.map(([a, b]) => [`[${quote(a)}]`.toLowerCase(), `[${quote(b)}]`]));
  for (const s of wb.sheets) for (const [k, cell] of s.cells) {
    if (!cell.f || !cell.f.toLowerCase().includes(at)) continue;
    const f = cell.f.replace(/\[(?:'.|[^'[\]])*\]/g, (m) => to.get(m.toLowerCase()) ?? m);
    if (f !== cell.f) { s.cells.set(k, { ...cell, f }); s.dirty = true; }
  }
}
