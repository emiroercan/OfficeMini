// Conditional formats: read from the XML they are kept in, worked out for the cells that are drawn, and
// written when the user makes or removes one. A rule changes only how a cell looks.
import { Workbook, Sheet, Range, RawBlock, Value, Border, inRange, isError, key, rowOf, colOf } from "./model";
import { Engine, Val, compare } from "./formula/engine";
import { shiftFormula, formulaFromFile, formulaToFile } from "./formula/tokens";
import { parseDxf, parseColor, Dxf } from "./xlsx-read";
import { resolveColor } from "./colors";
import { parseXml, escapeXml, escapeXmlText } from "../docx/xml";
import { decodeXmlAttr } from "../docx/zip";
import { foldText } from "./numfmt";
import { rangesOf } from "./validation";
import { sqrefOf, takeOut, baseOf } from "./sqref";

interface Point { type: string; val: string; gte: boolean; }
export interface CondRule {
  type: string; op: string; priority: number; stop: boolean; ranges: Range[]; dxf: Dxf | null;
  f: string[]; text: string; rank: number; percent: boolean; bottom: boolean; above: boolean; equal: boolean; stdDev: number;
  points: Point[]; colors: (string | null)[];            // of a colour scale, a bar or icons
  min: number; max: number; icons: string; reverse: boolean; showValue: boolean;
  src: { block: RawBlock; n: number };                   // where it stands: the n-th rule of a block
}
/** What the rules make of a cell. Colours are RRGGBB. */
export interface Look {
  bold?: boolean; italic?: boolean; strike?: boolean; underline?: boolean; color?: string | null; fill?: string | null; border?: Border; numFmt?: string;
  bar?: { from: number; to: number; color: string }; icon?: { set: string; i: number; of: number }; hideValue?: boolean;
}

const NS_SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const kids = (el: Element | null | undefined, name?: string) => (el ? Array.from(el.children).filter((c) => !name || c.localName === name) : []);
const at = (el: Element | null | undefined, name: string) => el?.getAttribute(name) ?? "";
const flag = (el: Element | null | undefined, name: string, d = false) => { const v = at(el, name); return v ? /^(1|true)$/.test(v) : d; };

/** The formats rules refer to by number. */
const dxfCache = new WeakMap<RawBlock, Dxf[]>();
function dxfsOf(wb: Workbook): Dxf[] {
  const b = wb.styles.rawTail.find((t) => t.name === "dxfs");
  if (!b) return [];
  let list = dxfCache.get(b);
  if (!list) { try { list = kids(parseXml(`<w ${wb.styles.rootAttrs || `xmlns="${NS_SS}"`}>${b.xml}</w>`).documentElement.firstElementChild, "dxf").map(parseDxf); } catch (e) { console.warn("formats of rules", e); list = []; } dxfCache.set(b, list); }
  return list;
}

const cache = new WeakMap<RawBlock[], { rules: CondRule[]; dxfs: Dxf[] }>();
/** The rules of a sheet, the first to count first. */
export function condRules(wb: Workbook, sheet: Sheet): CondRule[] {
  const dxfs = dxfsOf(wb), known = cache.get(sheet.rawBlocks);
  if (known && known.dxfs === dxfs) return known.rules;
  const rules: CondRule[] = [];
  for (const block of sheet.rawBlocks) {
    if (block.name !== "conditionalFormatting" && !(block.name === "extLst" && block.xml.includes("conditionalFormatting"))) continue;
    try {
      const decls = (sheet.rawRootAttrs.match(/xmlns(?::\w+)?="[^"]*"/g) || []).join(" ") || `xmlns="${NS_SS}"`;
      const root = parseXml(`<w ${decls}>${block.xml}</w>`).documentElement;
      Array.from(root.getElementsByTagName("*")).filter((e) => e.localName === "cfRule").forEach((el, n) => { const r = readRule(wb, el, dxfs, { block, n }); if (r) rules.push(r); });
    } catch (e) { console.warn("conditional formats", e); }
  }
  rules.sort((a, b) => a.priority - b.priority);
  cache.set(sheet.rawBlocks, { rules, dxfs });
  return rules;
}
function readRule(wb: Workbook, el: Element, dxfs: Dxf[], src: CondRule["src"]): CondRule | null {
  const area = el.parentElement!, newer = src.block.name === "extLst", type = at(el, "type");
  if (newer && type === "dataBar") return null;   // details of a bar whose rule stands in the main part
  const ranges = rangesOf(at(area, "sqref") || kids(area, "sqref")[0]?.textContent || ""); if (!ranges.length) return null;
  const scale = kids(el).find((c) => ["colorScale", "dataBar", "iconSet"].includes(c.localName)), id = at(el, "dxfId"), own = kids(el, "dxf")[0], num = (n: string, d: number) => { const v = parseFloat(at(el, n)); return isNaN(v) ? d : v; };
  const len = (n: string, d: number) => { const v = parseFloat(at(scale, n)); return isNaN(v) ? d : v; };
  return {
    type, op: at(el, "operator"), priority: num("priority", 1e9), stop: flag(el, "stopIfTrue"), ranges, dxf: own ? parseDxf(own) : id !== "" ? dxfs[parseInt(id, 10)] || null : null,
    f: kids(el).filter((c) => c.localName === "formula" || c.localName === "f").map((c) => formulaFromFile(c.textContent || "")), text: at(el, "text"),
    rank: num("rank", 10), percent: flag(el, "percent"), bottom: flag(el, "bottom"), above: flag(el, "aboveAverage", true), equal: flag(el, "equalAverage"), stdDev: num("stdDev", 0),
    points: kids(scale, "cfvo").map((p) => ({ type: at(p, "type"), val: at(p, "val") || kids(p, "f")[0]?.textContent || "", gte: flag(p, "gte", true) })), colors: kids(scale, "color").map((c) => resolveColor(parseColor(c), wb.themeColors)),
    min: len("minLength", 10) / 100, max: len("maxLength", 90) / 100, icons: at(scale, "iconSet") || "3TrafficLights1", reverse: flag(scale, "reverse"), showValue: flag(scale, "showValue", true), src,
  };
}

// ---- working them out -----------------------------------------------------------------

interface Stats { nums: number[]; counts: Map<string, number>; avg: number; sd: number; limits: (number | null)[]; }

/** An icon of a set, on a square of 16. */
export function iconOf(i: { set: string; i: number; of: number }): { d: string; color: string; turn: number } {
  const grey = /Gray/.test(i.set), t = i.of > 1 ? i.i / (i.of - 1) : 1, color = grey ? "#808080" : t < 0.25 ? "#D7433B" : t < 0.7 ? "#E8A33D" : "#3C9A5F";
  if (/Arrows|Triangles/.test(i.set)) return { d: "M8 2 L14 9 H10.2 V14 H5.8 V9 H2 Z", color, turn: 180 * (1 - t) };
  if (/Rating|Quarters/.test(i.set)) { const h = 12 * t; return { d: `M2 2H14V14H2Z M3 3V${(13 - h * 10 / 12).toFixed(1)}H13V3Z`, color: "#5A7DB5", turn: 0 }; }
  if (/Flags/.test(i.set)) return { d: "M3 2H4.4V14H3Z M4.4 2.5L13 5.5L4.4 8.8Z", color, turn: 0 };
  return { d: "M8 2.2A5.8 5.8 0 1 1 7.99 2.2Z", color, turn: 0 };
}

/** Looks of the cells of one sheet at a time, kept until something changes. */
export class CondFormats {
  private looks = new Map<number, Look | null>();
  private stats = new Map<CondRule, Stats>();
  private fixed = new Map<CondRule, Val[]>();
  private sheet: Sheet | null = null; private blocks: RawBlock[] | null = null;
  constructor(private wb: Workbook, private engine: () => Engine) {}
  clear() { this.looks.clear(); this.stats.clear(); this.fixed.clear(); }
  /** Does the sheet have rules at all? */
  any(sheet: Sheet): boolean { return sheet.rawBlocks.length > 0 && condRules(this.wb, sheet).length > 0; }

  at(sheet: Sheet, r: number, c: number): Look | null {
    const rules = condRules(this.wb, sheet);
    if (!rules.length) return null;
    if (sheet !== this.sheet || sheet.rawBlocks !== this.blocks) { this.clear(); this.sheet = sheet; this.blocks = sheet.rawBlocks; }
    const k = key(r, c), known = this.looks.get(k);
    if (known !== undefined) return known;
    let look: Look | null = null;
    const v = (sheet.cells.get(k)?.v ?? null) as Val;
    for (const rule of rules) {
      if (!rule.ranges.some((g) => inRange(g, r, c))) continue;
      let hit = false;
      try { hit = this.apply(sheet, rule, r, c, v, (l) => { look = { ...l, ...look }; }); } catch (e) { console.warn("conditional format", e); }
      if (hit && rule.stop) break;
    }
    this.looks.set(k, look);
    return look;
  }

  private apply(sheet: Sheet, rule: CondRule, r: number, c: number, v: Val, add: (l: Look) => void): boolean {
    if (rule.type === "colorScale" || rule.type === "dataBar" || rule.type === "iconSet") {
      if (typeof v !== "number") return false;
      const lim = this.statsOf(sheet, rule).limits;
      if (rule.type === "colorScale") { const fill = blend(v, lim, rule.colors); if (fill) add({ fill }); return !!fill; }
      if (rule.type === "iconSet") {
        let i = 0; rule.points.forEach((p, n) => { const l = lim[n]; if (n && l !== null && (p.gte ? v >= l : v > l)) i = n; });
        const of = rule.points.length || 3; add({ icon: { set: rule.icons, i: rule.reverse ? of - 1 - i : i, of }, ...(rule.showValue ? {} : { hideValue: true }) }); return true;
      }
      const lo = lim[0] ?? 0, hi = lim[1] ?? 1, span = hi - lo || 1, zero = lo < 0 && hi > 0 ? -lo / span : 0, p = Math.max(0, Math.min(1, (v - lo) / span));
      const len = zero ? p : rule.min + p * (rule.max - rule.min);
      add({ bar: { from: Math.min(zero, len), to: Math.max(zero, len), color: v < 0 && zero ? "FF5050" : rule.colors[0] || "638EC6" }, ...(rule.showValue ? {} : { hideValue: true }) });
      return true;
    }
    if (!this.holds(sheet, rule, r, c, v)) return false;
    const d = rule.dxf;
    if (d) {
      const { color, fill, ...rest } = d, look: Look = { ...rest };
      if (color !== undefined) look.color = resolveColor(color, this.wb.themeColors);
      if (fill) look.fill = resolveColor(fill, this.wb.themeColors);
      add(look);
    }
    return true;
  }
  private holds(sheet: Sheet, rule: CondRule, r: number, c: number, v: Val): boolean {
    const base = baseOf(rule.ranges), calc = (f: string) => this.engine().evaluateFormula(shiftFormula(f, r - base.r, c - base.c), sheet, r, c), blank = v === null || v === "";
    switch (rule.type) {
      case "cellIs": {
        if (isError(v as Value)) return false;
        // Most compare with a plain number or text: that is worked out once.
        let args = this.fixed.get(rule);
        if (!args) { args = rule.f.map(calc); if (rule.f.every((f) => /^(-?[\d.]+|"[^"]*")$/.test(f))) this.fixed.set(rule, args); }
        const [a = null, b = null] = args; if (isError(a as Value) || isError(b as Value)) return false;
        const x = compare(v, a), y = args.length > 1 ? compare(v, b) : 0;
        switch (rule.op) {
          case "equal": return x === 0; case "notEqual": return x !== 0; case "greaterThan": return x > 0; case "lessThan": return x < 0; case "greaterThanOrEqual": return x >= 0; case "lessThanOrEqual": return x <= 0;
          case "between": return (x >= 0 && y <= 0) || (x <= 0 && y >= 0); case "notBetween": return (x < 0 && y < 0) || (x > 0 && y > 0);
        }
        return false;
      }
      case "duplicateValues": case "uniqueValues": { if (blank) return false; const n = this.statsOf(sheet, rule).counts.get(this.engine().keyOf(v)) || 0; return rule.type === "uniqueValues" ? n === 1 : n > 1; }
      case "top10": {
        if (typeof v !== "number") return false;
        const { nums } = this.statsOf(sheet, rule), n = Math.max(1, Math.min(nums.length, rule.percent ? Math.floor((nums.length * rule.rank) / 100) : rule.rank));
        return rule.bottom ? v <= nums[n - 1] : v >= nums[nums.length - n];
      }
      case "aboveAverage": { if (typeof v !== "number") return false; const { avg, sd } = this.statsOf(sheet, rule), l = avg + (rule.above ? 1 : -1) * rule.stdDev * sd; return rule.above ? (rule.equal ? v >= l : v > l) : rule.equal ? v <= l : v < l; }
      case "containsText": case "notContainsText": case "beginsWith": case "endsWith": if (rule.text) {
        const t = foldText(blank ? "" : typeof v === "object" ? "" : String(v)), q = foldText(rule.text);
        return rule.type === "containsText" ? t.includes(q) : rule.type === "notContainsText" ? !t.includes(q) : rule.type === "beginsWith" ? t.startsWith(q) : t.endsWith(q);
      } break;
      case "containsBlanks": return typeof v === "string" ? !v.trim() : v === null; case "notContainsBlanks": return typeof v === "string" ? !!v.trim() : v !== null;
      case "containsErrors": return isError(v as Value); case "notContainsErrors": return !isError(v as Value);
    }
    if (!rule.f.length) return false;
    const res = calc(rule.f[0]);
    return res === true || (typeof res === "number" && res !== 0);
  }
  private statsOf(sheet: Sheet, rule: CondRule): Stats {
    let s = this.stats.get(rule); if (s) return s;
    const nums: number[] = [], counts = new Map<string, number>(), e = this.engine();
    const take = (v: Val) => { if (v === null || v === "") return; if (typeof v === "number") nums.push(v); if (rule.type.endsWith("Values")) { const k = e.keyOf(v); counts.set(k, (counts.get(k) || 0) + 1); } };
    const areas = rule.ranges.map((g) => ({ ...g, r2: Math.min(g.r2, sheet.maxRow), c2: Math.min(g.c2, sheet.maxCol) })), size = areas.reduce((n, g) => n + Math.max(0, g.r2 - g.r1 + 1) * Math.max(0, g.c2 - g.c1 + 1), 0);
    if (size < sheet.cells.size) { for (const g of areas) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) take((sheet.cells.get(key(r, c))?.v ?? null) as Val); }
    else for (const [k, cell] of sheet.cells) if (areas.some((g) => inRange(g, rowOf(k), colOf(k)))) take(cell.v as Val);
    nums.sort((a, b) => a - b);
    const avg = nums.reduce((a, b) => a + b, 0) / (nums.length || 1), sd = Math.sqrt(nums.reduce((a, b) => a + (b - avg) ** 2, 0) / (nums.length || 1)), lo = nums[0], hi = nums[nums.length - 1];
    const limits = rule.points.map((p): number | null => {
      if (!nums.length) return null;
      const n = parseFloat(p.val), val = String(n) === p.val.trim() || /^-?[\d.]+(e[-+]?\d+)?$/i.test(p.val.trim()) ? n : p.val ? e.evaluateFormula(formulaFromFile(p.val.replace(/^=/, "")), sheet, areas[0].r1, areas[0].c1) : 0;
      if (p.type === "min") return lo; if (p.type === "max") return hi; if (p.type === "autoMin") return Math.min(0, lo); if (p.type === "autoMax") return Math.max(0, hi);
      if (typeof val !== "number") return null;
      if (p.type === "percent") return lo + ((hi - lo) * val) / 100;
      if (p.type === "percentile") { const i = ((nums.length - 1) * val) / 100, f = Math.floor(i); return nums[f] + ((nums[f + 1] ?? nums[f]) - nums[f]) * (i - f); }
      return val;
    });
    s = { nums, counts, avg, sd, limits }; this.stats.set(rule, s);
    return s;
  }
}
function blend(v: number, limits: (number | null)[], colors: (string | null)[]): string | null {
  const p = limits.map((l, i) => ({ l, c: colors[i] })).filter((x): x is { l: number; c: string } => x.l !== null && !!x.c);
  if (!p.length) return null;
  if (v <= p[0].l) return p[0].c;
  for (let i = 1; i < p.length; i++) if (v <= p[i].l) {
    const t = (v - p[i - 1].l) / (p[i].l - p[i - 1].l || 1), part = (h: string, n: number) => parseInt(h.slice(n, n + 2), 16);
    return [0, 2, 4].map((n) => Math.round(part(p[i - 1].c, n) + (part(p[i].c, n) - part(p[i - 1].c, n)) * t).toString(16).padStart(2, "0")).join("").toUpperCase();
  }
  return p[p.length - 1].c;
}

// ---- making and removing them ------------------------------------------------------------

export interface NewRule { type: string; op?: string; f?: string[]; text?: string; rank?: number; percent?: boolean; bottom?: boolean; above?: boolean; scale?: { type: string; val?: string; color: string }[]; dxf?: { fill?: string | null; color?: string | null; bold?: boolean; italic?: boolean; strike?: boolean } }

/** The number of a format in the styles, added when it is not there. */
function dxfId(wb: Workbook, d: NonNullable<NewRule["dxf"]>): number {
  const font = (d.bold ? "<b/>" : "") + (d.italic ? "<i/>" : "") + (d.strike ? "<strike/>" : "") + (d.color ? `<color rgb="FF${d.color}"/>` : ""), xml = `<dxf>${font ? `<font>${font}</font>` : ""}${d.fill ? `<fill><patternFill><bgColor rgb="FF${d.fill}"/></patternFill></fill>` : ""}</dxf>`;
  const tail = wb.styles.rawTail, i = tail.findIndex((t) => t.name === "dxfs"), old = i >= 0 ? tail[i].xml : "", list: string[] = old.match(/<((?:\w+:)?dxf)\b(?:[^>]*\/>|[\s\S]*?<\/\1>)/g) || [], known = list.indexOf(xml);
  if (known >= 0) return known;
  const attrs = (/^<(?:\w+:)?dxfs\b([^>]*?)\/?>/.exec(old)?.[1] || "").replace(/\s*count="\d*"/, ""), b = { name: "dxfs", xml: `<dxfs count="${list.length + 1}"${attrs}>${list.join("")}${xml}</dxfs>` };
  if (i >= 0) tail[i] = b; else tail.push(b);
  return list.length;
}
const RULE = /<((?:\w+:)?cfRule)\b(?:[^>]*?\/>|[\s\S]*?<\/\1>)/g;

/** Add a rule that comes before all others. Call inside an undo entry of the sheet. */
export function addCondRule(wb: Workbook, sheet: Sheet, ranges: Range[], n: NewRule) {
  // The others move back by one.
  const blocks = sheet.rawBlocks.map((b) => (b.name === "conditionalFormatting" || b.name === "extLst" ? { ...b, xml: b.xml.replace(/(<(?:\w+:)?cfRule\b[^>]*\spriority=")(\d+)/g, (_m, p, v) => p + (parseInt(v, 10) + 1)) } : b));
  const a = (k: string, v: string | number | boolean | undefined) => (v === undefined || v === false || v === "" ? "" : ` ${k}="${v === true ? 1 : escapeXml(String(v))}"`);
  const f = (n.f || []).map((x) => `<formula>${escapeXmlText(formulaToFile(x))}</formula>`).join("");
  const scale = n.scale ? `<colorScale>${n.scale.map((s) => `<cfvo type="${s.type}"${a("val", s.val)}/>`).join("")}${n.scale.map((s) => `<color rgb="FF${s.color}"/>`).join("")}</colorScale>` : "";
  const rule = `<cfRule type="${n.type}"${n.dxf ? ` dxfId="${dxfId(wb, n.dxf)}"` : ""} priority="1"${n.above === false ? ' aboveAverage="0"' : ""}${a("percent", n.percent)}${a("bottom", n.bottom)}${a("operator", n.op)}${a("text", n.text)}${a("rank", n.rank)}>${f}${scale}</cfRule>`;
  sheet.rawBlocks = [...blocks, { name: "conditionalFormatting", xml: `<conditionalFormatting sqref="${sqrefOf(ranges)}">${rule}</conditionalFormatting>` }];
  sheet.dirty = true;
}
const tidy = (b: RawBlock): RawBlock | null => {
  if (b.name === "conditionalFormatting") return /<(\w+:)?cfRule\b/.test(b.xml) ? b : null;
  const xml = b.xml.replace(/<(\w+:conditionalFormatting)\b[^>]*>([\s\S]*?)<\/\1>/g, (all, _t, body) => (/<(\w+:)?cfRule\b/.test(body) ? all : "")).replace(/<(\w+:)?ext\b[^>]*>\s*<(\w+:conditionalFormattings)\b[^>]*>\s*<\/\2>\s*<\/(\w+:)?ext>/g, "");
  return /<(\w+:)?ext\b/.test(xml) ? { ...b, xml } : null;
};
export function removeCondRule(sheet: Sheet, rule: CondRule) {
  const id = new RegExp("<(?:\\w+:)?id>([^<]+)<").exec(((rule.src.block.xml.match(RULE) || [])[rule.src.n]) || "")?.[1];   // its other half in the extension list
  sheet.rawBlocks = sheet.rawBlocks.map((b) => {
    if (b === rule.src.block) { let n = 0; return tidy({ ...b, xml: b.xml.replace(RULE, (all) => (n++ === rule.src.n ? "" : all)) }); }
    return id && b.name === "extLst" && b.xml.includes(id) ? tidy({ ...b, xml: b.xml.replace(RULE, (all) => (all.slice(0, all.indexOf(">")).includes(id) ? "" : all)) }) : b;
  }).filter((b): b is RawBlock => !!b);
  sheet.dirty = true;
}
/** Take `cells` out of every rule. */
export function clearCondRules(sheet: Sheet, cells: Range[]) {
  sheet.rawBlocks = sheet.rawBlocks.map((b): RawBlock | null => {
    if (b.name !== "conditionalFormatting") return b;
    const m = /\ssqref="([^"]*)"/.exec(b.xml); if (!m) return b;
    const old = rangesOf(m[1]), left = takeOut(old, cells); if (sqrefOf(left) === sqrefOf(old)) return b; if (!left.length) return null;
    const p = baseOf(old), q = baseOf(left), dr = q.r - p.r, dc = q.c - p.c;
    let xml = b.xml.replace(m[0], ` sqref="${sqrefOf(left)}"`);
    if (dr || dc) xml = xml.replace(/(<(?:\w+:)?formula>)([^<]+)(<)/g, (_m, x, f, y) => x + escapeXmlText(formulaToFile(shiftFormula(formulaFromFile(decodeXmlAttr(f)), dr, dc))) + y);
    return { ...b, xml };
  }).filter((b): b is RawBlock => !!b);
  sheet.dirty = true;
}
