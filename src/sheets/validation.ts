// Data validation: which values a cell takes, and the drop-down lists. The rules stay in the XML they
// came in (a <dataValidations> block, and one in the extension list for lists on other sheets); they
// are read from there when asked for, and a change rewrites the block.
import { Workbook, Sheet, Range, RawBlock, Value, Cell, parseRef, inRange, isError, key } from "./model";
import { Engine } from "./formula/engine";
import { shiftFormula, formulaFromFile, formulaToFile } from "./formula/tokens";
import { decodeXmlAttr } from "../docx/zip";
import { escapeXml, escapeXmlText } from "../docx/xml";
import { formatValue, foldText, formatCodeFor } from "./numfmt";
import { sqrefOf, takeOut, baseOf } from "./sqref";

export type RuleType = "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom" | "any";
export type RuleOp = "between" | "notBetween" | "equal" | "notEqual" | "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual";
export interface Rule {
  type: RuleType; op: RuleOp; f1: string; f2: string; ranges: Range[];
  arrow: boolean;                                    // a list shows its button
  strict: "stop" | "warning" | "information" | null; // what happens to other values; null: they are taken
  title: string; text: string;                       // of the message about a wrong value
  promptTitle: string; prompt: string;               // shown while the cell is selected
}

const at = (attrs: string, name: string) => { const m = new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(attrs); return m ? decodeXmlAttr(m[1]).replace(/_x000[aAdD]_/g, "\n") : ""; };
const inner = (xml: string, tag: string) => { const m = new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${tag}>`).exec(xml); return m ? decodeXmlAttr(m[1].replace(/<[^>]*>/g, "")).trim() : ""; };
const RULE = /<(?:\w+:)?dataValidation\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?dataValidation>)/g;
export const rangesOf = (sqref: string): Range[] => sqref.trim().split(/\s+/).map((p) => parseRef(p)).filter((r): r is NonNullable<typeof r> => !!r).map(({ r1, c1, r2, c2 }) => ({ r1, c1, r2, c2 }));

const cache = new WeakMap<RawBlock[], Rule[]>();
export function rulesOf(sheet: Sheet): Rule[] {
  let rules = cache.get(sheet.rawBlocks);
  if (rules) return rules;
  rules = [];
  for (const b of sheet.rawBlocks) {
    if (b.name !== "dataValidations" && !(b.name === "extLst" && b.xml.includes("dataValidation"))) continue;
    for (const [, attrs, body = ""] of b.xml.matchAll(RULE)) {
      const type = (at(attrs, "type") || "any") as RuleType, on = (n: string) => /^(1|true)$/.test(at(attrs, n));
      const ranges = rangesOf(at(attrs, "sqref") || inner(body, "sqref"));
      if (!ranges.length) continue;
      rules.push({
        type: (type as string) === "none" ? "any" : type, op: (at(attrs, "operator") || "between") as RuleOp, f1: formulaFromFile(inner(body, "formula1")), f2: formulaFromFile(inner(body, "formula2")), ranges,
        arrow: type === "list" && !on("showDropDown"),   // the attribute says the opposite of its name
        strict: on("showErrorMessage") ? ((at(attrs, "errorStyle") || "stop") as Rule["strict"]) : null,
        title: at(attrs, "errorTitle"), text: at(attrs, "error"), promptTitle: on("showInputMessage") ? at(attrs, "promptTitle") : "", prompt: on("showInputMessage") ? at(attrs, "prompt") : "",
      });
    }
  }
  cache.set(sheet.rawBlocks, rules);
  return rules;
}
export function ruleAt(sheet: Sheet, r: number, c: number): Rule | null {
  for (const rule of rulesOf(sheet)) for (const rg of rule.ranges) if (inRange(rg, r, c)) return rule;
  return null;
}
export function hasList(sheet: Sheet, r: number, c: number): boolean { const rule = ruleAt(sheet, r, c); return !!rule && rule.arrow; }

/** A formula of the rule as it reads in the cell (r, c): it is written for the first cell of the rule. */
const here = (rule: Rule, f: string, r: number, c: number) => { const b = baseOf(rule.ranges); return shiftFormula(f, r - b.r, c - b.c); };

export interface ListItem { text: string; v: Value; }
/** The choices of a list. `typed` ones are to be read as if somebody typed them ("5" is a number). */
export function listItems(wb: Workbook, engine: Engine, sheet: Sheet, rule: Rule, r: number, c: number): { items: ListItem[]; typed: boolean } {
  const quoted = /^"((?:[^"]|"")*)"$/.exec(rule.f1);
  if (quoted) return { typed: true, items: quoted[1].replace(/""/g, '"').split(",").map((s) => s.trim()).filter(Boolean).map((text) => ({ text, v: text })) };
  const items: ListItem[] = [], seen = new Set<string>();
  for (const { v, s } of engine.evaluateList(here(rule, rule.f1, r, c), sheet, r, c)) {
    if (v === null || v === "" || isError(v)) continue;
    const text = typeof v === "string" ? v : formatValue(v, formatCodeFor((wb.styles.xfs[s] || wb.styles.xfs[0]).numFmtId, wb.styles.numFmts), wb.date1904).text;
    if (seen.has(text)) continue;
    seen.add(text); items.push({ text, v });
    if (items.length >= 5000) break;
  }
  return { items, typed: false };
}

/** Does the cell take this value? A rule that cannot be worked out lets everything through. */
export function accepts(wb: Workbook, engine: Engine, sheet: Sheet, rule: Rule, r: number, c: number, cell: Cell | null): boolean {
  const v = cell?.v ?? null;
  if (!cell || (v === null && cell.f === undefined) || rule.type === "any" || cell.f !== undefined) return true;
  const calc = (f: string) => engine.evaluateFormula(here(rule, f, r, c), sheet, r, c);
  if (rule.type === "list") { const { items } = listItems(wb, engine, sheet, rule, r, c); return !items.length || items.some((i) => sameItem(i, v)); }
  if (rule.type === "custom") {
    // The formula asks about the cell, so the new value has to be in it.
    const k = key(r, c), old = sheet.cells.get(k); sheet.cells.set(k, cell);
    try { const res = calc(rule.f1); return !(res === false || res === 0); } finally { if (old) sheet.cells.set(k, old); else sheet.cells.delete(k); }
  }
  const n = rule.type === "textLength" ? (typeof v === "string" ? v : String(v)).length : v;
  if (typeof n !== "number" || (rule.type === "whole" && !Number.isInteger(n))) return false;
  const a = calc(rule.f1), b = rule.op === "between" || rule.op === "notBetween" ? calc(rule.f2) : 0;
  if (typeof a !== "number" || typeof b !== "number") return true;
  switch (rule.op) {
    case "between": return n >= Math.min(a, b) && n <= Math.max(a, b);
    case "notBetween": return n < Math.min(a, b) || n > Math.max(a, b);
    case "equal": return n === a; case "notEqual": return n !== a;
    case "greaterThan": return n > a; case "lessThan": return n < a;
    case "greaterThanOrEqual": return n >= a; case "lessThanOrEqual": return n <= a;
  }
  return true;
}
export function sameItem(i: ListItem, v: Value): boolean { return i.v === v || (typeof v === "string" ? foldText(v.trim()) === foldText(i.text) : typeof v === "number" && typeof i.v === "string" && i.v.trim() !== "" && Number(i.v.replace(",", ".")) === v); }

const OPS: Record<RuleOp, string> = { between: "between", notBetween: "not between", equal: "equal to", notEqual: "not equal to", greaterThan: "greater than", lessThan: "less than", greaterThanOrEqual: "at least", lessThanOrEqual: "at most" };
/** What the rule asks for, in words. */
export function describeRule(rule: Rule, items?: ListItem[]): string {
  const what = { whole: "a whole number", decimal: "a number", date: "a date", time: "a time", textLength: "text with a length" } as Record<string, string>;
  if (rule.type === "list") return "one of the values in its list" + (items && items.length && items.length <= 8 ? ": " + items.map((i) => i.text).join(", ") : "");
  if (rule.type === "custom") return `a value for which =${rule.f1} is true`;
  if (rule.type === "any") return "any value";
  return `${what[rule.type]} ${OPS[rule.op]} ${rule.f1}${rule.op === "between" || rule.op === "notBetween" ? " and " + rule.f2 : ""}`;
}

/** Give `ranges` this rule, or none. Other rules keep the cells outside them. Call inside an undo entry of the sheet. */
export function setRule(sheet: Sheet, ranges: Range[], rule: Omit<Rule, "ranges"> | null) {
  const cut = (attrs: string, body: string | undefined, all: string, tag: string) => {
    const old = at(attrs, "sqref") || inner(body || "", "sqref"), left = takeOut(rangesOf(old), ranges), now = sqrefOf(left);
    if (!left.length) return "";
    if (now === sqrefOf(rangesOf(old))) return all;
    // The formulas are written for the first cell: they move along when another one becomes the first.
    const a = baseOf(rangesOf(old)), b = baseOf(left), dr = b.r - a.r, dc = b.c - a.c;
    let out = tag.includes(":") ? all.replace(/(<\w+:sqref>)[^<]*/, (_m, p) => p + now) : all.replace(/(\ssqref=")[^"]*/, (_m, p) => p + now);
    if (dr || dc) out = out.replace(/(<(?:\w+:)?(?:f|formula1|formula2)>)([^<]+)(<)/g, (_m, p, f, q) => p + escapeXmlText(formulaToFile(shiftFormula(formulaFromFile(decodeXmlAttr(f)), dr, dc))) + q);
    return out;
  };
  const blocks: RawBlock[] = [];
  let xml = "";
  for (const b of sheet.rawBlocks) {
    if (b.name !== "dataValidations" && !(b.name === "extLst" && b.xml.includes("dataValidation"))) { blocks.push(b); continue; }
    let out = b.xml.replace(RULE, (all, attrs, body) => cut(attrs, body, all, /^<([\w:]+)/.exec(all)![1]));
    if (b.name === "dataValidations") { xml = (out.match(RULE) || []).join(""); continue; }
    out = out.replace(/<(\w+:)?ext\b[^>]*>\s*<(\w+:dataValidations)\b[^>]*>\s*<\/\2>\s*<\/(\w+:)?ext>/g, "").replace(/(<\w+:dataValidations\b[^>]*\scount=")\d+("[^>]*>)([\s\S]*?<\/\w+:dataValidations>)/g, (_m, p, q, rest) => p + (rest.match(RULE) || []).length + q + rest);
    if (/<(\w+:)?ext\b/.test(out)) blocks.push({ ...b, xml: out });
  }
  if (rule) {
    const a = (n: string, v: string | boolean) => (v ? ` ${n}="${v === true ? 1 : escapeXml(v).replace(/\n/g, "_x000a_")}"` : ""), f = (n: string, v: string) => (v ? `<${n}>${escapeXmlText(formulaToFile(v))}</${n}>` : "");
    xml += `<dataValidation${rule.type === "any" ? "" : ` type="${rule.type}"`}${rule.strict && rule.strict !== "stop" ? ` errorStyle="${rule.strict}"` : ""}${rule.type !== "list" && rule.type !== "custom" && rule.op !== "between" ? ` operator="${rule.op}"` : ""} allowBlank="1"${a("showDropDown", rule.type === "list" && !rule.arrow)}${a("showInputMessage", !!(rule.prompt || rule.promptTitle))}${a("showErrorMessage", !!rule.strict)}`
      + `${a("errorTitle", rule.title)}${a("error", rule.text)}${a("promptTitle", rule.promptTitle)}${a("prompt", rule.prompt)} sqref="${sqrefOf(ranges)}">${f("formula1", rule.f1)}${f("formula2", rule.f2)}</dataValidation>`;
  }
  if (xml) blocks.push({ name: "dataValidations", xml: `<dataValidations count="${(xml.match(RULE) || []).length}">${xml}</dataValidations>` });
  sheet.rawBlocks = blocks;
  sheet.dirty = true;
}
