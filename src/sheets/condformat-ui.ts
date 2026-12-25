// The dialog for conditional formats: the rules of the sheet, and a form to add one.
import { el } from "../ui/widgets";
import { showDialog } from "../ui/dialog-core";
import { parseInput, locale } from "./numfmt";
import { Range, Sheet, Workbook, rangeRefShort } from "./model";
import { normalizeFormula } from "./formula/tokens";
import { CondRule, NewRule, condRules } from "./condformat";
import { resolveColor } from "./colors";

interface Kind { id: string; label: string; args: 0 | 1 | 2; what?: "value" | "text" | "count" | "formula"; scale?: boolean; make(a: string, b: string, first: string): NewRule; }
const cell = (id: string, label: string, args: 1 | 2 = 1): Kind => ({ id, label, args, what: "value", make: (a, b) => ({ type: "cellIs", op: id, f: args === 2 ? [a, b] : [a] }) });
const q = (s: string) => `"${s.replace(/"/g, '""')}"`;
const KINDS: Kind[] = [
  cell("greaterThan", "is greater than"), cell("lessThan", "is less than"), cell("between", "is between", 2), cell("equal", "is equal to"), cell("notEqual", "is not equal to"), cell("greaterThanOrEqual", "is at least"), cell("lessThanOrEqual", "is at most"),
  { id: "containsText", label: "has the text", args: 1, what: "text", make: (a, _b, x) => ({ type: "containsText", op: "containsText", text: a, f: [`NOT(ISERROR(SEARCH(${q(a)},${x})))`] }) },
  { id: "notContainsText", label: "does not have the text", args: 1, what: "text", make: (a, _b, x) => ({ type: "notContainsText", op: "notContains", text: a, f: [`ISERROR(SEARCH(${q(a)},${x}))`] }) },
  { id: "containsBlanks", label: "is empty", args: 0, make: (_a, _b, x) => ({ type: "containsBlanks", f: [`LEN(TRIM(${x}))=0`] }) },
  { id: "notContainsBlanks", label: "is not empty", args: 0, make: (_a, _b, x) => ({ type: "notContainsBlanks", f: [`LEN(TRIM(${x}))>0`] }) },
  { id: "duplicateValues", label: "is there more than once", args: 0, make: () => ({ type: "duplicateValues" }) },
  { id: "uniqueValues", label: "is there only once", args: 0, make: () => ({ type: "uniqueValues" }) },
  { id: "top", label: "is among the highest", args: 1, what: "count", make: (a) => ({ type: "top10", rank: +a }) },
  { id: "bottom", label: "is among the lowest", args: 1, what: "count", make: (a) => ({ type: "top10", rank: +a, bottom: true }) },
  { id: "above", label: "is above the average", args: 0, make: () => ({ type: "aboveAverage" }) },
  { id: "below", label: "is below the average", args: 0, make: () => ({ type: "aboveAverage", above: false }) },
  { id: "expression", label: "makes this formula true", args: 1, what: "formula", make: (a) => ({ type: "expression", f: [a] }) },
  { id: "scale", label: "colour scale, from low to high", args: 0, scale: true, make: () => ({ type: "colorScale" }) },
];
type Look = NonNullable<NewRule["dxf"]>;
const LOOKS: Look[] = [
  { fill: "FFC7CE", color: "9C0006" }, { fill: "FFEB9C", color: "9C5700" }, { fill: "C6EFCE", color: "006100" }, { fill: "CFE2F3", color: "1C4587" }, { fill: "E6D5F5", color: "5B2C83" }, { fill: "FF0000", color: "FFFFFF" }, { color: "C00000", bold: true }, { color: "808080", strike: true },
];
const SCALES: string[][] = [["F8696B", "FFEB84", "63BE7B"], ["63BE7B", "FFEB84", "F8696B"], ["FFFFFF", "63BE7B"], ["63BE7B", "FFFFFF"], ["FFFFFF", "F8696B"], ["FFFFFF", "5A8AC6"]];

const OPS: Record<string, string> = { ...Object.fromEntries(KINDS.filter((k) => k.what === "value").map((k) => [k.id, k.label])), notBetween: "is not between" };
/** A rule in words. */
export function describeCond(r: CondRule): string {
  const v = (s = "") => (/^".*"$/.test(s) ? s.slice(1, -1) : /^-?\d*\.?\d+$/.test(s) ? s.replace(".", locale().decimal) : "=" + s);
  switch (r.type) {
    case "cellIs": return `Value ${OPS[r.op] || r.op} ${r.f.map(v).join(" and ")}`;
    case "top10": return `Value is among the ${r.rank}${r.percent ? "%" : ""} ${r.bottom ? "lowest" : "highest"}`;
    case "aboveAverage": return `Value is ${r.above ? "above" : "below"} the average`;
    case "beginsWith": return `Value begins with ${r.text}`; case "endsWith": return `Value ends with ${r.text}`;
    case "containsErrors": return "Value is an error"; case "notContainsErrors": return "Value is not an error";
    case "colorScale": return "Colour scale"; case "dataBar": return "Bars"; case "iconSet": return "Icons";
    case "timePeriod": return "Date is within a period"; case "expression": return `=${r.f[0] || ""} is true`;
  }
  const k = KINDS.find((x) => x.id === r.type);
  return k ? `Value ${k.label}${r.text ? " " + r.text : ""}` : r.type;
}

export interface CondHost { wb: Workbook; sheet: Sheet; ranges: Range[]; first: string; add(n: NewRule): void; remove(r: CondRule): void; flash(m: string): void; }
export function condDialog(h: CondHost) {
  const kind = el("select", null, ...KINDS.map((k) => el("option", { value: k.id }, k.label))), a = el("input", { type: "text" }), b = el("input", { type: "text" }), and = el("span", { style: { color: "var(--ui-muted)" } }, "and");
  let look: Look = LOOKS[0], scale = SCALES[0];
  const css = (l: Look) => `${l.fill ? `background:#${l.fill};` : "background:#fff;"}${l.color ? `color:#${l.color};` : "color:#000;"}${l.bold ? "font-weight:700;" : ""}${l.italic ? "font-style:italic;" : ""}${l.strike ? "text-decoration:line-through;" : ""}`;
  const looks = el("div", { class: "cond-looks", role: "group", "aria-label": "Format" }), scales = el("div", { class: "cond-looks", role: "group", "aria-label": "Colours" });
  const pick = (box: HTMLElement, x: HTMLElement) => { box.querySelectorAll("button").forEach((e) => { e.classList.toggle("on", e === x); e.setAttribute("aria-pressed", String(e === x)); }); };
  for (const l of LOOKS) { const x = el("button", { type: "button", class: "cond-look", style: css(l) as any }, "Abc"); x.setAttribute("style", css(l)); x.addEventListener("click", () => { look = l; pick(looks, x); }); looks.appendChild(x); }
  // Colours of one's own.
  const own: Look = { fill: "FFF2CC", color: "000000" }, mine = el("button", { type: "button", class: "cond-look" }, "Abc"), fill = el("input", { type: "color", value: "#fff2cc", title: "Fill colour" }), text = el("input", { type: "color", value: "#000000", title: "Text colour" });
  const use = () => { own.fill = fill.value.slice(1).toUpperCase(); own.color = text.value.slice(1).toUpperCase(); mine.setAttribute("style", css(own)); look = own; pick(looks, mine); };
  use(); mine.addEventListener("click", use); fill.addEventListener("input", use); text.addEventListener("input", use);
  looks.append(mine, el("label", { class: "cond-own" }, fill, "Fill"), el("label", { class: "cond-own" }, text, "Text"));
  look = LOOKS[0]; pick(looks, looks.querySelector("button")!);
  for (const s of SCALES) { const x = el("button", { type: "button", class: "cond-look scale", "aria-label": "Colour scale" }); x.setAttribute("style", `background:linear-gradient(90deg,${s.map((c) => "#" + c).join(",")})`); x.addEventListener("click", () => { scale = s; pick(scales, x); }); scales.appendChild(x); }
  pick(scales, scales.querySelector("button")!);

  const row = (label: string, ...x: HTMLElement[]) => el("div", { class: "rule-row" }, el("label", null, label), el("div", { class: "rule-field" }, ...x));
  const list = el("div", { class: "cond-list" }), lookRow = row("Show it as", looks), scaleRow = row("Colours", scales), chosen = () => KINDS.find((k) => k.id === kind.value)!;
  const sync = () => {
    const k = chosen(); a.hidden = !k.args; and.hidden = b.hidden = k.args < 2; lookRow.hidden = !!k.scale; scaleRow.hidden = !k.scale;
    a.placeholder = k.what === "formula" ? `=${h.first}>100` : k.what === "count" ? "10" : k.what === "text" ? "Text" : "Value or =formula";
    if (k.what === "count" && !/^\d+$/.test(a.value)) a.value = "10";
  };
  kind.addEventListener("change", () => { a.value = b.value = ""; sync(); if (!a.hidden) a.focus(); }); sync();
  const render = () => {
    const rules = condRules(h.wb, h.sheet);
    list.replaceChildren(...rules.map((r) => {
      const chip = el("span", { class: "cond-look small" }, r.colors.length ? "" : "Abc"), d = r.dxf, hex = (c: Parameters<typeof resolveColor>[0]) => resolveColor(c, h.wb.themeColors);
      chip.setAttribute("style", r.colors.length ? `background:linear-gradient(90deg,${[...r.colors, ...(r.colors.length < 2 ? ["FFFFFF"] : [])].map((c) => "#" + (c || "FFFFFF")).join(",")})` : d ? css({ fill: d.fill ? hex(d.fill) : null, color: d.color ? hex(d.color) : null, bold: d.bold, italic: d.italic, strike: d.strike }) : "");
      const x = el("button", { type: "button", class: "cond-del", title: "Remove this rule", "aria-label": "Remove rule: " + describeCond(r) }, "✕");
      x.addEventListener("click", () => { h.remove(r); render(); });
      const where = r.ranges.map(rangeRefShort).join(", ");
      return el("div", { class: "cond-item" }, chip, el("span", { class: "cond-text", title: describeCond(r) }, describeCond(r)), el("span", { class: "cond-where", title: where }, where), x);
    }));
    if (!rules.length) list.appendChild(el("div", { class: "cond-none" }, "This sheet has no rules yet."));
  };
  render();
  const read = (s: string): string | null => {
    s = s.trim(); if (!s) return null;
    if (s.startsWith("=")) return normalizeFormula(s.slice(1));
    const v = parseInput(s, locale()).value;
    return typeof v === "number" ? String(v) : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : q(s);
  };
  const add = (): boolean => {
    const k = chosen(); let x = a.value.trim(), y = "";
    if (k.what === "value") { const m = read(x), n = k.args === 2 ? read(b.value) : ""; if (m === null || n === null) { h.flash("Enter a value"); return false; } x = m; y = n; }
    else if (k.what === "formula") { x = normalizeFormula(x.replace(/^=/, "")); if (!x) { h.flash("Enter a formula"); return false; } }
    else if (k.what === "count") { if (!(parseInt(x, 10) > 0)) { h.flash("Enter how many"); return false; } x = String(Math.min(1000, parseInt(x, 10))); }
    else if (k.what === "text" && !x) { h.flash("Enter the text"); return false; }
    const n = k.make(x, y, h.first);
    if (k.scale) n.scale = scale.map((color, i) => (i === 0 ? { type: "min", color } : i === scale.length - 1 ? { type: "max", color } : { type: "percentile", val: "50", color })); else n.dxf = { ...look };
    h.add(n); return true;
  };
  const where = h.ranges.map(rangeRefShort).join(", ");
  showDialog("Conditional formatting", el("div", { class: "rule-dialog" },
    el("div", { class: "cond-head" }, "Rules on this sheet, the first one counts first"), list,
    el("div", { class: "cond-head" }, `New rule for ${where.length > 50 ? where.slice(0, 50) + "…" : where}`), row("When a value", kind, a, and, b), lookRow, scaleRow), [
    { label: "Close" },
    { label: "Add rule", primary: true, action: () => { if (add()) render(); return false; } },
  ], { width: "560px" });
}
