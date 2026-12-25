// Drop-down lists in cells, the message about a value a cell does not take, the rule dialog, and the
// small box beside a cell with the hint of its rule or its note.
import { el, showPopup, PopupHandle } from "../ui/widgets";
import { showDialog } from "../ui/dialog-core";
import { foldText, parseInput, locale } from "./numfmt";
import { Range, rangeRefShort } from "./model";
import { normalizeFormula } from "./formula/tokens";
import { ListItem, Rule, RuleOp, RuleType, describeRule } from "./validation";

/** The list under a cell. Arrow keys, typing to narrow it down, Enter. */
export function showChoices(o: { x: number; y: number; top: number; width: number; items: ListItem[]; current: (i: ListItem) => boolean; onPick(i: ListItem): void; onClose(): void }): PopupHandle {
  return showPopup({ x: o.x, y: o.y }, (popup, close) => {
    popup.classList.add("cell-list");
    popup.style.minWidth = Math.max(120, Math.min(o.width, 480)) + "px";
    const search = el("input", { type: "text", placeholder: "Search", spellcheck: "false" }), list = el("div", { class: "list", role: "listbox" });
    let shown: ListItem[] = [], on = -1;
    if (o.items.length <= 8) search.classList.add("quiet");   // it still takes the keys
    const mark = (i: number, scroll = true) => { on = Math.max(0, Math.min(shown.length - 1, i)); list.querySelectorAll(".item").forEach((e, n) => { e.classList.toggle("active", n === on); if (n === on && scroll) e.scrollIntoView({ block: "nearest" }); }); };
    const render = () => {
      const q = foldText(search.value); shown = o.items.filter((i) => !q || foldText(i.text).includes(q)).slice(0, 500);
      list.replaceChildren(...shown.map((i, n) => {
        const e = el("div", { class: "item" + (o.current(i) ? " current" : ""), role: "option", title: i.text }, i.text);
        e.addEventListener("mousemove", () => mark(n, false)); e.addEventListener("click", () => { close(); o.onPick(i); });
        return e;
      }));
      if (!shown.length) list.appendChild(el("div", { class: "none" }, o.items.length ? "No matches" : "The list is empty"));
      mark(q ? 0 : Math.max(0, shown.findIndex(o.current)));
    };
    search.addEventListener("input", render);
    search.addEventListener("keydown", (e) => {
      const step = { ArrowDown: 1, ArrowUp: -1, PageDown: 8, PageUp: -8 }[e.key];
      if (step) mark(on + step); else if (e.key === "Enter" || e.key === "Tab") { const i = shown[on]; close(); if (i) o.onPick(i); } else if (e.key === "ArrowLeft" || e.key === "ArrowRight" || e.key.length === 1 || e.key === "Backspace") { e.stopPropagation(); return; } else return;
      e.preventDefault(); e.stopPropagation();
    });
    popup.append(search, list); render();
    setTimeout(() => { search.focus({ preventScroll: true }); mark(on); const r = popup.getBoundingClientRect(); if (r.bottom > innerHeight - 4 || r.top < o.y - 4) popup.style.top = Math.max(4, o.top - r.height) + "px"; }, 0);
  }, { onClose: o.onClose });
}

/** A value the cell does not take. Resolves to what the user wants. */
export function refuse(rule: Rule, items: ListItem[]): Promise<"retry" | "keep" | "cancel"> {
  return new Promise((resolve) => {
    let answer: "retry" | "keep" | "cancel" = "cancel";
    const text = rule.text || `This cell takes ${describeRule(rule, items)}.`;
    showDialog(rule.title || "This value does not fit here", el("p", { style: { whiteSpace: "pre-wrap", margin: "0", maxWidth: "420px" } }, text), [
      { label: "Cancel" },
      ...(rule.strict === "warning" ? [{ label: "Keep it", action: () => { answer = "keep"; } }] : []),
      { label: "Try again", primary: true, action: () => { answer = "retry"; } },
    ], { onClose: () => resolve(answer) });
  });
}

const TYPES: [RuleType, string][] = [["list", "List of values"], ["whole", "Whole number"], ["decimal", "Number"], ["date", "Date"], ["textLength", "Length of the text"], ["custom", "Formula that is true"], ["any", "Any value (no rule)"]];
const OPS: [RuleOp, string][] = [["between", "between"], ["notBetween", "not between"], ["equal", "equal to"], ["notEqual", "not equal to"], ["greaterThan", "greater than"], ["lessThan", "less than"], ["greaterThanOrEqual", "at least"], ["lessThanOrEqual", "at most"]];

/** The rule for the selected cells. `current`: the one they have now. Calls back with null to take it away. */
export function ruleDialog(ranges: Range[], current: Rule | null, onApply: (rule: Omit<Rule, "ranges"> | null) => void, flash: (m: string) => void) {
  const quoted = /^"((?:[^"]|"")*)"$/.exec(current?.f1 || ""), select = (list: [string, string][], v: string) => { const s = el("select", null, ...list.map(([k, t]) => el("option", { value: k }, t))); s.value = v; return s; };
  const type = select(TYPES, current && current.type !== "any" ? (current.type === "time" ? "decimal" : current.type) : "list"), op = select(OPS, current?.op || "between");
  const values = el("textarea", { rows: "5", placeholder: "One value on each line, or a range such as =Products!A2:A50", spellcheck: "false" });
  values.value = !current || current.type !== "list" ? "" : quoted ? quoted[1].replace(/""/g, '"').split(",").map((s) => s.trim()).join("\n") : "=" + current.f1;
  const num = (v: string) => el("input", { type: "text", value: v }), f1 = num(current && current.type !== "list" ? current.f1 : ""), f2 = num(current && current.type !== "list" ? current.f2 : ""), and = el("span", { style: { color: "var(--ui-muted)" } }, "and");
  const strict = select([["stop", "Refuse it"], ["warning", "Warn, and let me decide"], ["", "Accept it"]], current ? (current.strict === "information" ? "" : current.strict || "") : "stop"), msg = el("input", { type: "text", value: current?.text || "", placeholder: "Message (optional)" });
  const row = (label: string, ...x: HTMLElement[]) => el("div", { class: "rule-row" }, el("label", null, label), el("div", { class: "rule-field" }, ...x));
  const rows = { values: row("Values", values), cond: row("Must be", op, f1, and, f2), strict: row("Any other value", strict), msg: row("", msg) };
  const sync = () => {
    const t = type.value; rows.values.hidden = t !== "list"; rows.cond.hidden = t === "list" || t === "any"; op.hidden = t === "custom"; rows.strict.hidden = t === "any"; rows.msg.hidden = t === "any" || !strict.value;
    and.hidden = f2.hidden = t === "custom" || !/etween/.test(op.value); f1.placeholder = t === "custom" ? "=COUNTIF(A:A;A2)=1" : t === "date" ? "01.01.2026" : "0"; f2.placeholder = t === "date" ? "31.12.2026" : "100";
  };
  for (const s of [type, op, strict]) s.addEventListener("change", sync); sync();
  showDialog("Values allowed in " + ranges.map(rangeRefShort).join(", ").slice(0, 60), el("div", { class: "rule-dialog" }, row("Allow", type), rows.values, rows.cond, rows.strict, rows.msg), [
    { label: "Cancel" },
    ...(current ? [{ label: "Remove", action: () => onApply(null) }] : []),
    { label: "Apply", primary: true, action: () => {
      const t = type.value as RuleType; if (t === "any") { onApply(null); return; }
      let a = f1.value.trim(), b = f2.value.trim();
      if (t === "list") {
        const text = values.value.trim(); if (!text) { flash("Enter the values of the list"); return false; }
        if (text.startsWith("=")) a = normalizeFormula(text.slice(1));
        else {
          const list = text.split("\n").map((s) => s.trim()).filter(Boolean);
          if (list.some((s) => s.includes(","))) { flash("A value in this list cannot have a comma: put the values in cells and give their range"); return false; }
          a = `"${list.join(",").replace(/"/g, '""')}"`; if (a.length > 257) { flash("A list may have 255 characters in all: put the values in cells and give their range"); return false; }
        }
        b = "";
      } else {
        const read = (s: string) => (s.startsWith("=") ? normalizeFormula(s.slice(1)) : readNumber(s)), two = t !== "custom" && /etween/.test(op.value);
        a = t === "custom" ? normalizeFormula(a.replace(/^=/, "")) : read(a); b = two ? read(b) : "";
        if (!a || (two && !b)) { flash(t === "custom" ? "Enter a formula" : t === "date" ? "Enter a date" : "Enter a number"); return false; }
      }
      onApply({ type: t, op: t === "list" || t === "custom" ? "between" : (op.value as RuleOp), f1: a, f2: b, arrow: t === "list", strict: (strict.value || null) as Rule["strict"], title: current?.title || "", text: strict.value ? msg.value.trim() : "", promptTitle: current?.promptTitle || "", prompt: current?.prompt || "" });
    } },
  ], { width: "480px" });
}
const readNumber = (s: string): string => { const v = parseInput(s, locale()).value; return typeof v === "number" ? String(v) : ""; };

// ---- the box beside a cell ---------------------------------------------------------------

let tip: HTMLElement | null = null;
/** `box`: the cell in window coordinates. Null takes the box away. */
export function cellTip(box: { x: number; y: number; w: number; h: number } | null, title = "", text = "") {
  tip?.remove(); tip = null;
  if (!box || (!title && !text)) return;
  tip = el("div", { class: "cell-tip" }, title ? el("b", null, title) : null, text ? el("div", null, text) : null);
  document.body.appendChild(tip);
  const r = tip.getBoundingClientRect(); let x = box.x + box.w + 8, y = box.y;
  if (x + r.width > innerWidth - 4) x = box.x - r.width - 8; if (x < 4) { x = Math.max(4, Math.min(box.x, innerWidth - r.width - 4)); y = box.y + box.h + 6; }
  tip.style.left = x + "px"; tip.style.top = Math.max(4, Math.min(y, innerHeight - r.height - 4)) + "px";
}
