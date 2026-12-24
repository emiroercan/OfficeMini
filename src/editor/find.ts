// Find & replace: matches are computed per text block (so a word split across
// runs still matches) and highlighted with inline decorations. Supports plain
// text, whole word, regular expressions, a selection scope, Turkish-friendly
// case folding and case-preserving replacement.
import { Plugin, PluginKey, EditorState, Transaction, TextSelection } from "prosemirror-state";
import { Decoration, DecorationSet, EditorView } from "prosemirror-view";
import { Node as PMNode, Slice, Fragment } from "prosemirror-model";

export interface FindOptions { caseSensitive: boolean; wholeWord: boolean; regex: boolean; preserveCase: boolean; }
export interface Match { from: number; to: number; text: string; groups: string[]; groupRanges?: ({ from: number; to: number } | null)[]; }
export interface FindState {
  query: string;
  opts: FindOptions;
  scope: { from: number; to: number } | null;
  matches: Match[];
  current: number; // index into matches, -1 none
  active: boolean;
  decos: DecorationSet;
  error: string | null;
}

export const findKey = new PluginKey<FindState>("find");
export const DEFAULT_FIND_OPTIONS: FindOptions = { caseSensitive: false, wholeWord: false, regex: false, preserveCase: false };

function escapeRe(s: string) { return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }

/** Length-preserving case fold: lower-cases single characters and unifies the Turkish i variants. */
export function foldChar(ch: string): string {
  const c = ch.codePointAt(0)!;
  if (c === 0x130 || c === 0x131 || c === 0x49) return "i"; // İ ı I -> i
  if (c < 128) return c >= 65 && c <= 90 ? String.fromCharCode(c + 32) : ch;
  const l = ch.toLowerCase();
  return l.length === ch.length ? l : ch;
}
export function foldString(s: string): string {
  let out = "";
  for (const ch of s) out += foldChar(ch);
  return out;
}

/**
 * Text as it is compared; positions stay the same. A search for "ankara'da" typed with a straight
 * quote has to find the curly one the editor puts in, and a space finds a non-breaking one.
 */
function foldText(s: string, opts: FindOptions): string {
  // With the i flag JavaScript pairs i with I, but neither with İ or ı.
  if (opts.regex) return opts.caseSensitive ? s : s.replace(/[\u0130\u0131]/g, "i");
  s = s.replace(/[\u2018\u2019\u201b\u02bc]/g, "'").replace(/[\u201c\u201d\u201f]/g, '"').replace(/[\u00a0\u202f]/g, " ");
  return opts.caseSensitive ? s : foldString(s);
}

/** Build the search regex. Throws on an invalid regular expression. */
export function buildRegex(query: string, opts: FindOptions, multiline = false): RegExp {
  let src = opts.regex ? foldText(query, opts) : escapeRe(foldText(query, opts));
  if (opts.wholeWord) src = "(?<![\\p{L}\\p{N}_])(?:" + src + ")(?![\\p{L}\\p{N}_])";
  const flags = "gud" + (opts.regex && !opts.caseSensitive ? "i" : "") + (multiline ? "m" : "");
  return new RegExp(src, flags);
}

interface Hit { s: number; e: number; groups: ([number, number] | null)[]; }
/** Every non-empty match in `text`, as offsets. */
function hits(re: RegExp, text: string): Hit[] {
  const out: Hit[] = [];
  let m: RegExpExecArray | null;
  re.lastIndex = 0;
  while ((m = re.exec(text))) {
    // Step over a whole character: from the middle of an emoji the same empty match comes back for ever.
    if (!m[0].length) { re.lastIndex += (text.codePointAt(re.lastIndex) ?? 0) > 0xffff ? 2 : 1; continue; }
    out.push({ s: m.index, e: m.index + m[0].length, groups: ((m as any).indices as ([number, number] | undefined)[]).slice(1).map((g) => g || null) });
  }
  return out;
}

export function findMatches(doc: PMNode, query: string, opts: FindOptions, scope: { from: number; to: number } | null): { matches: Match[]; error: string | null } {
  const out: Match[] = [];
  if (!query) return { matches: out, error: null };
  let re: RegExp;
  try { re = buildRegex(query, opts); } catch (e) { return { matches: out, error: (e as Error).message.replace(/^Invalid regular expression: /, "") }; }
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    if (scope && (pos + node.nodeSize <= scope.from || pos >= scope.to)) return true;
    let text = "";
    const map: number[] = [];
    node.forEach((child, offset) => {
      const base = pos + 1 + offset;
      if (child.isText) {
        const t = child.text || "";
        for (let i = 0; i < t.length; i++) map.push(base + i);
        text += t;
      } else if (child.type.name === "tab") { map.push(base); text += "\t"; }
      else if (child.type.name === "hard_break") { map.push(base); text += "\n"; }
      else if (isMarker(child)) return;   // a bookmark or comment mark in the middle of a word is not seen
      else { map.push(base); text += "￼"; }
    });
    const range = (s: number, e: number) => (e > s ? { from: map[s], to: map[e - 1] + 1 } : null);
    if (text) for (const h of hits(re, foldText(text, opts))) {
      const { from, to } = range(h.s, h.e)!;
      if (scope && (from < scope.from || to > scope.to)) continue;
      out.push({ from, to, text: text.slice(h.s, h.e), groups: h.groups.map((g) => (g ? text.slice(g[0], g[1]) : "")), groupRanges: h.groups.map((g) => g && range(g[0], g[1])) });
    }
    return true;   // text boxes sit inside paragraphs
  });
  out.sort((a, b) => a.from - b.from);
  // A match around a text box hides the ones in it: they cannot both be replaced.
  let end = 0;
  return { matches: out.filter((m) => m.from >= end && (end = m.to) > 0), error: null };
}

const isMarker = (n: PMNode) => n.type.name === "opaque_inline" && n.attrs.kind === "marker";

/** Letter case of the replaced text, to be given to the new one. */
function caseOf(original: string, replacement: string, opts: FindOptions): "upper" | "first" | null {
  if (!opts.preserveCase || opts.caseSensitive || !replacement) return null;
  const letters = original.replace(/[^\p{L}]/gu, "");
  if (letters.length > 1 && letters === letters.toUpperCase()) return "upper";
  return letters && letters[0] === letters[0].toUpperCase() && letters.slice(1) === letters.slice(1).toLowerCase() ? "first" : null;
}
/** İ or I for i? Turkish when either text has letters only Turkish uses. */
function toUpper(s: string, original: string, replacement: string): string {
  return /[İıĞğŞş]/.test(original + replacement) ? s.toLocaleUpperCase("tr") : s.toUpperCase();
}

/** The parts of a replacement: text, or the number of a group (0 = the whole match). */
function parts(replacement: string, groups: number, opts: FindOptions): (string | number)[] {
  if (!opts.regex) return [replacement];
  const out: (string | number)[] = [];
  // "$5" without a fifth group is five dollars.
  for (const p of replacement.split(/(\$(?:\d|&|\$))/)) out.push(p === "$$" ? "$" : p === "$&" ? 0 : /^\$[1-9]$/.test(p) && +p[1] <= groups ? +p[1] : p);
  return out;
}

/** Expand $1..$9 / $& in regex mode and adapt letter case when requested. */
export function expandReplacement(m: Match, replacement: string, opts: FindOptions, original: string): string {
  const r = parts(replacement, m.groups.length, opts).map((p) => (typeof p === "string" ? p : p ? m.groups[p - 1] : original)).join("");
  const c = caseOf(original, r, opts);
  return !c ? r : c === "upper" ? toUpper(r, original, r) : toUpper(r.charAt(0), original, r) + r.slice(1);
}

/** What replaces a match in the document: text that looks like the text it replaces. */
function replacementFor(doc: PMNode, m: Match, replacement: string, opts: FindOptions): Fragment {
  const out: PMNode[] = [], kept = new Set<PMNode>();
  const marks = doc.nodeAt(m.from)!.marks;
  const inside = (from: number, to: number) => doc.slice(from, to).content.content as PMNode[];
  for (const p of parts(replacement, m.groups.length, opts)) {
    if (typeof p === "string") { if (p) out.push(doc.type.schema.text(p, marks)); continue; }
    // A group keeps its own formatting, tabs and pictures.
    const g = p ? m.groupRanges?.[p - 1] : m;
    if (g) for (const n of inside(g.from, g.to)) { out.push(n); kept.add(n); }
  }
  const text = out.map((n) => n.text || "").join(""), c = caseOf(m.text, text, opts);
  let first = true;
  const cased = out.map((n) => {
    if (!c || !n.isText) return n;
    const t = c === "upper" ? toUpper(n.text!, m.text, text) : first ? toUpper(n.text!.charAt(0), m.text, text) + n.text!.slice(1) : n.text!;
    first = false;
    return t === n.text ? n : doc.type.schema.text(t, n.marks);
  });
  // Bookmarks, pictures and the like that stood between the replaced letters are not text to replace.
  for (const n of inside(m.from, m.to)) if (!n.isText && !["tab", "hard_break"].includes(n.type.name) && !kept.has(n) && !out.some((k) => k.eq(n))) cased.push(n);
  return Fragment.fromArray(cased);
}

function decorate(doc: PMNode, matches: Match[], current: number): DecorationSet {
  if (!matches.length) return DecorationSet.empty;
  return DecorationSet.create(doc, matches.map((m, i) => Decoration.inline(m.from, m.to, { class: i === current ? "om-find cur" : "om-find" })));
}

export function findPlugin(): Plugin<FindState> {
  return new Plugin<FindState>({
    key: findKey,
    state: {
      init: () => ({ query: "", opts: { ...DEFAULT_FIND_OPTIONS }, scope: null, matches: [], current: -1, active: false, decos: DecorationSet.empty, error: null }),
      apply(tr, prev) {
        const meta = tr.getMeta(findKey) as Partial<FindState> | undefined;
        let next: FindState = meta ? { ...prev, ...meta } : prev;
        if (tr.docChanged && next.scope) next = { ...next, scope: { from: tr.mapping.map(next.scope.from, -1), to: tr.mapping.map(next.scope.to, 1) } };
        if (!next.active) {
          if (prev.active || prev.matches.length) return { ...next, matches: [], current: -1, decos: DecorationSet.empty, error: null };
          return next;
        }
        const recompute = !!meta && ("query" in meta || "opts" in meta || "active" in meta || "scope" in meta) || tr.docChanged;
        if (recompute) {
          const { matches, error } = findMatches(tr.doc, next.query, next.opts, next.scope);
          let current: number;
          if (meta && "current" in meta && meta.current !== undefined) current = meta.current;
          else if (!matches.length) current = -1;
          else if (tr.docChanged && !meta) current = Math.min(Math.max(0, prev.current), matches.length - 1);
          else {
            const selFrom = tr.selection.from;
            let best = matches.findIndex((m) => m.from >= selFrom);
            if (best < 0) best = 0;
            current = best;
          }
          return { ...next, matches, current, error, decos: decorate(tr.doc, matches, current) };
        }
        if (meta && "current" in meta) return { ...next, decos: decorate(tr.doc, next.matches, next.current) };
        return next;
      },
    },
    props: {
      decorations(state) { return findKey.getState(state)?.decos || null; },
    },
  });
}

export function getFind(state: EditorState): FindState { return findKey.getState(state)!; }

export function setFindQuery(view: EditorView, patch: Partial<FindState>) {
  view.dispatch(view.state.tr.setMeta(findKey, { active: true, ...patch }).setMeta("addToHistory", false));
}

export function closeFind(view: EditorView) {
  const st = getFind(view.state);
  if (!st.active) return false;
  view.dispatch(view.state.tr.setMeta(findKey, { active: false, scope: null }).setMeta("addToHistory", false));
  return true;
}

/** Move to the next/previous match (wrapping), select it and scroll it into view. Returns whether it wrapped. */
export function findStep(view: EditorView, dir: 1 | -1): { ok: boolean; wrapped: boolean } {
  const st = getFind(view.state);
  if (!st.matches.length) return { ok: false, wrapped: false };
  let idx: number;
  let wrapped = false;
  const sel = view.state.selection;
  const cur = st.current >= 0 ? st.matches[st.current] : null;
  const selOnCurrent = !!cur && sel.from === cur.from && sel.to === cur.to;
  if (selOnCurrent) {
    idx = st.current + dir;
    if (idx >= st.matches.length) { idx = 0; wrapped = true; }
    if (idx < 0) { idx = st.matches.length - 1; wrapped = true; }
  } else {
    const p = dir > 0 ? sel.to : sel.from;
    idx = dir > 0 ? st.matches.findIndex((m) => m.from >= p) : st.matches.map((m) => m.to <= p).lastIndexOf(true);
    if (idx < 0) { idx = dir > 0 ? 0 : st.matches.length - 1; wrapped = true; }
  }
  goTo(view, idx);
  return { ok: true, wrapped };
}

function goTo(view: EditorView, idx: number) {
  const m = getFind(view.state).matches[idx];
  view.dispatch(view.state.tr.setMeta(findKey, { current: idx }).setMeta("addToHistory", false).setSelection(TextSelection.create(view.state.doc, m.from, m.to)).scrollIntoView());
  // The editor only scrolls to its selection while it has the focus; here the find box has it.
  const el = view.hasFocus() ? null : view.dom.querySelector(".om-find.cur");
  if (!el || !el.scrollIntoView) return;
  const r = el.getBoundingClientRect(), box = (view.dom.closest("#workspace") || document.documentElement).getBoundingClientRect();
  if (r.top < box.top + 20 || r.bottom > Math.min(box.bottom, window.innerHeight) - 20 || r.left < box.left || r.right > box.right) el.scrollIntoView({ block: "center", inline: "nearest" });
}

/** Replace the current match (or jump to the next one if none is selected) and advance. */
export function replaceCurrent(view: EditorView, replacement: string): boolean {
  const st = getFind(view.state);
  if (!st.matches.length) return false;
  const sel = view.state.selection;
  const cur = st.current >= 0 ? st.matches[st.current] : null;
  if (!cur || sel.from !== cur.from || sel.to !== cur.to) { findStep(view, 1); return true; }
  const content = replacementFor(view.state.doc, cur, replacement, st.opts);
  view.dispatch(view.state.tr.replace(cur.from, cur.to, new Slice(content, 0, 0)));
  const after = getFind(view.state);
  if (after.matches.length) goTo(view, Math.max(0, after.matches.findIndex((m) => m.from >= cur.from + content.size)));
  return true;
}

export function replaceAll(view: EditorView, replacement: string): number {
  const st = getFind(view.state);
  if (!st.matches.length) return 0;
  const tr: Transaction = view.state.tr;
  for (let i = st.matches.length - 1; i >= 0; i--) {
    const m = st.matches[i];
    tr.replace(m.from, m.to, new Slice(replacementFor(view.state.doc, m, replacement, st.opts), 0, 0));
  }
  view.dispatch(tr);
  return st.matches.length;
}

// ---------------------------------------------------------------------------
// Plain-text search used by the Markdown source editor (textarea).

type Range = { from: number; to: number };
const textareaHits = (ta: HTMLTextAreaElement, query: string, opts: FindOptions, scope: Range | null) =>
  hits(buildRegex(query, opts, true), foldText(ta.value, opts)).filter((h) => !scope || h.s >= scope.from && h.e <= scope.to);

export function textareaFind(ta: HTMLTextAreaElement, query: string, opts: FindOptions, dir: 1 | -1, scope: Range | null = null): { count: number; index: number; wrapped: boolean; error: string | null } {
  if (!query) return { count: 0, index: -1, wrapped: false, error: null };
  let all: Hit[];
  try { all = textareaHits(ta, query, opts, scope); } catch (e) { return { count: 0, index: -1, wrapped: false, error: (e as Error).message }; }
  if (!all.length) return { count: 0, index: -1, wrapped: false, error: null };
  const selS = ta.selectionStart, selE = ta.selectionEnd;
  const onCurrent = all.findIndex((x) => x.s === selS && x.e === selE);
  let idx: number, wrapped = false;
  if (onCurrent >= 0) { idx = onCurrent + dir; if (idx >= all.length) { idx = 0; wrapped = true; } if (idx < 0) { idx = all.length - 1; wrapped = true; } }
  else { idx = dir > 0 ? all.findIndex((x) => x.s >= selE) : all.map((x) => x.e <= selS).lastIndexOf(true); if (idx < 0) { idx = dir > 0 ? 0 : all.length - 1; wrapped = true; } }
  const t = all[idx];
  ta.focus();
  ta.setSelectionRange(t.s, t.e);
  // scroll the selection into view
  const before = ta.value.slice(0, t.s);
  const line = before.split("\n").length - 1;
  const lh = parseFloat(getComputedStyle(ta).lineHeight) || 20;
  ta.scrollTop = Math.max(0, line * lh - ta.clientHeight / 2);
  return { count: all.length, index: idx, wrapped, error: null };
}

/** Put text in place of a range the way typing does, so that Ctrl+Z takes it back. */
export function textareaInsert(ta: HTMLTextAreaElement, from: number, to: number, text: string) {
  ta.focus();
  ta.setSelectionRange(from, to);
  if (from === to && !text) return;
  if (!(document.execCommand && document.execCommand(text ? "insertText" : "delete", false, text))) {
    ta.setRangeText(text, from, to, "end");
    ta.dispatchEvent(new Event("input", { bubbles: true }));
  }
}

export function textareaReplace(ta: HTMLTextAreaElement, query: string, replacement: string, opts: FindOptions, all: boolean, scope: Range | null = null): number {
  if (!query) return 0;
  let found: Hit[];
  try { found = textareaHits(ta, query, opts, scope); } catch { return 0; }
  // Without "all": the match that is selected. A word selected by hand inside a longer one is not a whole word.
  if (!all) found = found.filter((h) => h.s === ta.selectionStart && h.e === ta.selectionEnd);
  if (!found.length) return 0;
  const text = ta.value, start = found[0].s;
  let out = "", last = start;
  for (const h of found) {
    const orig = text.slice(h.s, h.e);
    out += text.slice(last, h.s) + expandReplacement({ from: 0, to: 0, text: orig, groups: h.groups.map((g) => (g ? text.slice(g[0], g[1]) : "")) }, replacement, opts, orig);
    last = h.e;
  }
  textareaInsert(ta, start, last, out);
  return found.length;
}
