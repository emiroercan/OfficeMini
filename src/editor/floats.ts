// Floating pictures, text boxes and drawings: where they stand on the page, how the text goes round
// them, and moving them with the mouse.
//
// They hang in the paragraph they are anchored to and are placed absolutely (`om-abs`) at the position
// the file gives. The text keeps clear of them by empty CSS floats, one pair for each stretch of the
// page, stacked from the top of the first paragraph concerned.
import { EditorView } from "prosemirror-view";
import { EditorState, NodeSelection, TextSelection, Transaction } from "prosemirror-state";
import { Node as PMNode } from "prosemirror-model";
import { schema } from "../schema";
import { fmt } from "../docx/units";
import type { PageGeom } from "./pagination";

/** Space to keep free from the start of the paragraph at `pos` on: a height, and how much of it on the left and right. */
export interface WrapSpace {
  pos: number; steps: { h: number; left: number; right: number }[];
  /** How far the text area reaches beyond the paragraph on either side. */
  outL: number; outR: number;
  /** An empty line has no width and would fit anywhere, also where nothing may stand: this gives it some. */
  push?: boolean;
}
interface Box { x: number; y: number; w: number; h: number; }
interface Area extends Box { full: boolean; }

/** As in pagination.ts, which imports this file. */
const PAGE_GAP = 18;
let zoom = 1;
export function setFloatZoom(z: number) { zoom = z; }

const attrNum = (el: HTMLElement, n: string) => { const v = parseFloat(el.getAttribute(n) || ""); return isNaN(v) ? null : v; };

/** The margins left and right of the text; also in the continuous view, which has no pages (`g` is null). */
function sides(para: HTMLElement, g: PageGeom | null): [number, number] {
  if (g) return [g.marL, g.marR];
  const s = para.closest<HTMLElement>(".ProseMirror")?.style;
  return [parseFloat(s?.paddingLeft || "") || 0, parseFloat(s?.paddingRight || "") || 0];
}

interface Place { box: Box; left: number; top: number; clip: string; }
/** Where `el` stands by its attributes. `origin`: the corner the coordinates count from; `pageTop`: that of its page. */
function place(el: HTMLElement, para: HTMLElement, origin: DOMRect, g: PageGeom | null, pageTop: number, body: boolean): Place {
  const pr = para.getBoundingClientRect(), er = el.getBoundingClientRect();
  // Absolute positions count from inside the border of the paragraph.
  const paraLeft = (pr.left - origin.left) / zoom + para.clientLeft, paraTop = (pr.top - origin.top) / zoom + para.clientTop;
  const w = el.offsetWidth || er.width / zoom, h = el.offsetHeight || er.height / zoom;
  const pageW = g ? g.pageW : origin.width / zoom, pageH = g ? g.pageH : Infinity;
  const [marL, marR] = sides(para, g), marT = g ? g.effMarT : 0, marB = g ? g.effMarB : 0;
  const cell = para.closest<HTMLElement>("td"), relH = el.getAttribute("data-relh") || "column", relV = el.getAttribute("data-relv") || "paragraph";
  let baseX = marL, areaW = pageW - marL - marR;
  if (cell && relH !== "page") { const cs = getComputedStyle(cell), cr = cell.getBoundingClientRect(), pl = parseFloat(cs.paddingLeft) || 0; baseX = (cr.left - origin.left) / zoom + pl; areaW = cr.width / zoom - pl - (parseFloat(cs.paddingRight) || 0); }
  else if (relH === "page") { baseX = 0; areaW = pageW; }
  else if (relH === "leftMargin" || relH === "insideMargin") { baseX = 0; areaW = marL; }
  else if (relH === "rightMargin" || relH === "outsideMargin") { baseX = pageW - marR; areaW = marR; }
  else if (relH === "character") baseX = paraLeft;
  const alignH = el.getAttribute("data-alignh"), alignV = el.getAttribute("data-alignv");
  const x = baseX + (alignH === "center" ? (areaW - w) / 2 : alignH === "right" || alignH === "outside" ? areaW - w : alignH ? 0 : attrNum(el, "data-offh") ?? 0);
  // Without pages there is no page to count from: things stay with their paragraph.
  let baseY = paraTop, areaH = 0;
  if (g && relV === "page") { baseY = pageTop; areaH = pageH; }
  else if (g && (relV === "margin" || relV === "insideMargin" || relV === "outsideMargin")) { baseY = pageTop + marT; areaH = pageH - marT - marB; }
  else if (g && relV === "topMargin") { baseY = pageTop; areaH = marT; }
  else if (g && relV === "bottomMargin") { baseY = pageTop + pageH - marB; areaH = marB; }
  const own = relV === "paragraph" || relV === "line" || !!g;
  let y = baseY + (alignV === "center" ? (areaH - h) / 2 : alignV === "bottom" || alignV === "outside" ? areaH - h : alignV ? 0 : own ? attrNum(el, "data-offv") ?? 0 : 0);
  // What hangs in the text and would leave the paper at the bottom is moved up, as Word does.
  if (g && body && own && !alignV && h <= pageH) y = Math.max(pageTop, Math.min(pageTop + pageH - h, y));
  // Nothing is printed beside the paper.
  const over = g ? [pageTop - y, x + w - pageW, y + h - pageTop - pageH, -x].map((n) => Math.max(0, n)) : [], clip = over.some((n) => n > 0.5) ? `inset(${over.map((n) => fmt(n) + "px").join(" ")})` : "";
  return { box: { x, y, w, h }, left: x - paraLeft, top: y - paraTop, clip };
}
function put(el: HTMLElement, p: Place) {
  el.style.left = fmt(p.left) + "px"; el.style.top = fmt(p.top) + "px";
  if (p.clip || el.style.clipPath) el.style.clipPath = p.clip;
}

/** The floating objects in `root` that are not inside another one. */
function anchorsIn(root: HTMLElement): { el: HTMLElement; para: HTMLElement }[] {
  const out: { el: HTMLElement; para: HTMLElement }[] = [];
  for (const el of Array.from(root.querySelectorAll<HTMLElement>(".om-anchor"))) {
    const para = el.parentElement?.closest<HTMLElement>(".om-p");
    if (!para || el.parentElement!.closest(".om-anchor")) continue;
    el.classList.add("om-abs");
    el.classList.toggle("om-behind", el.getAttribute("data-behind") === "1");
    out.push({ el, para });
  }
  return out;
}

/**
 * Place what floats in the document. Returns the space the text has to keep free. Something that
 * stands higher than its paragraph can push text down and so its paragraph and itself, without end:
 * `calm` lets it move only the text from its own paragraph on.
 */
export function layoutFloats(view: EditorView, g: PageGeom | null, pageTopAt: (pos: number) => number, calm = false): WrapSpace[] {
  const dom = view.dom as HTMLElement, list = anchorsIn(dom);
  if (!list.length) return [];
  const origin = dom.getBoundingClientRect(), flows = new Map<HTMLElement, Area[]>();   // the text of the page, or of one cell
  const placed = list.map(({ el, para }) => {
    const pos = (el as any).pmViewDesc?.posBefore ?? view.posAtDOM(para, 0), pageTop = g ? pageTopAt(pos) : 0;
    const p = place(el, para, origin, g, pageTop, true);
    const wrap = el.getAttribute("data-wrap") || "none";
    if (wrap !== "none") {
      const [t, r, b, l] = (el.getAttribute("data-dist") || "0 8 0 8").split(" ").map(Number);
      const a: Area = { x: p.box.x - l, y: p.box.y - t, w: p.box.w + l + r, h: p.box.h + t + b, full: wrap === "topAndBottom" };
      if (g) { const top = pageTop + g.effMarT, end = pageTop + g.pageH - g.effMarB, y2 = Math.min(end, a.y + a.h); a.y = Math.max(top, a.y); a.h = y2 - a.y; }
      if (calm) { const own = (para.getBoundingClientRect().top - origin.top) / zoom; if (a.y < own) { a.h -= own - a.y; a.y = own; } }
      // What fills the page, like a cover, leaves no place to go to: Word prints the text of its page over it.
      if (a.h > 1 && !(g && a.h > g.contentH * 0.95 && a.w > g.contentW * 0.95)) { const flow = para.parentElement!, list = flows.get(flow); if (list) list.push(a); else flows.set(flow, [a]); }
    }
    return { el, ...p };
  });
  for (const p of placed) put(p.el, p);
  return Array.from(flows).flatMap(([flow, areas]) => wrapSpaces(view, flow, origin, areas));
}

/** Text is not set in gaps narrower than this (Word: one inch). */
const NARROW = 96;

function wrapSpaces(view: EditorView, flow: HTMLElement, origin: DOMRect, areas: Area[]): WrapSpace[] {
  interface Para { pos: number; top: number; bottom: number; left: number; right: number; empty: boolean; }
  const paras: Para[] = [];
  let next: Element | null = flow.firstElementChild;
  let owner: any = flow;
  while (owner && !owner.pmViewDesc) owner = owner.parentElement;
  const desc = owner?.pmViewDesc, start = flow === view.dom ? 0 : desc.posAtStart;
  if (!desc?.node) return [];
  (desc.node as PMNode).forEach((node, offset) => {
    const pos = start + offset;
    let at = next;
    while (at && (at as any).pmViewDesc?.node !== node) at = at.nextElementSibling;
    if (!at) return;
    next = at.nextElementSibling;
    if (node.type !== schema.nodes.paragraph) return;
    const r = at.getBoundingClientRect(), cs = getComputedStyle(at), pad = (n: string) => parseFloat((cs as any)[n]) || 0;
    let empty = true;
    node.forEach((c) => { if (!(c.attrs.wrap && canFloat(c)) && !(c.type === schema.nodes.opaque_inline && c.attrs.kind === "marker")) empty = false; });
    paras.push({ pos, empty, top: (r.top - origin.top) / zoom + pad("paddingTop") + pad("borderTopWidth"), bottom: (r.bottom - origin.top) / zoom, left: (r.left - origin.left) / zoom + pad("paddingLeft") + pad("borderLeftWidth"), right: (r.right - origin.left) / zoom - pad("paddingRight") - pad("borderRightWidth") });
  });
  if (!paras.length) return [];
  const colL = Math.min(...paras.map((p) => p.left)), colR = Math.max(...paras.map((p) => p.right));
  // How far in from the left and from the right the space is taken, for each stretch down the page.
  const L: { y1: number; y2: number; edge: number }[] = [], R: typeof L = [];
  for (const a of areas) {
    const before = a.x - colL, behind = colR - (a.x + a.w), band = { y1: a.y, y2: a.y + a.h };
    if (behind >= colR - colL || before >= colR - colL) continue;   // beside the text
    if (a.full || Math.max(before, behind) < NARROW) L.push({ ...band, edge: colR });
    else if (before >= behind) R.push({ ...band, edge: a.x });
    else L.push({ ...band, edge: a.x + a.w });
  }
  const px = (n: number) => Math.round(n * 10) / 10, out: WrapSpace[] = [];
  for (const p of paras) if (p.empty && areas.some((a) => a.full && a.y < p.top + 8 && a.y + a.h > p.top + 1)) out.push({ pos: p.pos, steps: [], outL: 0, outR: 0, push: true });
  const cuts = Array.from(new Set([...L, ...R].flatMap((b) => [b.y1, b.y2]))).sort((a, b) => a - b), bands: { y1: number; y2: number; left: number; right: number }[] = [];
  for (let i = 0; i + 1 < cuts.length; i++) {
    const y1 = cuts[i], y2 = cuts[i + 1], here = (b: { y1: number; y2: number }) => b.y1 < y2 && b.y2 > y1;
    let l = Math.max(colL, ...L.filter(here).map((b) => b.edge)), r = Math.min(colR, ...R.filter(here).map((b) => b.edge));
    if (l === colL && r === colR) continue;
    if (r - l < NARROW) { l = colR; r = colR; }
    const left = px(l - colL), right = px(colR - r), last = bands[bands.length - 1];
    if (last && last.y2 === y1 && last.left === left && last.right === right) last.y2 = y2; else bands.push({ y1, y2, left, right });
  }
  while (bands.length) {
    // They start with the first paragraph that is touched and go on past its end; whatever begins before that joins them.
    const first = (b: { y1: number }) => paras.find((p) => p.bottom > b.y1 + 1), p = first(bands[0]);
    if (!p) { bands.shift(); continue; }
    const steps: WrapSpace["steps"] = [];
    let y = p.top;
    while (bands.length && (!steps.length || bands[0].y1 < y + 1 || (first(bands[0])?.top ?? Infinity) < y)) {
      const b = bands.shift()!;
      if (b.y2 <= y) continue;
      if (b.y1 > y) steps.push({ h: px(b.y1 - y), left: 0, right: 0 });
      steps.push({ h: px(b.y2 - Math.max(y, b.y1)), left: b.left, right: b.right });
      y = b.y2;
    }
    if (steps.length) out.push({ pos: p.pos, steps, outL: px(p.left - colL), outR: px(colR - p.right) });
  }
  return out;
}

export function wrapElement(s: WrapSpace): HTMLElement {
  const e = document.createElement("span"), part = (css: string) => { const c = document.createElement("span"); c.style.cssText = css; e.append(c); };
  e.className = "om-wrap";
  e.contentEditable = "false";
  if (s.push) part("display:inline-block;width:1px;");
  for (const { h, left, right } of s.steps) {
    part(`float:left;clear:both;height:${fmt(h)}px;width:${fmt(left)}px;margin-left:${fmt(-s.outL)}px;`);
    if (right) part(`float:right;height:${fmt(h)}px;width:${fmt(right)}px;margin-right:${fmt(-s.outR)}px;`);
  }
  return e;
}

/** Headers and footers stand on every page with the same things in the same places. */
export function layoutPageFloats(page: HTMLElement, g: PageGeom) {
  const list = anchorsIn(page);
  if (!list.length) return;
  const origin = page.getBoundingClientRect(), at = list.map(({ el, para }) => ({ el, ...place(el, para, origin, g, 0, false) }));
  for (const p of at) put(p.el, p);
}

// ---------------------------------------------------------------------------
// Changing what floats

export const canFloat = (n: PMNode) => n.type === schema.nodes.image && n.attrs.kind !== "object" || n.type === schema.nodes.textbox || n.type === schema.nodes.opaque_inline && !!n.attrs.art && !n.attrs.art.rule;

/** The selected picture or text box, or the text box the caret is in. */
export function floatAt(state: EditorState, inside = false): { node: PMNode; pos: number } | null {
  const sel = state.selection;
  if (sel instanceof NodeSelection && canFloat(sel.node)) return { node: sel.node, pos: sel.from };
  if (inside) for (let d = sel.$from.depth; d > 0; d--) if (sel.$from.node(d).type === schema.nodes.textbox) return { node: sel.$from.node(d), pos: sel.$from.before(d) };
  return null;
}
export const isFloating = (n: PMNode) => canFloat(n) && n.attrs.kind === "anchor" && !!n.attrs.wrap;

const FRESH = { type: "square", behind: false, relH: "margin", relV: "paragraph", alignH: null, alignV: null, offH: 0, offV: 0, distT: 0, distB: 0, distL: 12, distR: 12, float: null };

/** Change how the object at `pos` floats; null puts it in the line with the text. `edited` tells the writer. */
export function floatTr(state: EditorState, pos: number, patch: Record<string, unknown> | null): Transaction | null {
  const node = state.doc.nodeAt(pos);
  if (!node || !canFloat(node)) return null;
  const wrap = patch ? { ...FRESH, ...(node.attrs.wrap || {}), ...patch, edited: true } : null;
  const tr = state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, kind: node.type === schema.nodes.opaque_inline ? node.attrs.kind : patch ? "anchor" : "inline", wrap, inlined: !patch });
  return tr.setSelection(state.selection instanceof NodeSelection ? NodeSelection.create(tr.doc, pos) : state.selection.map(tr.doc, tr.mapping));
}

export function setFloat(view: EditorView, pos: number, patch: Record<string, unknown> | null) {
  const node = view.state.doc.nodeAt(pos), el = view.nodeDOM(pos) as HTMLElement | null, para = el?.parentElement?.closest<HTMLElement>(".om-p");
  // Out of the line: it stays where it stood.
  if (node && !node.attrs.wrap && patch && el && para) {
    const origin = (view.dom as HTMLElement).getBoundingClientRect(), r = el.getBoundingClientRect(), pr = para.getBoundingClientRect();
    patch = { relH: "column", relV: "paragraph", offH: Math.round((r.left - origin.left) / zoom - columnLeft(para, origin, geomNow())), offV: Math.round((r.top - pr.top) / zoom), ...patch };
  }
  const tr = floatTr(view.state, pos, patch);
  if (tr) view.dispatch(tr);
}

function columnLeft(para: HTMLElement, origin: DOMRect, g: PageGeom | null): number {
  const cell = para.closest<HTMLElement>("td");
  return cell ? (cell.getBoundingClientRect().left - origin.left) / zoom + (parseFloat(getComputedStyle(cell).paddingLeft) || 0) : sides(para, g)[0];
}

/** Give the object the corner (x, y), in px of the page column; it moves to the paragraph it stands beside. */
function moveTo(view: EditorView, pos: number, el: HTMLElement, x: number, y: number, g: PageGeom | null) {
  const node = view.state.doc.nodeAt(pos), para = el.parentElement?.closest<HTMLElement>(".om-p");
  if (!node || !para) return;
  const dom = view.dom as HTMLElement, origin = dom.getBoundingClientRect(), topOf = (e: Element) => (e.getBoundingClientRect().top - origin.top) / zoom;
  let target = para, to = -1;
  if (para.parentElement === dom) {
    // The last paragraph of this page that begins above it: what is below may then move without taking it along.
    const pageOf = (t: number) => (g ? Math.floor(t / (g.pageH + PAGE_GAP)) : 0), page = pageOf(Math.max(0, y));
    let next: Element | null = dom.firstElementChild, best = -1;
    view.state.doc.forEach((n, off) => {
      let at = next;
      while (at && (at as any).pmViewDesc?.node !== n) at = at.nextElementSibling;
      if (!at) return;
      next = at.nextElementSibling;
      if (n.type !== schema.nodes.paragraph) return;
      const top = topOf(at), rank = pageOf(top) === page ? (top <= y + 0.5 ? 3 : 2) : pageOf(top) < page ? 1 : 0;
      if (rank > best || rank === best && (rank === 3 || rank === 1)) { best = rank; target = at as HTMLElement; to = off; }
    });
  }
  const base = columnLeft(target, origin, g);
  const wrap = { ...FRESH, ...node.attrs.wrap, relH: "column", relV: "paragraph", alignH: null, alignV: null, offH: Math.round((x - base) * 100) / 100, offV: Math.round((y - topOf(target)) * 100) / 100, edited: true };
  const moved = node.type.create({ ...node.attrs, wrap }, node.content, node.marks), tr = view.state.tr, $pos = view.state.doc.resolve(pos);
  let at = pos;
  if (to >= 0 && target !== para && $pos.depth === 1) { tr.delete(pos, pos + node.nodeSize); at = tr.mapping.map(to + 1, -1); tr.insert(at, moved); }
  else tr.setNodeMarkup(pos, undefined, moved.attrs);
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, at)));
}

/** Move a floating object a little. */
export function nudge(view: EditorView, pos: number, dx: number, dy: number): boolean {
  const el = view.nodeDOM(pos) as HTMLElement | null; if (!el) return false;
  const o = (view.dom as HTMLElement).getBoundingClientRect(), r = el.getBoundingClientRect();
  moveTo(view, pos, el, (r.left - o.left) / zoom + dx, (r.top - o.top) / zoom + dy, geomNow());
  return true;
}

let geomNow: () => PageGeom | null = () => null;
export function setFloatGeometry(fn: typeof geomNow) { geomNow = fn; }

/** Mouse down on a floating object: select it, and drag it along. `click` is called when it was not moved. */
export function startMove(view: EditorView, getPos: () => number | undefined, el: HTMLElement, e: MouseEvent, click?: (e: MouseEvent) => void) {
  const pos = getPos();
  if (pos === undefined || e.button !== 0) return;
  e.preventDefault();
  view.focus();
  view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
  const x0 = e.clientX, y0 = e.clientY, left = parseFloat(el.style.left) || 0, top = parseFloat(el.style.top) || 0;
  let moved = false;
  const move = (ev: MouseEvent) => {
    const dx = (ev.clientX - x0) / zoom, dy = (ev.clientY - y0) / zoom;
    if (!moved && Math.hypot(dx, dy) < 3) return;
    moved = true;
    el.classList.add("moving");
    el.style.left = left + dx + "px"; el.style.top = top + dy + "px";
  };
  const up = (ev: MouseEvent) => {
    window.removeEventListener("mousemove", move, true); window.removeEventListener("mouseup", up, true); window.removeEventListener("keydown", esc, true);
    el.classList.remove("moving");
    if (!moved) { click?.(ev); return; }
    const p = getPos(), o = (view.dom as HTMLElement).getBoundingClientRect(), r = el.getBoundingClientRect();
    if (p !== undefined) moveTo(view, p, el, (r.left - o.left) / zoom, (r.top - o.top) / zoom, geomNow());
  };
  const esc = (ev: KeyboardEvent) => { if (ev.key !== "Escape") return; ev.preventDefault(); ev.stopPropagation(); el.style.left = left + "px"; el.style.top = top + "px"; moved = false; el.classList.remove("moving"); click = undefined; up(new MouseEvent("mouseup")); };
  window.addEventListener("mousemove", move, true); window.addEventListener("mouseup", up, true); window.addEventListener("keydown", esc, true);
}

/** Put the caret in a text box: where the click was, or at its end. */
export function caretInBox(view: EditorView, pos: number, e: MouseEvent) {
  const node = view.state.doc.nodeAt(pos), at = view.posAtCoords({ left: e.clientX, top: e.clientY });
  if (!node) return;
  const inside = at && at.pos > pos && at.pos < pos + node.nodeSize ? at.pos : pos + node.nodeSize - 1;
  view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(inside), -1)));
}

/** A mouse press on a drawing, or on something behind the text where there is no text: take hold of it. */
export function grab(view: EditorView, e: MouseEvent): boolean {
  if (e.button !== 0) return false;
  const el = objectAt(view, e);
  if (!el || !el.matches(".om-anchor.om-art, .om-behind")) return false;
  startMove(view, () => (el as any).pmViewDesc?.posBefore, el, e);
  return true;
}

/** The picture, drawing, formula or edge of a text box under the mouse. */
export function objectAt(view: EditorView, e: MouseEvent): HTMLElement | null {
  const t = e.target as HTMLElement, hit = t.closest?.<HTMLElement>(".om-img-wrap, .om-art, .om-math, .om-textbox");
  if (hit) return hit.classList.contains("om-textbox") && t !== hit ? null : hit;
  const under = document.elementsFromPoint?.(e.clientX, e.clientY).map((x) => x.closest<HTMLElement>(".om-behind")).find((x) => x && view.dom.contains(x));
  if (!under) return null;
  const range = document.createRange();
  range.selectNodeContents(t.closest(".om-p") || t);
  const text = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT);
  while (text.nextNode()) {
    if (under.contains(text.currentNode)) continue;
    range.selectNodeContents(text.currentNode);
    if (Array.from(range.getClientRects()).some((r) => e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top && e.clientY <= r.bottom)) return null;
  }
  return under;
}
