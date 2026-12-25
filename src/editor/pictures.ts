// What can be done with a picture beyond placing it: cut its edges off, turn it, put another one in
// its place, move it with the arrow keys.
import { EditorView } from "prosemirror-view";
import { Node as PMNode } from "prosemirror-model";
import { NodeSelection, Plugin } from "prosemirror-state";
import { schema } from "../schema";
import { isFloating, nudge } from "./floats";
import { fmt } from "../docx/units";

export interface Crop { l: number; t: number; r: number; b: number; }
const round = (n: number, d = 100) => Math.round(n * d) / d;
const NONE: Crop = { l: 0, t: 0, r: 0, b: 0 };

/** Older pictures (VML) say in another way what is cut off; those keep theirs. */
export const canCrop = (n: PMNode) => n.type === schema.nodes.image && (!n.attrs.raw || /<pic:blipFill\b/.test(n.attrs.raw)) && n.attrs.kind !== "object";

function change(view: EditorView, pos: number, patch: Record<string, unknown>, edited: object) {
  const n = view.state.doc.nodeAt(pos);
  if (!n || n.type !== schema.nodes.image) return;
  const tr = view.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...patch, edited: { ...(n.attrs.edited || {}), ...edited } });
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)));
}

export function setAlt(view: EditorView, pos: number, alt: string, size: { w: number; h: number }) { change(view, pos, { alt, ...size }, { alt: true }); }

/** Another picture in the place of this one: as wide as it was, and as high as that makes it. */
export function replacePicture(view: EditorView, pos: number, p: { src: string; bytes: Uint8Array; ext: string; w: number; h: number; name: string }) {
  const n = view.state.doc.nodeAt(pos); if (!n) return;
  change(view, pos, { src: p.src, media: { bytes: p.bytes, ext: p.ext }, ext: p.ext, rId: null, name: p.name, alt: p.name, crop: null, w: n.attrs.w, h: round((n.attrs.w * p.h) / p.w), origW: p.w, origH: p.h }, { media: true, crop: true, alt: true, size: true });
}

/** Turn the picture itself by a quarter, or mirror it: every program then shows it the same way. */
export async function turnPicture(view: EditorView, pos: number, how: "right" | "left" | "flipH" | "flipV"): Promise<boolean> {
  const n = view.state.doc.nodeAt(pos); if (!n || n.type !== schema.nodes.image) return false;
  const a = n.attrs, img = new Image();
  img.src = a.src;
  try { await img.decode(); } catch { return false; }
  // A drawing without a size of its own (SVG) gets enough pixels for print.
  const vector = a.ext === "svg", k = vector ? Math.max(1, (a.w * 3) / (img.naturalWidth || a.w)) : 1, w = Math.round((img.naturalWidth || a.w) * k), h = Math.round((img.naturalHeight || a.h) * k), quarter = how === "right" || how === "left";
  const c = document.createElement("canvas"); c.width = quarter ? h : w; c.height = quarter ? w : h;
  const g = c.getContext("2d"); if (!g) return false;
  g.translate(c.width / 2, c.height / 2);
  // Mirrored already by the file, it turns the other way round.
  if (quarter) g.rotate(((how === "right") !== (!!a.turn?.flipH !== !!a.turn?.flipV) ? 1 : -1) * Math.PI / 2); else g.scale(how === "flipH" ? -1 : 1, how === "flipV" ? -1 : 1);
  g.drawImage(img, -w / 2, -h / 2, w, h);
  const photo = /^jpe?g$/.test(a.ext || ""), url = c.toDataURL(photo ? "image/jpeg" : "image/png", 0.93), bytes = Uint8Array.from(atob(url.split(",")[1] || ""), (ch) => ch.charCodeAt(0));
  if (!bytes.length || view.state.doc.nodeAt(pos) !== n) return false;
  const q = a.crop as Crop | null, crop = !q ? null : how === "right" ? { l: q.b, t: q.l, r: q.t, b: q.r } : how === "left" ? { l: q.t, t: q.r, r: q.b, b: q.l } : how === "flipH" ? { ...q, l: q.r, r: q.l } : { ...q, t: q.b, b: q.t };
  const src = URL.createObjectURL(new Blob([bytes as BlobPart], { type: photo ? "image/jpeg" : "image/png" })), ext = photo ? "jpeg" : "png";
  change(view, pos, { src, media: { bytes, ext }, ext, rId: null, crop, ...(quarter ? { w: a.h, h: a.w, origW: a.origW && a.origH, origH: a.origH && a.origW } : {}) }, { media: true, ...(crop ? { crop: true } : {}), ...(quarter ? { size: true } : {}) });
  return true;
}

// ---- cutting the edges off ------------------------------------------------------------------

let open: { done(keep: boolean): void } | null = null;
/** Show the whole picture with a frame to drag over the part that stays. */
export function cropPicture(view: EditorView, pos: number) {
  open?.done(true);
  const n = view.state.doc.nodeAt(pos), dom = view.nodeDOM(pos) as HTMLElement | null;
  if (!n || !dom || !canCrop(n)) return;
  view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
  const a = n.attrs, was: Crop = a.crop || NONE, c: Crop = { ...was }, scale = dom.offsetWidth / a.w || 1;
  const fullW = a.w / (1 - was.l - was.r), fullH = a.h / (1 - was.t - was.b), W = fullW * scale, H = fullH * scale;
  const make = (cls: string) => { const e = document.createElement("span"); e.className = cls; return e; }, picture = () => { const i = document.createElement("img"); i.src = a.src; i.draggable = false; return i; };
  const box = make("om-crop"), frame = make("om-crop-frame"), shown = make("om-crop-view"), ghost = picture(), inside = picture();
  shown.append(inside); frame.append(shown); box.append(ghost, frame);
  box.style.cssText = `left:${fmt(-was.l * W)}px;top:${fmt(-was.t * H)}px;width:${fmt(W)}px;height:${fmt(H)}px;`;
  const t = a.turn as { rot: number; flipH: boolean; flipV: boolean } | null;
  if (t) { box.style.transformOrigin = `${fmt(was.l * W + dom.offsetWidth / 2)}px ${fmt(was.t * H + dom.offsetHeight / 2)}px`; box.style.transform = `rotate(${fmt(t.rot)}deg) scale(${t.flipH ? -1 : 1},${t.flipV ? -1 : 1})`; }
  inside.style.width = fmt(W) + "px"; inside.style.height = fmt(H) + "px";
  const paint = () => {
    frame.style.cssText = `left:${fmt(c.l * W)}px;top:${fmt(c.t * H)}px;width:${fmt((1 - c.l - c.r) * W)}px;height:${fmt((1 - c.t - c.b) * H)}px;`;
    inside.style.left = fmt(-c.l * W) + "px"; inside.style.top = fmt(-c.t * H) + "px";
  };
  const drag = (e: MouseEvent, side: string) => {
    e.preventDefault(); e.stopPropagation(); if (e.button !== 0) return;
    const c0 = { ...c }, zoom = (dom.getBoundingClientRect().width / dom.offsetWidth) || 1, turn = -((t?.rot || 0) * Math.PI) / 180, least = 0.04;
    const move = (ev: MouseEvent) => {
      const x = (t?.rot ? 1 : zoom), px = (ev.clientX - e.clientX) / x, py = (ev.clientY - e.clientY) / x;
      const dx = (px * Math.cos(turn) - py * Math.sin(turn)) * (t?.flipH ? -1 : 1) / W, dy = (px * Math.sin(turn) + py * Math.cos(turn)) * (t?.flipV ? -1 : 1) / H, keep = (v: number, max: number) => Math.max(0, Math.min(max, v));
      if (side === "move") { const mx = Math.max(-c0.l, Math.min(c0.r, dx)), my = Math.max(-c0.t, Math.min(c0.b, dy)); Object.assign(c, { l: c0.l + mx, r: c0.r - mx, t: c0.t + my, b: c0.b - my }); }
      if (side.includes("w")) c.l = keep(c0.l + dx, 1 - c.r - least); if (side.includes("e")) c.r = keep(c0.r - dx, 1 - c.l - least);
      if (side.includes("n")) c.t = keep(c0.t + dy, 1 - c.b - least); if (side.includes("s")) c.b = keep(c0.b - dy, 1 - c.t - least);
      paint();
    };
    const up = () => { window.removeEventListener("mousemove", move, true); window.removeEventListener("mouseup", up, true); };
    window.addEventListener("mousemove", move, true); window.addEventListener("mouseup", up, true);
  };
  for (const side of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) { const h = make("om-crop-handle " + side); h.addEventListener("mousedown", (e) => drag(e, side)); frame.append(h); }
  frame.addEventListener("mousedown", (e) => drag(e, "move"));
  box.addEventListener("mousedown", (e) => { e.preventDefault(); e.stopPropagation(); });
  box.addEventListener("dblclick", (e) => { e.stopPropagation(); done(true); });
  const done = (keep: boolean) => {
    if (open !== me) return;
    open = null; box.remove(); dom.classList.remove("cropping");
    window.removeEventListener("keydown", key, true); window.removeEventListener("mousedown", outside, true);
    const same = (["l", "t", "r", "b"] as const).every((k) => Math.abs(c[k] - was[k]) < 0.002);
    if (!keep || same || view.isDestroyed || view.state.doc.nodeAt(pos) !== n) return;
    const crop = c.l + c.t + c.r + c.b < 0.002 ? null : { l: round(c.l, 1e5), t: round(c.t, 1e5), r: round(c.r, 1e5), b: round(c.b, 1e5) };
    // What is left stays where it was.
    const f = isFloating(n) && !t?.rot ? a.wrap : null, off = (v: number | null | undefined, d: number) => (typeof v === "number" ? round(v + d) : v);
    const wrap = f ? { ...f, offH: f.alignH ? f.offH : off(f.offH, (c.l - was.l) * fullW), offV: f.alignV ? f.offV : off(f.offV, (c.t - was.t) * fullH), edited: true } : a.wrap;
    change(view, pos, { crop, w: round(fullW * (1 - c.l - c.r)), h: round(fullH * (1 - c.t - c.b)), wrap,
      origW: a.origW && round((a.origW * (1 - c.l - c.r)) / (1 - was.l - was.r)), origH: a.origH && round((a.origH * (1 - c.t - c.b)) / (1 - was.t - was.b)) }, { crop: true, size: true });
    view.focus();
  };
  const key = (e: KeyboardEvent) => { e.stopPropagation(); if (e.key === "Enter" || e.key === "Escape") { e.preventDefault(); done(e.key === "Enter"); view.focus(); } else if (e.key.length === 1 || /^(Delete|Backspace|Arrow)/.test(e.key)) e.preventDefault(); };
  const outside = (e: MouseEvent) => { if (!box.contains(e.target as Node)) done(true); };
  const me = open = { done };
  dom.classList.add("cropping"); dom.append(box); paint();
  window.addEventListener("keydown", key, true); window.addEventListener("mousedown", outside, true);
}

/** Double-click on a picture cuts its edges; the arrow keys move one that floats. */
export function picturePlugin(crops: () => boolean): Plugin {
  return new Plugin({
    props: {
      // A floating picture keeps the mouse to itself, so this has to look at the event.
      handleDOMEvents: {
        dblclick(view, e) {
          const el = (e.target as HTMLElement).closest?.(".om-img-wrap"), pos = (el as any)?.pmViewDesc?.posBefore as number | undefined, n = pos === undefined ? null : view.state.doc.nodeAt(pos);
          if (!n || !crops() || !canCrop(n) || (e.target as HTMLElement).classList.contains("handle")) return false;
          e.preventDefault(); cropPicture(view, pos!); return true;
        },
      },
      handleKeyDown(view, e) {
        const d = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, [number, number]>)[e.key], sel = view.state.selection;
        if (!d || e.ctrlKey || e.metaKey || e.altKey || !(sel instanceof NodeSelection) || !isFloating(sel.node)) return false;
        const by = e.shiftKey ? 10 : 1;
        return nudge(view, sel.from, d[0] * by, d[1] * by);
      },
    },
  });
}
