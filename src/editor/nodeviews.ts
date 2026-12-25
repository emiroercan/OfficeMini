// Node views: images with resize handles.
import { NodeView, EditorView } from "prosemirror-view";
import { Node as PMNode } from "prosemirror-model";
import { NodeSelection } from "prosemirror-state";
import { fmt } from "../docx/units";
import { anchorAttrs, cropCss, pictureCss, textboxAttrs, turnCss } from "../schema";
import { caretInBox, startMove } from "./floats";

export class ImageView implements NodeView {
  dom: HTMLElement;
  img: HTMLImageElement;
  private clip: HTMLElement;
  private handles: HTMLElement[] = [];
  private dragging: { startX: number; startY: number; w: number; h: number; corner: string } | null = null;

  constructor(private node: PMNode, private view: EditorView, private getPos: () => number | undefined) {
    this.dom = document.createElement("span");
    this.dom.className = "om-img-wrap";
    this.img = document.createElement("img");
    this.img.className = "om-img";
    this.img.draggable = false;
    this.clip = document.createElement("span");
    this.clip.className = "om-img-clip";
    this.clip.appendChild(this.img);
    this.dom.appendChild(this.clip);
    // One that floats is moved to where it is dropped; one in the text is dragged as text is.
    this.dom.addEventListener("mousedown", (e) => { if (this.floats() && e.button === 0 && !(e.target as HTMLElement).classList.contains("handle")) startMove(this.view, this.getPos, this.dom, e); });
    for (const c of ["nw", "ne", "sw", "se", "n", "e", "s", "w"]) {
      const h = document.createElement("span");
      h.className = "handle " + c;
      h.addEventListener("mousedown", (e) => this.startDrag(e, c));
      this.dom.appendChild(h);
      this.handles.push(h);
    }
    this.render();
  }

  private floats() { return this.node.attrs.kind === "anchor" && !!this.node.attrs.wrap; }

  private static alphaCache = new Map<string, boolean>();

  /** Detect transparency so dark mode can give the image a light plate instead of losing dark strokes. */
  private detectAlpha() {
    const a = this.node.attrs;
    const ext = String(a.ext || "").toLowerCase();
    if (ext === "jpeg" || ext === "jpg" || ext === "bmp") { this.dom.classList.remove("om-img-alpha"); return; }
    const src: string = a.src;
    const cached = ImageView.alphaCache.get(src);
    if (cached !== undefined) { this.dom.classList.toggle("om-img-alpha", cached); return; }
    const probe = new Image();
    probe.onload = () => {
      try {
        const w = Math.min(64, probe.naturalWidth || 64), h = Math.min(64, probe.naturalHeight || 64);
        const c = document.createElement("canvas");
        c.width = w; c.height = h;
        const g = c.getContext("2d", { willReadFrequently: true })!;
        g.drawImage(probe, 0, 0, w, h);
        const d = g.getImageData(0, 0, w, h).data;
        let alpha = false;
        for (let i = 3; i < d.length; i += 4) if (d[i] < 240) { alpha = true; break; }
        ImageView.alphaCache.set(src, alpha);
        this.dom.classList.toggle("om-img-alpha", alpha);
      } catch { /* tainted or unsupported: assume opaque */ }
    };
    probe.src = src;
  }

  private render() {
    const a = this.node.attrs;
    if (this.img.src !== a.src) { this.img.src = a.src; this.detectAlpha(); }
    this.img.alt = a.alt || "";
    // The place on the page is set by the layout pass (floats.ts): keep it until the next one.
    const { left, top } = this.dom.style, abs = this.dom.classList.contains("om-abs"), behind = this.dom.classList.contains("om-behind");
    this.dom.style.cssText = pictureCss(a as any) + (this.floats() && abs ? `left:${left};top:${top};` : "");
    this.clip.style.cssText = turnCss(a.turn);
    this.img.style.cssText = cropCss(a.crop);
    this.img.title = a.name || "";
    let cls = "om-img-wrap";
    for (const at of Array.from(this.dom.attributes)) if (at.name.startsWith("data-")) this.dom.removeAttribute(at.name);
    if (this.floats()) {
      cls += " om-anchor" + (abs ? " om-abs" : "") + (behind ? " om-behind" : "");
      for (const [k, v] of Object.entries(anchorAttrs(a.wrap))) this.dom.setAttribute(k, v);
    }
    if (this.dom.classList.contains("selected")) cls += " selected";
    if (this.dom.classList.contains("om-img-alpha")) cls += " om-img-alpha";
    this.dom.className = cls;
  }

  update(node: PMNode) {
    if (node.type !== this.node.type) return false;
    this.node = node;
    this.render();
    return true;
  }

  selectNode() { this.dom.classList.add("selected"); }
  deselectNode() { this.dom.classList.remove("selected"); }

  stopEvent(e: Event) {
    // Handle drags are ours; everything else goes to ProseMirror.
    return this.dragging !== null || (e.target as HTMLElement)?.classList?.contains("handle") || this.floats() && /^(mousedown|dragstart)$/.test(e.type) && (e as MouseEvent).button === 0;
  }

  ignoreMutation() { return true; }

  private startDrag(e: MouseEvent, corner: string) {
    e.preventDefault();
    e.stopPropagation();
    const pos = this.getPos();
    if (pos === undefined) return;
    this.view.dispatch(this.view.state.tr.setSelection(NodeSelection.create(this.view.state.doc, pos)));
    this.dragging = { startX: e.clientX, startY: e.clientY, w: this.node.attrs.w, h: this.node.attrs.h, corner };
    const zoom = parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--zoom")) || 1;
    let size = { w: this.node.attrs.w as number, h: this.node.attrs.h as number };
    const move = (ev: MouseEvent) => {
      if (!this.dragging) return;
      const dx = (ev.clientX - this.dragging.startX) / zoom;
      const dy = (ev.clientY - this.dragging.startY) / zoom;
      const side = this.dragging.corner, sx = side.includes("e") ? 1 : side.includes("w") ? -1 : 0;
      const sy = side.includes("s") ? 1 : side.includes("n") ? -1 : 0;
      let w = Math.max(8, this.dragging.w + dx * sx);
      let h = Math.max(8, this.dragging.h + dy * sy);
      // By a corner it keeps its proportions, by a side it is stretched.
      if (!ev.shiftKey && side.length === 2) {
        // keep aspect ratio, driven by the larger relative change
        const ratio = this.dragging.w / this.dragging.h;
        if (Math.abs(dx) > Math.abs(dy)) h = w / ratio; else w = h * ratio;
      }
      size = { w, h };
      const { left, top } = this.dom.style;
      this.dom.style.cssText = pictureCss({ ...this.node.attrs, w, h } as any) + (this.floats() ? `left:${left};top:${top};` : "");
    };
    const up = () => {
      window.removeEventListener("mousemove", move);
      window.removeEventListener("mouseup", up);
      if (!this.dragging) return;
      const { w, h } = size;
      this.dragging = null;
      const p = this.getPos();
      if (p !== undefined && (Math.round(w) !== Math.round(this.node.attrs.w) || Math.round(h) !== Math.round(this.node.attrs.h))) {
        this.view.dispatch(this.view.state.tr.setNodeMarkup(p, undefined, { ...this.node.attrs, w: Math.round(w * 100) / 100, h: Math.round(h * 100) / 100 }));
      }
    };
    window.addEventListener("mousemove", move);
    window.addEventListener("mouseup", up);
  }
}

/** A text box: its text is edited in place; by its edge it is selected, moved and resized. */
export class TextboxView implements NodeView {
  dom: HTMLElement;
  contentDOM: HTMLElement;
  private sizing = false;

  constructor(private node: PMNode, private view: EditorView, private getPos: () => number | undefined) {
    this.dom = document.createElement("span");
    this.contentDOM = document.createElement("div");
    this.contentDOM.className = "om-textbox-content";
    this.dom.appendChild(this.contentDOM);
    for (const c of ["nw", "ne", "sw", "se"]) {
      const h = document.createElement("span");
      h.className = "handle " + c; h.contentEditable = "false";
      h.addEventListener("mousedown", (e) => this.resize(e, c));
      this.dom.appendChild(h);
    }
    this.dom.addEventListener("mousedown", (e) => {
      if (e.target !== this.dom || e.button !== 0) return;
      const r = this.dom.getBoundingClientRect(), edge = Math.min(e.clientX - r.left, r.right - e.clientX, e.clientY - r.top, r.bottom - e.clientY) < 9;
      // Below the text of a box that is higher than it, a click means the text.
      startMove(this.view, this.getPos, this.dom, e, (ev) => { const p = this.getPos(); if (!edge && p !== undefined) caretInBox(this.view, p, ev); });
    });
    this.render();
  }

  private render() {
    const attrs = textboxAttrs(this.node.attrs), { left, top } = this.dom.style, had = ["om-abs", "om-behind", "selected"].filter((c) => this.dom.classList.contains(c));
    for (const at of Array.from(this.dom.attributes)) if (at.name.startsWith("data-")) this.dom.removeAttribute(at.name);
    for (const [k, v] of Object.entries(attrs)) this.dom.setAttribute(k, v);
    if (attrs.class.includes("om-anchor")) { this.dom.style.left = left; this.dom.style.top = top; }
    this.dom.classList.add(...(attrs.class.includes("om-anchor") ? had : had.filter((c) => c === "selected")));
  }

  update(node: PMNode) {
    if (node.type !== this.node.type) return false;
    const same = node.attrs === this.node.attrs || JSON.stringify(node.attrs) === JSON.stringify(this.node.attrs);
    this.node = node;
    if (!same) this.render();
    return true;
  }
  selectNode() { this.dom.classList.add("selected"); }
  deselectNode() { this.dom.classList.remove("selected"); }
  stopEvent(e: Event) { const t = e.target as HTMLElement; return this.sizing || (e.type === "mousedown" || e.type === "dragstart") && (t === this.dom && (e as MouseEvent).button === 0 || t.classList?.contains("handle") && t.parentElement === this.dom); }
  ignoreMutation(m: MutationRecord | { type: "selection"; target: Node }) { return m.type !== "selection" && !this.contentDOM.contains(m.target); }

  private resize(e: MouseEvent, corner: string) {
    e.preventDefault(); e.stopPropagation();
    const pos = this.getPos();
    if (pos === undefined) return;
    this.view.dispatch(this.view.state.tr.setSelection(NodeSelection.create(this.view.state.doc, pos)));
    const zoom = parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--zoom")) || 1, w0 = this.dom.offsetWidth, h0 = this.dom.offsetHeight;
    let w = w0, h = h0;
    this.sizing = true;
    const move = (ev: MouseEvent) => {
      w = Math.max(24, w0 + (ev.clientX - e.clientX) / zoom * (corner.includes("e") ? 1 : -1));
      h = Math.max(16, h0 + (ev.clientY - e.clientY) / zoom * (corner.includes("s") ? 1 : -1));
      this.dom.style.width = fmt(w) + "px"; this.dom.style.minHeight = fmt(h) + "px";
    };
    const up = () => {
      window.removeEventListener("mousemove", move, true); window.removeEventListener("mouseup", up, true);
      this.sizing = false;
      const p = this.getPos(), a = this.node.attrs;
      if (p === undefined || Math.round(w) === Math.round(w0) && Math.round(h) === Math.round(h0)) return;
      const tr = this.view.state.tr.setNodeMarkup(p, undefined, { ...a, w: Math.round(w * 100) / 100, h: Math.round(h * 100) / 100, sized: true, style: { ...a.style, auto: Math.round(h) === Math.round(h0) ? a.style?.auto : false } });
      this.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, p)));
    };
    window.addEventListener("mousemove", move, true); window.addEventListener("mouseup", up, true);
  }
}
