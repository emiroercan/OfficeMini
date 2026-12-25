// Writes where a picture or text box stands and how the text goes round it into its XML, after that
// was changed here. Everything else in the drawing stays as it was.
import { NS, attr, child, children, descendant, descendants } from "./xml";
import { pxToEmu, fmt } from "./units";

export interface Wrap {
  type: string; behind?: boolean; relH?: string; relV?: string; alignH?: string | null; alignV?: string | null;
  offH?: number | null; offV?: number | null; distT?: number; distR?: number; distB?: number; distL?: number; edited?: boolean;
}

const wp = (doc: Document, name: string, attrs: Record<string, string | number> = {}, ...kids: (Element | string)[]) => {
  const e = doc.createElementNS(NS.wp, "wp:" + name);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  for (const k of kids) e.append(k);
  return e;
};
const emu = (n: number | null | undefined) => pxToEmu(n || 0);

/** `root`: a w:drawing, a w:pict, the mc:AlternateContent that holds both, or the run around it. `wrap` null: in the line with the text. */
export function placeDrawing(root: Element, wrap: Wrap | null) {
  const box = descendants(root, NS.wp, "anchor")[0] || descendants(root, NS.wp, "inline")[0];
  if (box) { dropFallback(box); placeBox(box, wrap); return; }
  const shape = vmlShape(root);
  if (shape) placeVml(shape, wrap);
}

/** Another picture, other edges, another description in the drawing of a picture. */
export function editPicture(root: Element, e: { embed?: string; crop?: { l: number; t: number; r: number; b: number } | null; alt?: string; name?: string }) {
  const fill = descendant(root, NS.pic, "blipFill"), blip = child(fill, NS.a, "blip"), box = descendants(root, NS.wp, "anchor")[0] || descendants(root, NS.wp, "inline")[0];
  if (e.embed) {
    if (blip) { for (const n of ["embed", "link"]) blip.removeAttributeNS(NS.r, n); blip.setAttributeNS(NS.r, "r:embed", e.embed); child(blip, NS.a, "extLst")?.remove(); }   // the extension names the drawing an SVG was made from
    else { const data = descendant(root, NS.v, "imagedata"); if (data) { data.setAttributeNS(NS.r, "r:id", e.embed); for (const n of ["cropleft", "croptop", "cropright", "cropbottom"]) data.removeAttribute(n); } }
  }
  if (e.crop !== undefined && fill) {
    child(fill, NS.a, "srcRect")?.remove();
    if (e.crop) {
      const r = fill.ownerDocument!.createElementNS(NS.a, "a:srcRect");
      for (const k of ["l", "t", "r", "b"] as const) if (e.crop[k]) r.setAttribute(k, String(Math.round(e.crop[k] * 100000)));
      fill.insertBefore(r, blip ? blip.nextSibling : fill.firstChild);
    }
  }
  if (e.alt !== undefined) { const p = child(box || null, NS.wp, "docPr"), s = p ? null : vmlShape(root); if (p) { if (e.alt) p.setAttribute("descr", e.alt); else p.removeAttribute("descr"); } if (s) s.setAttribute("alt", e.alt); }
  if (box) dropFallback(box);
}

/** The older form of the same drawing would now say something else. It may be left out. */
function dropFallback(box: Element) {
  for (let e = box.parentElement; e; e = e.parentElement) if (e.localName === "AlternateContent") for (const f of children(e, NS.mc, "Fallback")) f.remove();
}

function placeBox(box: Element, wrap: Wrap | null) {
  const doc = box.ownerDocument!, was = box.localName === "anchor" ? box : null, kept = (n: string) => child(box, NS.wp, n);
  const extent = kept("extent") || wp(doc, "extent", { cx: 0, cy: 0 }), effect = kept("effectExtent"), docPr = kept("docPr"), frame = kept("cNvGraphicFramePr"), graphic = child(box, NS.a, "graphic");
  const body = [docPr, frame, graphic].filter((e): e is Element => !!e);
  let to: Element;
  if (!wrap) to = wp(doc, "inline", { distT: 0, distB: 0, distL: 0, distR: 0 }, extent, ...(effect ? [effect] : []), ...body);
  else {
    const pos = (name: string, rel: string, align: string | null | undefined, off: number | null | undefined) => wp(doc, name, { relativeFrom: rel }, wp(doc, align ? "align" : "posOffset", {}, align || String(emu(off))));
    const names: Record<string, string> = { square: "wrapSquare", tight: "wrapTight", through: "wrapThrough", topAndBottom: "wrapTopAndBottom" };
    const old = was && children(was, NS.wp).find((c) => c.localName === (names[wrap.type] || "wrapNone"));
    // The outline a tight wrapping follows is only known when the file had one.
    const around = old || (names[wrap.type] === "wrapTopAndBottom" ? wp(doc, "wrapTopAndBottom") : names[wrap.type] ? wp(doc, "wrapSquare", { wrapText: "bothSides" }) : wp(doc, "wrapNone"));
    const sizes = was ? children(was).filter((c) => /^sizeRel[HV]$/.test(c.localName)) : [];
    const keep = (n: string, d: string) => (was && attr(was, null, n)) || d;
    to = wp(doc, "anchor", {
      distT: emu(wrap.distT), distB: emu(wrap.distB), distL: emu(wrap.distL), distR: emu(wrap.distR), simplePos: 0, relativeHeight: keep("relativeHeight", "251659264"),
      behindDoc: wrap.behind ? 1 : 0, locked: keep("locked", "0"), layoutInCell: keep("layoutInCell", "1"), allowOverlap: keep("allowOverlap", "1"),
    }, wp(doc, "simplePos", { x: 0, y: 0 }), pos("positionH", wrap.relH || "column", wrap.alignH, wrap.offH), pos("positionV", wrap.relV || "paragraph", wrap.alignV, wrap.offV),
    extent, effect || wp(doc, "effectExtent", { l: 0, t: 0, r: 0, b: 0 }), around, ...body, ...sizes);
  }
  box.replaceWith(to);
}

/** Another width and height, in px. `grows`: the box still follows its text. */
export function sizeBox(root: Element, w: number, h: number, grows: boolean) {
  const box = descendants(root, NS.wp, "anchor")[0] || descendants(root, NS.wp, "inline")[0], cx = String(pxToEmu(w)), cy = String(pxToEmu(h));
  if (box) {
    const ext = child(box, NS.wp, "extent"), wsp = descendant(box, NS.wps, "wsp"), own = child(child(child(wsp, NS.wps, "spPr"), NS.a, "xfrm"), NS.a, "ext");
    for (const e of [ext, own]) if (e) { e.setAttribute("cx", cx); e.setAttribute("cy", cy); }
    // A size in per cent of the page would win over the one given.
    for (const c of children(box)) if (/^sizeRel[HV]$/.test(c.localName)) c.remove();
    const fit = child(child(wsp, NS.wps, "bodyPr"), NS.a, "spAutoFit");
    if (fit && !grows) fit.replaceWith(box.ownerDocument!.createElementNS(NS.a, "a:noAutofit"));
    dropFallback(box);
    return;
  }
  const shape = vmlShape(root), box2 = shape && descendant(shape, NS.v, "textbox");
  if (shape) restyle(shape, { width: pt(w), height: pt(h), "mso-width-percent": null, "mso-height-percent": null });
  if (box2 && !grows) restyle(box2, { "mso-fit-shape-to-text": null });
}

function vmlShape(root: Element): Element | null {
  const pict = root.localName === "pict" || root.localName === "object" ? root : descendant(root, NS.w, "pict");
  return children(pict, NS.v).find((c) => c.localName !== "shapetype") || null;
}
const pt = (px: number | null | undefined) => fmt((px || 0) * 0.75) + "pt";

/** Set (or with null remove) entries of a VML style attribute. */
function restyle(el: Element, set: Record<string, string | null>) {
  const list = (attr(el, null, "style") || "").split(";").map((s) => s.trim()).filter((s) => s && !(s.slice(0, s.indexOf(":")).trim() in set));
  for (const [k, v] of Object.entries(set)) if (v !== null) list.push(k + ":" + v);
  if (list.length) el.setAttribute("style", list.join(";")); else el.removeAttribute("style");
}

const VML_REL: Record<string, string> = { column: "text", paragraph: "text", character: "char", leftMargin: "left-margin-area", rightMargin: "right-margin-area", topMargin: "top-margin-area", bottomMargin: "bottom-margin-area" };

function placeVml(shape: Element, wrap: Wrap | null) {
  for (const w of descendants(shape.parentElement, NS.w10, "wrap")) w.remove();
  const none = { left: null, top: null, "margin-left": null, "margin-top": null, position: null, "mso-position-horizontal": null, "mso-position-vertical": null, "mso-position-horizontal-relative": null, "mso-position-vertical-relative": null };
  if (!wrap) { restyle(shape, { ...none, "z-index": null }); return; }
  const z = Math.abs(parseInt(/z-index:\s*(-?\d+)/.exec(attr(shape, null, "style") || "")?.[1] || "", 10)) || 251659264;
  restyle(shape, {
    ...none, position: "absolute", "margin-left": wrap.alignH ? "0" : pt(wrap.offH), "margin-top": wrap.alignV ? "0" : pt(wrap.offV), "z-index": String(wrap.behind ? -z : z),
    "mso-position-horizontal": wrap.alignH || "absolute", "mso-position-vertical": wrap.alignV || "absolute",
    "mso-position-horizontal-relative": VML_REL[wrap.relH || "column"] || wrap.relH!, "mso-position-vertical-relative": VML_REL[wrap.relV || "paragraph"] || wrap.relV!,
    "mso-wrap-distance-left": pt(wrap.distL), "mso-wrap-distance-right": pt(wrap.distR), "mso-wrap-distance-top": pt(wrap.distT), "mso-wrap-distance-bottom": pt(wrap.distB),
  });
  if (["square", "tight", "through", "topAndBottom"].includes(wrap.type)) {
    const e = shape.ownerDocument!.createElementNS(NS.w10, "w10:wrap");
    e.setAttribute("type", wrap.type);
    shape.append(e);
  }
}
