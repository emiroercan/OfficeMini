// Drawings that are shown but not edited: shapes, lines, groups and cover pages. They are read into
// plain data (`Art`), which the schema turns into SVG, pictures and text. The XML itself stays with the node.
import { NS, attr, child, children, descendant } from "./xml";
import { emuToPx, cssLenToPx, fmt } from "./units";
import type { DocContext } from "./styles";

export interface Paint { color: string; alpha: number; to?: string; angle?: number; }
export interface Crop { l: number; t: number; r: number; b: number; }
/** One piece of a drawing. Position and size in px, from the corner of the whole. */
export interface ArtItem {
  x: number; y: number; w: number; h: number; rot?: number; flipH?: boolean; flipV?: boolean;
  path?: string; fill?: Paint | null; line?: Paint | null; lineW?: number; dash?: string | null; tail?: boolean; head?: boolean;
  rId?: string; src?: string; crop?: Crop | null; round?: string | null;
  blocks?: any[]; pad?: number[]; valign?: string;
}
export interface Art { w: number; h: number; items: ArtItem[]; rule?: string; }
export interface ShapeStyle {
  fill?: string; line?: string; lineW?: number; padL?: number; padR?: number; padT?: number; padB?: number;
  auto?: boolean; valign?: string; radius?: string; back?: string; rot?: number;
}

const num = (el: Element | null | undefined, name: string, d = 0) => { const v = parseInt(attr(el as Element, null, name) || "", 10); return isNaN(v) ? d : v; };

/** The colour of a fill or a line, or null when there is none. */
export function paintOf(el: Element | null, ctx: DocContext, own: Paint | null = null): Paint | null {
  if (!el) return null;
  const color = (c: Element | null): Paint | null => {
    if (!c) return null;
    const sub = (n: string) => { const e = child(c, NS.a, n); return e ? num(e, "val", 100000) : undefined; };
    let hex: string | null = null;
    if (c.localName === "srgbClr") hex = attr(c, null, "val");
    else if (c.localName === "sysClr") hex = attr(c, null, "lastClr") || "000000";
    else if (c.localName === "prstClr") hex = ({ black: "000000", white: "FFFFFF", red: "FF0000", blue: "0000FF", green: "008000", yellow: "FFFF00", gray: "808080", orange: "FFA500" } as Record<string, string>)[attr(c, null, "val") || ""] || "000000";
    else if (c.localName === "schemeClr") { const v = attr(c, null, "val") || "accent1"; if (v === "phClr") return own; hex = ctx.schemeColor(v, sub("lumMod"), sub("lumOff")); }
    if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
    const shade = sub("shade"), tint = sub("tint");
    if (shade !== undefined || tint !== undefined) {
      const f = (shade ?? tint!) / 100000;
      hex = [0, 2, 4].map((i) => { const v = parseInt(hex!.slice(i, i + 2), 16); return Math.round(shade !== undefined ? v * f : 255 - (255 - v) * f).toString(16).padStart(2, "0"); }).join("").toUpperCase();
    }
    return { color: hex, alpha: (sub("alpha") ?? 100000) / 100000 };
  };
  const COLORS = ["srgbClr", "schemeClr", "sysClr", "prstClr"];
  const first = (e: Element) => children(e).find((c) => COLORS.includes(c.localName)) || null;
  if (el.localName === "gradFill") {
    const stops = children(child(el, NS.a, "gsLst") || el).filter((g) => g.localName === "gs").sort((a, b) => num(a, "pos") - num(b, "pos"));
    const a = stops[0] && color(first(stops[0])), b = stops.length && color(first(stops[stops.length - 1]));
    if (!a) return null;
    const lin = child(el, NS.a, "lin");
    return b ? { ...a, to: b.color, angle: lin ? num(lin, "ang") / 60000 : 90 } : a;
  }
  if (el.localName === "pattFill") return color(first(child(el, NS.a, "fgClr") || el));
  return color(first(el));
}

const FILLS = ["solidFill", "gradFill", "pattFill", "blipFill", "noFill"];
const fillEl = (el: Element | null) => (el ? children(el).find((c) => c.namespaceURI === NS.a && FILLS.includes(c.localName)) || null : null);

/** Fill and line of a shape, from its own properties or its style. */
export function shapePaint(sp: Element, spPr: Element | null, ctx: DocContext, group: Element | null = null) {
  const style = children(sp).find((c) => c.localName === "style") || null, ref = (n: string) => { const e = style ? child(style, NS.a, n) : null; return e && attr(e, null, "idx") !== "0" ? e : null; };
  let own = fillEl(spPr);
  if (!own && spPr && child(spPr, NS.a, "grpFill")) own = fillEl(group);
  const fill = own ? (own.localName === "noFill" ? null : paintOf(own, ctx)) : paintOf(ref("fillRef"), ctx);
  const ln = spPr ? child(spPr, NS.a, "ln") : null, lnFill = fillEl(ln);
  const line = lnFill ? (lnFill.localName === "noFill" ? null : paintOf(lnFill, ctx)) : paintOf(ref("lnRef"), ctx);
  const dash = ln ? child(ln, NS.a, "prstDash") : null, end = (n: string) => { const e = ln ? child(ln, NS.a, n) : null; return !!e && !!attr(e, null, "type") && attr(e, null, "type") !== "none"; };
  return { fill, line, lineW: line ? Math.max(0.5, emuToPx(num(ln, "w", 9525))) : 0, dash: dash ? attr(dash, null, "val") : null, tail: end("tailEnd"), head: end("headEnd"), blip: own?.localName === "blipFill" ? own : null };
}

/** Outline of a preset or custom shape as an SVG path in a box of w × h. */
export function outline(spPr: Element | null, w: number, h: number): { path: string; open?: boolean; round?: string } {
  const f = (n: number) => fmt(n, 2), poly = (...p: number[][]) => "M" + p.map(([x, y]) => `${f(x * w)} ${f(y * h)}`).join("L") + "Z";
  const cust = spPr ? child(spPr, NS.a, "custGeom") : null, list = cust ? child(cust, NS.a, "pathLst") : null;
  if (list) {
    let d = "";
    for (const p of children(list)) {
      const pw = num(p, "w") || 1, ph = num(p, "h") || 1;
      let x = 0, y = 0;
      const pt = (e: Element) => { x = num(e, "x") / pw * w; y = num(e, "y") / ph * h; return `${f(x)} ${f(y)}`; };
      for (const c of children(p)) {
        const pts = children(c).filter((k) => k.localName === "pt");
        if (c.localName === "moveTo") d += "M" + pts.map(pt).join(" ");
        else if (c.localName === "lnTo") d += "L" + pts.map(pt).join(" ");
        else if (c.localName === "cubicBezTo") d += "C" + pts.map(pt).join(" ");
        else if (c.localName === "quadBezTo") d += "Q" + pts.map(pt).join(" ");
        else if (c.localName === "close") d += "Z";
        else if (c.localName === "arcTo") {
          const rx = num(c, "wR") / pw * w, ry = num(c, "hR") / ph * h, a = num(c, "stAng") / 60000 * Math.PI / 180, s = num(c, "swAng") / 60000 * Math.PI / 180;
          const cx = x - rx * Math.cos(a), cy = y - ry * Math.sin(a);
          x = cx + rx * Math.cos(a + s); y = cy + ry * Math.sin(a + s);
          d += `A${f(rx)} ${f(ry)} 0 ${Math.abs(s) > Math.PI ? 1 : 0} ${s > 0 ? 1 : 0} ${f(x)} ${f(y)}`;
        }
      }
    }
    if (d) return { path: d };
  }
  const geom = spPr ? child(spPr, NS.a, "prstGeom") : null, name = (geom && attr(geom, null, "prst")) || "rect";
  const av = geom ? child(geom, NS.a, "avLst") : null, adj = (n: string, d: number) => { const g = av ? children(av).find((e) => attr(e, null, "name") === n) : null, m = g ? /val\s+(-?\d+)/.exec(attr(g, null, "fmla") || "") : null; return (m ? +m[1] : d) / 100000; };
  const m = Math.min(w, h);
  switch (name) {
    case "ellipse": case "flowChartConnector": return { path: `M0 ${f(h / 2)}A${f(w / 2)} ${f(h / 2)} 0 1 1 ${f(w)} ${f(h / 2)}A${f(w / 2)} ${f(h / 2)} 0 1 1 0 ${f(h / 2)}Z`, round: "50%" };
    case "roundRect": case "flowChartAlternateProcess": case "flowChartTerminator": {
      const r = name === "flowChartTerminator" ? m / 2 : Math.min(0.5, adj("adj", 16667)) * m;
      return { path: `M${f(r)} 0H${f(w - r)}A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)}V${f(h - r)}A${f(r)} ${f(r)} 0 0 1 ${f(w - r)} ${f(h)}H${f(r)}A${f(r)} ${f(r)} 0 0 1 0 ${f(h - r)}V${f(r)}A${f(r)} ${f(r)} 0 0 1 ${f(r)} 0Z`, round: f(r) + "px" };
    }
    case "line": case "straightConnector1": return { path: `M0 0L${f(w)} ${f(h)}`, open: true };
    case "bentConnector3": { const x = adj("adj1", 50000) * w; return { path: `M0 0H${f(x)}V${f(h)}H${f(w)}`, open: true }; }
    case "curvedConnector3": return { path: `M0 0C${f(w / 2)} 0 ${f(w / 2)} ${f(h)} ${f(w)} ${f(h)}`, open: true };
    case "triangle": { const a = adj("adj", 50000); return { path: poly([a, 0], [1, 1], [0, 1]) }; }
    case "rtTriangle": return { path: poly([0, 0], [1, 1], [0, 1]) };
    case "diamond": case "flowChartDecision": return { path: poly([.5, 0], [1, .5], [.5, 1], [0, .5]) };
    case "parallelogram": case "flowChartInputOutput": { const a = Math.min(1, adj("adj", 25000) * m / w); return { path: poly([a, 0], [1, 0], [1 - a, 1], [0, 1]) }; }
    case "trapezoid": { const a = Math.min(.5, adj("adj", 25000) * m / w); return { path: poly([a, 0], [1 - a, 0], [1, 1], [0, 1]) }; }
    case "hexagon": { const a = Math.min(.5, adj("adj", 25000) * m / w); return { path: poly([a, 0], [1 - a, 0], [1, .5], [1 - a, 1], [a, 1], [0, .5]) }; }
    case "pentagon": return { path: poly([.5, 0], [1, .382], [.809, 1], [.191, 1], [0, .382]) };
    case "octagon": { const x = adj("adj", 29289) * m / w, y = adj("adj", 29289) * m / h; return { path: poly([x, 0], [1 - x, 0], [1, y], [1, 1 - y], [1 - x, 1], [x, 1], [0, 1 - y], [0, y]) }; }
    case "homePlate": { const a = adj("adj", 50000) * m / w; return { path: poly([0, 0], [1 - a, 0], [1, .5], [1 - a, 1], [0, 1]) }; }
    case "chevron": { const a = adj("adj", 50000) * m / w; return { path: poly([0, 0], [1 - a, 0], [1, .5], [1 - a, 1], [0, 1], [a, .5]) }; }
    case "plus": case "mathPlus": { const x = adj("adj", 25000) * m / w, y = adj("adj", 25000) * m / h; return { path: poly([x, 0], [1 - x, 0], [1 - x, y], [1, y], [1, 1 - y], [1 - x, 1 - y], [1 - x, 1], [x, 1], [x, 1 - y], [0, 1 - y], [0, y], [x, y]) }; }
    case "star5": return { path: poly(...Array.from({ length: 10 }, (_v, i) => { const r = i % 2 ? .2 : .5, t = -Math.PI / 2 + i * Math.PI / 5; return [.5 + r * Math.cos(t) * 1.05, .53 + r * Math.sin(t) * 1.05]; })) };
    case "rightArrow": case "leftArrow": case "upArrow": case "downArrow": {
      const side = name === "rightArrow" || name === "leftArrow", s = (1 - adj("adj1", 50000)) / 2, l = Math.min(1, adj("adj2", 50000) * m / (side ? w : h));
      const p = [[0, s], [1 - l, s], [1 - l, 0], [1, .5], [1 - l, 1], [1 - l, 1 - s], [0, 1 - s]];
      return { path: poly(...p.map(([a, b]) => (name === "rightArrow" ? [a, b] : name === "leftArrow" ? [1 - a, b] : name === "downArrow" ? [b, a] : [b, 1 - a]))) };
    }
    case "leftRightArrow": { const s = (1 - adj("adj1", 50000)) / 2, l = Math.min(.5, adj("adj2", 50000) * m / w); return { path: poly([0, .5], [l, 0], [l, s], [1 - l, s], [1 - l, 0], [1, .5], [1 - l, 1], [1 - l, 1 - s], [l, 1 - s], [l, 1]) }; }
    default: return { path: poly([0, 0], [1, 0], [1, 1], [0, 1]) };
  }
}

export function cropOf(blipFill: Element | null): Crop | null {
  const r = blipFill ? child(blipFill, NS.a, "srcRect") : null;
  if (!r) return null;
  const c = { l: num(r, "l") / 100000, t: num(r, "t") / 100000, r: num(r, "r") / 100000, b: num(r, "b") / 100000 };
  return (c.l || c.t || c.r || c.b) && c.l + c.r < 0.98 && c.t + c.b < 0.98 ? c : null;
}

/** Rotation in degrees and mirroring of an a:xfrm. */
export function turnOf(xfrm: Element | null): { rot: number; flipH: boolean; flipV: boolean } {
  return { rot: num(xfrm, "rot") / 60000, flipH: attr(xfrm as Element, null, "flipH") === "1", flipV: attr(xfrm as Element, null, "flipV") === "1" };
}

/** Is the text of a box laid out by the box, and how? */
export function bodyOf(bodyPr: Element | null): Pick<ShapeStyle, "padL" | "padR" | "padT" | "padB" | "valign" | "auto"> {
  const ins = (n: string, d: number) => { const v = bodyPr ? attr(bodyPr, null, n) : null; return v ? emuToPx(parseInt(v, 10)) * 0.75 : d; };
  const a = bodyPr ? attr(bodyPr, null, "anchor") : null;
  return { padL: ins("lIns", 7.2), padR: ins("rIns", 7.2), padT: ins("tIns", 3.6), padB: ins("bIns", 3.6), ...(a === "ctr" ? { valign: "center" } : a === "b" ? { valign: "end" } : {}), ...(bodyPr && child(bodyPr, NS.a, "spAutoFit") ? { auto: true } : {}) };
}

interface Reader { ctx: DocContext; picture(rId: string | null): { src: string } ; blocks(content: Element): any[]; }

/** A shape on its own or a group with everything in it. `w`, `h`: size on the page. */
export function readArt(root: Element, w: number, h: number, r: Reader): Art | null {
  const items: ArtItem[] = [];
  interface Space { x: number; y: number; sx: number; sy: number; cx: number; cy: number; }
  const one = (el: Element, s: Space, group: Element | null) => {
    const spPr = children(el).find((c) => c.localName === "spPr") || null, xfrm = spPr ? child(spPr, NS.a, "xfrm") : null;
    const off = xfrm ? child(xfrm, NS.a, "off") : null, ext = xfrm ? child(xfrm, NS.a, "ext") : null;
    const top = el === root;
    const box = top ? { x: 0, y: 0, w, h } : { x: s.x + (num(off, "x") - s.cx) * s.sx, y: s.y + (num(off, "y") - s.cy) * s.sy, w: num(ext, "cx") * s.sx, h: num(ext, "cy") * s.sy };
    const t = turnOf(xfrm), turn = { ...(t.rot ? { rot: t.rot } : {}), ...(t.flipH ? { flipH: true } : {}), ...(t.flipV ? { flipV: true } : {}) };
    if (el.localName === "pic") {
      const bf = children(el).find((c) => c.localName === "blipFill") || null, blip = bf ? child(bf, NS.a, "blip") : null, rId = blip ? attr(blip, NS.r, "embed") : null;
      items.push({ ...box, ...turn, rId: rId || undefined, src: r.picture(rId).src, crop: cropOf(bf), round: outline(spPr, box.w, box.h).round || null });
      return;
    }
    const p = shapePaint(el, spPr, r.ctx, group), o = outline(spPr, box.w, box.h);
    if (p.blip) { const blip = child(p.blip, NS.a, "blip"), rId = blip ? attr(blip, NS.r, "embed") : null; items.push({ ...box, ...turn, rId: rId || undefined, src: r.picture(rId).src, crop: cropOf(p.blip), round: o.round || null }); }
    if (p.fill && !o.open || p.line) items.push({ ...box, ...turn, path: o.path, fill: o.open ? null : p.fill, line: p.line, lineW: p.lineW, dash: p.dash, tail: p.tail, head: p.head });
    const txbx = descendant(el, NS.w, "txbxContent");
    if (txbx) {
      const b = bodyOf(children(el).find((c) => c.localName === "bodyPr") || null);
      items.push({ ...box, ...(t.rot ? { rot: t.rot } : {}), blocks: r.blocks(txbx), pad: [b.padT!, b.padR!, b.padB!, b.padL!], valign: b.valign });
    }
  };
  const all = (group: Element, s: Space, parentFill: Element | null) => {
    const pr = children(group).find((c) => c.localName === "grpSpPr") || null, fill = pr && fillEl(pr) ? pr : parentFill;
    for (const c of children(group)) {
      if (c.localName === "grpSp") {
        const x = child(children(c).find((k) => k.localName === "grpSpPr") || c, NS.a, "xfrm"), g = (n: string) => (x ? child(x, NS.a, n) : null);
        const sx = (num(g("ext"), "cx") / (num(g("chExt"), "cx") || 1)) * s.sx, sy = (num(g("ext"), "cy") / (num(g("chExt"), "cy") || 1)) * s.sy;
        all(c, { x: s.x + (num(g("off"), "x") - s.cx) * s.sx, y: s.y + (num(g("off"), "y") - s.cy) * s.sy, sx: sx || s.sx, sy: sy || s.sy, cx: num(g("chOff"), "x"), cy: num(g("chOff"), "y") }, fill);
      } else if (["wsp", "sp", "cxnSp", "pic"].includes(c.localName)) one(c, s, fill);
    }
  };
  if (["wgp", "wpc", "grpSp"].includes(root.localName)) {
    const pr = children(root).find((c) => c.localName === "grpSpPr") || null, x = pr ? child(pr, NS.a, "xfrm") : null, g = (n: string) => (x ? child(x, NS.a, n) : null);
    const cw = num(g("chExt"), "cx") || num(g("ext"), "cx"), ch = num(g("chExt"), "cy") || num(g("ext"), "cy"), unit = emuToPx(1);
    all(root, { x: 0, y: 0, sx: cw ? w / cw : unit, sy: ch ? h / ch : unit, cx: num(g("chOff"), "x"), cy: num(g("chOff"), "y") }, null);
  } else one(root, { x: 0, y: 0, sx: 1, sy: 1, cx: 0, cy: 0 }, null);
  return items.length ? { w, h, items } : null;
}

/** A VML shape without text: a rectangle, an oval, a line, or the line Word makes of three dashes. */
export function readVml(shape: Element, w: number, h: number): Art | null {
  const hex = (v: string | null, d: string) => { const m = /^#?([0-9a-f]{6}|[0-9a-f]{3})\b/i.exec(v || ""); return m ? (m[1].length === 3 ? m[1].replace(/./g, "$&$&") : m[1]).toUpperCase() : d; };
  const off = (n: string) => /^(f|false|0)$/i.test(attr(shape, null, n) || "");
  if (attr(shape, NS.o, "hr") === "t") return { w: 0, h: Math.max(1, h), items: [], rule: hex(attr(shape, null, "fillcolor"), "A0A0A0") };
  if (shape.localName === "line") {
    const p = (n: string) => (attr(shape, null, n) || "0,0").split(",").map((v) => cssLenToPx(v.trim()) || 0), [x1, y1] = p("from"), [x2, y2] = p("to");
    const W = Math.abs(x2 - x1), H = Math.abs(y2 - y1);
    return { w: Math.max(1, W), h: Math.max(1, H), items: [{ x: 0, y: 0, w: W, h: H, path: `M0 0L${fmt(W)} ${fmt(H)}`, flipV: (x2 - x1) * (y2 - y1) < 0, line: { color: hex(attr(shape, null, "strokecolor"), "000000"), alpha: 1 }, lineW: cssLenToPx(attr(shape, null, "strokeweight")) || 1 }] };
  }
  if (!["rect", "roundrect", "oval"].includes(shape.localName) || !w || !h) return null;
  const path = shape.localName === "oval" ? `M0 ${fmt(h / 2)}A${fmt(w / 2)} ${fmt(h / 2)} 0 1 1 ${fmt(w)} ${fmt(h / 2)}A${fmt(w / 2)} ${fmt(h / 2)} 0 1 1 0 ${fmt(h / 2)}Z` : `M0 0H${fmt(w)}V${fmt(h)}H0Z`;
  return { w, h, items: [{ x: 0, y: 0, w, h, path, fill: off("filled") ? null : { color: hex(attr(shape, null, "fillcolor"), "FFFFFF"), alpha: 1 }, line: off("stroked") ? null : { color: hex(attr(shape, null, "strokecolor"), "000000"), alpha: 1 }, lineW: cssLenToPx(attr(shape, null, "strokeweight")) || 1 }] };
}

const SVG = "http://www.w3.org/2000/svg";
let ids = 0;
/** One piece as an SVG element that fills its box. */
export function svgOf(it: ArtItem, css: (hex: string, line?: boolean) => string = (c) => "#" + c): SVGSVGElement {
  const svg = document.createElementNS(SVG, "svg"), make = (n: string, a: Record<string, string>, to: Element = svg) => { const e = document.createElementNS(SVG, n); for (const [k, v] of Object.entries(a)) e.setAttribute(k, v); to.appendChild(e); return e; };
  svg.setAttribute("viewBox", `0 0 ${fmt(Math.max(it.w, 0.1))} ${fmt(Math.max(it.h, 0.1))}`);
  svg.setAttribute("preserveAspectRatio", "none");
  svg.setAttribute("style", "position:absolute;left:0;top:0;width:100%;height:100%;overflow:visible;");
  let fill = it.fill ? css(it.fill.color) : "none";
  if (it.fill?.to) {
    const id = "omg" + ++ids, a = (it.fill.angle || 0) * Math.PI / 180, g = make("linearGradient", { id, x1: fmt(.5 - Math.cos(a) / 2), y1: fmt(.5 - Math.sin(a) / 2), x2: fmt(.5 + Math.cos(a) / 2), y2: fmt(.5 + Math.sin(a) / 2) });
    make("stop", { offset: "0", "stop-color": css(it.fill.color) }, g); make("stop", { offset: "1", "stop-color": css(it.fill.to) }, g);
    fill = `url(#${id})`;
  }
  const w = it.lineW || 1, dash = it.line && it.dash && it.dash !== "solid" ? (/^(sys)?dot$/i.test(it.dash) ? [1, 2] : /lg/.test(it.dash) ? [8, 3] : [4, 3]).map((n) => fmt(n * w)).join(" ") : null;
  make("path", { d: it.path || "", fill, "fill-rule": "evenodd", ...(it.fill && it.fill.alpha < 1 ? { "fill-opacity": fmt(it.fill.alpha) } : {}), ...(it.line ? { stroke: css(it.line.color, true), "stroke-width": fmt(w), ...(it.line.alpha < 1 ? { "stroke-opacity": fmt(it.line.alpha) } : {}) } : {}), ...(dash ? { "stroke-dasharray": dash } : {}) });
  if (it.line && (it.tail || it.head)) {
    // Arrow heads point along the line, which runs from corner to corner.
    const L = Math.hypot(it.w, it.h) || 1, ux = it.w / L, uy = it.h / L, s = Math.max(5, w * 3.5);
    const arrow = (x: number, y: number, d: number) => make("path", { d: `M${fmt(x)} ${fmt(y)}L${fmt(x - d * s * ux - s * uy / 2)} ${fmt(y - d * s * uy + s * ux / 2)}L${fmt(x - d * s * ux + s * uy / 2)} ${fmt(y - d * s * uy - s * ux / 2)}Z`, fill: css(it.line!.color, true) });
    if (it.tail) arrow(it.w, it.h, 1);
    if (it.head) arrow(0, 0, -1);
  }
  return svg;
}
