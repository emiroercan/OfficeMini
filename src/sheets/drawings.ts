// Pictures, shapes and charts that lie over the cells, and pictures that stand in a cell. The drawing
// part of the file stays the source: it is read into plain data for the grid, and every change edits its
// XML, so what we do not show (effects, links, charts) is kept. Charts are shown as a frame only.
import { Workbook, Sheet, Cell } from "./model";
import { Entry } from "./edit";
import { sheetParts, relsPartOf } from "./blocks";
import { Package, parseRels, resolveTarget, mimeForExt } from "../docx/zip";
import { NS, parseXml, attr, child, children, escapeXml } from "../docx/xml";
import { Crop, ArtItem, cropOf, turnOf, outline, readArt } from "../docx/shapes";
import { emfToDataUrl } from "../docx/images";
import type { DocContext } from "../docx/styles";

const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
export const EMU = 9525;

/** A corner: a cell and how far into it, in px at 100%. */
export interface Corner { c: number; dx: number; r: number; dy: number; }
export interface Anchor { from: Corner | null; to: Corner | null; pos: { x: number; y: number } | null; size: { w: number; h: number } | null; }
export interface TextLine { text: string; size: number; bold: boolean; italic: boolean; color: string | null; align: string; }
export interface Shape {
  kind: "picture" | "shape" | "chart";
  anchor: Anchor;
  name: string;
  media: string | null;       // part with the picture
  crop: Crop | null; rot: number; flipH: boolean; flipV: boolean; round: string | null;
  size: { w: number; h: number };              // as the file says, for shapes drawn from their own measures
  art: ArtItem[]; text: TextLine[]; valign: string;
}
export interface Box { x: number; y: number; w: number; h: number; }

// ---- reading ---------------------------------------------------------------------

export function drawingPart(wb: Workbook, sheet: Sheet): string | null { return sheetParts(wb, sheet, "drawing")[0]?.part || null; }

const cache = new WeakMap<Uint8Array, { rels: Uint8Array | undefined; shapes: Shape[] }>();
const NONE: Shape[] = [];
/** What lies on the sheet, from back to front. The place in the list is the place among the anchors of the part. */
export function shapesOf(wb: Workbook, sheet: Sheet): Shape[] {
  const part = drawingPart(wb, sheet), bytes = part ? wb.pkg.get(part) : undefined;
  if (!part || !bytes) return NONE;
  const rels = wb.pkg.get(relsPartOf(part)), known = cache.get(bytes);
  if (known && known.rels === rels) return known.shapes;
  let shapes: Shape[] = [];
  try { shapes = anchorsOf(parseXml(wb.pkg.text(part)!)).map((a) => readAnchor(wb, part, a)); } catch (e) { console.warn("drawing", e); }
  cache.set(bytes, { rels, shapes });
  return shapes;
}

const anchorsOf = (doc: Document) => children(doc.documentElement).filter((e) => /^(twoCell|oneCell|absolute)Anchor$/.test(e.localName));
const sub = (el: Element | null | undefined, name: string) => (el ? children(el).find((c) => c.localName === name) || null : null);
const int = (el: Element | null, name: string) => parseInt((el && attr(el, null, name)) || "", 10) || 0;
const textNum = (el: Element | null, name: string) => parseInt(sub(el, name)?.textContent || "", 10) || 0;
/** The object inside an anchor; newer kinds are wrapped with a fallback. */
function objectOf(anchor: Element): Element | null {
  for (const e of children(anchor)) {
    if (e.localName === "AlternateContent") { const c = sub(e, "Choice"), f = sub(e, "Fallback"), inner = (c && children(c)[0]) || (f && children(f)[0]); if (inner) return inner; }
    if (["pic", "sp", "grpSp", "graphicFrame", "cxnSp", "contentPart"].includes(e.localName)) return e;
  }
  return null;
}

function readAnchor(wb: Workbook, part: string, a: Element): Shape {
  const corner = (n: string): Corner | null => { const e = sub(a, n); return e ? { c: textNum(e, "col"), dx: textNum(e, "colOff") / EMU, r: textNum(e, "row"), dy: textNum(e, "rowOff") / EMU } : null; };
  const o = objectOf(a), spPr = sub(o, "spPr") || sub(o, "grpSpPr"), xfrm = child(spPr, NS.a, "xfrm"), xe = child(xfrm, NS.a, "ext"), own = { w: int(xe, "cx") / EMU, h: int(xe, "cy") / EMU };
  const ext = sub(a, "ext"), pos = sub(a, "pos"), to = corner("to"), keeps = attr(a, null, "editAs") === "oneCell" || attr(a, null, "editAs") === "absolute";
  const size = ext ? { w: int(ext, "cx") / EMU, h: int(ext, "cy") / EMU } : keeps && own.w > 0 && own.h > 0 && !(int(xfrm, "rot") % 21600000) ? own : null;
  const nv = o ? children(o).find((e) => /^nv.*Pr$/.test(e.localName)) || null : null, t = turnOf(xfrm);
  const shape: Shape = {
    kind: "shape", anchor: { from: corner("from"), to: size ? null : to, pos: pos ? { x: int(pos, "x") / EMU, y: int(pos, "y") / EMU } : null, size }, name: attr(sub(nv, "cNvPr"), null, "name") || "",
    media: null, crop: null, ...t, round: null, size: own, art: [], text: [], valign: "start",
  };
  if (!o) return shape;
  const rels = parseRels(wb.pkg.text(relsPartOf(part))), media = (id: string | null) => { const r = id ? rels.get(id) : undefined; return r && r.mode !== "External" ? resolveTarget(part, r.target) : null; };
  if (o.localName === "pic") {
    const fill = sub(o, "blipFill");
    shape.kind = "picture"; shape.media = media(attr(child(fill, NS.a, "blip"), NS.r, "embed")); shape.crop = cropOf(fill);
    shape.round = outline(spPr, 100, 100).round || null;
  } else if (o.localName === "graphicFrame" || o.localName === "contentPart") shape.kind = "chart";
  else {
    const ctx = { schemeColor: (name: string, mod?: number, off?: number) => scheme(wb, name, mod, off) } as unknown as DocContext;
    const art = own.w || own.h ? readArt(o, own.w, own.h, { ctx, picture: (id) => ({ src: media(id) || "" }), blocks: () => [] }) : null;
    shape.art = art?.items.map((i) => (o.localName === "grpSp" ? i : { ...i, rot: undefined, flipH: undefined, flipV: undefined })) || [];   // the turn of the whole is ours
    const body = sub(o, "txBody"), anchor = body && attr(sub(body, "bodyPr"), null, "anchor");
    if (body) { shape.text = linesOf(wb, body); shape.valign = anchor === "ctr" ? "center" : anchor === "b" ? "end" : "start"; }
  }
  return shape;
}

const SCHEME = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
function scheme(wb: Workbook, name: string, mod?: number, off?: number): string | null {
  const hex = wb.themeColors[SCHEME.indexOf(({ tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" } as Record<string, string>)[name] || name)];
  if (!hex) return null;
  const m = (mod ?? 100000) / 100000, o = (off ?? 0) / 100000;
  return [0, 2, 4].map((i) => Math.max(0, Math.min(255, Math.round(parseInt(hex.slice(i, i + 2), 16) * m + 255 * o))).toString(16).padStart(2, "0")).join("").toUpperCase();
}
function linesOf(wb: Workbook, body: Element): TextLine[] {
  const out: TextLine[] = [];
  for (const p of children(body, NS.a, "p")) {
    const runs = children(p, NS.a, "r"), pr = child(runs[0], NS.a, "rPr"), fill = child(pr, NS.a, "solidFill"), c = fill && children(fill)[0];
    const color = !c ? null : c.localName === "srgbClr" ? attr(c, null, "val") : c.localName === "schemeClr" ? scheme(wb, attr(c, null, "val") || "tx1") : null;
    const text = runs.map((r) => child(r, NS.a, "t")?.textContent || "").join("");
    out.push({ text, size: (int(pr, "sz") || 1100) / 100, bold: !!pr && attr(pr, null, "b") === "1", italic: !!pr && attr(pr, null, "i") === "1", color, align: attr(child(p, NS.a, "pPr"), null, "algn") || "l" });
  }
  while (out.length && !out[out.length - 1].text) out.pop();
  return out;
}

// ---- pictures in cells --------------------------------------------------------------

const inCells = new WeakMap<Workbook, (string | null)[]>();
/** The picture that is the value of a cell ("Place in cell"), as the part it is in. */
export function cellPicture(wb: Workbook, cell: Cell | undefined): string | null {
  if (!cell?.vm || cell.f !== undefined) return null;
  let list = inCells.get(wb);
  if (!list) { try { list = readCellPictures(wb.pkg); } catch (e) { console.warn("pictures in cells", e); list = []; } inCells.set(wb, list); }
  return list[cell.vm - 1] || null;
}
/** vm on the cell → a value in metadata.xml → a rich value → a relationship → the picture. */
function readCellPictures(pkg: Package): (string | null)[] {
  const doc = (part: string) => { const t = pkg.text("xl/" + part); return t ? parseXml(t).documentElement : null; };
  const meta = doc("metadata.xml"), values = doc("richData/rdrichvalue.xml"), kinds = doc("richData/rdrichvaluestructure.xml"), links = doc("richData/richValueRel.xml");
  if (!meta || !values || !kinds || !links) return [];
  const types = children(sub(meta, "metadataTypes")).map((t) => attr(t, null, "name")), future = children(meta).filter((e) => e.localName === "futureMetadata").find((e) => attr(e, null, "name") === "XLRICHVALUE");
  const rich = future ? children(future).map((bk) => { const b = Array.from(bk.getElementsByTagName("*")).find((e) => e.localName === "rvb"); return b ? int(b, "i") : -1; }) : [];
  const rvs = children(values), at = children(kinds).map((s) => children(s).findIndex((k) => attr(k, null, "n") === "_rvRel:LocalImageIdentifier"));
  const ids = children(links).map((r) => attr(r, NS.r, "id")), part = "xl/richData/richValueRel.xml", rels = parseRels(pkg.text(relsPartOf(part)));
  return children(sub(meta, "valueMetadata")).map((bk) => {
    const rc = children(bk).find((e) => types[int(e, "t") - 1] === "XLRICHVALUE"), rv = rc && rvs[rich[int(rc, "v")]], k = rv ? at[int(rv, "s")] : -1;
    const n = rv && k >= 0 ? parseInt(children(rv)[k]?.textContent || "", 10) : -1, rel = rels.get(ids[n] || "");
    return rel ? resolveTarget(part, rel.target) : null;
  });
}

// ---- loading ------------------------------------------------------------------------

export interface Loaded { img: HTMLImageElement; url: string; ok: boolean; small: Map<number, HTMLCanvasElement>; }
const loaded = new Map<Uint8Array, Loaded | null>();
/** The picture in a part, being loaded on first use; `ready` is called once it can be drawn. Null when it cannot be shown. */
export function pictureOf(wb: Workbook, part: string, ready: () => void): Loaded | null {
  const bytes = wb.pkg.get(part);
  if (!bytes) return null;
  const known = loaded.get(bytes);
  if (known !== undefined) return known;
  const ext = part.split(".").pop()!.toLowerCase(), url = ext === "emf" || ext === "wmf" ? emfToDataUrl(bytes, ext) : URL.createObjectURL(new Blob([bytes as BlobPart], { type: mimeForExt(ext) }));
  if (!url) { loaded.set(bytes, null); return null; }
  const l: Loaded = { img: new Image(), url, ok: false, small: new Map() };
  loaded.set(bytes, l);
  l.img.onload = () => { l.ok = true; ready(); };
  l.img.onerror = () => { loaded.set(bytes, null); ready(); };
  l.img.src = url;
  return l;
}
/** Another workbook takes the place of this one. */
export function releasePictures() { for (const l of loaded.values()) if (l) URL.revokeObjectURL(l.url); loaded.clear(); }

/** What to draw for a picture shown `w` px wide: a copy near that size when the original is far larger, as scaling a photo in every frame is slow. */
export function sized(l: Loaded, w: number): { src: CanvasImageSource; w: number; h: number } {
  const nw = l.img.naturalWidth || 300, nh = l.img.naturalHeight || 150;
  let step = 64; while (step < w) step *= 2;
  if (step * 1.5 >= nw) return { src: l.img, w: nw, h: nh };
  let c = l.small.get(step);
  if (!c) {
    c = document.createElement("canvas"); c.width = step; c.height = Math.max(1, Math.round((nh * step) / nw));
    const g = c.getContext("2d"); if (!g) return { src: l.img, w: nw, h: nh };
    g.imageSmoothingQuality = "high"; g.drawImage(l.img, 0, 0, c.width, c.height);
    l.small.set(step, c);
  }
  return { src: c, w: c.width, h: c.height };
}

// ---- changing -----------------------------------------------------------------------

/** Undo for parts of the package: only those that differ are put back. */
export function partsEntry(wb: Workbook, label: string, mutate: () => void): Entry {
  const before = new Map(wb.pkg.parts); mutate(); const after = new Map(wb.pkg.parts);
  const names = new Set([...before.keys(), ...after.keys()].filter((n) => before.get(n) !== after.get(n)));
  const go = (to: Map<string, Uint8Array>) => { for (const n of names) { const b = to.get(n); if (b) wb.pkg.parts.set(n, b); else wb.pkg.parts.delete(n); } };
  return { label, undo() { go(before); }, redo() { go(after); } };
}

export const free = (taken: (n: string) => boolean, name: (i: number) => string) => { let i = 1; while (taken(name(i))) i++; return name(i); };
export function addContentType(pkg: Package, what: "Default" | "Override", key: string, type: string) {
  const part = "[Content_Types].xml", at = what === "Default" ? `Extension="${key}"` : `PartName="/${key}"`;
  const ct = pkg.text(part) || XML + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>';
  if (new RegExp(`<${what}\\b[^>]*${at.replace(/[.[\]/]/g, "\\$&")}`, "i").test(ct)) { if (!pkg.has(part)) pkg.setText(part, ct); return; }
  const el = `<${what} ${at} ContentType="${type}"/>`;
  pkg.setText(part, what === "Default" ? ct.replace(/<Types\b[^>]*>/, (m) => m + el) : ct.replace(/<\/Types>\s*$/, el + "</Types>"));
}
/** Add a relationship to `part`; returns its id. */
export function addRel(pkg: Package, part: string, type: string, target: string): string {
  const rels = relsPartOf(part), xml = (pkg.text(rels) || XML + `<Relationships xmlns="${RELS}"></Relationships>`).replace(/<Relationships\b([^>]*)\/>/, "<Relationships$1></Relationships>");
  const taken = parseRels(xml), id = free((n) => taken.has(n), (i) => "rId" + i);
  pkg.setText(rels, xml.replace(/<\/Relationships>\s*$/, `<Relationship Id="${id}" Type="${REL}/${type}" Target="${escapeXml(target)}"/></Relationships>`));
  return id;
}
/** A sheet made in this session gets its part when it is saved; something that hangs on the part needs its name now. */
export function ensurePart(wb: Workbook, sheet: Sheet): string {
  if (!sheet.part) sheet.part = free((n) => wb.pkg.has(n) || wb.sheets.some((s) => s.part === n), (i) => `xl/worksheets/sheet${i}.xml`);
  return sheet.part;
}
/** The drawing part of a sheet, made when there is none. That is no step to undo: an empty drawing does no harm, a missing one breaks the file. */
function ensureDrawing(wb: Workbook, sheet: Sheet): string {
  const have = drawingPart(wb, sheet);
  if (have && wb.pkg.has(have)) return have;
  const pkg = wb.pkg, part = free((n) => pkg.has(n), (i) => `xl/drawings/drawing${i}.xml`);
  pkg.setText(part, XML + `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${NS.a}"></xdr:wsDr>`);
  addContentType(pkg, "Override", part, "application/vnd.openxmlformats-officedocument.drawing+xml");
  addRel(pkg, ensurePart(wb, sheet), "drawing", "../drawings/" + part.split("/").pop());
  linkDrawing(wb, sheet);
  return part;
}
/** The sheet has to name its drawing. An undo that goes back before the first picture takes the name away again. */
export function linkDrawing(wb: Workbook, sheet: Sheet) {
  const rel = sheetParts(wb, sheet, "drawing")[0];
  if (!rel || !wb.pkg.has(rel.part) || sheet.rawBlocks.some((b) => b.name === "drawing")) return;
  sheet.rawBlocks = [...sheet.rawBlocks, { name: "drawing", xml: `<drawing xmlns:r="${REL}" r:id="${rel.id}"/>` }];
  sheet.dirty = true;
}

function editDrawing(wb: Workbook, sheet: Sheet, label: string, f: (doc: Document, anchors: Element[], part: string) => void): Entry {
  const part = ensureDrawing(wb, sheet);
  return partsEntry(wb, label, () => {
    const doc = parseXml(wb.pkg.text(part)!);
    f(doc, anchorsOf(doc), part);
    wb.pkg.setText(part, XML + new XMLSerializer().serializeToString(doc.documentElement));
  });
}

const cornerXml = (tag: string, c: Corner) => `<xdr:${tag}><xdr:col>${c.c}</xdr:col><xdr:colOff>${Math.round(c.dx * EMU)}</xdr:colOff><xdr:row>${c.r}</xdr:row><xdr:rowOff>${Math.round(c.dy * EMU)}</xdr:rowOff></xdr:${tag}>`;
/** A piece of drawing XML as nodes of `doc`. */
function fragment(doc: Document, xml: string): Element {
  return doc.importNode(parseXml(`<w xmlns:xdr="${XDR}" xmlns:a="${NS.a}" xmlns:r="${REL}">${xml}</w>`).documentElement.firstElementChild!, true);
}

/** Where a shape stands after it was moved or resized: its corners, and its size in px at 100%. */
export interface Placement { from: Corner; to: Corner; w: number; h: number; x: number; y: number; }
export function placeShape(wb: Workbook, sheet: Sheet, i: number, p: Placement, label = "Move picture"): Entry {
  return editDrawing(wb, sheet, label, (doc, anchors) => {
    const a = anchors[i]; if (!a) return;
    const swap = (name: string, xml: string) => { const old = sub(a, name); if (old) a.replaceChild(fragment(doc, xml), old); };
    swap("from", cornerXml("from", p.from)); swap("to", cornerXml("to", p.to));
    const set = (e: Element | null, v: Record<string, number>) => { if (e) for (const [k, n] of Object.entries(v)) e.setAttribute(k, String(Math.round(n * EMU))); };
    set(sub(a, "ext"), { cx: p.w, cy: p.h }); set(sub(a, "pos"), { x: p.x, y: p.y });
    const o = objectOf(a), x = sub(sub(o, "spPr") || sub(o, "grpSpPr") || o, "xfrm");
    set(sub(x, "off"), { x: p.x, y: p.y }); if (o?.localName !== "graphicFrame") set(sub(x, "ext"), { cx: p.w, cy: p.h });
  });
}
export function removeShape(wb: Workbook, sheet: Sheet, i: number, label = "Delete picture"): Entry {
  return editDrawing(wb, sheet, label, (_doc, anchors, part) => {
    const a = anchors[i]; if (!a) return;
    const ids = new Set<string>(); for (const e of [a, ...Array.from(a.getElementsByTagName("*"))]) for (const at of Array.from(e.attributes)) if (at.namespaceURI === NS.r) ids.add(at.value);
    a.parentNode!.removeChild(a);
    // Its picture goes with it, unless something else on the sheet or in the file uses it.
    const rest = new XMLSerializer().serializeToString(_doc), rels = relsPartOf(part);
    for (const id of ids) if (!rest.includes(`"${id}"`)) {
      const xml = wb.pkg.text(rels), rel = parseRels(xml).get(id); if (!xml || !rel) continue;
      wb.pkg.setText(rels, xml.replace(new RegExp(`<Relationship\\b(?=[^>]*\\sId="${id}")[^>]*?(?:/>|>\\s*</Relationship>)`), ""));
      const target = resolveTarget(part, rel.target);
      if (/\/media\//.test(target) && !usesPart(wb.pkg, target)) wb.pkg.delete(target);
    }
  });
}
const usesPart = (pkg: Package, target: string) => { const file = target.split("/").pop()!; for (const n of pkg.parts.keys()) if (n.endsWith(".rels") && pkg.text(n)!.includes("/" + file)) return true; return false; };

/** Put the shape before or behind all others. */
export function orderShape(wb: Workbook, sheet: Sheet, i: number, front: boolean): Entry {
  return editDrawing(wb, sheet, front ? "Bring to front" : "Send to back", (_doc, anchors) => {
    const a = anchors[i], root = a?.parentNode; if (!root) return;
    if (front) root.appendChild(a); else root.insertBefore(a, anchors[0]);
  });
}

const CLEAN: Record<string, string> = { jpg: "jpeg", jpe: "jpeg" };
/** Put a picture on the sheet. `like`: the crop, turn and look of the one it is a copy of. */
export function addPicture(wb: Workbook, sheet: Sheet, bytes: Uint8Array, ext: string, p: Placement, name = "", label = "Insert picture", like: Shape | null = null): Entry {
  ensureDrawing(wb, sheet);
  return editDrawing(wb, sheet, label, (doc, anchors, part) => {
    const e = CLEAN[ext] || ext, pkg = wb.pkg;
    let media = ""; for (const [n, b] of pkg.parts) if (/^xl\/media\//.test(n) && b.length === bytes.length && n.endsWith("." + e) && b.every((v, i) => v === bytes[i])) { media = n; break; }
    if (!media) { media = free((n) => pkg.has(n), (i) => `xl/media/image${i}.${e}`); pkg.set(media, bytes); }
    addContentType(pkg, "Default", e, mimeForExt(e));
    const rel = Array.from(parseRels(pkg.text(relsPartOf(part))).values()).find((r) => resolveTarget(part, r.target) === media), rId = rel?.id || addRel(pkg, part, "image", "../media/" + media.split("/").pop());
    let id = 1; for (const x of Array.from(doc.getElementsByTagName("*"))) if (x.localName === "cNvPr") id = Math.max(id, int(x, "id") + 1);
    const c = like?.crop, n = (v: number) => Math.round(v * 100000), turn = like ? `${like.rot ? ` rot="${Math.round(like.rot * 60000)}"` : ""}${like.flipH ? ' flipH="1"' : ""}${like.flipV ? ' flipV="1"' : ""}` : "";
    doc.documentElement.appendChild(fragment(doc, `<xdr:twoCellAnchor editAs="oneCell">${cornerXml("from", p.from)}${cornerXml("to", p.to)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${anchors.length + 1}" descr="${escapeXml(name)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`
      + `<xdr:blipFill><a:blip r:embed="${rId}"/>${c ? `<a:srcRect l="${n(c.l)}" t="${n(c.t)}" r="${n(c.r)}" b="${n(c.b)}"/>` : ""}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm${turn}><a:off x="${Math.round(p.x * EMU)}" y="${Math.round(p.y * EMU)}"/><a:ext cx="${Math.round(p.w * EMU)}" cy="${Math.round(p.h * EMU)}"/></a:xfrm>`
      + `<a:prstGeom prst="${like?.round === "50%" ? "ellipse" : like?.round ? "roundRect" : "rect"}"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`));
  });
}

/** The pictures of a sheet for its copy. Charts are left out: each needs parts of its own. */
export function copyDrawing(wb: Workbook, from: Sheet, to: Sheet) {
  const src = drawingPart(wb, from), text = src && wb.pkg.text(src);
  if (!src || !text) return;
  const doc = parseXml(text), rels = wb.pkg.text(relsPartOf(src));
  for (const a of anchorsOf(doc)) { const o = objectOf(a); if (!o || o.localName === "graphicFrame" || o.localName === "contentPart") a.parentNode!.removeChild(a); }
  if (!anchorsOf(doc).length) return;
  const part = ensureDrawing(wb, to);
  wb.pkg.setText(part, XML + new XMLSerializer().serializeToString(doc.documentElement));
  if (rels) wb.pkg.setText(relsPartOf(part), rels.replace(/<Relationship\b[^>]*Type="[^"]*\/(?:chart|chartEx|diagram\w+)"[^>]*?(?:\/>|>\s*<\/Relationship>)/g, ""));
}

// ---- drawing on the canvas --------------------------------------------------------------

/** Draw a shape into `b`, given in px at the zoom `z`. */
export function paintShape(ctx: CanvasRenderingContext2D, wb: Workbook, s: Shape, b: Box, z: number, dpr: number, ready: () => void) {
  if (b.w < 0.5 && b.h < 0.5) return;
  ctx.save();
  if (s.rot || s.flipH || s.flipV) { ctx.translate(b.x + b.w / 2, b.y + b.h / 2); ctx.rotate((s.rot * Math.PI) / 180); ctx.scale(s.flipH ? -1 : 1, s.flipV ? -1 : 1); ctx.translate(-b.x - b.w / 2, -b.y - b.h / 2); }
  if (s.kind === "chart") frame(ctx, b, "Chart" + (s.name ? ": " + s.name : ""), z);
  else if (s.kind === "picture") paintPicture(ctx, wb, s.media, b, s.crop, s.round, z, dpr, ready);
  else {
    const kx = s.size.w ? b.w / s.size.w : z, ky = s.size.h ? b.h / s.size.h : z;
    for (const it of s.art) {
      const r: Box = { x: b.x + it.x * kx, y: b.y + it.y * ky, w: it.w * kx, h: it.h * ky };
      ctx.save();
      if (it.rot || it.flipH || it.flipV) { ctx.translate(r.x + r.w / 2, r.y + r.h / 2); ctx.rotate(((it.rot || 0) * Math.PI) / 180); ctx.scale(it.flipH ? -1 : 1, it.flipV ? -1 : 1); ctx.translate(-r.x - r.w / 2, -r.y - r.h / 2); }
      if (it.path) {
        const path = new Path2D(); path.addPath(new Path2D(it.path), new DOMMatrix([kx, 0, 0, ky, r.x, r.y]));
        if (it.fill) { ctx.globalAlpha = it.fill.alpha; ctx.fillStyle = "#" + it.fill.color; ctx.fill(path, "evenodd"); }
        if (it.line) { ctx.globalAlpha = it.line.alpha; ctx.strokeStyle = "#" + it.line.color; ctx.lineWidth = Math.max(0.5, (it.lineW || 1) * z); if (it.dash && it.dash !== "solid") ctx.setLineDash([4 * z, 3 * z]); ctx.stroke(path); }
      } else if (it.src) paintPicture(ctx, wb, it.src, r, it.crop || null, it.round || null, z, dpr, ready);
      ctx.restore();
    }
    paintText(ctx, s, b, z);
  }
  ctx.restore();
}

export function paintPicture(ctx: CanvasRenderingContext2D, wb: Workbook, part: string | null, b: Box, crop: Crop | null, round: string | null, z: number, dpr: number, ready: () => void) {
  const l = part ? pictureOf(wb, part, ready) : null;
  if (!l) { frame(ctx, b, "Picture", z); return; }
  if (!l.ok) return;
  const c = crop || { l: 0, t: 0, r: 0, b: 0 }, fx = 1 - c.l - c.r, fy = 1 - c.t - c.b, im = sized(l, (b.w * dpr) / fx);
  ctx.save();
  if (round) { ctx.beginPath(); if (round === "50%") ctx.ellipse(b.x + b.w / 2, b.y + b.h / 2, b.w / 2, b.h / 2, 0, 0, Math.PI * 2); else ctx.roundRect(b.x, b.y, b.w, b.h, Math.min(b.w, b.h) * 0.1667); ctx.clip(); }
  ctx.imageSmoothingQuality = "high";
  // A crop may be negative: then there is an empty margin round the picture.
  const sx = Math.max(0, c.l), sy = Math.max(0, c.t), ex = Math.min(1, 1 - c.r), ey = Math.min(1, 1 - c.b);
  try { ctx.drawImage(im.src, sx * im.w, sy * im.h, (ex - sx) * im.w, (ey - sy) * im.h, b.x + ((sx - c.l) / fx) * b.w, b.y + ((sy - c.t) / fy) * b.h, ((ex - sx) / fx) * b.w, ((ey - sy) / fy) * b.h); } catch { /* an SVG without a size */ }
  ctx.restore();
}
function frame(ctx: CanvasRenderingContext2D, b: Box, label: string, z: number) {
  ctx.fillStyle = "rgba(128,134,139,0.10)"; ctx.fillRect(b.x, b.y, b.w, b.h);
  ctx.strokeStyle = "rgba(128,134,139,0.7)"; ctx.lineWidth = 1; ctx.setLineDash([4, 3]); ctx.strokeRect(b.x + 0.5, b.y + 0.5, Math.max(0, b.w - 1), Math.max(0, b.h - 1)); ctx.setLineDash([]);
  ctx.beginPath(); ctx.rect(b.x, b.y, b.w, b.h); ctx.clip();
  ctx.fillStyle = "#80868b"; ctx.font = `${12 * z}px sans-serif`; ctx.textAlign = "center"; ctx.textBaseline = "middle"; ctx.fillText(label, b.x + b.w / 2, b.y + b.h / 2);
}
function paintText(ctx: CanvasRenderingContext2D, s: Shape, b: Box, z: number) {
  if (!s.text.length) return;
  const padX = 9.6 * z, padY = 4.8 * z, w = Math.max(1, b.w - 2 * padX), rows: { t: TextLine; text: string; h: number }[] = [];
  const font = (t: TextLine) => `${t.italic ? "italic " : ""}${t.bold ? "bold " : ""}${(t.size * z * 96) / 72}px Calibri,Carlito,sans-serif`;
  for (const t of s.text) {
    ctx.font = font(t); const h = ((t.size * z * 96) / 72) * 1.22; let cur = "";
    for (const word of t.text.split(/(\s+)/)) { if (cur && ctx.measureText(cur + word).width > w) { rows.push({ t, text: cur.trimEnd(), h }); cur = word.trimStart(); } else cur += word; }
    rows.push({ t, text: cur, h });
  }
  const total = rows.reduce((a, r) => a + r.h, 0);
  let y = s.valign === "center" ? b.y + (b.h - total) / 2 : s.valign === "end" ? b.y + b.h - padY - total : b.y + padY;
  ctx.beginPath(); ctx.rect(b.x, b.y, b.w, b.h); ctx.clip(); ctx.textBaseline = "alphabetic";
  for (const r of rows) {
    ctx.font = font(r.t); ctx.fillStyle = r.t.color ? "#" + r.t.color : "#000000"; ctx.textAlign = r.t.align === "ctr" ? "center" : r.t.align === "r" ? "right" : "left";
    ctx.fillText(r.text, r.t.align === "ctr" ? b.x + b.w / 2 : r.t.align === "r" ? b.x + b.w - padX : b.x + padX, y + r.h * 0.8); y += r.h;
  }
}
