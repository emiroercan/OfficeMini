// ProseMirror document -> document.xml (+ package updates). Untouched XML is
// re-emitted verbatim; only properties the editor can change are patched, and
// they are patched into the original property elements (schema order kept).
import { Node as PMNode, Mark } from "prosemirror-model";
import { schema, SectProps } from "../schema";
import { NS, parseXml, child, children, wattr, serialize, escapeXml, escapeXmlText, NO_BREAK_HYPHEN, SOFT_HYPHEN } from "./xml";
import { Package, parseRels, resolveTarget, mimeForExt, Relationship, REL_TYPES } from "./zip";
import { ctx, NumLevel, AbstractNum, NumDef } from "./styles";
import { parsePPr, parseRPr, parseTcPr, parseTrPr, parseTblPr, ParaProps, RunProps, RowProps, CellProps, TableProps, Border } from "./props";
import { pxToEmu, pxToTwips, fmt } from "./units";
import { parseSectPr, enclose, LoadedDoc, SdtInfo } from "./parse";
import { TableMap } from "prosemirror-tables";
import { editPicture, placeDrawing, sizeBox } from "./place";

const PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"];
const RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"];
const TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"];
const TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"];

const TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange"];
const SECTPR_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

const MAIN_TYPES: Record<string, string> = {
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
  dotx: "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
  docm: "application/vnd.ms-word.document.macroEnabled.main+xml",
  dotm: "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
};

const REQUIRED_DECLS: Record<string, string> = {
  w: NS.w, r: NS.r, wp: NS.wp, a: NS.a, pic: NS.pic, mc: NS.mc, v: NS.v, o: NS.o,
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  wps: NS.wps, wpg: NS.wpg,
  wp14: "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
};

/** Fragment (re)parsing with the document's namespace declarations in scope. */
class Frag {
  private wrapperOpen: string;
  constructor(private decls: Map<string, string>) {
    let open = "<om-root";
    for (const [p, uri] of decls) open += p ? ` xmlns:${p}="${uri}"` : ` xmlns="${uri}"`;
    for (const [p, uri] of Object.entries(REQUIRED_DECLS)) if (!decls.has(p)) open += ` xmlns:${p}="${uri}"`;
    this.wrapperOpen = open + ">";
  }
  parse(xml: string): Element {
    const doc = parseXml(this.wrapperOpen + xml + "</om-root>");
    const el = doc.documentElement.firstElementChild;
    if (!el) throw new Error("empty fragment");
    return el;
  }
  ser(el: Element): string { return serialize(el, this.decls); }
}

function wEl(doc: Document, name: string): Element { return doc.createElementNS(NS.w, "w:" + name); }
function setW(el: Element, name: string, value: string | number) { el.setAttributeNS(NS.w, "w:" + name, String(value)); }

/** Insert/replace child `name` respecting the schema order. Returns the element (or null when removed). */
function setChild(parent: Element, name: string, order: string[], remove = false): Element | null {
  let existing: Element | null = null;
  for (const c of children(parent, NS.w)) if (c.localName === name) { existing = c; break; }
  if (remove) { if (existing) parent.removeChild(existing); return null; }
  if (existing) return existing;
  const el = wEl(parent.ownerDocument!, name);
  const idx = order.indexOf(name);
  let before: Element | null = null;
  for (const c of children(parent, NS.w)) {
    const ci = order.indexOf(c.localName);
    if (ci > idx) { before = c; break; }
  }
  parent.insertBefore(el, before);
  return el;
}

function setValEl(parent: Element, name: string, order: string[], val: string | number | null | undefined) {
  if (val === null || val === undefined) { setChild(parent, name, order, true); return; }
  const el = setChild(parent, name, order)!;
  setW(el, "val", val);
}

function setToggle(parent: Element, name: string, order: string[], val: boolean | undefined) {
  if (val === undefined) { setChild(parent, name, order, true); return; }
  const el = setChild(parent, name, order)!;
  for (const a of Array.from(el.attributes)) el.removeAttribute(a.name);
  if (!val) setW(el, "val", "0");
}

function borderEl(doc: Document, name: string, b: Border): Element {
  const el = wEl(doc, name);
  setW(el, "val", b.val); setW(el, "sz", b.sz); setW(el, "space", b.space); setW(el, "color", b.color);
  return el;
}

/** Add elements at the end of a part's root element, which may be written as an empty `<Tag/>`. */
function appendTo(xml: string, tag: string, add: string): string {
  const end = xml.lastIndexOf(`</${tag}>`);
  if (end >= 0) return xml.slice(0, end) + add + xml.slice(end);
  return xml.replace(new RegExp(`<${tag}\\b([^>]*?)/>`), (_m, at) => `<${tag}${at}>${add}</${tag}>`);
}

/** Replace the content of every outermost w:txbxContent (the DrawingML box and its VML fallback). */
function fillTextboxes(raw: string, content: string): string {
  let out = "", from = 0, depth = 0;
  for (const m of raw.matchAll(/<(\/?)((?:[\w.-]+:)?txbxContent)\b[^>]*?(\/?)>/g)) {
    const [tag, close, name, empty] = m, at = m.index!;
    if (empty) { if (depth === 0) { out += raw.slice(from, at) + tag.replace(/\s*\/>$/, ">") + content + `</${name}>`; from = at + tag.length; } }
    else if (!close) { if (depth++ === 0) { out += raw.slice(from, at + tag.length) + content; from = at + tag.length; } }
    else if (--depth === 0) from = at;
  }
  return out + raw.slice(from);
}

const FLD_CHAR = /<(?:[\w.-]+:)?fldChar\b[^>]*fldCharType="(begin|separate|end)"[^>]*>/g;

/**
 * Close fields whose end was deleted and drop ends whose beginning was. A table of contents is one
 * field over many paragraphs, and its end usually sits alone in the blank line after it.
 */
function balanceFields(xml: string): string {
  const open: { at: number }[] = [];
  const edits: { at: number; len: number; add: string }[] = [];
  for (const m of xml.matchAll(FLD_CHAR)) {
    const top = open[open.length - 1];
    if (m[1] === "begin") open.push({ at: m.index! });
    else if (m[1] === "separate" && top) top.at = m.index!;
    else if (top) open.pop();
    else if (m[0].endsWith("/>")) edits.push({ at: m.index!, len: m[0].length, add: "" });
  }
  // The field then ends with the paragraph its result starts in; what follows is ordinary text.
  for (const o of open) edits.push({ at: xml.indexOf("</w:p>", o.at), len: 0, add: '<w:r><w:fldChar w:fldCharType="end"/></w:r>' });
  for (const e of edits.sort((a, b) => b.at - a.at)) if (e.at >= 0) xml = xml.slice(0, e.at) + e.add + xml.slice(e.at + e.len);
  return xml;
}

/** A cell the parser added to fill a short row, still without content or formatting. */
function isBlankPad(cell: PMNode): boolean {
  const { pad, ...rest } = cell.attrs.props, p = cell.firstChild!;
  const plain = (o: object) => Object.values(o).every((v) => v === null || v === undefined);
  return !!pad && cell.attrs.rowspan === 1 && plain(rest) && cell.childCount === 1 && p.type === schema.nodes.paragraph && !p.content.size && plain(p.attrs.props);
}

export class DocxWriter {
  private frag: Frag;
  private rprCache = new Map<string, string>();
  private rels: Map<string, Relationship>;
  private relsPart: string;
  private newRels: string[] = [];
  private nextRelId: number;
  private docPrIds = new Set<number>();
  private newMedia: { part: string; bytes: Uint8Array; ext: string; rId: string }[] = [];
  private sdtsWritten = new Set<number>();
  private markersWritten = new Set<string>();
  private mediaCounter: number;
  private docPart: string;
  private themeFonts = ctx.theme;

  constructor(private loaded: LoadedDoc) {
    this.frag = new Frag(loaded.rootDecls);
    this.docPart = loaded.docPart;
    // Read from the package, not from `loaded`: an earlier save that could not reach the disk has
    // already added its relationships and media there.
    this.relsPart = resolveTarget(this.docPart, "_rels/" + this.docPart.split("/").pop() + ".rels");
    this.rels = parseRels(loaded.pkg.text(this.relsPart));
    let max = 0;
    for (const id of this.rels.keys()) { const m = /^rId(\d+)$/.exec(id); if (m) max = Math.max(max, parseInt(m[1], 10)); }
    this.nextRelId = max + 1;
    for (const m of loaded.docXml.matchAll(/docPr\b[^>]*?\sid="(\d+)"/g)) this.docPrIds.add(parseInt(m[1], 10));
    let mc = 0;
    // Large pictures are still compressed (`deferred`) but their names are taken all the same.
    for (const name of [...loaded.pkg.parts.keys(), ...loaded.pkg.deferred]) { const m = /media\/image(\d+)\./i.exec(name); if (m) mc = Math.max(mc, parseInt(m[1], 10)); }
    this.mediaCounter = mc + 1;
  }

  // ---- package level ------------------------------------------------------

  write(doc: PMNode, ext?: string): Uint8Array {
    const pkg = this.loaded.pkg;
    let bodyXml = this.writeBlocks(doc.content);
    const balanced = balanceFields(bodyXml);
    if (balanced !== bodyXml && balanceFields(this.loaded.docXml) === this.loaded.docXml) bodyXml = balanced;
    // Reassemble document.xml around the original root element, whatever prefix it uses.
    const root = parseXml(this.loaded.docXml).documentElement;
    let rootOpen = "<" + root.nodeName;
    for (const a of Array.from(root.attributes)) rootOpen += ` ${a.name}="${escapeXml(a.value)}"`;
    for (const [p, uri] of Object.entries(REQUIRED_DECLS)) if (!root.hasAttribute("xmlns:" + p)) rootOpen += ` xmlns:${p}="${uri}"`;
    // Preserve non-body children of the root (e.g. w:background).
    let before = "", after = "";
    let seenBody = false, hadSect = false;
    for (const c of children(root)) {
      if (c.namespaceURI === NS.w && c.localName === "body") { seenBody = true; hadSect = !!child(c, NS.w, "sectPr"); continue; }
      if (seenBody) after += this.frag.ser(c); else before += this.frag.ser(c);
    }
    const sectXml = this.writeSectPr(doc.attrs.sect as SectProps, hadSect);
    const out = `${XML_DECL}${rootOpen}>${before}<w:body>${bodyXml}${sectXml}</w:body>${after}</${root.nodeName}>`;
    pkg.setText(this.docPart, out);
    this.flushNumbering(pkg);
    this.flushRels(pkg);
    this.flushMedia(pkg);
    if (ext && MAIN_TYPES[ext]) this.setMainType(pkg, ext);
    return pkg.toBytes();
  }

  /** A template or macro document saved under another extension: Word refuses to open it unless the declared type agrees. */
  private setMainType(pkg: Package, ext: string) {
    const ct = pkg.text("[Content_Types].xml") || "";
    const cur = Object.entries(MAIN_TYPES).find(([, type]) => ct.includes(`"${type}"`));
    if (!cur || cur[0] === ext) return;
    let next = ct.replace(`"${cur[1]}"`, `"${MAIN_TYPES[ext]}"`);
    if (!ext.endsWith("m")) {
      const drop = (xml: string, what: RegExp) => xml.replace(/<(?:Override|Relationship)\b[^>]*>/g, (tag) => (what.test(tag) ? "" : tag));
      for (const name of Array.from(pkg.parts.keys())) if (/\/vba(Project|Data)\.[^/]*$/i.test(name)) pkg.delete(name);
      next = drop(next, /\/vba(Project|Data)\./i);
      pkg.setText(this.relsPart, drop(pkg.text(this.relsPart) || "", /relationships\/vbaProject"/));
    }
    pkg.setText("[Content_Types].xml", next);
  }

  /** The id of a relationship, reusing an existing one: the same link or picture is written again on every save. */
  private relFor(type: string, target: string, external: boolean): string {
    for (const r of this.rels.values()) if (r.type === type && r.target === target && (r.mode === "External") === external) return r.id;
    const id = `rId${this.nextRelId++}`;
    this.rels.set(id, { id, type, target, mode: external ? "External" : null });
    this.newRels.push(`<Relationship Id="${id}" Type="${type}" Target="${escapeXml(target)}"${external ? ' TargetMode="External"' : ""}/>`);
    return id;
  }

  private flushRels(pkg: Package) {
    if (!this.newRels.length) return;
    const xml = pkg.text(this.relsPart) || XML_DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    pkg.setText(this.relsPart, appendTo(xml, "Relationships", this.newRels.join("")));
    this.newRels = [];
  }

  private flushMedia(pkg: Package) {
    if (!this.newMedia.length) return;
    let ct = pkg.text("[Content_Types].xml") || "";
    for (const m of this.newMedia) {
      pkg.set(m.part, m.bytes);
      if (!new RegExp(`<Default\\b[^>]*\\sExtension="${m.ext}"`, "i").test(ct)) {
        const mime = mimeForExt(m.ext);
        ct = ct.replace(/<Types\b[^>]*>/, (s) => s + `<Default Extension="${m.ext}" ContentType="${mime === "application/octet-stream" ? "image/" + m.ext : mime}"/>`);
      }
    }
    pkg.setText("[Content_Types].xml", ct);
    this.newMedia = [];
  }

  private flushNumbering(pkg: Package) {
    if (!ctx.newAbstractNums.length && !ctx.newNums.length) return;
    let part: string | null = null;
    for (const r of this.rels.values()) if (r.type === REL_TYPES.numbering) { part = resolveTarget(this.docPart, r.target); break; }
    if (!part) { part = resolveTarget(this.docPart, "numbering.xml"); this.relFor(REL_TYPES.numbering, "numbering.xml", false); }
    let xml = pkg.text(part);
    if (!xml) {
      xml = `<w:numbering xmlns:w="${NS.w}" xmlns:r="${NS.r}"/>`;
      const ct = pkg.text("[Content_Types].xml") || "";
      if (!ct.includes(`"/${part}"`)) pkg.setText("[Content_Types].xml", appendTo(ct, "Types", `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`));
    }
    const added = parseXml(`<w:numbering xmlns:w="${NS.w}">${ctx.newAbstractNums.map((a) => this.abstractNumXml(a)).join("")}${ctx.newNums.map((n) => this.numXml(n)).join("")}</w:numbering>`);
    // Order in the part: abstractNum elements, num elements, numIdMacAtCleanup.
    const numbering = parseXml(xml), root = numbering.documentElement;
    const cleanup = child(root, NS.w, "numIdMacAtCleanup"), firstNum = child(root, NS.w, "num") || cleanup;
    for (const el of children(added.documentElement)) root.insertBefore(numbering.importNode(el, true), el.localName === "abstractNum" ? firstNum : cleanup);
    pkg.setText(part, XML_DECL + serialize(root));
    ctx.newAbstractNums = [];
    ctx.newNums = [];
  }

  private abstractNumXml(a: AbstractNum): string {
    let s = `<w:abstractNum w:abstractNumId="${a.id}"><w:multiLevelType w:val="${a.multiLevelType || "hybridMultilevel"}"/>`;
    for (const [i, l] of a.levels) s += this.levelXml(i, l);
    return s + "</w:abstractNum>";
  }
  private levelXml(i: number, l: NumLevel): string {
    let s = `<w:lvl w:ilvl="${i}"><w:start w:val="${l.start}"/><w:numFmt w:val="${l.numFmt}"/><w:lvlText w:val="${escapeXml(l.lvlText)}"/><w:lvlJc w:val="${l.lvlJc}"/>`;
    s += `<w:pPr><w:ind w:left="${l.pPr.indLeft ?? 720}" w:hanging="${l.pPr.indHanging ?? 360}"/></w:pPr>`;
    if (l.rPr.font) s += `<w:rPr><w:rFonts w:ascii="${escapeXml(l.rPr.font)}" w:hAnsi="${escapeXml(l.rPr.font)}" w:hint="default"/></w:rPr>`;
    return s + "</w:lvl>";
  }
  private numXml(n: NumDef): string {
    return `<w:num w:numId="${n.numId}"><w:abstractNumId w:val="${n.abstractNumId}"/></w:num>`;
  }

  /** The last section's properties: only what differs from the original element is patched. */
  private writeSectPr(sect: SectProps, hadSect: boolean): string {
    const el = this.frag.parse(sect.xml || "<w:sectPr/>");
    const orig = parseSectPr(el, () => ""), fresh = !sect.xml && hadSect;
    const patch = (name: string, values: Record<string, [keyof SectProps, string | number | null]>) => {
      const changed = (key: keyof SectProps) => fresh || sect[key] !== orig[key];
      if (!Object.values(values).some(([key]) => changed(key))) return;
      const isNew = !child(el, NS.w, name), c = setChild(el, name, SECTPR_ORDER)!;
      for (const [at, [key, v]] of Object.entries(values)) {
        if (!isNew && !changed(key)) continue;
        if (v === null) c.removeAttributeNS(NS.w, at); else setW(c, at, v);
      }
      c.removeAttributeNS(NS.w, "code"); // the printer's number for the old paper size
    };
    patch("pgSz", { w: ["pgW", sect.pgW], h: ["pgH", sect.pgH], orient: ["orient", sect.orient || null] });
    patch("pgMar", { top: ["marT", sect.marT], right: ["marR", sect.marR], bottom: ["marB", sect.marB], left: ["marL", sect.marL], header: ["header", sect.header], footer: ["footer", sect.footer], gutter: ["gutter", sect.gutter] });
    return sect.xml || el.firstChild ? this.frag.ser(el) : "";
  }

  // ---- blocks -------------------------------------------------------------

  /** Join pieces of XML, putting the content controls back around the ones that sat in them. */
  private inSdts(items: { xml: string; sdt: SdtInfo | null }[]): string {
    let out = "";
    const open: { info: SdtInfo; buf: string }[] = [];
    const add = (xml: string) => { if (open.length) open[open.length - 1].buf += xml; else out += xml; };
    const close = () => {
      const { info, buf } = open.pop()!;
      // Something was inserted in the middle of it: the second half cannot have the same id.
      const pr = this.sdtsWritten.has(info.id) ? info.pr.replace(/<w:id\b[^>]*\/>/, "") : info.pr;
      this.sdtsWritten.add(info.id);
      add(`<w:sdt>${pr}${info.endPr || ""}<w:sdtContent>${buf}</w:sdtContent></w:sdt>`);
    };
    for (const { xml, sdt } of items) {
      const path: SdtInfo[] = [];
      for (let s = sdt; s; s = s.parent) path.unshift(s);
      let same = 0;
      while (same < open.length && same < path.length && open[same].info.id === path[same].id) same++;
      while (open.length > same) close();
      for (const info of path.slice(same)) open.push({ info, buf: "" });
      add(xml);
    }
    while (open.length) close();
    return out;
  }

  writeBlocks(fragment: { forEach(f: (n: PMNode) => void): void }): string {
    const items: { xml: string; sdt: SdtInfo | null }[] = [];
    fragment.forEach((node) => { items.push({ xml: this.writeBlock(node), sdt: node.attrs.sdt }); });
    return this.inSdts(items);
  }

  writeBlock(node: PMNode): string {
    switch (node.type) {
      case schema.nodes.paragraph: return this.writeParagraph(node);
      case schema.nodes.table: return this.writeTable(node);
      case schema.nodes.opaque_block: return node.attrs.xml || "";
      default: return "";
    }
  }

  /** The original XML of a paragraph, row or table that has not been edited since it was loaded, else null. */
  private verbatim(node: PMNode): string | null {
    const src = node.attrs.src;
    if (typeof src !== "number") return null;
    const orig = this.loaded.origNodes[src];
    const el = this.loaded.origEls[src];
    return orig && el && node.eq(orig) ? this.frag.ser(el) : null;
  }

  writeParagraph(node: PMNode): string {
    // Untouched paragraph: re-emit the original w:p (runs, rsids, proofErr, everything).
    const raw = this.verbatim(node);
    if (raw !== null) return raw;
    const props = node.attrs.props as ParaProps;
    const pPr = this.buildPPr(node.attrs.pPr, props, node.attrs.sectPr);
    return `<w:p>${pPr}${this.writeInlines(node)}</w:p>`;
  }

  private buildPPr(raw: string | null, cur: ParaProps, sectPr: string | null): string {
    let el: Element;
    let orig: ParaProps = {};
    if (raw) { el = this.frag.parse(raw); orig = parsePPr(el, this.themeFonts); }
    else {
      const keys = Object.keys(cur).filter((k) => (cur as any)[k] !== undefined && (cur as any)[k] !== null && k !== "rPr");
      if (!keys.length && !sectPr) return "";
      el = this.frag.parse("<w:pPr/>");
    }
    this.patchPPr(el, orig, cur);
    const existingSect = child(el, NS.w, "sectPr");
    if (sectPr) el.insertBefore(this.frag.parse(sectPr), existingSect || child(el, NS.w, "pPrChange"));
    if (existingSect) el.removeChild(existingSect);
    if (!el.firstChild && !el.attributes.length) return "";
    return this.frag.ser(el);
  }

  private patchPPr(el: Element, o: ParaProps, c: ParaProps) {
    const O = PPR_ORDER;
    if ((c.pStyle || null) !== (o.pStyle || null)) setValEl(el, "pStyle", O, c.pStyle || null);
    if ((c.jc || null) !== (o.jc || null)) setValEl(el, "jc", O, c.jc || null);
    const n = (v: number | null | undefined) => (v === undefined ? null : v);
    if (n(c.indLeft) !== n(o.indLeft) || n(c.indRight) !== n(o.indRight) || n(c.indHanging) !== n(o.indHanging) || n(c.indFirstLine) !== n(o.indFirstLine)) {
      if (n(c.indLeft) === null && n(c.indRight) === null && n(c.indHanging) === null && n(c.indFirstLine) === null) setChild(el, "ind", O, true);
      else {
        const ind = setChild(el, "ind", O)!;
        const setOrRemove = (name: string, v: number | null) => { if (v === null) ind.removeAttributeNS(NS.w, name); else setW(ind, name, v); };
        setOrRemove("left", n(c.indLeft)); ind.removeAttributeNS(NS.w, "start");
        setOrRemove("right", n(c.indRight)); ind.removeAttributeNS(NS.w, "end");
        setOrRemove("hanging", n(c.indHanging));
        setOrRemove("firstLine", n(c.indFirstLine));
      }
    }
    if (n(c.spBefore) !== n(o.spBefore) || n(c.spAfter) !== n(o.spAfter) || n(c.spLine) !== n(o.spLine) || (c.spLineRule || null) !== (o.spLineRule || null) || !!c.spBeforeAuto !== !!o.spBeforeAuto || !!c.spAfterAuto !== !!o.spAfterAuto) {
      const sp = setChild(el, "spacing", O)!;
      const setOrRemove = (name: string, v: number | string | null) => { if (v === null) sp.removeAttributeNS(NS.w, name); else setW(sp, name, v); };
      setOrRemove("before", n(c.spBefore)); setOrRemove("after", n(c.spAfter));
      setOrRemove("line", n(c.spLine)); setOrRemove("lineRule", c.spLine !== undefined && c.spLine !== null ? (c.spLineRule || "auto") : null);
      // An explicit "0" matters: it switches off what the style says.
      const auto = (v: boolean | undefined) => (v === undefined ? null : v ? "1" : "0");
      setOrRemove("beforeAutospacing", auto(c.spBeforeAuto)); setOrRemove("afterAutospacing", auto(c.spAfterAuto));
      if (!sp.attributes.length) el.removeChild(sp);
    }
    if (n(c.numId) !== n(o.numId) || n(c.ilvl) !== n(o.ilvl)) {
      if (c.numId === null || c.numId === undefined) setChild(el, "numPr", O, true);
      else {
        const np = setChild(el, "numPr", O)!;
        while (np.firstChild) np.removeChild(np.firstChild);
        const il = wEl(el.ownerDocument!, "ilvl"); setW(il, "val", c.ilvl ?? 0); np.appendChild(il);
        const ni = wEl(el.ownerDocument!, "numId"); setW(ni, "val", c.numId); np.appendChild(ni);
      }
    }
    const tog = (key: keyof ParaProps, name: string) => { if (!!(c as any)[key] !== !!(o as any)[key]) setToggle(el, name, O, (c as any)[key] ? true : undefined); };
    tog("keepNext", "keepNext"); tog("keepLines", "keepLines"); tog("pageBreakBefore", "pageBreakBefore");
    tog("contextual", "contextualSpacing"); tog("bidi", "bidi");
    if ((c.shd || null) !== (o.shd || null)) {
      if (!c.shd) setChild(el, "shd", O, true);
      else { const sh = setChild(el, "shd", O)!; setW(sh, "val", "clear"); setW(sh, "color", "auto"); setW(sh, "fill", c.shd); }
    }
    if (c.bdrBottom !== o.bdrBottom || c.bdrTop !== o.bdrTop) {
      const hasAny = c.bdrTop || c.bdrBottom || c.bdrLeft || c.bdrRight;
      if (!hasAny) setChild(el, "pBdr", O, true);
      else if (!child(el, NS.w, "pBdr")) {
        const pb = setChild(el, "pBdr", O)!;
        for (const [name, b] of [["top", c.bdrTop], ["left", c.bdrLeft], ["bottom", c.bdrBottom], ["right", c.bdrRight]] as const) if (b) pb.appendChild(borderEl(el.ownerDocument!, name, b));
      }
    }
  }

  // ---- inline -------------------------------------------------------------

  private rPrFor(mark: Mark | undefined): string {
    if (!mark) return "";
    const key = (mark.attrs.xml || "") + "\0" + JSON.stringify(mark.attrs.props);
    let s = this.rprCache.get(key);
    if (s !== undefined) return s;
    const props = mark.attrs.props as RunProps;
    let el: Element, orig: RunProps = {};
    if (mark.attrs.xml) { el = this.frag.parse(mark.attrs.xml); orig = parseRPr(el, this.themeFonts); }
    else el = this.frag.parse("<w:rPr/>");
    this.patchRPr(el, orig, props);
    s = el.firstChild || el.attributes.length ? this.frag.ser(el) : "";
    this.rprCache.set(key, s);
    return s;
  }

  private patchRPr(el: Element, o: RunProps, c: RunProps) {
    const O = RPR_ORDER;
    if ((c.rStyle || null) !== (o.rStyle || null)) setValEl(el, "rStyle", O, c.rStyle || null);
    if ((c.font ?? null) !== (o.font ?? null)) {
      if (!c.font) setChild(el, "rFonts", O, true);
      else {
        const rf = setChild(el, "rFonts", O)!;
        for (const a of ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"]) rf.removeAttributeNS(NS.w, a);
        setW(rf, "ascii", c.font); setW(rf, "hAnsi", c.font); setW(rf, "cs", c.font);
        if (rf.hasAttributeNS(NS.w, "eastAsia")) setW(rf, "eastAsia", c.font);
      }
    }
    if ((c.size ?? null) !== (o.size ?? null)) { setValEl(el, "sz", O, c.size ?? null); setValEl(el, "szCs", O, c.size ?? null); }
    const tog = (key: keyof RunProps, name: string, cs?: string) => {
      if ((c as any)[key] !== (o as any)[key]) {
        setToggle(el, name, O, (c as any)[key] === undefined ? undefined : !!(c as any)[key]);
        if (cs) setToggle(el, cs, O, (c as any)[key] === undefined ? undefined : !!(c as any)[key]);
      }
    };
    tog("b", "b", "bCs"); tog("i", "i", "iCs"); tog("caps", "caps"); tog("smallCaps", "smallCaps");
    tog("strike", "strike"); tog("dstrike", "dstrike"); tog("vanish", "vanish"); tog("rtl", "rtl");
    if ((c.u ?? null) !== (o.u ?? null)) setValEl(el, "u", O, c.u ?? null);
    if ((c.color ?? null) !== (o.color ?? null)) {
      if (!c.color) setChild(el, "color", O, true);
      else { const ce = setChild(el, "color", O)!; for (const a of ["themeColor", "themeTint", "themeShade"]) ce.removeAttributeNS(NS.w, a); setW(ce, "val", c.color); }
    }
    if ((c.highlight ?? null) !== (o.highlight ?? null)) setValEl(el, "highlight", O, c.highlight && c.highlight !== "none" ? c.highlight : null);
    if ((c.shd ?? null) !== (o.shd ?? null)) {
      if (!c.shd) setChild(el, "shd", O, true);
      else { const sh = setChild(el, "shd", O)!; setW(sh, "val", "clear"); setW(sh, "color", "auto"); setW(sh, "fill", c.shd); }
    }
    if ((c.vertAlign ?? null) !== (o.vertAlign ?? null)) setValEl(el, "vertAlign", O, c.vertAlign && c.vertAlign !== "baseline" ? c.vertAlign : null);
    if ((c.spacing ?? null) !== (o.spacing ?? null)) setValEl(el, "spacing", O, c.spacing ?? null);
  }

  writeInlines(node: PMNode): string {
    let out = "";
    // Group by hyperlink mark, then by wrapper (tracked insertion, ...), then by run mark.
    let curLink: Mark | null = null, curWrap: Mark | null = null;
    let linkBuf = "", wrapBuf = "";
    let runMark: Mark | undefined | null = null;
    let runBuf = "";
    let runOpen = false;
    const emit = (s: string) => { if (curWrap) wrapBuf += s; else if (curLink) linkBuf += s; else out += s; };
    const flushRun = () => { if (runOpen) { emit(`<w:r>${this.rPrFor(runMark || undefined)}${runBuf}</w:r>`); runOpen = false; runBuf = ""; runMark = null; } };
    const flushWrap = () => {
      flushRun();
      if (!curWrap) return;
      const s = enclose(curWrap.attrs.open, wrapBuf);
      curWrap = null; wrapBuf = "";
      emit(s);
    };
    const flushLink = () => {
      flushWrap();
      if (curLink) {
        const attrs = this.linkAttrs(curLink);
        out += attrs === null ? linkBuf : `<w:hyperlink ${attrs}>${linkBuf}</w:hyperlink>`;
        curLink = null; linkBuf = "";
      }
    };
    const { rpr: rprType, link: linkType, wrap: wrapType } = schema.marks;
    const sameMark = (a: Mark | null, b: Mark | null) => a === b || !!(a && b && a.eq(b));
    node.forEach((child) => {
      const link = linkType.isInSet(child.marks) || null, wrap = wrapType.isInSet(child.marks) || null;
      if (!sameMark(link, curLink)) { flushLink(); curLink = link; }
      if (!sameMark(wrap, curWrap)) { flushWrap(); curWrap = wrap; }
      const rm = rprType.isInSet(child.marks);
      const t = child.type;
      if (t === schema.nodes.text || t === schema.nodes.tab) {
        if (!runOpen || !(rm === runMark || (rm && runMark && rm.eq(runMark)))) { flushRun(); runOpen = true; runMark = rm; }
        runBuf += t === schema.nodes.tab ? child.attrs.raw || "<w:tab/>" : this.textXml(child.text || "");
        return;
      }
      flushRun();
      if (t === schema.nodes.hard_break) {
        const kind = child.attrs.kind;
        const br = kind === "page" ? '<w:br w:type="page"/>' : kind === "column" ? '<w:br w:type="column"/>' : child.attrs.clear ? `<w:br w:type="textWrapping" w:clear="${child.attrs.clear}"/>` : "<w:br/>";
        emit(`<w:r>${this.rPrFor(rm)}${br}</w:r>`);
      } else if (t === schema.nodes.image) {
        emit(`<w:r>${this.rPrFor(rm)}${this.imageXml(child)}</w:r>`);
      } else if (t === schema.nodes.textbox) {
        emit(`<w:r>${rm ? this.rPrFor(rm) : child.attrs.rPr || ""}${this.textboxXml(child)}</w:r>`);
      } else if (t === schema.nodes.math) {
        // Word stores equations as OMML; until that converter exists the TeX source is kept as
        // text, in the $…$ form Markdown uses, so nothing is lost when the file is reopened.
        const a = child.attrs;
        emit(`<w:r>${this.rPrFor(rm)}${this.textXml(a.display ? `$$${a.tex}$$` : `$${a.tex}$`)}</w:r>`);
      } else if (t === schema.nodes.opaque_inline) {
        emit(child.attrs.kind === "sym" ? `<w:r>${this.rPrFor(rm)}${child.attrs.xml}</w:r>` : child.attrs.kind === "shape" ? this.placed(child.attrs.xml || "", child.attrs) : child.attrs.xml || "");
      }
    });
    flushLink();
    return out;
  }

  private textXml(text: string): string {
    let out = "", buf = "";
    const flush = () => { if (buf) { out += `<w:t xml:space="preserve">${escapeXmlText(buf)}</w:t>`; buf = ""; } };
    for (const ch of text) {
      if (ch === NO_BREAK_HYPHEN) { flush(); out += "<w:noBreakHyphen/>"; }
      else if (ch === SOFT_HYPHEN) { flush(); out += "<w:softHyphen/>"; }
      else if (ch === "\t") { flush(); out += "<w:tab/>"; }
      else if (ch === "\n") { flush(); out += "<w:br/>"; }
      else buf += ch;
    }
    flush();
    return out;
  }

  private linkAttrs(mark: Mark): string | null {
    const a = mark.attrs;
    if (a.raw !== null) return a.raw;
    const href = String(a.href || "").trim();
    const anchor = a.anchor || (/^#./.test(href) ? href.slice(1) : null);
    if (anchor) return `w:anchor="${escapeXml(anchor)}" w:history="1"`;
    if (!href) return null;
    // Spaces are not allowed in a relationship target.
    return `r:id="${this.relFor(REL_TYPES.hyperlink, href.replace(/\s/g, encodeURIComponent), true)}" w:history="1"`;
  }

  /** Relationship id for the bytes of a picture that was inserted here, adding the part when it is new. */
  private mediaRel(media: { bytes: Uint8Array; ext?: string }): string {
    const ext = (media.ext || "png").toLowerCase(), bytes = media.bytes;
    const same = (b: Uint8Array | undefined) => !!b && b.length === bytes.length && b.every((v, i) => v === bytes[i]);
    for (const m of this.newMedia) if (m.ext === ext && same(m.bytes)) return m.rId;
    // After a save the picture is in the package but the node still carries its bytes.
    for (const r of this.rels.values()) {
      if (r.type !== REL_TYPES.image || r.mode === "External" || !r.target.toLowerCase().endsWith("." + ext)) continue;
      if (same(this.loaded.pkg.get(resolveTarget(this.docPart, r.target)))) return r.id;
    }
    const target = `media/image${this.mediaCounter++}.${ext}`, rId = this.relFor(REL_TYPES.image, target, false);
    this.newMedia.push({ part: resolveTarget(this.docPart, target), bytes, ext, rId });
    return rId;
  }

  private newDocPrId(): number {
    let id = this.docPrIds.size + 1;
    while (this.docPrIds.has(id)) id++;
    this.docPrIds.add(id);
    return id;
  }

  /** The drawing with the place and size given to it here. */
  private placed(xml: string, a: { [k: string]: any }): string {
    const place = a.inlined || a.wrap && (a.wrap.edited || a.kind === "anchor" && !a.raw);
    if (!xml || !place && !a.sized) return xml;
    const el = this.frag.parse(xml);
    if (place) placeDrawing(el, a.inlined ? null : a.wrap);
    if (a.sized && a.w && a.h) sizeBox(el, a.w, a.h, !!a.style?.auto);
    return this.frag.ser(el);
  }

  private imageXml(node: PMNode): string { return this.placed(this.repainted(this.plainImageXml(node), node.attrs), node.attrs); }
  /** The drawing with the picture, edges and description given to it here. */
  private repainted(xml: string, a: { [k: string]: any }): string {
    const e = a.edited || {}, fresh = !a.raw && a.crop;
    if (!xml || !fresh && !(a.raw && (e.crop || e.media || e.alt))) return xml;
    const el = this.frag.parse(xml);
    editPicture(el, { ...(a.raw && e.media && a.media ? { embed: this.mediaRel(a.media) } : {}), ...(fresh || e.crop ? { crop: a.crop } : {}), ...(a.raw && e.alt ? { alt: a.alt || "" } : {}) });
    return this.frag.ser(el);
  }

  private plainImageXml(node: PMNode): string {
    const a = node.attrs;
    const cx = pxToEmu(a.w), cy = pxToEmu(a.h);
    if (a.raw) {
      let raw: string = a.raw;
      if (a.edited?.size || a.origW !== null && (Math.abs(a.w - a.origW) > 0.5 || Math.abs(a.h - a.origH) > 0.5)) {
        const sized = (tag: string) => tag.replace(/\bcx="[^"]*"/, `cx="${cx}"`).replace(/\bcy="[^"]*"/, `cy="${cy}"`);
        raw = raw.replace(/<wp:extent\b[^>]*>/, sized);
        raw = raw.replace(/<a:ext\b[^>]*\bc[xy]="[^>]*>/, sized);
        raw = raw.replace(/(<v:shape\b[^>]*style=")([^"]*)"/, (_m, p1, style) => {
          const st = style.replace(/width:[^;]+/, `width:${fmt(a.w * 0.75)}pt`).replace(/height:[^;]+/, `height:${fmt(a.h * 0.75)}pt`);
          return `${p1}${st}"`;
        });
      }
      return raw;
    }
    // New image: add media + relationship.
    let blip = a.rId ? `r:embed="${a.rId}"` : "";
    if (!blip && a.media) blip = `r:embed="${this.mediaRel(a.media)}"`;
    if (!blip) {
      // Copied from this document (only the address survives the clipboard), or from a web page.
      for (const [id, m] of this.loaded.media) if (m.url === a.src) { blip = `r:embed="${id}"`; break; }
      if (!blip && /^https?:/i.test(a.src)) blip = `r:link="${this.relFor(REL_TYPES.image, a.src, true)}"`;
    }
    if (!blip) return "";
    const id = this.newDocPrId();
    const name = escapeXml(a.name || `Picture ${id}`), descr = a.alt && a.alt !== a.name ? ` descr="${escapeXml(a.alt)}"` : "";
    return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}"${descr}/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${blip}/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  }

  private textboxXml(node: PMNode): string {
    return node.attrs.raw ? fillTextboxes(this.placed(node.attrs.raw, node.attrs), this.writeCellBlocks(node)) : "";
  }

  // ---- tables -------------------------------------------------------------

  writeTable(node: PMNode): string {
    const rawTbl = this.verbatim(node);
    if (rawTbl !== null) return rawTbl;
    const props = node.attrs.props as TableProps;
    const map = TableMap.get(node);
    // Column widths: prefer live colwidth attrs (column resizing) over the parsed grid.
    const grid: number[] = (node.attrs.grid as number[] | null) ? [...(node.attrs.grid as number[])] : new Array(map.width).fill(Math.round(9000 / map.width));
    for (let col = 0; col < map.width; col++) {
      for (let row = 0; row < map.height; row++) {
        const cell = node.nodeAt(map.map[row * map.width + col]);
        if (cell && cell.attrs.colspan === 1 && cell.attrs.colwidth && cell.attrs.colwidth[0]) {
          const tw = pxToTwips(cell.attrs.colwidth[0]);
          if (Math.abs(tw - grid[col]) > 10) grid[col] = tw;
          break;
        }
      }
    }
    while (grid.length < map.width) grid.push(grid[grid.length - 1] || 1000);
    const sum = (g: number[], col: number, span: number) => g.slice(col, col + span).reduce((a, b) => a + b, 0);
    // Were these columns resized (or added, or removed) here? If not the cells keep their own w:tcW,
    // which need not agree with the grid: Word goes by the cells.
    const file = node.attrs.grid as number[] | null;
    const resized = (col: number, span: number) => !file || file.length !== map.width || Math.abs(sum(file, col, span) - sum(grid, col, span)) > 10;
    // Track vertical merges: pending[col] = {remaining rows, span, raw continuation cells, index}
    const pending = new Map<number, { rows: number; span: number; tcs: string[]; i: number; width: number; resized: boolean }>();
    const rows: { xml: string; sdt: SdtInfo | null }[] = [];
    node.forEach((row) => {
      const done = (xml: string) => { rows.push({ xml: this.marker(row.attrs.pre) + xml + this.marker(row.attrs.post), sdt: row.attrs.sdt }); };
      // An unchanged row is copied verbatim unless it takes part in a vertical merge,
      // which needs the continuation bookkeeping below.
      let spans = pending.size > 0;
      row.forEach((cell) => { if ((cell.attrs.rowspan as number) > 1) spans = true; });
      const rawRow = spans || this.hasHiddenCell(row) ? null : this.verbatim(row);
      if (rawRow !== null) { done(rawRow); return; }
      const cells: { xml: string; sdt: SdtInfo | null }[] = [];
      const gaps = this.rowGaps(row, pending);
      let col = 0;
      const emitPending = () => {
        const p = pending.get(col);
        if (!p) return false;
        cells.push({ xml: this.continuationCell(p.tcs[p.i], p), sdt: null });
        p.i++; p.rows--;
        if (p.rows <= 0) pending.delete(col);
        col += p.span;
        return true;
      };
      row.forEach((cell, _off, i) => {
        while (emitPending()) { /* continuation cells before this one */ }
        const cprops = cell.attrs.props as CellProps;
        const span = cell.attrs.colspan as number, rowspan = cell.attrs.rowspan as number;
        const width = sum(grid, col, span), changed = resized(col, span);
        // Padding cells (not in the original) at the ends of the row: Word tolerates short rows, so skip them.
        if (i >= gaps.first && i < gaps.last) {
          const xml = `<w:tc>${this.buildTcPr(cell.attrs.tcPr, cprops, span, rowspan, width, changed)}${this.writeCellBlocks(cell)}</w:tc>`;
          cells.push({ xml: this.marker(cell.attrs.pre) + xml + this.marker(cell.attrs.post), sdt: cell.attrs.sdt });
        }
        if (rowspan > 1) pending.set(col, { rows: rowspan - 1, span, tcs: cell.attrs.vmergeTcPr || [], i: 0, width, resized: changed });
        col += span;
      });
      while (col < map.width && emitPending()) { /* trailing continuation cells */ }
      // any remaining pending cells at columns beyond what this row emitted
      for (const [c] of Array.from(pending.entries()).sort((a, b) => a[0] - b[0])) {
        if (c >= col) { col = c; emitPending(); }
      }
      done(`<w:tr>${row.attrs.tblPrEx || ""}${this.buildTrPr(row.attrs.trPr, gaps, row.attrs.props as RowProps)}${this.inSdts(cells)}</w:tr>`);
    });
    const gridXml = grid.slice(0, map.width).map((w) => `<w:gridCol w:w="${w}"/>`).join("");
    return `<w:tbl>${this.buildTblPr(node.attrs.tblPr, props)}<w:tblGrid>${gridXml}</w:tblGrid>${this.inSdts(rows)}</w:tbl>`;
  }

  /** Range markers kept next to a row or cell; once only, since commands that copy a cell copy them too. */
  private marker(xml: string | null): string {
    if (!xml || this.markersWritten.has(xml)) return "";
    this.markersWritten.add(xml);
    return xml;
  }

  /** The blocks of a cell or text box. Word calls the file corrupt when the last one is not a paragraph. */
  private writeCellBlocks(node: PMNode): string {
    let last: PMNode | null = null;
    node.forEach((b) => { if (b.type !== schema.nodes.opaque_block || b.attrs.label) last = b; });
    return this.writeBlocks(node.content) + (last && (last as PMNode).type === schema.nodes.paragraph ? "" : "<w:p/>");
  }

  /** A cell hidden under the vertical merge above it: the original one where there is one. */
  private continuationCell(raw: string | undefined, p: { span: number; width: number; resized: boolean }): string {
    const tc = this.frag.parse(raw || "<w:tc><w:p/></w:tc>");
    let pr = child(tc, NS.w, "tcPr");
    if (!pr) { pr = wEl(tc.ownerDocument!, "tcPr"); tc.insertBefore(pr, tc.firstChild); }
    this.patchTcSize(pr, parseTcPr(pr), p.span, p.width, p.resized || !raw);
    const vm = setChild(pr, "vMerge", TCPR_ORDER)!;
    if (wattr(vm, "val") === "restart") vm.removeAttributeNS(NS.w, "val");
    return this.frag.ser(tc);
  }

  /** Does the original of this row hold the hidden part of a merged cell? The row does not show it, so it can be gone meanwhile. */
  private hasHiddenCell(row: PMNode): boolean {
    const el = this.loaded.origEls[row.attrs.src];
    return !!el && Array.from(el.getElementsByTagNameNS(NS.w, "vMerge")).some((v) => wattr(v, "val") !== "restart");
  }

  /**
   * The filler cells at both ends of a row: cells `first` up to `last` are real, the others cover `before` and
   * `after` columns. Where a merged cell from above (`pending`) reaches the end, there is no gap but a blank cell.
   */
  private rowGaps(row: PMNode, pending: Map<number, { span: number }>): { first: number; last: number; before: number; after: number } {
    let first = 0, last = row.childCount, before = 0, after = 0, end = 0;
    const cols: number[] = [];
    const skip = () => { for (let p = pending.get(end); p; p = pending.get(end)) end += p.span; };
    row.forEach((cell) => { skip(); cols.push(end); end += cell.attrs.colspan; });
    const from = Math.min(...pending.keys()), to = Math.max(...pending.keys());
    if (/gridBefore/.test(row.attrs.trPr || "")) while (first < last && cols[first] < from && isBlankPad(row.child(first))) before += row.child(first++).attrs.colspan;
    while (last > first && cols[last - 1] > to && isBlankPad(row.child(last - 1))) after += row.child(--last).attrs.colspan;
    return { first, last, before, after };
  }

  /** Row properties, with w:gridBefore/w:gridAfter as wide as the gaps are now. */
  private buildTrPr(raw: string | null, gaps: { before: number; after: number }, cur: RowProps): string {
    const was = raw ? parseTrPr(this.frag.parse(raw)) : {}, sized = (cur.height || null) !== (was.height || null), header = !!cur.header !== !!was.header;
    if (!sized && !header && (!raw || !/gridBefore|gridAfter/.test(raw))) return raw || "";
    const el = this.frag.parse(raw || "<w:trPr/>");
    if (sized) { const h = setChild(el, "trHeight", TRPR_ORDER, !cur.height); if (h && cur.height) { setW(h, "val", cur.height); setW(h, "hRule", cur.hRule || "atLeast"); } }
    if (header) setChild(el, "tblHeader", TRPR_ORDER, !cur.header);
    for (const [name, widthName, span] of [["gridBefore", "wBefore", gaps.before], ["gridAfter", "wAfter", gaps.after]] as const) {
      const c = child(el, NS.w, name);
      if (!c || parseInt(wattr(c, "val") || "0", 10) === span) continue;
      setValEl(el, name, TRPR_ORDER, span || null);
      setChild(el, widthName, TRPR_ORDER, true);
    }
    return this.frag.ser(el);
  }

  private buildTblPr(raw: string | null, cur: TableProps): string {
    let el: Element, orig: TableProps = {};
    if (raw) { el = this.frag.parse(raw); orig = parseTblPr(el); }
    else el = this.frag.parse("<w:tblPr/>");
    const O = TBLPR_ORDER;
    if ((cur.tblStyle || null) !== (orig.tblStyle || null)) setValEl(el, "tblStyle", O, cur.tblStyle || null);
    if (!raw) { const w = setChild(el, "tblW", O)!; setW(w, "w", cur.width?.w ?? 0); setW(w, "type", cur.width?.type ?? "auto"); }
    if ((cur.jc || null) !== (orig.jc || null)) setValEl(el, "jc", O, cur.jc || null);
    if (cur.borders && JSON.stringify(cur.borders) !== JSON.stringify(orig.borders)) {
      const tb = setChild(el, "tblBorders", O)!;
      while (tb.firstChild) tb.removeChild(tb.firstChild);
      for (const name of ["top", "left", "bottom", "right", "insideH", "insideV"] as const) { const b = cur.borders[name]; if (b) tb.appendChild(borderEl(el.ownerDocument!, name, b)); }
    }
    if (!raw && !child(el, NS.w, "tblLook")) { const lk = setChild(el, "tblLook", O)!; setW(lk, "val", "04A0"); setW(lk, "firstRow", "1"); setW(lk, "lastRow", "0"); setW(lk, "firstColumn", "1"); setW(lk, "lastColumn", "0"); setW(lk, "noHBand", "0"); setW(lk, "noVBand", "1"); }
    return this.frag.ser(el);
  }

  /** Width and column span of a cell; the width only when the cell is new or its columns changed. */
  private patchTcSize(el: Element, orig: CellProps, span: number, width: number, resized: boolean) {
    const sameSpan = span === (orig.gridSpan || 1);
    if ((resized || !sameSpan) && (!orig.width || orig.width.type !== "dxa" || Math.abs(orig.width.w - width) > 10)) { const w = setChild(el, "tcW", TCPR_ORDER)!; setW(w, "w", width); setW(w, "type", "dxa"); }
    if (!sameSpan) setValEl(el, "gridSpan", TCPR_ORDER, span > 1 ? span : null);
  }

  private buildTcPr(raw: string | null, cur: CellProps, span: number, rowspan: number, width: number, resized: boolean): string {
    let el: Element, orig: CellProps = {};
    if (raw) { el = this.frag.parse(raw); orig = parseTcPr(el); }
    else el = this.frag.parse("<w:tcPr/>");
    const O = TCPR_ORDER;
    this.patchTcSize(el, orig, span, width, resized || !raw);
    if (rowspan > 1) { const vm = setChild(el, "vMerge", O)!; setW(vm, "val", "restart"); }
    else if (orig.vMerge) setChild(el, "vMerge", O, true);
    if ((cur.shd ?? null) !== (orig.shd ?? null)) {
      if (!cur.shd) setChild(el, "shd", O, true);
      else { const sh = setChild(el, "shd", O)!; setW(sh, "val", "clear"); setW(sh, "color", "auto"); setW(sh, "fill", cur.shd); }
    }
    if ((cur.vAlign ?? null) !== (orig.vAlign ?? null)) setValEl(el, "vAlign", O, cur.vAlign ?? null);
    if (cur.borders && JSON.stringify(cur.borders) !== JSON.stringify(orig.borders)) {
      const tb = setChild(el, "tcBorders", O)!;
      for (const [i, name] of (["top", "left", "bottom", "right"] as const).entries()) {
        const b = cur.borders[name], old = child(tb, NS.w, name) || (name === "left" ? child(tb, NS.w, "start") : name === "right" ? child(tb, NS.w, "end") : null);
        if (!b || JSON.stringify(b) === JSON.stringify(orig.borders?.[name])) continue;
        const e = borderEl(el.ownerDocument!, name, b);
        // The others of a cell (its inner lines, its diagonals) come after these four.
        if (old) tb.replaceChild(e, old); else tb.insertBefore(e, children(tb, NS.w).find((c) => { const at = ["top", "left", "bottom", "right"].indexOf(c.localName === "start" ? "left" : c.localName === "end" ? "right" : c.localName); return at < 0 || at > i; }) || null);
      }
    }
    return this.frag.ser(el);
  }
}

/** `ext` is the extension the file is going to have, when it may differ from the one it was opened with. */
export function writeDocx(loaded: LoadedDoc, doc: PMNode, ext?: string): Uint8Array {
  return new DocxWriter(loaded).write(doc, ext);
}

export { parseRels, wattr };
