// document.xml -> ProseMirror document. Everything we do not model is kept as
// raw XML on the nodes so it can be written back untouched.
import { Node as PMNode } from "prosemirror-model";
import { schema, SectProps, DEFAULT_SECT, clearCssCaches } from "../schema";
import { NS, parseXml, child, children, wattr, wint, attr, onOff, serialize, escapeXml, rootNamespaceDecls, runText, descendant, descendants, NO_BREAK_HYPHEN, SOFT_HYPHEN } from "./xml";
import { Package, parseRels, resolveTarget, Relationship, mimeForExt, REL_TYPES } from "./zip";
import { DocContext, setContext } from "./styles";
import { parsePPr, parseRPr, parseTblPr, parseTrPr, parseTcPr, ParaProps, RunProps, CellProps } from "./props";
import { emuToPx, cssLenToPx } from "./units";
import { placeholderImage, emfToDataUrl } from "./images";
import { bodyOf, cropOf, outline, readArt, readVml, shapePaint, ShapeStyle, turnOf } from "./shapes";

export interface MediaEntry { part: string; url: string; ext: string; bytes: Uint8Array | null; deferred: boolean; }

/** Large media stays compressed until after first paint. */
export function shouldDeferMedia(name: string, size: number): boolean {
  return name.includes("/media/") && (size > 400_000 || /\.(emf|wmf)$/i.test(name));
}

/** Turn raw media bytes into something the webview can display. */
export function mediaUrl(bytes: Uint8Array, ext: string): string {
  if (ext === "emf" || ext === "wmf") return emfToDataUrl(bytes, ext) || placeholderImage(200, 120, ext.toUpperCase() + " image");
  return URL.createObjectURL(new Blob([bytes as BlobPart], { type: mimeForExt(ext) }));
}

/**
 * Inflate deferred media one entry per call; `onEach` receives the rId and its
 * final URL so image nodes can be updated. Resolves when everything is loaded.
 */
export function resolveDeferredMedia(loaded: LoadedDoc, onEach: (rId: string, entry: MediaEntry) => void): Promise<void> {
  const pending = Array.from(loaded.media.entries()).filter(([, m]) => m.deferred);
  return new Promise((resolve) => {
    const step = () => {
      const next = pending.shift();
      if (!next) { resolve(); return; }
      const [rId, m] = next;
      try {
        const bytes = loaded.pkg.get(m.part);
        if (bytes) { m.bytes = bytes; m.url = mediaUrl(bytes, m.ext); }
      } catch (e) { loaded.warnings.push("Failed to load " + m.part + ": " + (e as Error).message); }
      m.deferred = false;
      onEach(rId, m);
      setTimeout(step, 0);
    };
    setTimeout(step, 0);
  });
}

export interface HeaderFooter { rId: string; part: string; doc: PMNode; xml: string; }

export interface LoadedDoc {
  pkg: Package;
  ctx: DocContext;
  doc: PMNode;
  docPart: string;
  docXml: string;
  rels: Map<string, Relationship>;
  media: Map<string, MediaEntry>;
  headers: Map<string, HeaderFooter>;
  footers: Map<string, HeaderFooter>;
  rootDecls: Map<string, string>;
  warnings: string[];
  /** Original w:p / w:tr / w:tbl elements, indexed by the node's `src` attr (main document, headers and footers). */
  origEls: Element[];
  /** The nodes as they were parsed, same index; a node that is still `eq` to its entry is written back verbatim. */
  origNodes: (PMNode | undefined)[];
}

const SYMBOL_MAP: Record<number, string> = {
  0xf0b7: "•", 0xf0a7: "▪", 0xf0a8: "□", 0xf0fc: "✓", 0xf0fe: "☒", 0xf0fd: "☑", 0xf0d8: "➢", 0xf076: "❖",
  0xf06c: "●", 0xf06e: "■", 0xf075: "◆", 0xf0a1: "○", 0xf09f: "•", 0xf0a0: " ", 0xf0d7: "×", 0xf0ae: "→",
  0xf0ac: "←", 0xf0a3: "≤", 0xf0b3: "≥", 0xf0b1: "±", 0xf0b0: "°", 0xf0bc: "…", 0xf0b9: "≠", 0xf0bb: "≈",
  0xf0d6: "√", 0xf0e5: "∑", 0xf0a5: "∞", 0xf0be: "−", 0xf02d: "−", 0xf0a2: "′", 0xf0a4: "⁄", 0xf0ab: "↔",
  0xf0e0: "◊", 0xf0e8: "⇒", 0xf0f0: "ð", 0xf0d5: "∏", 0xf0f8: "ø", 0xf0b2: "″", 0xf03e: "∼",
};

export function mapSymbolChar(font: string | null | undefined, ch: string): string {
  const code = ch.codePointAt(0) || 0;
  if (code >= 0xf000 && code <= 0xf0ff) {
    if (SYMBOL_MAP[code]) return SYMBOL_MAP[code];
    if (/symbol|wingdings|webdings/i.test(font || "")) return "•";
    return String.fromCodePoint(code - 0xf000);
  }
  return ch;
}

type Json = any;

/** `buf`: the elements of the field so far, each with the marks of what surrounds it. */
interface FieldState { depth: number; buf: { el: Element; marks: Json[] }[]; instr: string; result: string; inResult: boolean; }

/** Put start tags (outermost first) and their end tags around some XML. */
export function enclose(open: string[], xml: string): string {
  return open.join("") + xml + open.map((o) => `</${/^<([^\s>]+)/.exec(o)![1]}>`).reverse().join("");
}

/** A content control (w:sdt) around blocks, rows or cells; `parent` is the one it sits in. */
export interface SdtInfo { id: number; pr: string; endPr: string; parent: SdtInfo | null; }

/** A w:tr or w:tc with what surrounds it. */
interface Slot { el: Element; sdt: SdtInfo | null; pre: string | null; post: string | null; }

const MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const RANGE_MARKER = /^(bookmark|commentRange|perm|moveFromRange|moveToRange|customXml(Ins|Del|MoveFrom|MoveTo)Range)(Start|End)$/;
const MAX_SPAN = 1000; // Word stops at 63 columns; an absurd w:gridSpan must not hang the parser

class BodyParser {
  private sdtCounter = 0;
  private rprCache = new Map<string, Json>();
  warnings: string[] = [];

  constructor(
    private ctx: DocContext,
    private rels: Map<string, Relationship>,
    private media: Map<string, MediaEntry>,
    private rootDecls: Map<string, string>,
    private origEls: Element[] = [],
  ) {}

  ser(el: Element): string { return serialize(el, this.rootDecls); }

  /** Keep the original element so an unchanged node can be written back verbatim; returns its `src` index. */
  private remember(el: Element): number { this.origEls.push(el); return this.origEls.length - 1; }

  // ---- blocks -------------------------------------------------------------

  private sdtInfo(el: Element, parent: SdtInfo | null): SdtInfo {
    const pr = child(el, NS.w, "sdtPr"), endPr = child(el, NS.w, "sdtEndPr");
    return { id: ++this.sdtCounter, pr: pr ? this.ser(pr) : "", endPr: endPr ? this.ser(endPr) : "", parent };
  }

  parseBlocks(container: Element, inTable: boolean, tblStyle: string | null, sdt: SdtInfo | null): Json[] {
    const out: Json[] = [];
    for (const el of children(container)) this.parseBlock(el, out, inTable, tblStyle, sdt);
    return out;
  }

  parseBlock(el: Element, out: Json[], inTable: boolean, tblStyle: string | null, sdt: SdtInfo | null) {
    const opaque = (label: string) => { out.push({ type: "opaque_block", attrs: { xml: this.ser(el), label, sdt } }); };
    if (el.namespaceURI === NS.w) {
      // Block-level markers: keep as opaque, rendered invisibly.
      if (RANGE_MARKER.test(el.localName)) { opaque(""); return; }
      switch (el.localName) {
        case "p": out.push(this.parseParagraph(el, inTable, tblStyle, sdt)); return;
        case "tbl": out.push(this.parseTable(el, sdt)); return;
        case "sectPr": return; // handled by caller
        case "tcPr": case "trPr": case "tblPr": case "tblGrid": case "tblPrEx": case "pPr": return; // properties, handled by their owners
        case "sdt": {
          const content = child(el, NS.w, "sdtContent");
          const info = this.sdtInfo(el, sdt);
          if (content) {
            const before = out.length;
            for (const c of children(content)) this.parseBlock(c, out, inTable, tblStyle, info);
            if (out.length === before) out.push(this.emptyParagraph(inTable, tblStyle, info));
          }
          return;
        }
        case "customXml": {
          const before = out.length;
          for (const c of children(el)) this.parseBlock(c, out, inTable, tblStyle, sdt);
          if (out.length === before) opaque("Custom XML (preserved)");
          return;
        }
        case "customXmlPr": case "proofErr": return;
        case "altChunk": opaque("Embedded content (altChunk) preserved"); return;
      }
    }
    if (el.namespaceURI === NS.mc && el.localName === "AlternateContent") {
      const choice = child(el, NS.mc, "Choice") || child(el, NS.mc, "Fallback");
      if (choice) for (const c of children(choice)) this.parseBlock(c, out, inTable, tblStyle, sdt);
      return;
    }
    opaque(`Unsupported element <${el.nodeName}> (preserved)`);
  }

  emptyParagraph(inTable: boolean, tblStyle: string | null, sdt: SdtInfo | null): Json {
    return { type: "paragraph", attrs: { pPr: null, props: {}, inTable, tblStyle, sdt, sectPr: null } };
  }

  parseParagraph(p: Element, inTable: boolean, tblStyle: string | null, sdt: SdtInfo | null): Json {
    const pPrEl = child(p, NS.w, "pPr");
    const props: ParaProps = pPrEl ? parsePPr(pPrEl, this.ctx.theme) : {};
    let sectPr: string | null = null;
    if (pPrEl) {
      const sp = child(pPrEl, NS.w, "sectPr");
      if (sp) sectPr = this.ser(sp);
    }
    const content: Json[] = [];
    const field: FieldState = { depth: 0, buf: [], instr: "", result: "", inResult: false };
    for (const el of children(p)) {
      if (el === pPrEl) continue;
      this.parseInline(el, content, [], field);
    }
    if (field.depth > 0) this.flushField(field, content);
    const src = this.remember(p);
    const attrs = { pPr: pPrEl ? this.ser(pPrEl) : null, props, inTable, tblStyle, sdt, sectPr, src };
    const node: Json = { type: "paragraph", attrs };
    if (content.length) node.content = content;
    return node;
  }

  // ---- inline -------------------------------------------------------------

  private marksFor(rPrEl: Element | null, extra: Json[]): Json[] {
    if (!rPrEl) return extra.length ? extra : [];
    const xml = this.ser(rPrEl);
    let m = this.rprCache.get(xml);
    if (!m) {
      m = { type: "rpr", attrs: { xml, props: parseRPr(rPrEl, this.ctx.theme) } };
      this.rprCache.set(xml, m);
    }
    return extra.length ? [...extra, m] : [m];
  }

  /** `<w:x attr="...">` of an element, for putting it back around edited content. */
  private attrString(el: Element): string { return Array.from(el.attributes).map((a) => `${a.name}="${escapeXml(a.value)}"`).join(" "); }

  /** Marks for the content of a wrapper that is not shown; the writer puts the wrapper back around it. */
  private wrapMarks(el: Element, marks: Json[]): Json[] {
    const at = this.attrString(el);
    const pr = child(el, NS.w, el.localName + "Pr"); // smartTagPr, customXmlPr
    const open = `<${el.nodeName}${at ? " " + at : ""}>${pr ? this.ser(pr) : ""}`;
    const cur = marks.find((m) => m.type === "wrap");
    return [...marks.filter((m) => m !== cur), { type: "wrap", attrs: { open: [...(cur ? cur.attrs.open : []), open] } }];
  }

  /** `marks` are those of the elements around (hyperlink, wrappers); every node made here carries them. */
  parseInline(el: Element, out: Json[], marks: Json[], field: FieldState) {
    // Inside a complex field everything is buffered verbatim.
    if (field.depth > 0 && !this.containsFieldChar(el)) {
      field.buf.push({ el, marks });
      if (field.inResult) field.result += runText(el);
      else field.instr += this.instrText(el);
      // The end of the field can sit in a wrapper (a tracked insertion, a content control).
      for (const f of descendants(el, NS.w, "fldChar")) { const type = wattr(f, "fldCharType"); field.depth += type === "begin" ? 1 : type === "end" ? -1 : 0; }
      if (field.depth <= 0) this.flushField(field, out);
      return;
    }
    const opaque = (attrs: Json) => { out.push({ type: "opaque_inline", attrs: { xml: this.ser(el), text: "", ...attrs }, marks }); };
    if (el.namespaceURI === NS.w) {
      if (RANGE_MARKER.test(el.localName)) { opaque({ kind: "marker" }); return; }
      switch (el.localName) {
        case "r": this.parseRun(el, out, marks, field); return;
        case "hyperlink": {
          const rid = attr(el, NS.r, "id");
          const rel = rid ? this.rels.get(rid) : undefined;
          const anchor = wattr(el, "anchor");
          const mark = { type: "link", attrs: { href: rel ? rel.target : anchor ? "#" + anchor : "", rId: rid, anchor, tooltip: wattr(el, "tooltip"), raw: this.attrString(el) } };
          for (const c of children(el)) this.parseInline(c, out, [mark, ...marks], field);
          return;
        }
        case "fldSimple": opaque({ text: runText(el), kind: "field", field: (wattr(el, "instr") || "").trim() }); return;
        case "sdt": {
          const content = child(el, NS.w, "sdtContent");
          opaque({ text: content ? runText(content) : "", kind: "sdt" });
          return;
        }
        case "smartTag": case "customXml": case "ins": case "moveTo": case "dir": case "bdo": {
          const inner = this.wrapMarks(el, marks);
          for (const c of children(el)) this.parseInline(c, out, inner, field);
          return;
        }
        case "del": case "moveFrom": opaque({ kind: "marker" }); return;
        case "pPr": case "proofErr": case "smartTagPr": case "customXmlPr": return;
      }
    }
    if (el.namespaceURI === NS.mc && el.localName === "AlternateContent") {
      const choice = child(el, NS.mc, "Choice") || child(el, NS.mc, "Fallback");
      if (choice) for (const c of children(choice)) this.parseInline(c, out, marks, field);
      return;
    }
    // Math (m:oMath, m:oMathPara; its text is in m:t, not w:t) and anything else: opaque, show its text.
    opaque({ text: el.namespaceURI === MATH_NS ? (el.textContent || "").trim() : runText(el), kind: "object" });
  }

  private containsFieldChar(el: Element): boolean {
    if (el.namespaceURI !== NS.w || el.localName !== "r") return false;
    return !!child(el, NS.w, "fldChar");
  }

  private instrText(el: Element): string {
    let s = "";
    for (const t of el.getElementsByTagNameNS(NS.w, "instrText")) s += t.textContent || "";
    return s;
  }

  private flushField(field: FieldState, out: Json[]) {
    // A field that begins in one hyperlink or tracked insertion and ends in another carries them itself.
    const around = field.buf.map(({ marks }) => marks.flatMap((m): string[] => (m.type === "link" ? [`<w:hyperlink ${m.attrs.raw}>`] : m.attrs.open)));
    const same = around.every((o) => o.join() === around[0].join());
    const xml = field.buf.map(({ el }, i) => (same ? this.ser(el) : enclose(around[i], this.ser(el)))).join("");
    const marks = same ? field.buf[0].marks : [];
    out.push({ type: "opaque_inline", attrs: { xml, text: field.result, kind: "field", field: field.instr.trim() }, marks });
    field.depth = 0; field.buf = []; field.instr = ""; field.result = ""; field.inResult = false;
  }

  /** A run with field characters: usually one, but a whole field in a single run is legal too. */
  private parseFieldRun(r: Element, out: Json[], marks: Json[], field: FieldState) {
    if (field.depth === 0) { field.buf = []; field.instr = ""; field.result = ""; field.inResult = false; }
    let inField = field.depth > 0;
    for (const c of children(r)) {
      if (c.namespaceURI === NS.w && c.localName === "fldChar") {
        const type = wattr(c, "fldCharType");
        if (type === "begin") { field.depth++; inField = true; }
        else if (type === "separate" && field.depth === 1) field.inResult = true;
        else if (type === "end" && field.depth > 0) field.depth--;
      } else if (field.inResult || field.depth === 0) field.result += runText(c);
      else if (c.localName === "instrText") field.instr += c.textContent || "";
    }
    if (!inField) { // stray separate/end of a field that began in an earlier paragraph: keep as marker
      out.push({ type: "opaque_inline", attrs: { xml: this.ser(r), text: "", kind: "marker" }, marks });
      return;
    }
    field.buf.push({ el: r, marks });
    if (field.depth === 0) this.flushField(field, out);
  }

  /** Text of a w:t as Word reads it: outer spaces count only with xml:space="preserve", a line end in the XML is a space. */
  private runTextOf(t: Element): string {
    const s = (t.textContent || "").replace(/\r?\n/g, " ");
    return t.getAttribute("xml:space") === "preserve" || t.ownerDocument.documentElement.getAttribute("xml:space") === "preserve" ? s : s.replace(/^[ \t]+|[ \t]+$/g, "");
  }

  parseRun(r: Element, out: Json[], outer: Json[], field: FieldState) {
    if (child(r, NS.w, "fldChar")) { this.parseFieldRun(r, out, outer, field); return; }
    const rPrEl = child(r, NS.w, "rPr");
    const marks = this.marksFor(rPrEl, outer);
    const rPr: string = rPrEl ? marks[marks.length - 1].attrs.xml : "";
    const withMarks = (n: Json) => { if (marks.length) n.marks = marks; return n; };
    // What is kept as XML goes back into a run of its own (with this run's properties), so its
    // neighbours in the run stay editable and are written once.
    const opaque = (c: Element, attrs: Json) => { out.push({ type: "opaque_inline", attrs: { xml: `<w:r>${rPr}${this.ser(c)}</w:r>`, text: "", ...attrs }, marks: outer }); };
    const object = (n: Json | null) => {
      if (!n) return;
      if (n.type === "opaque_inline") { n.attrs.xml = `<w:r>${rPr}${n.attrs.xml}</w:r>`; n.marks = outer; }
      else if (n.type === "textbox") { n.attrs.rPr = rPr || null; n.marks = outer.filter((m) => m.type === "wrap"); }
      else withMarks(n);
      out.push(n);
    };
    for (const c of children(r)) {
      if (c === rPrEl) continue;
      if (c.namespaceURI === NS.w) {
        switch (c.localName) {
          case "t": { const t = this.runTextOf(c); if (t) out.push(withMarks({ type: "text", text: t })); break; }
          case "tab": out.push(withMarks({ type: "tab" })); break;
          case "ptab": out.push(withMarks({ type: "tab", attrs: { raw: this.ser(c) } })); break;
          case "br": out.push(withMarks({ type: "hard_break", attrs: { kind: wattr(c, "type") || "textWrapping", clear: wattr(c, "clear") } })); break;
          case "cr": out.push(withMarks({ type: "hard_break", attrs: { kind: "textWrapping", clear: null } })); break;
          case "noBreakHyphen": out.push(withMarks({ type: "text", text: NO_BREAK_HYPHEN })); break;
          case "softHyphen": out.push(withMarks({ type: "text", text: SOFT_HYPHEN })); break;
          case "sym": {
            // Shown as the closest Unicode character, which is only a guess: the file keeps the symbol.
            const code = parseInt(wattr(c, "char") || "0", 16);
            const ch = code > 0 && code <= 0xffff ? mapSymbolChar(wattr(c, "font"), String.fromCodePoint(code)) : "";
            out.push(withMarks({ type: "opaque_inline", attrs: { xml: this.ser(c), text: ch, kind: "sym" } }));
            break;
          }
          case "drawing": object(this.parseDrawing(c, marks)); break;
          case "pict": object(this.parsePict(c, marks)); break;
          case "object": object(this.parseObject(c)); break;
          case "footnoteReference": case "endnoteReference":
            opaque(c, { text: wattr(c, "id") || "", kind: "field", field: c.localName === "footnoteReference" ? "FOOTNOTE" : "ENDNOTE" });
            break;
          case "commentReference": case "annotationRef": case "footnoteRef": case "endnoteRef":
          case "instrText": case "delText": case "delInstrText": opaque(c, { kind: "marker" }); break;
          case "lastRenderedPageBreak": break;
          case "dayShort": case "dayLong": case "monthShort": case "monthLong": case "yearShort": case "yearLong":
            opaque(c, { kind: "field", field: c.localName.toUpperCase() }); break;
          default: opaque(c, { text: runText(c), kind: "object" });
        }
      } else if (c.namespaceURI === NS.mc && c.localName === "AlternateContent") object(this.parseAlternate(c, marks));
      else opaque(c, { text: runText(c), kind: "object" });
    }
  }

  private parseAlternate(ac: Element, marks: Json[]): Json | null {
    const choice = child(ac, NS.mc, "Choice");
    const fallback = child(ac, NS.mc, "Fallback");
    const raw = this.ser(ac);
    if (choice) {
      for (const c of children(choice)) {
        if (c.namespaceURI === NS.w && c.localName === "drawing") { const n = this.parseDrawing(c, marks, raw); if (n) return n; }
        if (c.namespaceURI === NS.w && c.localName === "pict") { const n = this.parsePict(c, marks, raw); if (n) return n; }
      }
    }
    if (fallback) {
      for (const c of children(fallback)) {
        if (c.namespaceURI === NS.w && c.localName === "pict") { const n = this.parsePict(c, marks, raw); if (n) return n; }
        if (c.namespaceURI === NS.w && c.localName === "drawing") { const n = this.parseDrawing(c, marks, raw); if (n) return n; }
      }
    }
    return { type: "opaque_inline", attrs: { xml: raw, text: runText(ac), kind: "object" } };
  }

  // ---- drawings -----------------------------------------------------------

  private mediaFor(rId: string | null): MediaEntry | undefined {
    return rId ? this.media.get(rId) : undefined;
  }

  parseDrawing(d: Element, marks: Json[], rawOverride?: string): Json | null {
    const raw = rawOverride ?? this.ser(d);
    const inline = child(d, NS.wp, "inline");
    const anchor = child(d, NS.wp, "anchor");
    const box = inline || anchor;
    const shape = (text: string, w: number, h: number, wrap: Json | null, art: Json | null) => ({ type: "opaque_inline", attrs: { xml: raw, text, kind: "shape", w: w || 40, h: h || 20, wrap, art } });
    if (!box) return shape("", 40, 20, null, null);
    const extent = child(box, NS.wp, "extent");
    let w = emuToPx(parseInt(attr(extent, null, "cx") || "0", 10));
    let h = emuToPx(parseInt(attr(extent, null, "cy") || "0", 10));
    const docPr = child(box, NS.wp, "docPr");
    const name = attr(docPr, null, "name") || "";
    const alt = attr(docPr, null, "descr") || "";
    const wrap = anchor ? this.parseAnchorWrap(anchor, w) : null;
    const kind = anchor ? "anchor" : "inline";
    const graphic = child(box, NS.a, "graphic");
    const gd = child(graphic, NS.a, "graphicData");
    const uri = attr(gd, null, "uri") || "";
    if (uri.endsWith("/picture")) {
      const pic = child(gd, NS.pic, "pic");
      const blipFill = child(pic, NS.pic, "blipFill");
      const blip = child(blipFill, NS.a, "blip");
      let rId = attr(blip, NS.r, "embed") || attr(blip, NS.r, "link");
      // Prefer SVG when present (Word stores PNG fallback in blip, SVG in an extension).
      const svg = blip ? descendant(blip, NS.asvg, "svgBlip") : null;
      const svgId = svg ? attr(svg, NS.r, "embed") : null;
      let m = this.mediaFor(svgId) || this.mediaFor(rId);
      if (svgId && this.mediaFor(svgId)) rId = rId; // keep original rId for round-trip; url from svg
      const src = m ? (m.deferred ? placeholderImage(w || 100, h || 60, "Loading…") : m.url) : placeholderImage(w || 100, h || 60, "Missing image");
      const t = turnOf(child(child(pic, NS.pic, "spPr"), NS.a, "xfrm")), turn = t.rot || t.flipH || t.flipV ? t : null;
      return { type: "image", attrs: { src, w: w || 100, h: h || 60, rId, raw, kind, name, alt, wrap, crop: cropOf(blipFill), turn, media: null, origW: w || 100, origH: h || 60, ext: m ? m.ext : null } };
    }
    if (uri.endsWith("/wordprocessingShape")) {
      const wsp = child(gd, NS.wps, "wsp");
      const txbx = child(wsp, NS.wps, "txbx");
      const content = txbx ? child(txbx, NS.w, "txbxContent") : null;
      const style = this.shapeStyle(wsp, w, h);
      if (content) {
        const blocks = this.parseBlocks(content, false, null, null);
        if (!blocks.length) blocks.push(this.emptyParagraph(false, null, null));
        return { type: "textbox", attrs: { raw, w: w || null, h: h || null, kind, style, wrap }, content: blocks };
      }
      return shape("", w, h, wrap, wsp ? this.art(wsp, w, h) : null);
    }
    if (uri.endsWith("/wordprocessingGroup") || uri.endsWith("/wordprocessingCanvas")) {
      // Shown as it is, not edited; its text is there for the word count and for searching the source.
      const text = gd ? Array.from(gd.getElementsByTagNameNS(NS.w, "txbxContent")).map((t) => runText(t)).join(" ") : "";
      const root = gd ? children(gd).find((c) => c.localName === "wgp" || c.localName === "wpc") : null;
      return shape(text ? "Group: " + text.slice(0, 80) : "Group shape", w, h, wrap, root ? this.art(root, w, h) : null);
    }
    return shape(name || "Drawing", w, h, wrap, null);
  }

  private art(root: Element, w: number, h: number): Json | null {
    return readArt(root, w, h, {
      ctx: this.ctx,
      picture: (rId) => { const m = this.mediaFor(rId); return { src: m ? m.url : placeholderImage(100, 60, "Missing image") }; },
      blocks: (content) => this.parseBlocks(content, false, null, null),
    }) as Json | null;
  }

  private shapeStyle(wsp: Element | null, w: number, h: number): Json {
    const s: ShapeStyle & { path?: string } = {};
    if (!wsp) return s as Json;
    const spPr = child(wsp, NS.wps, "spPr"), p = shapePaint(wsp, spPr, this.ctx), o = outline(spPr, w || 100, h || 40);
    if (p.fill && p.fill.alpha > 0) s.fill = p.fill.color;
    if (p.line) { s.line = p.line.color; s.lineW = p.lineW; }
    if (o.round) s.radius = o.round;
    else if (!/^M0 0L[\d.]+ 0L[\d.]+ [\d.]+L0 [\d.]+Z$/.test(o.path)) s.path = o.path;
    const rot = turnOf(child(spPr, NS.a, "xfrm")).rot;
    if (rot) s.rot = rot;
    return Object.assign(s, bodyOf(child(wsp, NS.wps, "bodyPr"))) as Json;
  }

  contentWidthPx = 600;

  private parseAnchorWrap(anchor: Element, w: number): Json {
    const wrap: Json = { type: "none", float: null, behind: attr(anchor, null, "behindDoc") === "1" };
    // A place in per cent of the page stands beside the same in fixed units, for programs that do not know it.
    const place = (n: string) => child(anchor, NS.wp, n) || children(anchor, NS.mc, "AlternateContent").map((c) => descendant(child(c, NS.mc, "Fallback"), NS.wp, n)).find((e) => !!e) || null;
    const posH = place("positionH");
    const posV = place("positionV");
    const relH = attr(posH, null, "relativeFrom") || "column";
    const relV = attr(posV, null, "relativeFrom") || "paragraph";
    const alignH = child(posH, NS.wp, "align")?.textContent || null;
    const alignV = child(posV, NS.wp, "align")?.textContent || null;
    const offH = child(posH, NS.wp, "posOffset")?.textContent;
    const offV = child(posV, NS.wp, "posOffset")?.textContent;
    const dist = (n: string) => { const v = attr(anchor, null, n); return v ? emuToPx(parseInt(v, 10)) : 0; };
    wrap.distL = dist("distL"); wrap.distR = dist("distR"); wrap.distT = dist("distT"); wrap.distB = dist("distB");
    for (const c of children(anchor, NS.wp)) {
      if (c.localName === "wrapSquare") wrap.type = "square";
      else if (c.localName === "wrapTight") wrap.type = "tight";
      else if (c.localName === "wrapThrough") wrap.type = "through";
      else if (c.localName === "wrapTopAndBottom") wrap.type = "topAndBottom";
      else if (c.localName === "wrapNone") wrap.type = "none";
    }
    wrap.relH = relH; wrap.relV = relV;
    wrap.alignH = alignH; wrap.alignV = alignV;
    wrap.offH = offH ? emuToPx(parseInt(offH, 10)) : null;
    wrap.offV = offV ? emuToPx(parseInt(offV, 10)) : null;
    // Float side for the flow fallback.
    let side: string | null = null;
    if (alignH === "right" || alignH === "outside") side = "right";
    else if (alignH === "left" || alignH === "inside") side = "left";
    else if (alignH === "center") side = "center";
    else if (wrap.offH !== null) side = wrap.offH + w / 2 > this.contentWidthPx / 2 ? "right" : "left";
    if (wrap.type === "topAndBottom") wrap.float = side === "right" ? "right" : side === "center" ? "center" : "left";
    else if (wrap.type === "none") wrap.float = null;
    else wrap.float = side === "right" ? "right" : "left";
    return wrap;
  }

  parsePict(p: Element, marks: Json[], rawOverride?: string): Json | null {
    const raw = rawOverride ?? this.ser(p);
    // Find the first shape-ish VML element.
    let shape: Element | null = null;
    for (const c of children(p)) if (c.namespaceURI === NS.v && c.localName !== "shapetype") { shape = c; break; }
    if (!shape) return { type: "opaque_inline", attrs: { xml: raw, text: "", kind: "shape", w: 40, h: 20 } };
    const style = attr(shape, null, "style") || "";
    const get = (k: string) => { const m = new RegExp("(?:^|;)\\s*" + k + ":([^;]+)").exec(style); return m ? m[1].trim() : null; };
    const w = cssLenToPx(get("width")) || 0;
    const h = cssLenToPx(get("height")) || 0;
    const wrap = get("position") === "absolute" ? this.vmlWrap(shape, get, w) : null, kind = wrap ? "anchor" : "inline";
    const imagedata = descendant(shape, NS.v, "imagedata");
    if (imagedata) {
      const rId = attr(imagedata, NS.r, "id") || attr(imagedata, NS.o, "relid");
      const m = this.mediaFor(rId);
      const src = m ? m.url : placeholderImage(w || 100, h || 60, "Missing image");
      return { type: "image", attrs: { src, w: w || 100, h: h || 60, rId, raw, kind, name: attr(shape, null, "alt") || "", alt: "", wrap, media: null, origW: w || 100, origH: h || 60, ext: m ? m.ext : null } };
    }
    const boxes = descendants(p, NS.w, "txbxContent"), content = boxes[0];
    // Several boxes cannot be edited as one: show them as a shape.
    if (boxes.length > 1) return { type: "opaque_inline", attrs: { xml: raw, text: "Group: " + boxes.map((b) => runText(b)).join(" ").slice(0, 80), kind: "shape", w: w || 40, h: h || 20, wrap } };
    if (content) {
      const blocks = this.parseBlocks(content, false, null, null);
      if (!blocks.length) blocks.push(this.emptyParagraph(false, null, null));
      const st: Json = {};
      const fill = attr(shape, null, "fillcolor");
      if (fill && !/^#?fff(fff)?$/i.test(fill)) st.fill = fill.replace("#", "");
      if (attr(shape, null, "stroked") !== "f") { st.line = (attr(shape, null, "strokecolor") || "#000000").replace("#", ""); st.lineW = 1; }
      if (/mso-fit-shape-to-text:\s*t/i.test(attr(descendant(shape, NS.v, "textbox"), null, "style") || "")) st.auto = true;
      return { type: "textbox", attrs: { raw, w: w || null, h: h || null, kind, style: st, wrap }, content: blocks };
    }
    const art = readVml(shape, w, h);
    return { type: "opaque_inline", attrs: { xml: raw, text: "", kind: "shape", w: art?.w || w || 40, h: art?.h || h || 20, wrap, art } };
  }

  /** Position of a floating VML shape, in the terms DrawingML uses. */
  private vmlWrap(shape: Element, get: (k: string) => string | null, w: number): Json {
    const H = get("mso-position-horizontal"), V = get("mso-position-vertical"), px = (k: string, d = 0) => cssLenToPx(get(k)) ?? d;
    const rel = (v: string | null, d: string) => (!v || v === "text" ? d : v === "char" ? "character" : v.replace(/-margin-area$/, "Margin"));
    const kind = attr(descendant(shape, NS.w10, "wrap") || descendant(shape.parentElement, NS.w10, "wrap"), null, "type") || "none";
    const wrap: Json = {
      type: kind, float: null, behind: /^-/.test(get("z-index") || ""),
      relH: rel(get("mso-position-horizontal-relative"), "column"), relV: rel(get("mso-position-vertical-relative"), "paragraph"),
      alignH: H && H !== "absolute" ? H : null, alignV: V && V !== "absolute" ? V : null,
      offH: px("margin-left") + px("left"), offV: px("margin-top") + px("top"),
      distL: px("mso-wrap-distance-left", 12), distR: px("mso-wrap-distance-right", 12), distT: px("mso-wrap-distance-top"), distB: px("mso-wrap-distance-bottom"),
    };
    wrap.float = kind === "none" ? null : wrap.alignH === "right" || (!wrap.alignH && wrap.offH + w / 2 > this.contentWidthPx / 2) ? "right" : "left";
    return wrap;
  }

  parseObject(o: Element): Json | null {
    const raw = this.ser(o);
    const shape = descendant(o, NS.v, "shape");
    const imagedata = shape ? descendant(shape, NS.v, "imagedata") : null;
    const style = attr(shape, null, "style") || "";
    const get = (k: string) => { const m = new RegExp("(?:^|;)\\s*" + k + ":([^;]+)").exec(style); return m ? m[1].trim() : null; };
    const w = cssLenToPx(get("width")) || 100, h = cssLenToPx(get("height")) || 60;
    const rId = imagedata ? attr(imagedata, NS.r, "id") : null;
    const m = this.mediaFor(rId);
    const src = m ? m.url : placeholderImage(w, h, "Embedded object");
    return { type: "image", attrs: { src, w, h, rId, raw, kind: "object", name: "Embedded object", alt: "", wrap: null, media: null, origW: w, origH: h, ext: m ? m.ext : null } };
  }

  // ---- tables -------------------------------------------------------------

  /**
   * The rows of a table or the cells of a row, also those inside content controls and custom XML
   * (any depth: a repeating section is two controls around each row), with the bookmark and
   * comment range markers that stand between them.
   */
  private collect(owner: Element, name: "tr" | "tc"): Slot[] {
    const out: Slot[] = [];
    let pre = "";
    const walk = (container: Element, sdt: SdtInfo | null) => {
      for (const c of children(container)) {
        if (c.namespaceURI === NS.w) {
          if (c.localName === name) { out.push({ el: c, sdt, pre: pre || null, post: null }); pre = ""; continue; }
          if (c.localName === "sdt") { const content = child(c, NS.w, "sdtContent"); if (content) walk(content, this.sdtInfo(c, sdt)); continue; }
          if (c.localName === "customXml") { walk(c, sdt); continue; }
          if (/^(tblPr|tblGrid|tblPrEx|trPr|customXmlPr|proofErr)$/.test(c.localName)) continue;
        }
        pre += this.ser(c);
      }
    };
    walk(owner, null);
    if (pre && out.length) out[out.length - 1].post = pre;
    return out;
  }

  parseTable(tbl: Element, sdt: SdtInfo | null): Json {
    const tblPrEl = child(tbl, NS.w, "tblPr");
    const props = parseTblPr(tblPrEl);
    const tblStyle = props.tblStyle || null;
    const trs = this.collect(tbl, "tr").map((slot) => {
      const trPrEl = child(slot.el, NS.w, "trPr");
      const before = Math.min(MAX_SPAN, Math.max(0, wint(child(trPrEl, NS.w, "gridBefore"), "val") || 0));
      const tcs = this.collect(slot.el, "tc").map((c) => {
        const pr = child(c.el, NS.w, "tcPr"), cprops: CellProps = parseTcPr(pr);
        return { ...c, pr, cprops, span: Math.min(MAX_SPAN, Math.max(1, cprops.gridSpan || 1)) };
      });
      return { ...slot, trPrEl, before, tcs, width: tcs.reduce((n, c) => n + c.span, before) };
    });
    // Column widths. Columns w:tblGrid leaves out (some producers write none) come from the cells.
    const grid = children(child(tbl, NS.w, "tblGrid"), NS.w, "gridCol").map((g) => wint(g, "w") ?? 0);
    const given = grid.length, gridCount = trs.reduce((n, r) => Math.max(n, r.width), Math.max(1, given));
    if (given < gridCount) {
      for (const r of trs) {
        let col = r.before;
        for (const c of r.tcs) { if (c.span === 1 && col >= given && !grid[col] && c.cprops.width?.type === "dxa" && c.cprops.width.w > 0) grid[col] = c.cprops.width.w; col += c.span; }
      }
      for (let i = given; i < gridCount; i++) grid[i] ??= Math.round(9000 / gridCount);
    }
    // Build rows with vMerge resolution.
    const rows: Json[] = [];
    // open[col] = the cell json that started a vertical merge covering this column
    const open: (Json | null)[] = new Array(gridCount).fill(null);
    for (const r of trs) {
      const cells: Json[] = [];
      let col = r.before, pre = "";
      if (col > 0) { cells.push(this.padCell(col, grid, 0)); open.fill(null, 0, col); }
      for (const c of r.tcs) {
        const { span, cprops } = c;
        pre += c.pre || "";
        const above = open[col];
        if (cprops.vMerge === "continue" && above && above.attrs.colspan === span && (col === 0 || open[col - 1] !== above)) {
          above.attrs.rowspan += 1;
          (above.attrs.vmergeTcPr as string[]).push(this.ser(c.el));
          pre += c.post || ""; // goes to the next cell that shows
        } else {
          const colwidth = grid.slice(col, col + span).map((w) => Math.round(emuToPx(w * 635)));
          const cell: Json = {
            type: "table_cell",
            attrs: { colspan: span, rowspan: 1, colwidth, tcPr: c.pr ? this.ser(c.pr) : null, props: cprops, vmergeTcPr: [], sdt: c.sdt, pre: pre || null, post: c.post },
            content: this.parseBlocks(c.el, true, tblStyle, null),
          };
          if (!cell.content.length) cell.content.push(this.emptyParagraph(true, tblStyle, null));
          cells.push(cell);
          pre = "";
          for (let i = 0; i < span; i++) open[col + i] = cprops.vMerge === "restart" ? cell : null;
        }
        col += span;
      }
      const lastCell = cells[cells.length - 1];
      if (pre && lastCell) lastCell.attrs.post = (lastCell.attrs.post || "") + pre;
      // Word allows short rows; pad so the table map is rectangular.
      if (col < gridCount) { cells.push(this.padCell(gridCount - col, grid, col)); open.fill(null, col); }
      const exEl = child(r.el, NS.w, "tblPrEx");
      rows.push({ type: "table_row", attrs: { trPr: r.trPrEl ? this.ser(r.trPrEl) : null, tblPrEx: exEl ? this.ser(exEl) : null, props: parseTrPr(r.trPrEl), sdt: r.sdt, pre: r.pre, post: (lastCell ? "" : pre) + (r.post || "") || null, src: this.remember(r.el) }, content: cells });
    }
    if (!rows.length) rows.push({ type: "table_row", attrs: { trPr: null, props: {} }, content: [this.padCell(gridCount, grid, 0)] });
    return { type: "table", attrs: { tblPr: tblPrEl ? this.ser(tblPrEl) : null, props, grid, sdt, src: this.remember(tbl) }, content: rows };
  }

  private padCell(span: number, grid: number[], col: number): Json {
    const colwidth = grid.slice(col, col + span).map((w) => Math.round(emuToPx(w * 635)));
    return {
      type: "table_cell",
      attrs: { colspan: span, rowspan: 1, colwidth, tcPr: null, props: { pad: true }, vmergeTcPr: [] },
      content: [this.emptyParagraph(true, null, null)],
    };
  }
}

// ---------------------------------------------------------------------------

export function parseSectPr(sp: Element | null, ser: (e: Element) => string): SectProps {
  const s: SectProps = { ...DEFAULT_SECT, headers: {}, footers: {} };
  if (!sp) return s;
  const pgSz = child(sp, NS.w, "pgSz");
  if (pgSz) { s.pgW = wint(pgSz, "w") ?? s.pgW; s.pgH = wint(pgSz, "h") ?? s.pgH; s.orient = wattr(pgSz, "orient"); }
  const mar = child(sp, NS.w, "pgMar");
  if (mar) {
    s.marT = wint(mar, "top") ?? s.marT; s.marR = wint(mar, "right") ?? s.marR;
    s.marB = wint(mar, "bottom") ?? s.marB; s.marL = wint(mar, "left") ?? s.marL;
    s.header = wint(mar, "header") ?? s.header; s.footer = wint(mar, "footer") ?? s.footer;
    s.gutter = wint(mar, "gutter") ?? 0;
  }
  // A negative margin is as far from the edge, but lets a tall header overlap the text.
  s.marT = Math.abs(s.marT); s.marB = Math.abs(s.marB);
  s.titlePg = !!onOff(child(sp, NS.w, "titlePg"));
  for (const h of children(sp, NS.w, "headerReference")) {
    const t = wattr(h, "type") || "default"; const id = attr(h, NS.r, "id");
    if (id) (s.headers as any)[t] = id;
  }
  for (const f of children(sp, NS.w, "footerReference")) {
    const t = wattr(f, "type") || "default"; const id = attr(f, NS.r, "id");
    if (id) (s.footers as any)[t] = id;
  }
  const cols = child(sp, NS.w, "cols");
  s.cols = wint(cols, "num") || 1;
  s.xml = ser(sp);
  return s;
}

function loadMedia(pkg: Package, sourcePart: string, rels: Map<string, Relationship>, media: Map<string, MediaEntry>, warnings: string[], later = true) {
  for (const rel of rels.values()) {
    if (rel.type !== REL_TYPES.image) continue;
    if (rel.mode === "External") continue;
    const part = resolveTarget(sourcePart, rel.target);
    const ext = (part.split(".").pop() || "").toLowerCase();
    if (later && pkg.isDeferred(part)) {
      media.set(rel.id, { part, url: placeholderImage(200, 120, "Loading…"), ext, bytes: null, deferred: true });
      continue;
    }
    const bytes = pkg.get(part);
    if (!bytes) { warnings.push("Missing media part " + part); continue; }
    media.set(rel.id, { part, url: mediaUrl(bytes, ext), ext, bytes, deferred: false });
  }
}

const STRICT_NS = "http://purl.oclc.org/ooxml/";

/** "Strict Open XML" files use their own namespace names; the same file with the usual ones is what Word saves by default. */
function strictToTransitional(pkg: Package) {
  for (const name of Array.from(pkg.parts.keys())) {
    if (!/\.(xml|rels)$/i.test(name)) continue;
    const xml = pkg.text(name)!;
    if (!xml.includes(STRICT_NS)) continue;
    pkg.setText(name, xml.replace(/="http:\/\/purl\.oclc\.org\/ooxml\/(\w+)\/([\w/]+)"/g, (_m, area: string, rest: string) =>
      `="http://schemas.openxmlformats.org/${area}/2006/${rest.replace(/(extended|custom)Properties$/, "$1-properties")}"`).replace(/\s[\w:]*conformance="strict"/, ""));
  }
}

const LENGTH = /="-?[\d.]+(?:pt|in|cm|mm|pc|pi|%)"/;
const PT: Record<string, number> = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, pi: 12 };

/** Lengths may be written with a unit ("2.5cm"); turn them into the plain numbers everything here works with. */
function plainLengths(xml: string): string {
  if (!LENGTH.test(xml)) return xml;
  return xml.replace(/<w:(pgSz|pgMar|cols?|ind|spacing|tab|tblW|tcW|gridCol|tblInd|trHeight|tblCellSpacing|wBefore|wAfter|top|left|bottom|right|start|end|defaultTabStop|sz|szCs|kern|position|tblpPr|framePr|docGrid)\b[^>]*>/g, (tag, name) =>
    tag.replace(/="(-?[\d.]+)(pt|in|cm|mm|pc|pi|%)"/g, (_m, n, unit) => {
      const halfPoints = /^(sz|szCs|kern|position)$/.test(name);
      return `="${Math.round(parseFloat(n) * (unit === "%" ? 50 : PT[unit] * (halfPoints ? 2 : 20)))}"`;
    }));
}

export function loadDocx(bytes: Uint8Array): LoadedDoc {
  const pkg = Package.fromBytes(bytes, shouldDeferMedia);
  const warnings: string[] = [];
  // Locate the main document part via package rels.
  if (pkg.text("_rels/.rels")?.includes(STRICT_NS)) strictToTransitional(pkg);
  const pkgRels = parseRels(pkg.text("_rels/.rels"));
  let docPart = "word/document.xml";
  for (const r of pkgRels.values()) if (r.type === REL_TYPES.officeDocument) { docPart = resolveTarget("", r.target); break; }
  if (!pkg.has(docPart)) throw new Error("Not a Word document (missing " + docPart + ")");
  const relsPart = resolveTarget(docPart, "_rels/" + docPart.split("/").pop() + ".rels");
  const rels = parseRels(pkg.text(relsPart));
  const partFor = (type: string, fallback: string) => {
    for (const r of rels.values()) if (r.type === type) return resolveTarget(docPart, r.target);
    return fallback;
  };
  const part = (type: string, fallback: string) => { const xml = pkg.text(partFor(type, resolveTarget(docPart, fallback))); return xml && plainLengths(xml); };
  const ctx = DocContext.parse(
    part(REL_TYPES.styles, "styles.xml"),
    part(REL_TYPES.theme, "theme/theme1.xml"),
    part(REL_TYPES.numbering, "numbering.xml"),
    part(REL_TYPES.settings, "settings.xml"),
  );
  setContext(ctx);
  clearCssCaches();

  const media = new Map<string, MediaEntry>();
  loadMedia(pkg, docPart, rels, media, warnings);

  const docXml = plainLengths(pkg.text(docPart)!);
  const xml = parseXml(docXml);
  const root = xml.documentElement;
  const rootDecls = rootNamespaceDecls(root);
  const body = child(root, NS.w, "body");
  if (!body) throw new Error("Document has no body");
  const origEls: Element[] = [];
  const origNodes: (PMNode | undefined)[] = [];
  const recordNodes = (d: PMNode) => d.descendants((n) => { if (typeof n.attrs.src === "number") origNodes[n.attrs.src] = n; });
  const parser = new BodyParser(ctx, rels, media, rootDecls, origEls);
  const sect = parseSectPr(child(body, NS.w, "sectPr"), (e) => parser.ser(e));
  parser.contentWidthPx = Math.max(100, (sect.pgW - sect.marL - sect.marR) / 15);
  const blocks = parser.parseBlocks(body, false, null, null);
  if (!blocks.length) blocks.push(parser.emptyParagraph(false, null, null));
  const doc = schema.nodeFromJSON({ type: "doc", attrs: { sect }, content: blocks });
  recordNodes(doc);
  warnings.push(...parser.warnings);

  // Headers & footers referenced by the final section.
  const headers = new Map<string, HeaderFooter>();
  const footers = new Map<string, HeaderFooter>();
  const loadHF = (rId: string, into: Map<string, HeaderFooter>) => {
    const rel = rels.get(rId);
    if (!rel) return;
    const part = resolveTarget(docPart, rel.target);
    const text = plainLengths(pkg.text(part) || "");
    if (!text) return;
    try {
      const hfRels = parseRels(pkg.text(part.split("/").slice(0, -1).join("/") + "/_rels/" + part.split("/").pop() + ".rels"));
      const hfMedia = new Map<string, MediaEntry>();
      loadMedia(pkg, part, hfRels, hfMedia, warnings, false);   // on every page: there is nothing to gain by waiting
      const hx = parseXml(text);
      const p = new BodyParser(ctx, hfRels, hfMedia, rootNamespaceDecls(hx.documentElement), origEls);
      const hb = p.parseBlocks(hx.documentElement, false, null, null);
      if (!hb.length) hb.push(p.emptyParagraph(false, null, null));
      const hdoc = schema.nodeFromJSON({ type: "doc", attrs: { sect }, content: hb });
      recordNodes(hdoc);
      into.set(rId, { rId, part, doc: hdoc, xml: text });
    } catch (e) {
      warnings.push("Failed to parse " + part + ": " + (e as Error).message);
    }
  };
  for (const id of Object.values(sect.headers)) if (id) loadHF(id, headers);
  for (const id of Object.values(sect.footers)) if (id) loadHF(id, footers);

  return { pkg, ctx, doc, docPart, docXml, rels, media, headers, footers, rootDecls, warnings, origEls, origNodes };
}

/** Create an empty document with a built-in default template. */
export function emptyDocument(): PMNode {
  return schema.nodeFromJSON({
    type: "doc",
    attrs: { sect: { ...DEFAULT_SECT, headers: {}, footers: {} } },
    content: [{ type: "paragraph", attrs: { pPr: null, props: {}, inTable: false, tblStyle: null, sdt: null, sectPr: null } }],
  });
}

export { runText };
