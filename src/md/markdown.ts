// Markdown <-> document, and HTML normalization used for paste and import.
import { Marked } from "marked";
import { Node as PMNode, DOMParser as PMDOMParser } from "prosemirror-model";
import { schema } from "../schema";
import { ctx } from "../docx/styles";
import { RunProps, ParaProps } from "../docx/props";
import { paragraphStyle, effectiveRunProps } from "../schema";

// ---------------------------------------------------------------------------
// HTML -> normalized HTML (one <span data-rpr> per text run, flat paragraphs)

interface Inline { b?: boolean; i?: boolean; u?: string; strike?: boolean; font?: string; size?: number; color?: string; highlight?: string; shd?: string; vertAlign?: string; }

function parseColor(v: string): string | null {
  v = v.trim();
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(v);
  if (m) return [m[1], m[2], m[3]].map((x) => parseInt(x, 10).toString(16).padStart(2, "0")).join("").toUpperCase();
  if (/^#[0-9a-f]{6}$/i.test(v)) return v.slice(1).toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(v)) return v.slice(1).split("").map((c) => c + c).join("").toUpperCase();
  const named: Record<string, string> = { black: "000000", white: "FFFFFF", red: "FF0000", blue: "0000FF", green: "008000", yellow: "FFFF00", gray: "808080", grey: "808080", orange: "FFA500", purple: "800080" };
  return named[v.toLowerCase()] || null;
}

function sizeToHalfPt(v: string, base: number): number | null {
  const m = /^([\d.]+)(px|pt|em|rem|%)?$/.exec(v.trim());
  if (!m) {
    const kw: Record<string, number> = { "xx-small": 14, "x-small": 16, small: 20, medium: 22, large: 27, "x-large": 36, "xx-large": 48 };
    return kw[v.trim()] || null;
  }
  const n = parseFloat(m[1]);
  switch (m[2]) {
    case "pt": return Math.round(n * 2);
    case "em": case "rem": return Math.round(n * base);
    case "%": return Math.round((n / 100) * base);
    default: return Math.round(n * 1.5); // px -> half-points (96dpi)
  }
}

function inlineFrom(el: HTMLElement, inh: Inline): Inline {
  const out: Inline = { ...inh };
  const tag = el.tagName.toLowerCase();
  if (tag === "b" || tag === "strong") out.b = true;
  if (tag === "i" || tag === "em" || tag === "cite" || tag === "var") out.i = true;
  if (tag === "u" || tag === "ins") out.u = "single";
  if (tag === "s" || tag === "strike" || tag === "del") out.strike = true;
  if (tag === "sup") out.vertAlign = "superscript";
  if (tag === "sub") out.vertAlign = "subscript";
  if (tag === "code" || tag === "kbd" || tag === "samp" || tag === "tt") { out.font = "Consolas"; if (!el.closest("pre")) out.shd = "F2F2F2"; }
  if (tag === "mark") out.highlight = "yellow";
  if (tag === "font") {
    const face = el.getAttribute("face"); if (face) out.font = face.split(",")[0].replace(/["']/g, "").trim();
    const color = el.getAttribute("color"); const c = color && parseColor(color); if (c) out.color = c;
    const size = el.getAttribute("size"); if (size) { const map: Record<string, number> = { "1": 16, "2": 20, "3": 24, "4": 28, "5": 36, "6": 48, "7": 72 }; if (map[size]) out.size = map[size]; }
  }
  const st = el.style;
  if (st) {
    const fw = st.fontWeight; if (fw) out.b = fw === "bold" || fw === "bolder" || parseInt(fw, 10) >= 600;
    const fs = st.fontStyle; if (fs) out.i = fs === "italic" || fs === "oblique";
    const td = st.textDecorationLine || st.textDecoration; if (td) { if (/underline/.test(td)) out.u = "single"; if (/line-through/.test(td)) out.strike = true; if (td === "none") { out.u = undefined; } }
    const ff = st.fontFamily; if (ff) { const f = ff.split(",")[0].replace(/["']/g, "").trim(); if (f && !/^(serif|sans-serif|monospace|system-ui|inherit)$/i.test(f)) out.font = f; }
    const fsz = st.fontSize; if (fsz) { const s = sizeToHalfPt(fsz, out.size || 22); if (s) out.size = s; }
    const col = st.color; if (col) { const c = parseColor(col); if (c) out.color = c; }
    const bg = st.backgroundColor; if (bg && bg !== "transparent") { const c = parseColor(bg); if (c && c !== "FFFFFF") out.shd = c; }
    const va = st.verticalAlign; if (va === "super") out.vertAlign = "superscript"; else if (va === "sub") out.vertAlign = "subscript";
  }
  return out;
}

function rprJson(inl: Inline): string | null {
  const p: RunProps = {};
  if (inl.b) p.b = true; if (inl.i) p.i = true; if (inl.u) p.u = inl.u; if (inl.strike) p.strike = true;
  if (inl.font) p.font = inl.font; if (inl.size) p.size = inl.size; if (inl.color) p.color = inl.color;
  if (inl.highlight) p.highlight = inl.highlight; if (inl.shd) p.shd = inl.shd; if (inl.vertAlign) p.vertAlign = inl.vertAlign;
  return Object.keys(p).length ? JSON.stringify(p) : null;
}

/**
 * A formula in HTML: our own markers (from Markdown or the clipboard), or KaTeX / MathJax /
 * MathML output pasted from a web page, which carries the TeX source as an annotation.
 */
function mathOf(el: HTMLElement): { tex: string; display: boolean; block: boolean; fence: string | null } | null {
  const kind = el.getAttribute("data-math");
  if (kind) return { tex: el.getAttribute("data-tex") || "", display: kind === "display", block: el.tagName.toLowerCase() === "div", fence: el.getAttribute("data-fence") };
  const cls = el.classList;
  if (cls && (cls.contains("katex") || cls.contains("katex-display") || el.tagName.toLowerCase() === "math" || cls.contains("MathJax") || el.tagName.toLowerCase() === "mjx-container")) {
    const ann = el.querySelector('annotation[encoding="application/x-tex"]');
    const tex = ann?.textContent?.trim() || el.getAttribute("alttext") || "";
    if (!tex) return null;
    const display = cls.contains("katex-display") || !!el.querySelector(".katex-display") || el.getAttribute("display") === "block" || el.getAttribute("display") === "true";
    return { tex, display, block: display, fence: null };
  }
  return null;
}

const BLOCK_TAGS = new Set(["p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "li", "ul", "ol", "blockquote", "pre", "table", "tr", "td", "th", "tbody", "thead", "tfoot", "section", "article", "header", "footer", "main", "nav", "aside", "hr", "figure", "figcaption", "dl", "dt", "dd", "address", "center"]);

interface ListCtx { numId: number; level: number; kind: "bullet" | "decimal"; }
interface LinkCtx { href: string; title: string | null; }

/**
 * What a Markdown block needs to be written back that Word has no property for. It rides along in
 * the paragraph's (or table's) `props`; the DOCX writer ignores keys it does not know.
 */
interface MdProps extends ParaProps {
  mdBox?: string;     // containers around the block, outermost first: ">" a quote, "-" a list item it continues
  mdMark?: string;    // list marker used in the file: "-" "*" "+", or "." ")" after the number
  mdLeft?: boolean;   // table column written as ":---"
  mdLoose?: boolean;  // list items separated by blank lines
  mdCode?: number;    // which fenced block the paragraph came from (Enter splits it into several)
  mdLang?: string;    // info string of the fence: "js"
  mdFence?: string;   // "---": YAML front matter
}

interface NormalizeOptions {
  md: boolean;   // our own Markdown output: keep tabs, non-breaking spaces and source references
  newList: (kind: "bullet" | "decimal") => number;
}

/** Create a list; numbers are plain decimals on every level, as both HTML and Markdown show them. */
function newDecimalOrBulletList(o: NormalizeOptions, kind: "bullet" | "decimal", level: number, start: number): number {
  const id = o.newList(kind);
  const abs = ctx.abstractNums.get(ctx.nums.get(id)?.abstractNumId ?? -1);
  if (kind === "decimal" && abs) for (const l of abs.levels.values()) { l.numFmt = "decimal"; l.lvlJc = "left"; if (l.ilvl === level) l.start = start; }
  return id;
}

/**
 * Collects HTML into `out`, rewritten so that every text node is wrapped in a single
 * <span data-rpr> with its effective formatting, lists are flat numbered paragraphs, and only
 * structure the schema understands remains.
 */
function normalizer(src: Document, o: NormalizeOptions) {
  const out = src.createElement("div");
  const listCache = new Map<string, number>();
  const listId = (kind: "bullet" | "decimal", key: string, level: number, start: number) => {
    let id = listCache.get(key);
    if (!id) { id = newDecimalOrBulletList(o, kind, level, start); listCache.set(key, id); }
    return id;
  };

  let curPara: HTMLElement | null = null;
  let pendingAttrs: Record<string, string> = {};
  let box = "";                                                      // containers of the block being read
  let item: { num: string; box: string; md: MdProps } | null = null; // list item still without its first paragraph
  let mdText = o.md;                                                 // current text comes from Markdown, not from an HTML block
  const ensurePara = (attrs?: Record<string, string>, extra?: MdProps) => {
    if (!curPara) {
      curPara = src.createElement("p");
      for (const [k, v] of Object.entries(attrs || pendingAttrs)) curPara.setAttribute(k, v);
      const md: MdProps = { ...extra };
      let within = box;
      if (item) { curPara.setAttribute("data-num", item.num); within = item.box; Object.assign(md, item.md); item = null; }
      else {
        // A further block of a list item: it lines up with the item's text and has no number of its own.
        const depth = within.split("-").length - 1;
        if (depth) { md.indLeft = 720 * depth; if (!curPara.hasAttribute("data-style")) { const ls = ctx.styleIdByName("List Paragraph"); if (ls) curPara.setAttribute("data-style", ls); } }
      }
      if (within) md.mdBox = within;
      if (Object.keys(md).length) curPara.setAttribute("data-md", JSON.stringify(md));
      out.appendChild(curPara);
    }
    return curPara;
  };
  const endPara = () => {
    // The line break before a closing HTML tag is not a space at the end of the paragraph.
    const last = o.md && !mdText && curPara ? (curPara as HTMLElement).lastElementChild : null;
    if (last && last.hasAttribute("data-mdraw") === false && last.tagName === "SPAN" && !last.className && !last.hasAttribute("data-math")) last.textContent = last.textContent!.replace(/[ \t]+$/, "");
    curPara = null;
  };

  const emitText = (text: string, inl: Inline, link: LinkCtx | null, pre: boolean) => {
    // Markdown keeps non-breaking spaces and tabs; browsers put &nbsp; next to inline tags when
    // copying, so pasted ones become ordinary spaces.
    if (!pre) text = !o.md ? text.replace(/\s+/g, " ") : mdText ? text.replace(/[ \t\r\f]*\n[ \t\r\f]*/g, " ") : text.replace(/[ \t\r\n\f]+/g, " ");
    if (!text) return;
    if (!pre) {
      // Whitespace between blocks must not create paragraphs.
      if (!curPara && !text.trim()) return;
      if (curPara && !curPara.childNodes.length && !text.trim()) return;
      if (o.md && (!curPara || !curPara.childNodes.length || curPara.lastElementChild?.tagName === "BR")) text = text.replace(/^[ \t]+/, "");
    }
    const p = ensurePara();
    let target: HTMLElement = p;
    if (link) { const a = src.createElement("a"); a.setAttribute("href", link.href); if (link.title) a.setAttribute("title", link.title); p.appendChild(a); target = a; }
    const j = rprJson(inl);
    const run = (t: string) => { const span = src.createElement("span"); if (j) span.setAttribute("data-rpr", j); span.textContent = t; target.appendChild(span); };
    if (pre) {
      text.split("\n").forEach((line, i) => { if (i > 0) target.appendChild(src.createElement("br")); if (line) run(line); });
      return;
    }
    if (!o.md) { run(text); return; }
    text.split("\t").forEach((t, i) => { if (i > 0) target.appendChild(tabEl()); if (t) run(t); });
  };
  const tabEl = () => { const t = src.createElement("span"); t.className = "om-tab"; return t; };
  /** An inline object (picture, formula, break); it keeps the link around it. */
  const emitNode = (node: HTMLElement, link: LinkCtx | null, paraAttrs: Record<string, string>) => {
    const p = ensurePara(paraAttrs);
    if (!link) { p.appendChild(node); return; }
    const a = src.createElement("a"); a.setAttribute("href", link.href); if (link.title) a.setAttribute("title", link.title);
    a.appendChild(node); p.appendChild(a);
  };

  const walk = (node: Node, inl: Inline, link: LinkCtx | null, list: ListCtx | null, pre: boolean, paraAttrs: Record<string, string>) => {
    if (node.nodeType === 3) { emitText(node.nodeValue || "", inl, link, pre); return; }
    if (node.nodeType === 8 && o.md && curPara) { const c = src.createElement("span"); c.setAttribute("data-mdraw", `<!--${node.nodeValue}-->`); (curPara as HTMLElement).appendChild(c); return; }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();
    if (tag === "script" || tag === "style" || tag === "head" || tag === "meta" || tag === "title" || tag === "o:p") return;
    if (tag === "br") { emitNode(src.createElement("br"), link, paraAttrs); return; }
    if (tag === "input" && list && (el.getAttribute("type") || "").toLowerCase() === "checkbox") { emitText(el.hasAttribute("checked") ? "[x]" : "[ ]", inl, link, false); return; }
    // The editor's own inline nodes, copied from another window.
    if (el.classList.contains("om-tab")) { emitNode(tabEl(), link, paraAttrs); return; }
    if (el.classList.contains("om-pagebreak") || /(^|;)\s*(page-)?break-after\s*:\s*(always|page)/i.test(el.getAttribute("style") || "")) {
      for (const c of Array.from(el.childNodes)) if (!(c as HTMLElement).classList?.contains("om-pagebreak-label")) walk(c, inl, link, list, pre, paraAttrs);
      const br = src.createElement("span"); br.className = "om-pagebreak";
      emitNode(br, null, paraAttrs);
      if (BLOCK_TAGS.has(tag)) endPara();
      return;
    }
    const math = mathOf(el);
    if (math) {
      const span = src.createElement("span");
      span.setAttribute("data-math", math.display ? "display" : "inline");
      span.setAttribute("data-tex", math.tex);
      if (math.fence) span.setAttribute("data-fence", math.fence);
      if (math.display && math.block) {
        // Display math on its own: a centered paragraph holding just the formula.
        endPara();
        ensurePara({ "data-align": "center" }).appendChild(span);
        endPara();
      } else emitNode(span, link, paraAttrs);
      return;
    }
    if (tag === "img") {
      const s = el.getAttribute("src"); if (!s) return;
      const img = src.createElement("img");
      img.setAttribute("src", s); img.setAttribute("alt", el.getAttribute("alt") || "");
      const size = (v: string | null) => (v && !v.trim().endsWith("%") ? parseFloat(v) : 0) || 0;
      const w = size(el.getAttribute("width") || el.style.width), h = size(el.getAttribute("height") || el.style.height);
      if (w) img.setAttribute("width", String(w)); if (h) img.setAttribute("height", String(h));
      if (o.md) { img.setAttribute("data-ref", s); img.setAttribute("title", el.getAttribute("title") || ""); }
      emitNode(img, link, paraAttrs);
      return;
    }
    if (tag === "hr") { if (item) ensurePara({}); endPara(); const p = ensurePara({ "data-hr": "1" }); p.appendChild(src.createElement("span")); endPara(); return; }
    if (tag === "a") { const href = el.getAttribute("href"); if (href) link = { href, title: el.getAttribute("title") }; }
    if (tag === "table") {
      if (item) ensurePara({});   // a list item starting with a table still needs its number
      endPara();
      const t = src.createElement("table");
      if (box) t.setAttribute("data-md", JSON.stringify({ mdBox: box }));
      const tbody = src.createElement("tbody");
      t.appendChild(tbody);
      const saved = { box, pendingAttrs };
      for (const tr of Array.from(el.querySelectorAll("tr"))) {
        if (tr.closest("table") !== el) continue;
        const row = src.createElement("tr");
        for (const cell of Array.from(tr.children)) {
          const ct = cell.tagName.toLowerCase();
          if (ct !== "td" && ct !== "th") continue;
          const td = src.createElement("td");
          if (cell.getAttribute("colspan")) td.setAttribute("colspan", cell.getAttribute("colspan")!);
          if (cell.getAttribute("rowspan")) td.setAttribute("rowspan", cell.getAttribute("rowspan")!);
          const bg = (cell as HTMLElement).style?.backgroundColor; if (bg) td.style.backgroundColor = bg;
          const al = (cell as HTMLElement).style?.textAlign || cell.getAttribute("align");
          // Cell content: render into a temporary container
          const saveOut = out.childNodes.length;
          curPara = null; box = "";
          const cellAttrs: Record<string, string> = al ? { "data-align": al } : {};
          pendingAttrs = cellAttrs;
          const cellInl = ct === "th" ? { ...inl, b: true } : inl;
          for (const c of Array.from(cell.childNodes)) walk(c, inlineFrom(cell as HTMLElement, cellInl), link, null, pre, cellAttrs);
          curPara = null;
          const produced = Array.from(out.childNodes).slice(saveOut);
          if (!produced.length) { const p = src.createElement("p"); if (al) p.setAttribute("data-align", al); produced.push(p); }
          for (const p of produced) td.appendChild(p);
          if (o.md && al === "left") for (const p of Array.from(td.children)) p.setAttribute("data-md", '{"mdLeft":true}');   // the default, but written in the file
          row.appendChild(td);
        }
        if (row.childNodes.length) tbody.appendChild(row);
      }
      box = saved.box; pendingAttrs = saved.pendingAttrs;
      if (tbody.childNodes.length) out.appendChild(t);
      endPara();
      return;
    }
    if (tag === "ul" || tag === "ol") {
      if (item) ensurePara({});   // "- - x": the outer item is empty
      endPara();
      const kind = tag === "ul" ? "bullet" : "decimal";
      const level = list ? Math.min(8, list.level + 1) : 0;
      const start = tag === "ol" ? parseInt(el.getAttribute("start") || "1", 10) || (el.getAttribute("start") === "0" ? 0 : 1) : 1;
      // A nested list of the same kind is the next level of its parent. Any other needs a definition
      // of its own, or "- a" with numbered steps under it would come out as bullets.
      const numId = list && list.kind === kind && start === 1 ? list.numId
        : listId(kind, list && kind === "bullet" ? `${list.numId}/${level}` : `${kind}:${out.childNodes.length}`, level, start);
      const ctxList: ListCtx = { numId, level, kind };
      const md: MdProps = {};
      if (el.hasAttribute("data-mark")) md.mdMark = el.getAttribute("data-mark")!;
      if (el.hasAttribute("data-loose")) md.mdLoose = true;
      const outer = box, outerAttrs = pendingAttrs;
      for (const li of Array.from(el.children)) {
        if (li.tagName.toLowerCase() !== "li") { walk(li, inl, link, ctxList, pre, paraAttrs); continue; }
        endPara();
        item = { num: `${numId}/${level}`, box: outer, md };
        box = outer + "-"; pendingAttrs = {};
        for (const c of Array.from(li.childNodes)) walk(c, inlineFrom(li as HTMLElement, inl), link, ctxList, pre, {});
        if (item) ensurePara({});
        endPara();
        box = outer;
      }
      pendingAttrs = outerAttrs;
      return;
    }
    const isBlock = BLOCK_TAGS.has(tag);
    let attrs = paraAttrs;
    let extra: MdProps | undefined;
    const outerBox = box;
    if (isBlock) {
      endPara();
      attrs = {};
      // Plain containers inherit style/list attrs from the enclosing block (blockquote > p, li > p).
      if (tag === "p" || tag === "div" || tag === "section" || tag === "article" || tag === "center") {
        if (paraAttrs["data-style"]) attrs["data-style"] = paraAttrs["data-style"];
      }
      if (/^h[1-6]$/.test(tag)) attrs["data-style"] = "Heading" + tag[1];
      else if (tag === "blockquote") { attrs["data-style"] = "Quote"; box += ">"; if (item) item.box = box.replace(/-(?=>$)/, ""); }
      else if (tag === "pre") {
        attrs["data-style"] = "Code"; pre = true; inl = { ...inl, font: "Consolas" };
        if (o.md) extra = { mdCode: out.childNodes.length + 1, ...(el.dataset.lang ? { mdLang: el.dataset.lang } : {}), ...(el.dataset.fence ? { mdFence: el.dataset.fence } : {}) };
      }
      // A paragraph copied from another window of the editor: its style and list live in attributes.
      if (el.classList.contains("om-p")) {
        const st = el.getAttribute("data-style"), num = /^(\d+)\/(\d+)$/.exec(el.getAttribute("data-num") || ""), kind = el.getAttribute("data-list");
        if (st) attrs["data-style"] = st;
        if (num && (kind === "bullet" || kind === "decimal")) item = { num: `${listId(kind, "om:" + num[1], 0, 1)}/${num[2]}`, box, md: {} };
      }
      const al = el.style?.textAlign || el.getAttribute("align") || (tag === "center" ? "center" : paraAttrs["data-align"]);
      if (al) attrs["data-align"] = al;
      pendingAttrs = attrs;
      // Leaf blocks always produce a paragraph (even when empty); containers create one lazily.
      if (/^h[1-6]$/.test(tag) || tag === "pre" || tag === "p") ensurePara(attrs, extra);
    }
    const childInl = inlineFrom(el, inl);
    for (const c of Array.from(el.childNodes)) walk(c, childInl, link, list, pre, attrs);
    // The newline that ends a code block is not an empty last line.
    if (tag === "pre" && (curPara as HTMLElement | null)?.lastElementChild?.tagName === "BR") (curPara as HTMLElement).lastElementChild!.remove();
    if (isBlock) { endPara(); pendingAttrs = paraAttrs; box = outerBox; }
  };

  return {
    out,
    /** Rewrite the children of `root`; `text` = their whitespace is Markdown's, not HTML's. */
    add(root: Node, text = o.md) {
      mdText = text;
      for (const c of Array.from(root.childNodes)) walk(c, {}, null, null, false, {});
      endPara();
    },
    /** Apply collected paragraph attrs as inline styles/attributes the schema parse rules understand. */
    finish(): HTMLElement {
      for (const p of Array.from(out.querySelectorAll("p"))) {
        const style = p.getAttribute("data-style");
        if (style) p.setAttribute("data-pstyle", style);
        const al = p.getAttribute("data-align");
        if (al) p.style.textAlign = al;
      }
      return out;
    },
  };
}

/** Any HTML (the clipboard's) as markup the schema can parse; see normalizer(). */
export function normalizeHtml(html: string): string {
  const src = new DOMParser().parseFromString(html, "text/html");
  const n = normalizer(src, { md: false, newList: (kind) => ctx.createList(kind) });
  n.add(src.body);
  return n.finish().innerHTML;
}

// The schema's own parse rules, plus what the normalizer adds in data-* attributes.
const paraRule = schema.nodes.paragraph.spec.parseDOM![0].getAttrs as (dom: HTMLElement) => Record<string, any>;
const tableRule = schema.nodes.table.spec.parseDOM![0].getAttrs as (dom: HTMLElement) => Record<string, any>;
const imageRule = schema.nodes.image.spec.parseDOM![0].getAttrs as (dom: HTMLElement) => Record<string, any>;
const withMd = (rule: (dom: HTMLElement) => Record<string, any>) => (dom: HTMLElement) => {
  const a = rule(dom);
  try { return { ...a, props: { ...a.props, ...JSON.parse(dom.getAttribute("data-md")!) } }; } catch { return a; }
};
export const htmlParser = new PMDOMParser(schema, [
  { tag: "p[data-md]", node: "paragraph", getAttrs: withMd(paraRule) as any },
  { tag: "table[data-md]", node: "table", getAttrs: withMd(tableRule) as any },
  { tag: "span.om-pagebreak", node: "hard_break", getAttrs: () => ({ kind: "page" }) },
  // Raw inline Markdown with nothing to show (a comment): an invisible marker holding the source.
  { tag: "span[data-mdraw]", node: "opaque_inline", getAttrs: (dom) => ({ kind: "marker", field: RAW_MD + (dom as HTMLElement).getAttribute("data-mdraw") }) },
  { tag: "a[href][title]", mark: "link", getAttrs: (dom) => ({ href: (dom as HTMLElement).getAttribute("href"), tooltip: (dom as HTMLElement).getAttribute("title") || null }) },
  // A picture in a Markdown file remembers the reference it was written with. origW/origH 0 = the file says how wide/high.
  { tag: "img[data-ref]", node: "image", getAttrs: (dom) => {
    const e = dom as HTMLElement, a = imageRule(e);
    return { ...a, name: e.getAttribute("title") || "", media: a.media ? { ...a.media, ref: e.getAttribute("data-ref") } : null, origW: e.hasAttribute("width") ? 0 : null, origH: e.hasAttribute("height") ? 0 : null };
  } },
  ...PMDOMParser.fromSchema(schema).rules,
]);
const RAW_MD = "md:";

// ---------------------------------------------------------------------------
// Markdown -> document

const escAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const mathHtml = (tex: string, display: boolean, fence: string | null, block: boolean) =>
  `<${block ? "div" : "span"} data-math="${display ? "display" : "inline"}" data-tex="${escAttr(tex)}"${fence ? ` data-fence="${escAttr(fence)}"` : ""}></${block ? "div" : "span"}>`;
export const MATH_FENCES = ["latex", "math", "tex", "katex"];
const INLINE_MATH = [/^\$(?![\s$])((?:\\[\s\S]|[^\\$\n]|\n(?!\s*\n))*?[^\s\\])\$(?!\d)/, /^\$([^\s$\\])\$(?!\d)/];

/** Does a run of code begin in the first `len` characters and end after them? Code binds tighter than dollars. */
function cutsCode(src: string, len: number): boolean {
  for (let i = src.indexOf("`"); i >= 0 && i < len;) {
    const run = /^`+/.exec(src.slice(i))![0].length, rest = src.slice(i + run);
    const close = new RegExp("(?<!`)`{" + run + "}(?!`)").exec(rest);
    const end = i + run + (close ? close.index + run : 0);
    if (end > len) return true;
    i = src.indexOf("`", end);
  }
  return false;
}

/**
 * Markdown with LaTeX math, the way pandoc / GitHub / Obsidian write it:
 * - `$…$` inline: no space just inside the dollars, and no digit right after the closing one,
 *   so prices ("$5 and $10") stay text; `\$` is a literal dollar. A dollar in code closes nothing.
 * - `$$…$$` display math, on its own lines or inside a paragraph.
 * - fenced code blocks tagged latex / math / tex render as display math.
 * - `\[…\]` as a block of its own and `\(…\)`, if there is TeX in them: otherwise they are escaped brackets.
 */
const TEXISH = /[\\^_=]/;
const blockMath = (src: string) => { const m = /^[ \t]{0,3}\$\$([\s\S]+?)\$\$[ \t]*(?:\n+|$)/.exec(src); return m && m[1].trim() ? m : null; };
const bracketMath = (src: string) => { const m = /^[ \t]{0,3}\\\[((?:(?!\n[ \t]*\n)[\s\S])+?)\\\][ \t]*(?:\n+|$)/.exec(src); return m && TEXISH.test(m[1]) ? m : null; };
/** The first line of this paragraph, after its own first one, where a block of ours really begins: the paragraph ends there. */
function lineWhere(src: string, sign: string, is: (rest: string) => unknown): number | undefined {
  const blank = src.search(/\n[ \t]*(\n|$)/), end = blank < 0 ? src.length : blank;
  for (let i = src.indexOf("\n"); i >= 0 && i < end; i = src.indexOf("\n", i + 1)) {
    if (sign ? src.slice(i + 1, i + 5 + sign.length).trimStart().startsWith(sign) : /^[ \t]{0,3}[<\\]/.test(src.slice(i + 1, i + 5))) if (is(src.slice(i + 1))) return i + 1;
  }
  return undefined;
}
const PAGE_BREAK = /^[ \t]{0,3}(?:<!--[ \t]*(?:page[ -]?break|new[ -]?page)[ \t]*-->|\\(?:newpage|pagebreak|clearpage)(?:\{\})?|<div class="page-?break"[^>]*>\s*<\/div>|<page-?break[ \t]*\/?>)[ \t]*(?:\n+|$)/i;
const md = new Marked({ gfm: true, breaks: false }, {
  extensions: [
    {
      name: "blockMath",
      level: "block",
      start: (src: string) => lineWhere(src, "$$", blockMath),
      tokenizer(src: string) {
        const m = blockMath(src);
        if (!m) return undefined;
        return { type: "blockMath", raw: m[0], tex: m[1].trim(), fence: /^\s*\n/.test(m[1]) ? "$$\n" : "$$" };
      },
      renderer(t: any) { return mathHtml(t.tex, true, t.fence, true); },
    },
    {
      // The way LaTeX itself, and chats, write a formula on its own: \[ and \] with TeX between them.
      name: "bracketMath",
      level: "block",
      start: (src: string) => lineWhere(src, "\\[", bracketMath),
      tokenizer(src: string) {
        const m = bracketMath(src);
        if (!m) return undefined;
        return { type: "bracketMath", raw: m[0], tex: m[1].trim() };
      },
      renderer(t: any) { return mathHtml(t.tex, true, "$$\n", true); },
    },
    {
      // Marks for a new page, as different programs write them.
      name: "pageBreak",
      level: "block",
      start: (src: string) => lineWhere(src, "", (s) => PAGE_BREAK.exec(s)),
      tokenizer(src: string) { const m = PAGE_BREAK.exec(src); return m ? { type: "pageBreak", raw: m[0] } : undefined; },
      renderer() { return '<div style="page-break-after: always"></div>'; },
    },
    {
      name: "inlineMath",
      level: "inline",
      start(src: string) { const i = src.search(/\$|\\\(/); return i < 0 ? undefined : i; },
      tokenizer(src: string) {
        if ((this as any).lexer.state.inRawBlock) return undefined;   // between <code> tags
        const b = /^\\\(((?:\\(?!\))[\s\S]|[^\\\n]|\n(?!\s*\n))+?)\\\)/.exec(src);
        if (b && TEXISH.test(b[1]) && !cutsCode(src, b[0].length)) return { type: "inlineMath", raw: b[0], tex: b[1].trim(), display: false };
        let m = /^\$\$((?:\\[\s\S]|[^\\$])+?)\$\$/.exec(src);
        if (m && !cutsCode(src, m[0].length)) return { type: "inlineMath", raw: m[0], tex: m[1].trim(), display: true };
        m = INLINE_MATH[0].exec(src) || INLINE_MATH[1].exec(src);
        if (m && !cutsCode(src, m[0].length)) return { type: "inlineMath", raw: m[0], tex: m[1], display: false };
        return undefined;
      },
      renderer(t: any) { return mathHtml(t.tex, t.display, null, false); },
    },
  ],
  // "[^1]: https://…" is a footnote, not the address of a link called "^1".
  tokenizer: { def(src: string) { return /^ {0,3}\[\^/.test(src) ? undefined : false; } } as any,
  renderer: {
    code(this: unknown, t: any) {
      const info = String(t.lang || "").trim(), lang = info.toLowerCase();
      if (MATH_FENCES.includes(lang) && String(t.text).trim()) return mathHtml(String(t.text).trim(), true, lang, true);
      return `<pre${info ? ` data-lang="${escAttr(info)}"` : ""}><code>${escAttr(t.text)}\n</code></pre>\n`;
    },
    // marked's own output plus the marker and the spacing, so that an edited list keeps them.
    list(this: any, t: any) {
      const m = /^\s*(?:([-*+])|\d+([.)]))/.exec(t.raw), tag = t.ordered ? "ol" : "ul";
      const at = (t.ordered && t.start !== 1 ? ` start="${t.start}"` : "") + (m ? ` data-mark="${m[1] || m[2]}"` : "") + (t.loose ? ' data-loose=""' : "");
      return `<${tag}${at}>\n${t.items.map((i: any) => this.listitem(i)).join("")}</${tag}>\n`;
    },
  } as any,
});

/** A stretch of a Markdown file: the blocks it became (none for a comment or a link definition). */
interface MdGroup { raw: string; sep: string; nodes: PMNode[]; }
/**
 * The text a document was read from, in groups. What still equals what was read is written back
 * character for character; only blocks that were really edited are generated anew.
 */
export interface MdSource { head: string; groups: MdGroup[]; labels: Set<string>; }

const VOID_TAGS = /^(area|base|br|col|embed|hr|img|input|link|meta|source|track|wbr)$/i;
/** Tags left open by a piece of HTML that change how the Markdown after it looks. */
function openWrappers(html: string, stack: string[] = []): string[] {
  for (const m of html.replace(/<!--[\s\S]*?-->/g, "").matchAll(/<(\/?)([a-z][a-z0-9-]*)((?:"[^"]*"|'[^']*'|[^>"'])*)>/gi)) {
    const tag = m[2].toLowerCase();
    if (VOID_TAGS.test(tag) || m[3].endsWith("/")) continue;
    if (!m[1]) stack.push(/\b(align|style)\s*=/i.test(m[3]) || /^(table|thead|tbody|tr|td|th|ul|ol|li|dl|center|blockquote|pre)$/.test(tag) ? tag : "-" + tag);
    else { const i = Math.max(stack.lastIndexOf(tag), stack.lastIndexOf("-" + tag)); if (i >= 0) stack.length = i; }
  }
  return stack;
}

function parseGroups(src: string, newList: NormalizeOptions["newList"]): { doc: PMNode; source: MdSource } {
  src = src.replace(/\r\n?/g, "\n");
  const source: MdSource = { head: "", groups: [], labels: new Set() };
  const parts: { raw: string; html: string; text: boolean }[] = [];
  let pos = 0;
  // YAML front matter is not Markdown: read as such it turns into a rule and a heading.
  const fm = /^---[ \t]*\n((?:[ \t]*\n|#.*\n)*[\w"'][^:\n]*:(?:[ \t].*)?\n(?:[\s\S]*?\n)?)(?:---|\.\.\.)[ \t]*(?=\n|$)/.exec(src);
  if (fm) { parts.push({ raw: fm[0], html: `<pre data-fence="---"><code>${escAttr(fm[1])}</code></pre>`, text: true }); pos = fm[0].length; }
  const body = src.slice(pos), at0 = pos;
  const tokens = md.lexer(body) as any[];
  for (const l of Object.keys((tokens as any).links || {})) source.labels.add(l);
  const html = (ts: any[]) => (md.parser(ts as any) as string).replace(/(<[^>]*>)|&#(?:0*9|x0*9);|&Tab;/gi, (_m, tag) => tag || '<span class="om-tab"></span>');
  for (let i = 0; i < tokens.length; i++) {
    let end = i + 1;
    if (tokens[i].type === "html") {
      const stack = openWrappers(tokens[i].raw);
      if (stack.some((t) => t[0] !== "-")) {
        let e = i + 1;
        while (e < tokens.length && stack.length) { if (tokens[e].type === "html") openWrappers(tokens[e].raw, stack); e++; }
        if (!stack.length) end = e;
      }
    }
    const group = tokens.slice(i, end), raw = group.map((t) => t.raw).join("");
    // marked says nothing about link definitions: they are the text between two tokens. It also
    // drops trailing blanks of a last list item. If all else fails the rest is one group.
    let at = pos - at0, len = raw.length;
    while (at >= 0 && !body.startsWith(raw, at)) at = body.indexOf("\n", at) + 1 || -1;
    if (at < 0) { at = pos - at0; len = raw.trimEnd().length; if (!body.startsWith(raw.trimEnd(), at)) { end = tokens.length; len = body.length - at; } }
    else if (at > pos - at0) { parts.push({ raw: src.slice(pos, at0 + at), html: "", text: true }); pos = at0 + at; }
    parts.push({ raw: src.slice(pos, at0 + at + len), html: html(tokens.slice(i, end)), text: tokens[i].type !== "html" || end > i + 1 });
    pos = at0 + at + len;
    i = end - 1;
  }
  if (pos < src.length) parts.push({ raw: src.slice(pos), html: "", text: true });

  const dom = new DOMParser().parseFromString("", "text/html");
  const n = normalizer(dom, { md: true, newList });
  const counts: number[] = [];
  for (const p of parts) {
    const before = n.out.childNodes.length;
    if (p.html) n.add(new DOMParser().parseFromString(p.html, "text/html").body, p.text);
    counts.push(n.out.childNodes.length - before);
  }
  const out = n.finish();
  // "&nbsp;" on its own is how an empty paragraph is written.
  for (const p of Array.from(out.querySelectorAll("p"))) if (p.textContent === "\u00a0" && !p.querySelector("img,br,a,[data-math]")) p.textContent = "";
  let doc = htmlParser.parse(out, { preserveWhitespace: "full" });
  const exact = !out.childNodes.length || doc.childCount === out.childNodes.length;
  if (!doc.childCount) doc = schema.nodes.doc.create(doc.attrs, schema.nodes.paragraph.create());
  let c = 0;
  parts.forEach((p, i) => {
    const nodes: PMNode[] = [];
    if (exact) for (let k = 0; k < counts[i]; k++) nodes.push(doc.child(c++));
    const m = /^([\s\S]*?)(\s*)$/.exec(p.raw)!, last = source.groups[source.groups.length - 1];
    if (!m[1] && !nodes.length) { if (last) last.sep += p.raw; else source.head += p.raw; return; }
    source.groups.push({ raw: m[1], sep: m[2], nodes });
  });
  if (!exact) { console.warn("markdown: blocks do not line up with the text"); source.groups = []; }
  return { doc, source };
}

export function parseMarkdown(src: string): { doc: PMNode; source: MdSource } {
  return parseGroups(src, (kind) => ctx.createList(kind));
}
export function markdownToDoc(src: string): PMNode { return parseMarkdown(src).doc; }

/** `after` is `before` with only attributes filled in (pictures loaded): still what the file says. */
export function carrySource(source: MdSource, before: PMNode, after: PMNode) {
  if (before.childCount !== after.childCount) return;
  const now = new Map<PMNode, PMNode>();
  before.forEach((n, _o, i) => { if (n !== after.child(i)) now.set(n, after.child(i)); });
  if (now.size) for (const g of source.groups) g.nodes = g.nodes.map((n) => now.get(n) || n);
}

// ---------------------------------------------------------------------------
// Document -> Markdown

export interface MarkdownResult { markdown: string; assets: { name: string; bytes: Uint8Array }[]; blockLines: number[]; }
/** How a picture is referred to; `bytes` when the file has to be written next to the Markdown. */
export type ResolveImage = (node: PMNode) => { name: string; bytes?: Uint8Array } | null;

interface Fmt { link: string; b: string; i: string; strike: string; u: string; mark: string; sup: string; sub: string; css: string; code: string; }
type FmtKey = keyof Fmt;
/** `raw` is finished Markdown (a formula, a picture), "\n" a line break. */
interface Seg { text: string; raw?: string; fmt: Fmt; }
interface InlineOpts { lead: string; cell?: boolean; noBold?: boolean; }

const FMT_ORDER: FmtKey[] = ["link", "b", "i", "strike", "u", "mark", "sup", "sub", "css"];
const NO_FMT: Fmt = { link: "", b: "", i: "", strike: "", u: "", mark: "", sup: "", sub: "", css: "", code: "" };
const fmtKey = (f: Fmt) => FMT_ORDER.map((k) => f[k]).join("\u0001") + f.code;
const MONO = /consolas|courier|mono/i;
const PUNCT = /[!-/:-@[-`{-~\p{P}\p{S}]/u;
const URLISH = /(?:https?:\/\/|ftp:\/\/|www\.)[^\s<]+/gi;

const plainHref = (h: string) => { try { return decodeURI(h); } catch { return h; } };
/** A link that Markdown makes of the bare address by itself. */
function isAutolink(text: string, href: string): boolean {
  if (/[?!.,:;*_~'"()\s]$/.test(text)) return false;
  const same = (a: string) => plainHref(a) === plainHref(href);
  if (/^(https?|ftp):\/\/\S+$/i.test(text)) return same(text);
  if (/^www\.\S+$/i.test(text)) return same("http://" + text);
  return /^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(text) && same("mailto:" + text);
}

const linkDest = (href: string) => {
  let depth = 0, bad = !href || /[\s<>]/.test(href);
  for (const c of href) { if (c === "(") depth++; else if (c === ")" && --depth < 0) bad = true; }
  href = href.replace(/\\/g, "\\\\");
  return bad || depth ? `<${href.replace(/</g, "%3C").replace(/>/g, "%3E").replace(/\n/g, " ")}>` : href;
};
const linkTitle = (t: string | null | undefined) => (t ? ` "${t.replace(/([\\"])/g, "\\$1").replace(/\s*\n\s*/g, " ")}"` : "");

/** Indexes of characters in a paragraph's text that Markdown would take for markup. */
function escapes(full: string, inLink: (i: number) => boolean, linkAt: (i: number) => boolean, labels: Set<string>, all: boolean, block: boolean): Set<number> {
  const out = new Set<number>(), count = (c: string) => full.split(c).length - 1;
  const ws = (c: string | undefined) => c === undefined || /\s/.test(c), word = (c: string | undefined) => c !== undefined && /[\p{L}\p{N}_]/u.test(c);
  const ticks = count("`"), tildes = count("~"), urls: [number, number][] = [];
  for (const m of full.matchAll(URLISH)) urls.push([m.index!, m.index! + m[0].length]);
  for (let i = 0; i < full.length; i++) {
    const c = full[i], p = full[i - 1], n = full[i + 1];
    if (/[A-Za-z0-9 ]/.test(c)) continue;
    // The last resort also keeps addresses from becoming links, which would swallow the escapes in them.
    if (all) { if (/[\\`*_{}[\]<>#+!~$@]/.test(c) || c === ":" && n === "/" || c === "." && /www$/i.test(full.slice(Math.max(0, i - 3), i))) out.add(i); continue; }
    if (c === "\\") { if (ws(n) || n === "\ufffc" || /[!-/:-@[-`{-~]/.test(n)) out.add(i); continue; }
    if (c === "[") {
      const m = /^\[([^[\]\n]*)\]([([:]?)/.exec(full.slice(i, i + 300));
      if (inLink(i) || m && (m[2] === "(" || m[2] === "[" || (m[2] === ":" && (i === 0 || p === "\n") && m[1][0] !== "^") || labels.has(m[1].trim().toLowerCase().replace(/\s+/g, " ")))) out.add(i);
      continue;
    }
    if (c === "]") { if (inLink(i)) out.add(i); continue; }
    if (c === "!") { if (linkAt(i + 1)) out.add(i); continue; }
    if (c === "<") { if (n && /[A-Za-z/!?]/.test(n)) out.add(i); continue; }
    if (urls.some(([a, b]) => i >= a && i < b)) continue;
    if (c === "`" ? ticks > 1 || full.includes("\ufffc") : c === "*" ? !(ws(p) && ws(n)) : c === "_" ? !(word(p) && word(n)) && !(ws(p) && ws(n)) : c === "~" && tildes > 1) out.add(i);
  }
  // Dollars only where they would really make a formula: "$5 and $10" is not one.
  for (let i = 0; !all && i < full.length; i++) {
    if (full[i] !== "$" || out.has(i)) continue;
    if (full[i + 1] === "$" ? full.indexOf("$$", i + 2) > 0 : INLINE_MATH.some((re) => re.test(full.slice(i)))) out.add(i);
  }
  // Characters that only mean something at the start of a line.
  if (block) for (let i = 0; i >= 0 && i < full.length; i = full.indexOf("\n", i) + 1 || -1) {
    const end = full.indexOf("\n", i), line = full.slice(i, end < 0 ? undefined : end);
    const num = /^\d{1,9}(?=[.)](\s|$))/.exec(line);
    if (num) out.add(i + num[0].length);
    else if (/^([-+*]|#{1,6})(\s|$)|^>|^([-_*=])(\s*\3)*\s*$|^~~~|^```/.test(line)) out.add(i);
  }
  return out;
}

/** A run of code, in a fence unlike any run of backticks in it. */
function codeSpan(text: string, tags: boolean): string {
  if (tags) return `<code>${escAttr(text).replace(/\|/g, "&#124;").replace(/([\\*_[\]`~$])/g, "\\$1").replace(/:(?=\/)|@|\.(?<=www\.)/gi, (c) => `&#${c.charCodeAt(0)};`)}</code>`;
  const runs = (text.match(/`+/g) || []).map((r) => r.length);
  let fence = "`";
  while (runs.includes(fence.length)) fence += "`";
  const pad = /^`|`$/.test(text) || /^ .*\S.* $/.test(text) ? " " : "";
  return fence + pad + text + pad + fence;
}

export function docToMarkdown(doc: PMNode, resolveImage: ResolveImage, source?: MdSource | null): MarkdownResult {
  const assets: { name: string; bytes: Uint8Array }[] = [];
  const labels = source?.labels || new Set<string>();
  const kids: PMNode[] = [];
  doc.forEach((n) => { kids.push(n); });
  const isPara = (n: PMNode) => n.type === schema.nodes.paragraph;

  // ---- inline content

  const imageMd = (n: PMNode): string => {
    const a = n.attrs, r = resolveImage(n);
    const ref: string = r ? r.name : a.media?.ref ?? (/^blob:/.test(a.src) ? "" : a.src);
    if (!ref) return "";
    if (r?.bytes) assets.push({ name: r.name, bytes: r.bytes });
    // For a picture of a Markdown file `name` is the title; Word's is a name like "Picture 1".
    const own = !a.rId && !a.raw && (!a.media || a.media.ref !== undefined);
    const alt: string = a.alt || (own ? "" : a.name) || "", title = own && a.name !== a.alt ? a.name : "";
    // Its size is given only when it is not the picture's own; the height only when the proportions differ too.
    const resized = !a.rId && !a.raw && a.origW > 0 && a.origH > 0 && (Math.abs(a.w - a.origW) > 1 || Math.abs(a.h - a.origH) > 1);
    const w = resized || a.origW === 0 ? ` width="${Math.round(a.w)}"` : "";
    const h = resized && Math.abs(a.h - a.origH * a.w / a.origW) > 1 || a.origH === 0 ? ` height="${Math.round(a.h)}"` : "";
    if (w || h) return `<img src="${escAttr(ref)}" alt="${escAttr(alt)}"${title ? ` title="${escAttr(title)}"` : ""}${w}${h}>`;
    return `![${alt.replace(/([\\[\]])/g, "\\$1").replace(/\s*\n\s*/g, " ")}](${linkDest(ref)}${linkTitle(title)})`;
  };

  const segsOf = (nodes: PMNode[], para: PMNode, image: (n: PMNode) => string = imageMd): Seg[] => {
    const paraFont = paragraphStyle(para).rPr, segs: Seg[] = [];
    const add = (text: string, fmt: Fmt, raw?: string) => {
      const last = segs[segs.length - 1];
      if (raw === undefined && last && last.raw === undefined && fmtKey(last.fmt) === fmtKey(fmt)) last.text += text;
      else if (raw !== "") segs.push({ text, fmt, raw });
    };
    for (const n of nodes) {
      const p: RunProps = effectiveRunProps((n.marks.find((k) => k.type === schema.marks.rpr)?.attrs.props || {}) as RunProps);
      const l = n.marks.find((k) => k.type === schema.marks.link)?.attrs;
      const href: string = l ? l.href || (l.anchor ? "#" + l.anchor : "") : "", css: string[] = [];
      if (p.size && p.size !== paraFont.size) css.push(`font-size:${p.size / 2}pt`);
      if (p.color && p.color !== "auto" && p.color !== paraFont.color) css.push(`color:#${p.color}`);
      const on = (v: unknown) => (v ? "1" : "");
      const fmt: Fmt = {
        link: href ? JSON.stringify([href, l!.raw === null && l!.tooltip || ""]) : "",
        b: on(p.b && !paraFont.b), i: on(p.i && !paraFont.i), strike: on(p.strike), u: on(p.u && p.u !== "none"), mark: on(p.highlight && p.highlight !== "none"),
        sup: on(p.vertAlign === "superscript"), sub: on(p.vertAlign === "subscript"), css: css.join(";"), code: on(MONO.test(p.font || "") && !MONO.test(paraFont.font || "")),
      };
      const t = n.type.name;
      if (t === "text") add(n.text!, fmt);
      else if (t === "tab") add("\t", { ...fmt, code: "" });
      else if (t === "hard_break") add("", { ...fmt, link: "", code: "" }, "\n");
      else if (t === "image") add("", { ...NO_FMT, link: fmt.link }, image(n));
      else if (t === "math") { const tex = String(n.attrs.tex).replace(/\s*\n\s*/g, "\n"); add("", { ...fmt, code: "" }, n.attrs.display ? `$$${tex}$$` : `$${tex}$`); }
      else if (t === "opaque_inline") { if (String(n.attrs.field || "").startsWith(RAW_MD)) add("", NO_FMT, n.attrs.field.slice(RAW_MD.length)); else if (n.attrs.text) add(n.attrs.text, fmt); }
      else if (t === "textbox") n.forEach((b) => { if (isPara(b)) { segs.push(...segsOf(b.content.content as PMNode[], b, image)); add(" ", NO_FMT); } });
    }
    return segs;
  };

  /** Text and formatting without the ways of writing it, to compare what was meant with what was read. */
  const signature = (segs: Seg[], noBold: boolean): string => {
    let out = "", key = "";
    for (let i = 0; i < segs.length; i++) {
      const s = segs[i];
      let f = noBold ? { ...s.fmt, b: "" } : s.fmt;
      if (f.link) {
        let a = i, b = i; const same = (k: number) => segs[k]?.fmt.link === s.fmt.link;
        while (same(a - 1)) a--; while (same(b + 1)) b++;
        const [href, title] = JSON.parse(f.link);
        f = { ...f, link: isAutolink(segs.slice(a, b + 1).map((x) => x.raw ?? x.text).join(""), href) ? "" : plainHref(href) + title };
      }
      for (const w of (s.raw ?? s.text).split(/([\s\u00a0]+)/)) {
        if (!w) continue;
        if (/^[\s\u00a0]+$/.test(w)) { out += w.includes("\n") ? "\n" : w.replace(/\u00a0/g, " "); continue; }
        const k = fmtKey(f);
        if (k !== key) { out += `\u0002${k}\u0003`; key = k; }
        out += w;
      }
    }
    return out.replace(/[ \t]*\n[ \t]*/g, "\n").trim();
  };

  /** Segments as Markdown. Level 0 is the way one would type it; 1 uses tags for bold and italic, 2 also escapes every special character. */
  const writeSegs = (segs: Seg[], o: InlineOpts, level: number): string => {
    let full = "";
    const starts = segs.map((s) => { const at = full.length; full += s.raw !== undefined ? (s.raw === "\n" ? "\n" : "\ufffc") : s.fmt.code ? "\ufffc".repeat(s.text.length) : s.text; return at; });
    const segAt = (i: number) => { let k = starts.length - 1; while (k > 0 && starts[k] > i) k--; return segs[k]; };
    const esc = escapes(full, (i) => !!segAt(i)?.fmt.link, (i) => i < full.length && !!segAt(i).fmt.link && !segAt(i - 1)?.fmt.link, labels, level > 1, !/^#/.test(o.lead));
    if (/^#/.test(o.lead)) { const m = /(^|\s)#+\s*$/.exec(full); if (m) esc.add(full.trimEnd().length - 1); }   // "# C #" would lose its last one
    const text = (s: Seg, at: number): string => {
      let out = "";
      for (let i = 0; i < s.text.length; i++) {
        const c = s.text[i], g = at + i, lineStart = !full.slice(full.lastIndexOf("\n", g - 1) + 1, g).trim();
        if (lineStart && c === " ") out += "&nbsp;";
        else if (c === "\t" && (lineStart || o.lead === "- " && full.slice(0, g).includes("\n"))) out += "&#9;";
        else if (c === "\u00a0") out += lineStart || !full.slice(g).split("\n", 1)[0].trim() ? "&nbsp;" : c;
        else if (c === "&" && /^&(#\d+|#x[0-9a-f]+|[a-z][a-z0-9]*);/i.test(full.slice(g, g + 40))) out += "&amp;";
        else out += (esc.has(g) ? "\\" : "") + c;
      }
      return out;
    };
    const brk = (i: number) => o.cell || /^#/.test(o.lead) || segs[i - 1]?.raw === "\n" || segs[i + 1]?.raw === "\n" || !full.slice(0, starts[i]).trim() || !full.slice(starts[i]).trim() ? "<br>" : "  \n";
    const write = (from: number, to: number, k: number, prev: string, next: string): string => {
      if (k === FMT_ORDER.length) {
        let out = "";
        for (let i = from; i < to; i++) {
          const s = segs[i];
          // `\|` cannot stand between backticks in a table.
          out += s.raw === "\n" ? brk(i) : s.raw !== undefined ? (o.cell ? s.raw.replace(/\n/g, " ") : s.raw) : s.fmt.code ? codeSpan(s.text, level > 1 || !!o.cell && s.text.includes("\\|")) : text(s, starts[i]);
        }
        return out;
      }
      const key = FMT_ORDER[k], val = (i: number) => (key === "b" && o.noBold ? "" : segs[i].fmt[key]);
      let out = "";
      for (let i = from; i < to;) {
        let e = i + 1;
        while (e < to && val(e) === val(i)) e++;
        const v = val(i), before = (out || prev).slice(-1), after = e < to ? (val(e) && (key === "b" || key === "i") ? "*" : full[starts[e]] ?? "") : next;
        if (!v) { out += write(i, e, k + 1, before, after); i = e; continue; }
        const plain = segs.slice(i, e).map((s) => s.raw ?? s.text).join("");
        if (key === "link") {
          const [href, title] = JSON.parse(v);
          const bare = level === 0 && !title && isAutolink(plain, href) && !/[\p{L}\p{N}_/]/u.test(before) && /^[.,;:!?)'"]*(\s|$)/.test(full.slice(starts[e] ?? full.length)) && segs.slice(i, e).every((s) => s.raw === undefined && fmtKey({ ...s.fmt, link: "" }) === fmtKey(NO_FMT));
          out += bare ? plain : `[${write(i, e, k + 1, "[", "]")}](${linkDest(href)}${linkTitle(title)})`;
        } else if (key === "b" || key === "i" || key === "strike") {
          const m = /^((?:\s|&nbsp;|&#9;|<br>)*)([\s\S]*?)((?:\s|&nbsp;|&#9;|<br>)*)$/.exec(write(i, e, k + 1, "", ""))!;
          const [mark, tag] = key === "b" ? ["**", "b"] : key === "i" ? ["*", "i"] : ["~~", "s"];
          // Markers only count next to a word: "**Not:**metin" shows its asterisks.
          const b = m[1] ? " " : before, a = m[3] ? " " : after, core = m[2];
          const free = (c: string) => !c || /\s/.test(c) || PUNCT.test(c);
          const ok = level === 0 && b !== mark[0] && a !== mark[0] && (free(b) || !PUNCT.test(core[0])) && (free(a) || !PUNCT.test(core[core.length - 1]));
          out += !core ? m[0] : m[1] + (ok ? mark + core + mark : `<${tag}>${core}</${tag}>`) + m[3];
        } else out += (key === "css" ? `<span style="${v}">` : `<${key}>`) + write(i, e, k + 1, ">", "<") + (key === "css" ? "</span>" : `</${key}>`);
        i = e;
      }
      return out;
    };
    return write(0, segs.length, 0, "", "");
  };

  let listNo = 1e6;   // list ids for text that is only read to check it
  const inlineMd = (nodes: PMNode[], para: PMNode, o: InlineOpts): string => {
    const segs = segsOf(nodes, para);
    let out = writeSegs(segs, o, 0);
    // Nothing Markdown could misread: most paragraphs.
    if (segs.every((s) => s.raw === undefined && fmtKey(s.fmt) === fmtKey(NO_FMT)) && !/[\\`*_[\]<>#+~|&$=@:-]|\d[.)]|www/.test(out)) return out;
    const want = signature(segs, !!o.noBold);
    for (let level = 0; level < 3; level++) {
      if (level) out = writeSegs(segs, o, level);
      const back = parseGroups(o.lead + out, () => ++listNo).doc, first = back.firstChild!;
      if (back.childCount !== 1 || !isPara(first)) continue;
      const refs = nodes.filter((n) => n.type === schema.nodes.image).map(imageRef);
      const got = segsOf(first.content.content as PMNode[], first, (n) => (n.attrs.media?.ref ?? n.attrs.src) && refs.length ? refs.shift()! : "?");
      if (signature(got, !!o.noBold) === want) return out;
    }
    return out;
  };
  /** The picture's Markdown without storing its bytes a second time. */
  const imageRef = (n: PMNode) => { const len = assets.length, s = imageMd(n); assets.length = len; return s; };

  // ---- blocks

  type Item = { numId: number; ilvl: number; ord: boolean; n: number; mark: string; loose: boolean };
  type Box = { quote: boolean; item?: Item; mark: string };
  const mdOf = (n: PMNode) => (n.attrs.props || {}) as MdProps;
  const numbers = new Map<PMNode, number>(), counts = new Map<number, number[]>(), started = new Set<number>();
  const listOf = (n: PMNode): Item | null => {
    if (!isPara(n)) return null;
    const { numId, ilvl } = paragraphStyle(n).pPr;
    if (!numId) return null;
    const lvl = ctx.numLevel(numId, ilvl || 0), p = mdOf(n);
    return { numId, ilvl: ilvl || 0, ord: !!lvl && lvl.numFmt !== "bullet", n: numbers.get(n) ?? 1, mark: p.mdMark || "", loose: !!p.mdLoose };
  };
  // The number each item shows: a list goes on counting after the text that interrupts it.
  kids.forEach((k, i) => {
    // The same node can stand in two places after a paste; each has its own number.
    const n = numbers.has(k) ? kids[i] = k.type.create(k.attrs, k.content, k.marks) : k, l = listOf(n);
    if (!l) return;
    // As in the editor: lists of the same kind go on counting unless one starts over.
    const num = ctx.nums.get(l.numId), key = num?.abstractNumId ?? -l.numId, c = counts.get(key) || [];
    counts.set(key, c);
    if (!started.has(l.numId)) { started.add(l.numId); for (const [at, o] of num?.overrides || []) if (o.start !== null) c[at] = o.start - 1; }
    c[l.ilvl] = c[l.ilvl] === undefined ? ctx.numStart(l.numId, l.ilvl) : c[l.ilvl] + 1;
    c.length = l.ilvl + 1;
    numbers.set(n, c[l.ilvl]);
  });
  const styleOf = (p: PMNode) => (paragraphStyle(p).pPr.pStyle || "").toLowerCase();
  const isCode = (p: PMNode) => {
    if (!isPara(p) || styleOf(p) !== "code" && !MONO.test(paragraphStyle(p).rPr.font || "")) return false;
    let ok = true;   // a picture or a formula cannot be shown inside a fence
    p.forEach((n) => { if (!n.isText && n.type !== schema.nodes.tab && !(n.type === schema.nodes.hard_break && n.attrs.kind !== "page") && n.attrs.kind !== "marker") ok = false; });
    return ok;
  };
  const isRule = (p: PMNode) => !!paragraphStyle(p).pPr.bdrBottom && !p.textContent.trim();
  const isFormula = (p: PMNode) => p.childCount === 1 && p.firstChild!.type === schema.nodes.math && p.firstChild!.attrs.display;
  /** Quotes (">") and list items ("-") around a block, outermost first. */
  const pathOf = (n: PMNode, item: Item | null): string => {
    let box = mdOf(n).mdBox || "";
    if (isPara(n)) {
      const st = styleOf(n);
      if (st === "quote" || st === "intensequote") { if (!box.includes(">")) box += ">"; }
      else if (box.includes(">") && !item && (!st || st === "normal") && !isRule(n) && !isFormula(n) && n.content.size) box = box.replace(/>/g, "");
    }
    // A paragraph moved out to the margin has left the list.
    if (!item && isPara(n) && box.includes("-") && !paragraphStyle(n).pPr.indLeft) box = box.slice(0, box.indexOf("-"));
    if (item) {
      let d = box.split("-").length - 1;
      for (; d < item.ilvl; d++) box += "-";
      for (; d > item.ilvl; d--) box = box.slice(0, box.lastIndexOf("-"));
    }
    return box;
  };

  const codeLines = (p: PMNode): string[] => {
    let t = "";
    p.forEach((n) => { t += n.type === schema.nodes.hard_break ? "\n" : n.type === schema.nodes.tab ? "\t" : n.text || ""; });
    return t.split("\n");
  };
  const tableLines = (table: PMNode): string[] => {
    const rows: string[][] = [], align: string[] = [], below: number[] = [];   // below: rows still covered by a cell above
    const cellText = (cell: PMNode, head: boolean): string => {
      const parts: string[] = [];
      cell.forEach((b) => {
        if (isPara(b)) {
          const kidsOf = b.content.content as PMNode[], noBold = head && segsOf(kidsOf, b, () => "").every((s) => s.fmt.b || !s.text.trim());
          parts.push(inlineMd(kidsOf, b, { lead: "", cell: true, noBold }));
        } else if (b.type === schema.nodes.table) b.forEach((r) => { const t: string[] = []; r.forEach((c) => { t.push(cellText(c, false)); }); parts.push(t.filter(Boolean).join(" ")); });
      });
      return parts.join("<br>").replace(/(<br>)+$/, "");
    };
    table.forEach((row, _o, ri) => {
      const cells: string[] = [];
      const skip = () => { while (below[cells.length]) { below[cells.length]--; cells.push(""); } };
      row.forEach((cell) => {
        skip();
        const jc = cell.firstChild && isPara(cell.firstChild) ? paragraphStyle(cell.firstChild).pPr.jc : null;
        if (ri === 0) align[cells.length] = mdOf(cell.firstChild!).mdLeft && !jc ? ":---" : jc === "center" ? ":---:" : jc === "right" || jc === "end" ? "---:" : "---";
        const txt = cellText(cell, ri === 0).replace(/\|/g, "\\|").trim();
        for (let i = 0; i < cell.attrs.colspan; i++) { if (cell.attrs.rowspan > 1) below[cells.length] = cell.attrs.rowspan - 1; cells.push(i ? "" : txt); }
      });
      skip();
      rows.push(cells);
    });
    const width = Math.max(1, ...rows.map((r) => r.length));
    const line = (r: string[]) => "| " + Array.from({ length: width }, (_x, i) => r[i] || "").join(" | ") + " |";
    return [line(rows[0]), "|" + Array.from({ length: width }, (_x, i) => ` ${align[i] || "---"} `).join("|") + "|", ...rows.slice(1).map(line)];
  };

  /** The lines of one paragraph, without what surrounds it; several blocks when a page break divides it. */
  const paraBlocks = (p: PMNode, item: Item | null, first: boolean): string[][] => {
    const eff = paragraphStyle(p).pPr, style = styleOf(p), md = mdOf(p);
    if (isFormula(p) && !item) {
      // A paragraph holding only a display formula is a math block.
      const { tex, fence } = p.firstChild!.attrs, t = String(tex);
      if (fence && MATH_FENCES.includes(fence)) return [["```" + fence, ...t.split("\n"), "```"]];
      return [fence === "$$" && !t.includes("\n") ? [`$$${t}$$`] : ["$$", ...t.split("\n"), "$$"]];
    }
    if (isCode(p)) {
      const lines = codeLines(p);
      if (md.mdFence === "---" && first && !lines.some((l) => /^(---|\.\.\.)\s*$/.test(l))) return [["---", ...lines, "---"]];
      const fence = "`".repeat(Math.max(2, ...lines.map((l) => /`{3,}/.exec(l)?.[0].length || 0)) + 1);
      return [[fence + (md.mdLang || (md.mdFence ? "yaml" : "")), ...lines, fence]];
    }
    if (isRule(p)) return [["---"]];
    const hm = item && !item.mark ? null : /heading\s?(\d)/.exec(style) || /^(?:başlık|titre|überschrift)\s?(\d)/.exec(style) || (style === "title" ? ["", "1"] : null);
    const lead = hm ? "#".repeat(Math.min(6, Math.max(1, parseInt(hm[1], 10)))) + " " : "";
    const parts: PMNode[][] = [[]], out: string[][] = [];
    p.forEach((n) => { if (n.type === schema.nodes.hard_break && n.attrs.kind === "page") parts.push([]); else parts[parts.length - 1].push(n); });
    parts.forEach((nodes, i) => {
      if (i) out.push(['<div style="page-break-after: always"></div>']);
      const text = inlineMd(nodes, p, { lead: lead || (item ? "- " : "") }).replace(/[ \t]+$/, "");
      if (!text && parts.length > 1 && !(item && i === 0)) return;
      const lines = lead ? [(lead + text).trimEnd()] : (text || "&nbsp;").split("\n");
      const jc = item ? null : lead ? md.jc : eff.jc;
      out.push(jc === "center" || jc === "right" || jc === "both" ? [`<div align="${jc === "both" ? "justify" : jc}">`, "", ...lines, "", "</div>"] : lines);
    });
    return out;
  };

  /** Blocks that belong together in the text: one list, one quote, one fence. */
  const joins = (a: PMNode | undefined, b: PMNode | undefined): boolean => {
    if (!a || !b) return false;
    const inList = (n: PMNode) => !!listOf(n) || pathOf(n, null).includes("-");
    if (inList(a) && inList(b)) return true;
    if (isCode(a) && isCode(b) && mdOf(a).mdCode === mdOf(b).mdCode) return true;
    return pathOf(a, listOf(a))[0] === ">" && pathOf(b, listOf(b))[0] === ">";
  };

  /** Write blocks from scratch. `lineOf` receives the line each of them starts on. */
  const writeRun = (nodes: PMNode[], first: boolean, lineOf: number[]): string => {
    const lines: string[] = [];
    let open: Box[] = [], afterItem = false;   // afterItem: the last block written was an item's own text
    const prefix = (boxes: Box[], from: number) => boxes.map((b, i) => (b.quote ? "> " : i >= from ? b.mark + " " : " ".repeat(b.mark.length + 1))).join("");
    const put = (path: string, item: Item | null, block: string[]) => {
      let same = 0;
      while (same < path.length && same < open.length && (path[same] === ">") === open[same].quote) same++;
      const quotes: Box[] = Array.from(path.slice(same)).filter((c) => c === ">").map(() => ({ quote: true, mark: ">" }));
      const before = !quotes.length && open[same] && !open[same].quote ? open[same] : null;   // the list right above
      const boxes = [...open.slice(0, same), ...quotes];
      let tight = false;
      if (item) {
        const goesOn = !!before && before.item!.numId === item.numId && before.item!.ord === item.ord;
        let mark = item.ord ? (item.mark === ")" ? ")" : ".") : /^[-*+]$/.test(item.mark) ? item.mark : "-";
        // Two lists in a row need different markers, or they would be read as one.
        const above = before && before.item!.ord === item.ord ? before.mark.slice(-1) : "";
        if (goesOn) mark = above; else if (above === mark) mark = item.ord ? (mark === "." ? ")" : ".") : mark === "-" ? "*" : "-";
        tight = !item.loose && (goesOn || afterItem && !quotes.length && open.length === same && same > 0 && (!item.ord || item.n === 1));
        boxes.push({ quote: false, item, mark: item.ord ? item.n + mark : mark });
      }
      if (lines.length && !tight) lines.push(prefix(open.slice(0, same), same).trimEnd());
      lineOf.push(lines.length);
      const at = boxes.length - (item ? 1 : 0);
      block.forEach((l, i) => { lines.push((prefix(boxes, i ? boxes.length : at) + l).trimEnd() === "" ? "" : l ? prefix(boxes, i ? boxes.length : at) + l : prefix(boxes, i ? boxes.length : at).trimEnd()); });
      open = boxes; afterItem = !!item;
    };
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i], item = listOf(n);
      if (n.type === schema.nodes.table) { put(pathOf(n, null), null, tableLines(n)); continue; }
      if (!isPara(n)) { lineOf.push(lines.length); continue; }
      const path = pathOf(n, item), blocks = paraBlocks(n, item, first && i === 0);
      if (isCode(n) && !(first && i === 0 && mdOf(n).mdFence)) {
        // Enter in a code block makes a new paragraph; all of them are one fence.
        const more: PMNode[] = [];
        while (nodes[i + 1 + more.length] && isCode(nodes[i + 1 + more.length]) && !listOf(nodes[i + 1 + more.length]) && mdOf(nodes[i + 1 + more.length]).mdCode === mdOf(n).mdCode && pathOf(nodes[i + 1 + more.length], null) === (item ? path + "-" : path)) more.push(nodes[i + 1 + more.length]);
        if (more.length) {
          const all = [n, ...more].map(codeLines), flat = all.flat();
          const fence = "`".repeat(Math.max(2, ...flat.map((l) => /`{3,}/.exec(l)?.[0].length || 0)) + 1);
          put(path, item, [fence + (mdOf(n).mdLang || ""), ...flat, fence]);
          let l = lineOf[lineOf.length - 1] + 1 + all[0].length;
          for (const x of all.slice(1)) { lineOf.push(l); l += x.length; }
          i += more.length;
          continue;
        }
      }
      const at = lineOf.length;
      blocks.forEach((b, k) => put(k ? path + (item ? "-" : "") : path, k ? null : item, b));
      if (!blocks.length) lineOf.push(lines.length);
      lineOf.length = at + 1;
    }
    return lines.join("\n");
  };

  // ---- the whole file

  /** Which source group each run of blocks still is. */
  const groups = source?.groups || [], hit = new Map<number, number>();
  const byText = new Map<string, number[]>();
  groups.forEach((g, i) => { if (g.nodes.length) { const t = g.nodes[0].textContent; byText.set(t, [...(byText.get(t) || []), i]); } });
  const nextWithNodes = (g: number) => { for (g++; g < groups.length && !groups[g].nodes.length;) g++; return g; };
  for (let i = 0, last = -1; i < kids.length;) {
    const fits = (g: number) => groups[g].nodes.every((n, k) => !!kids[i + k] && (n === kids[i + k] || n.eq(kids[i + k])));
    const cand = byText.get(kids[i].textContent) || [], next = nextWithNodes(last);
    const g = cand.includes(next) && fits(next) ? next : cand.find((c) => c > last && fits(c)) ?? cand.find(fits);
    if (g === undefined) { i++; continue; }
    hit.set(i, g); last = g; i += groups[g].nodes.length;
  }
  // A list with a new item, or a quote with a new line, is written again as a whole.
  for (let changed = true; changed;) {
    changed = false;
    for (const [i, g] of hit) {
      const end = i + groups[g].nodes.length;
      let prev: number | undefined;
      for (const [pi, pg] of hit) if (pi + groups[pg].nodes.length === i) prev = pg;
      const next = hit.get(end);
      if (joins(kids[i - 1], kids[i]) && !(prev !== undefined && nextWithNodes(prev) === g) || joins(kids[end - 1], kids[end]) && !(next !== undefined && nextWithNodes(g) === next)) { hit.delete(i); changed = true; }
    }
  }
  // Blocks that were moved keep their text, but comments and link definitions follow the ones in order.
  const order = Array.from(hit.entries()).sort((a, b) => a[0] - b[0]), inOrder = new Set<number>();
  {
    const best: number[] = [], prev: number[] = [], tails: number[] = [];
    order.forEach(([, g], i) => {
      let lo = 0, hi = tails.length;
      while (lo < hi) { const m = (lo + hi) >> 1; if (order[tails[m]][1] < g) lo = m + 1; else hi = m; }
      prev[i] = lo ? tails[lo - 1] : -1; tails[lo] = i; best[i] = lo;
    });
    for (let i = tails.length ? tails[tails.length - 1] : -1; i >= 0; i = prev[i]) inOrder.add(order[i][0]);
  }

  const blockLines: number[] = [];
  const out: string[] = [];
  let line = 0, lastGroup: number | null = null;
  const write = (text: string, g: number | null, lineOf: number[]) => {
    const sep = !out.length ? source?.head || "" : lastGroup !== null && g === lastGroup + 1 ? groups[lastGroup].sep : "\n\n";
    line += sep.split("\n").length - 1;
    for (const l of lineOf) blockLines.push(line + l);
    line += text.split("\n").length - 1;
    out.push(sep, text);
    lastGroup = g;
  };
  /** The line each block of an untouched group starts on, found by its first words. */
  const linesIn = (g: MdGroup): number[] => {
    const raw = g.raw.split("\n");
    let at = 0;
    return g.nodes.map((n, k) => {
      const word = /[\p{L}\p{N}]+/u.exec(n.textContent)?.[0];
      for (let l = k ? at + 1 : 0; k && word && l < raw.length; l++) if (raw[l].includes(word)) { at = l; break; }
      return at;
    });
  };
  /** Edited blocks that stand where groups from..to of the file were, and the comments between those. */
  const between = (nodes: PMNode[], from: number, to: number) => {
    const lost = groups.slice(from, to).reduce((n, g) => n + g.nodes.length, 0);
    let g = from, used = 0, run: PMNode[] = [];
    const flush = () => { if (run.length) { const l: number[] = []; const t = writeRun(run, !out.length, l); if (t || l.length) write(t, null, l); run = []; } };
    const floats = () => { for (; g < to && !groups[g].nodes.length; g++) { flush(); write(groups[g].raw, g, []); } };
    for (const n of nodes) {
      if (!used) floats();
      const was = nodes.length === lost && g < to ? groups[g] : null;
      const own = was && was.nodes.length === 1 ? sameWrapper(was, n) : null;
      if (own !== null) { flush(); write(own, null, [0]); } else run.push(n);
      if (g < to && ++used >= groups[g].nodes.length) { g++; used = 0; }
    }
    if (used) { g++; used = 0; }
    flush();
    // What was deleted takes the comments inside it along, not the ones at its edges.
    if (nodes.length) floats();
    let end = to;
    while (end > g && !groups[end - 1].nodes.length) end--;
    if (!nodes.length) floats();
    for (g = Math.max(g, end); g < to; g++) write(groups[g].raw, g, []);
  };
  /** Text changed inside `<summary>…</summary>` or `<p align="center">…</p>`: keep the tags. */
  const sameWrapper = (g: MdGroup, n: PMNode): string | null => {
    const m = /^((?:\s*<(?![/!])[^>]+>)+\s*)([^<>]*\S)(\s*(?:<\/[^>]+>\s*)*)$/.exec(g.raw), old = g.nodes[0];
    if (!m || !isPara(n) || !isPara(old) || !n.textContent.trim() || JSON.stringify(n.attrs) !== JSON.stringify(old.attrs)) return null;
    const plain = (p: PMNode) => { let ok = true; p.forEach((c) => { if (!c.isText || c.marks.length) ok = false; }); return ok; };
    return plain(n) && plain(old) ? m[1] + n.textContent.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;") + m[3] : null;
  };
  let cursor = 0;
  for (let i = 0; i <= kids.length;) {
    let end = i;
    while (end < kids.length && !hit.has(end)) end++;
    let to = groups.length;
    for (const [at, g] of order) if (at >= end && inOrder.has(at) && hit.has(at)) { to = g; break; }
    if (hit.has(end) && !inOrder.has(end)) to = Math.min(to, cursor);   // a moved block comes next: nothing of the file ends here
    between(kids.slice(i, end), cursor, Math.max(cursor, to));
    cursor = Math.max(cursor, to);
    if (end >= kids.length) break;
    const g = hit.get(end)!;
    write(groups[g].raw, inOrder.has(end) ? g : null, linesIn(groups[g]));
    if (inOrder.has(end)) cursor = g + 1;
    i = end + groups[g].nodes.length;
  }
  const end = groups.length ? groups[groups.length - 1].sep : "\n";
  if (kids.length === 1 && out.length === 2 && out[1] === "&nbsp;") return { markdown: "", assets, blockLines: [0] };   // an empty file
  return { markdown: out.join("").replace(/\s+$/, "") + end, assets, blockLines };
}

export type { ParaProps };
