// ProseMirror schema modelled closely on WordprocessingML so documents round-trip.
import { Schema, NodeSpec, MarkSpec, Node as PMNode, Mark, DOMSerializer } from "prosemirror-model";
import { ctx } from "./docx/styles";
import { ParaProps, RunProps, TableProps, RowProps, CellProps, Border, runCss, paraCss, merge, borderCss, cssColor, cssBgColor, cssTextColor, fontStack } from "./docx/props";
import { twipsToPx, fmt, twipsToPt } from "./docx/units";
import { Art, Crop, svgOf } from "./docx/shapes";

export interface SectProps {
  pgW: number; pgH: number; // twips
  marT: number; marR: number; marB: number; marL: number;
  header: number; footer: number; gutter: number;
  orient: string | null;
  titlePg: boolean;
  headers: { default?: string; first?: string; even?: string };
  footers: { default?: string; first?: string; even?: string };
  cols: number;
  xml: string | null;
}

export const DEFAULT_SECT: SectProps = {
  pgW: 11906, pgH: 16838, marT: 1417, marR: 1417, marB: 1417, marL: 1417,
  header: 708, footer: 708, gutter: 0, orient: null, titlePg: false, headers: {}, footers: {}, cols: 1, xml: null,
};

// ---------------------------------------------------------------------------
// CSS caches (cleared when a new document context is installed)
let runCssCache = new Map<string, string>();
export function clearCssCaches() { runCssCache = new Map(); }

export function effectiveRunProps(props: RunProps): RunProps {
  if (props.rStyle) return merge(ctx.resolveCharStyle(props.rStyle), props);
  return props;
}

function runStyle(mark: Mark): string {
  const props = mark.attrs.props as RunProps;
  // The xml alone is not enough: formatting applied in the editor changes only the props.
  const key = (mark.attrs.xml ?? "") + "\0" + JSON.stringify(props);
  let css = runCssCache.get(key);
  if (css === undefined) {
    css = runCss(effectiveRunProps(props));
    runCssCache.set(key, css);
  }
  return css;
}

export function paragraphStyle(node: PMNode): { css: string; pPr: ParaProps; rPr: RunProps } {
  const a = node.attrs;
  const eff = ctx.effectivePara(a.props as ParaProps, a.tblStyle, !!a.inTable);
  let rPr = { ...eff.rPr };
  if (node.content.size === 0 && (a.props as ParaProps).rPr) rPr = merge(rPr, (a.props as ParaProps).rPr!);
  delete rPr.vanish; delete rPr.highlight; delete rPr.shd; delete rPr.vertAlign;
  const css = runCss(rPr) + paraCss(eff.pPr, rPr.font, rPr.size || 22, !!a.inTable);
  return { css, pPr: eff.pPr, rPr };
}

// ---------------------------------------------------------------------------
// Nodes

const paragraph: NodeSpec = {
  content: "inline*",
  group: "block",
  attrs: {
    pPr: { default: null },        // original w:pPr XML (string) for round-trip
    props: { default: {} },        // parsed direct ParaProps
    tblStyle: { default: null },   // table style id when inside a table
    inTable: { default: false },
    sdt: { default: null },        // content control around this block (SdtInfo in docx/parse)
    sectPr: { default: null },     // raw w:sectPr for a section break in this paragraph
    src: { default: null },        // index into LoadedDoc.origEls: the original w:p this came from
  },
  parseDOM: [
    { tag: "p", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement) },
    { tag: "h1", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Heading1") },
    { tag: "h2", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Heading2") },
    { tag: "h3", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Heading3") },
    { tag: "h4", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Heading4") },
    { tag: "h5", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Heading5") },
    { tag: "h6", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Heading6") },
    { tag: "li", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement) },
    { tag: "div", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement) },
    { tag: "blockquote", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Quote") },
    { tag: "pre", preserveWhitespace: "full", getAttrs: (dom) => attrsFromHtmlBlock(dom as HTMLElement, "Code") },
  ],
  toDOM(node) {
    const { css, pPr } = paragraphStyle(node);
    const attrs: Record<string, string> = { class: "om-p", style: css };
    if (pPr.numId) { attrs.class += " om-num"; attrs["data-num"] = `${pPr.numId}/${pPr.ilvl || 0}`; }
    if (pPr.keepNext) attrs["data-keepnext"] = "1";
    if (pPr.keepLines) attrs["data-keeplines"] = "1";
    if (pPr.pageBreakBefore) attrs["data-pbb"] = "1";
    if (pPr.contextual) attrs["data-ctx"] = "1";
    if (pPr.pStyle) attrs["data-style"] = pPr.pStyle;
    if (node.attrs.sectPr) attrs.class += " om-sectbreak";
    if (pPr.tabs && pPr.tabs.length) attrs["data-tabs"] = pPr.tabs.map((t) => `${t.pos}:${t.val}`).join(";");
    if (pPr.indHanging && pPr.indLeft) attrs["data-hang"] = String(pPr.indLeft);
    if (pPr.indRight) attrs["data-indr"] = String(pPr.indRight);
    return ["p", attrs, 0];
  },
};

function attrsFromHtmlBlock(dom: HTMLElement, style?: string) {
  const props: ParaProps = {};
  if (style) props.pStyle = style;
  const ps = dom.getAttribute("data-pstyle");
  if (ps) props.pStyle = ctx.styles.has(ps) ? ps : (ctx.styleIdByName(ps.replace(/(\d)$/, " $1")) || ctx.styleIdByName(ps) || ps);
  if (dom.getAttribute("data-hr")) props.bdrBottom = { val: "single", sz: 6, color: "A0A0A0", space: 1 };
  const num = dom.getAttribute("data-num");
  if (num) {
    const [id, lvl] = num.split("/");
    props.numId = parseInt(id, 10); props.ilvl = parseInt(lvl || "0", 10);
    const ls = ctx.styleIdByName("List Paragraph");
    if (ls && !props.pStyle) props.pStyle = ls;
  }
  const align = dom.style?.textAlign || dom.getAttribute("align");
  if (align === "center") props.jc = "center";
  else if (align === "right") props.jc = "right";
  else if (align === "justify") props.jc = "both";
  return { props };
}

const table: NodeSpec = {
  content: "table_row+",
  group: "block",
  tableRole: "table",
  isolating: true,
  attrs: {
    tblPr: { default: null },   // raw XML
    props: { default: {} },     // TableProps
    grid: { default: null },    // number[] twips
    sdt: { default: null },
    src: { default: null },     // index into LoadedDoc.origEls (original w:tbl)
  },
  parseDOM: [{ tag: "table", getAttrs: () => ({ props: { tblStyle: ctx.styleIdByName("Table Grid") || null }, grid: null }) }],
  toDOM(node) {
    const props = node.attrs.props as TableProps;
    const st = ctx.resolveTableStyle(props.tblStyle);
    const borders = { ...(st.tblPr.borders || {}), ...(props.borders || {}) };
    const mar = { ...(st.tblPr.cellMar || {}), ...(props.cellMar || {}) };
    let style = "";
    const bv = (b: Border | undefined) => { const c = borderCss(b); return c && c !== "none" ? c : "none"; };
    style += `--bt:${bv(borders.top)};--bb:${bv(borders.bottom)};--bl:${bv(borders.left)};--br:${bv(borders.right)};`;
    style += `--bih:${bv(borders.insideH)};--biv:${bv(borders.insideV)};`;
    style += `--cpt:${fmt(twipsToPt(mar.top ?? 0))}pt;--cpb:${fmt(twipsToPt(mar.bottom ?? 0))}pt;--cpl:${fmt(twipsToPt(mar.left ?? 108))}pt;--cpr:${fmt(twipsToPt(mar.right ?? 108))}pt;`;
    const grid: number[] | null = node.attrs.grid;
    const total = grid ? grid.reduce((a, b) => a + b, 0) : 0;
    if (props.width && props.width.type === "pct") style += `width:${fmt(props.width.w / 50)}%;`;
    else if (props.width && props.width.type === "dxa" && props.width.w > 0) style += `width:${fmt(twipsToPx(props.width.w))}px;`;
    else if (total) style += `width:${fmt(twipsToPx(total))}px;`;
    const pos = props.pos;
    if (pos && (pos.xSpec || pos.x !== null && pos.x !== undefined)) {
      // Floating table: honour the horizontal position relative to the text/margin edge
      // (page-anchored offsets are treated the same; text does not wrap around the table).
      if (pos.xSpec === "center") style += "margin-left:auto;margin-right:auto;";
      else if (pos.xSpec === "right" || pos.xSpec === "outside") style += "margin-left:auto;";
      else if (pos.xSpec !== "left" && pos.xSpec !== "inside" && pos.x) style += `margin-left:${fmt(twipsToPx(pos.x))}px;`;
    } else if (props.jc === "center") style += "margin-left:auto;margin-right:auto;";
    else if (props.jc === "right" || props.jc === "end") style += "margin-left:auto;";
    else {
      const ind = (props.indent ?? st.tblPr.indent ?? 0) - (mar.left ?? 108);
      if (ind) style += `margin-left:${fmt(twipsToPx(ind))}px;`;
    }
    if (props.shd) style += `background-color:${cssBgColor(props.shd)};`;
    const cols: any[] = ["colgroup"];
    if (grid) for (const w of grid) cols.push(["col", { style: `width:${fmt(twipsToPx(w))}px` }]);
    const layout = props.layout === "fixed" || !!grid ? "fixed" : "auto";
    return ["table", { class: "om-tbl", style: style + `table-layout:${layout};` }, cols, ["tbody", 0]];
  },
};

const table_row: NodeSpec = {
  content: "table_cell*",   // a row can be empty: all of it merged into the rows above
  tableRole: "row",
  attrs: {
    trPr: { default: null },
    tblPrEx: { default: null }, // raw w:tblPrEx (table properties this row overrides)
    props: { default: {} }, // RowProps
    sdt: { default: null }, // content control around the row
    pre: { default: null }, // bookmark/comment range markers standing right before the w:tr
    post: { default: null }, // ... and after it, on the last row
    src: { default: null }, // index into LoadedDoc.origEls (original w:tr)
  },
  parseDOM: [{ tag: "tr", getAttrs: () => ({ props: {} }) }],
  toDOM(node) {
    const p = node.attrs.props as RowProps;
    let style = "";
    if (p.height) style += `height:${fmt(twipsToPx(p.height))}px;`;
    const attrs: Record<string, string> = { style };
    if (p.header) attrs["data-header"] = "1";
    if (p.cantSplit) attrs["data-cantsplit"] = "1";
    return ["tr", attrs, 0];
  },
};

const table_cell: NodeSpec = {
  content: "block+",
  tableRole: "cell",
  isolating: true,
  attrs: {
    colspan: { default: 1 },
    rowspan: { default: 1 },
    colwidth: { default: null },
    tcPr: { default: null },
    props: { default: {} },     // CellProps
    vmergeTcPr: { default: null }, // raw w:tc of the continuation cells swallowed by rowspan
    sdt: { default: null },     // content control around the cell
    pre: { default: null },     // range markers between the cells, as on table_row
    post: { default: null },
  },
  parseDOM: [
    { tag: "td", getAttrs: (dom) => cellAttrsFromDom(dom as HTMLElement) },
    { tag: "th", getAttrs: (dom) => cellAttrsFromDom(dom as HTMLElement) },
  ],
  toDOM(node) {
    const p = node.attrs.props as CellProps;
    let style = "";
    if (p.shd) style += `background-color:${cssBgColor(p.shd)};`;
    if (p.vAlign === "center") style += "vertical-align:middle;";
    else if (p.vAlign === "bottom") style += "vertical-align:bottom;";
    if (p.borders) {
      for (const side of ["top", "bottom", "left", "right"] as const) {
        const b = p.borders[side];
        if (b) style += `border-${side}:${borderCss(b)};`;
      }
    }
    if (p.mar) {
      if (p.mar.top !== undefined) style += `padding-top:${fmt(twipsToPt(p.mar.top))}pt;`;
      if (p.mar.bottom !== undefined) style += `padding-bottom:${fmt(twipsToPt(p.mar.bottom))}pt;`;
      if (p.mar.left !== undefined) style += `padding-left:${fmt(twipsToPt(p.mar.left))}pt;`;
      if (p.mar.right !== undefined) style += `padding-right:${fmt(twipsToPt(p.mar.right))}pt;`;
    }
    if (p.noWrap) style += "white-space:nowrap;";
    const attrs: Record<string, any> = { style };
    if (node.attrs.colspan !== 1) attrs.colspan = node.attrs.colspan;
    if (node.attrs.rowspan !== 1) attrs.rowspan = node.attrs.rowspan;
    return ["td", attrs, 0];
  },
};

function cellAttrsFromDom(dom: HTMLElement) {
  const cs = parseInt(dom.getAttribute("colspan") || "1", 10) || 1;
  const rs = parseInt(dom.getAttribute("rowspan") || "1", 10) || 1;
  const props: CellProps = {};
  if (dom.tagName === "TH") { /* header cells: bold handled by run marks */ }
  const bg = dom.style?.backgroundColor;
  if (bg) { const hex = rgbToHex(bg); if (hex) props.shd = hex; }
  return { colspan: cs, rowspan: rs, props };
}

export function rgbToHex(c: string): string | null {
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
  if (m) return [m[1], m[2], m[3]].map((x) => parseInt(x, 10).toString(16).padStart(2, "0")).join("").toUpperCase();
  if (/^#[0-9a-f]{6}$/i.test(c)) return c.slice(1).toUpperCase();
  return null;
}

const image: NodeSpec = {
  inline: true,
  group: "inline",
  marks: "_",
  atom: true,
  draggable: true,
  attrs: {
    src: { default: "" },
    w: { default: 100 }, // css px
    h: { default: 100 },
    rId: { default: null },
    raw: { default: null },   // original w:drawing / w:pict XML
    kind: { default: "inline" }, // inline | anchor
    name: { default: "" },
    alt: { default: "" },
    wrap: { default: null },  // {type, hAlign, vAlign, distL...}
    media: { default: null }, // {ext, bytes} for newly inserted images
    origW: { default: null }, // px size when the drawing was parsed
    origH: { default: null },
    ext: { default: null },
    crop: { default: null },  // {l, t, r, b}: parts of the picture that are cut off, 0…1
    turn: { default: null },  // {rot, flipH, flipV}
    inlined: { default: false },   // was floating in the file and was put in the line here
    edited: { default: null },     // {crop, media, alt, size}: what was changed here about the picture of the file
  },
  parseDOM: [{
    tag: "img[src]",
    getAttrs: (dom) => {
      const el = dom as HTMLImageElement;
      const src = el.getAttribute("src") || "";
      let media: { ext: string; bytes: Uint8Array } | null = null;
      let ext: string | null = null;
      const m = /^data:image\/([a-z0-9+.-]+);base64,(.*)$/i.exec(src);
      if (m) {
        try {
          const bin = atob(m[2]);
          const bytes = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
          ext = m[1].toLowerCase() === "svg+xml" ? "svg" : m[1].toLowerCase() === "jpeg" ? "jpeg" : m[1].toLowerCase();
          media = { ext, bytes };
        } catch { /* keep as plain src */ }
      }
      const w = parseFloat(el.getAttribute("width") || "") || el.width || 0;
      const h = parseFloat(el.getAttribute("height") || "") || el.height || 0;
      return { src, alt: el.getAttribute("alt") || "", w: w || 200, h: h || 150, kind: "inline", raw: null, media, ext, origW: null, origH: null, rId: null, name: el.getAttribute("alt") || "" };
    },
  }],
  toDOM(node) {
    const a = node.attrs, attrs: Record<string, string> = { class: "om-img", style: pictureCss(a as any) };
    if (a.kind === "anchor" && a.wrap) { Object.assign(attrs, anchorAttrs(a.wrap)); attrs.class += " om-anchor"; }
    const img: Record<string, string> = { src: a.src, alt: a.alt || "", draggable: "false" };
    if (!a.crop && !a.turn) return ["img", { ...img, ...attrs }];
    attrs.class += " om-img-crop";
    return ["span", attrs, ["span", { class: "om-img-clip", style: turnCss(a.turn) }, ["img", { ...img, style: cropCss(a.crop) }]]];
  },
};

/**
 * Size of a picture. In the text it is never wider than its line nor higher than a page (Word cuts it
 * off there), and keeps its proportions; a floating one has the size the file gives.
 */
export function pictureCss(a: { w: number; h: number; kind?: string; wrap?: unknown }): string {
  const w = Math.max(1, a.w), h = Math.max(1, a.h);
  if (a.kind === "anchor" && a.wrap) return `width:${fmt(w)}px;height:${fmt(h)}px;`;
  return `width:min(${fmt(w)}px, 100%, calc(var(--content-h, 100000px) * ${fmt(w / h, 5)} * 0.98));height:auto;aspect-ratio:${fmt(w)} / ${fmt(h)};`;
}
/** The whole picture inside a frame that shows the part that was not cut off. */
export function cropCss(c: Crop | null): string {
  if (!c) return "";
  const w = 1 / (1 - c.l - c.r), h = 1 / (1 - c.t - c.b);
  return `position:absolute;max-width:none;width:${fmt(w * 100, 3)}%;height:${fmt(h * 100, 3)}%;left:${fmt(-c.l * w * 100, 3)}%;top:${fmt(-c.t * h * 100, 3)}%;`;
}
export function turnCss(t: { rot: number; flipH: boolean; flipV: boolean } | null): string {
  return t ? `transform:${t.rot ? `rotate(${fmt(t.rot)}deg) ` : ""}${t.flipH || t.flipV ? `scale(${t.flipH ? -1 : 1},${t.flipV ? -1 : 1})` : ""};` : "";
}

/** Data attributes describing an anchored object's position; consumed by the layout pass. */
export function anchorAttrs(wrap: any): Record<string, string> {
  const o: Record<string, string> = { "data-wrap": wrap.type || "none" };
  if (wrap.relH) o["data-relh"] = wrap.relH;
  if (wrap.relV) o["data-relv"] = wrap.relV;
  if (wrap.offH !== null && wrap.offH !== undefined) o["data-offh"] = fmt(wrap.offH);
  if (wrap.offV !== null && wrap.offV !== undefined) o["data-offv"] = fmt(wrap.offV);
  if (wrap.alignH) o["data-alignh"] = wrap.alignH;
  if (wrap.alignV) o["data-alignv"] = wrap.alignV;
  if (wrap.float) o["data-float"] = wrap.float;
  if (wrap.behind) o["data-behind"] = "1";
  o["data-dist"] = [wrap.distT ?? 0, wrap.distR ?? 8, wrap.distB ?? 0, wrap.distL ?? 8].map((n: number) => fmt(n || 0)).join(" ");
  return o;
}

const textbox: NodeSpec = {
  inline: true,
  group: "inline",
  marks: "_",
  content: "block+",
  isolating: true,
  attrs: {
    raw: { default: null },
    w: { default: null },
    h: { default: null },
    kind: { default: "anchor" },
    style: { default: null }, // {fill, line, lineW, padL, padR, padT, padB}
    wrap: { default: null },
    rPr: { default: null },   // raw w:rPr of the run holding the box (kept off the marks: it must not style the text inside)
    contentPath: { default: "txbx" },
    sized: { default: false },     // given another size here
    inlined: { default: false },   // taken into the line here (`wrap` is null then)
  },
  parseDOM: [{ tag: "span.om-textbox", getAttrs: () => ({}) }],
  toDOM(node) { return ["span", textboxAttrs(node.attrs), ["div", { class: "om-textbox-content" }, 0]]; },
};

export function textboxAttrs(a: Record<string, any>): Record<string, string> {
  const s = a.style || {}, attrs: Record<string, string> = {};
  let style = "", cls = "om-textbox";
  if (a.w) style += `width:${fmt(a.w)}px;`;
  if (a.h && !s.auto) style += `min-height:${fmt(a.h)}px;`;
  if (s.path && a.w && a.h) {
    // An arrow, a callout or the like: drawn behind the text.
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${fmt(a.w)} ${fmt(a.h)}" preserveAspectRatio="none"><path d="${s.path}" fill="${s.fill ? plain(cssBgColor(s.fill)) : "none"}" ${s.line ? `stroke="${plain(cssTextColor(s.line))}" stroke-width="${fmt(s.lineW || 1)}"` : ""}/></svg>`;
    style += `background:url("data:image/svg+xml,${encodeURIComponent(svg)}") 0 0 / 100% 100% no-repeat;`;
  } else {
    if (s.fill) style += `background-color:${cssBgColor(s.fill)};`;
    if (s.line) style += `border:${fmt(s.lineW || 1)}px solid ${cssTextColor(s.line)};`;
    if (s.radius) style += `border-radius:${s.radius};`;
  }
  if (s.valign) { cls += " om-valign"; style += `justify-content:${s.valign === "center" ? "center" : "flex-end"};`; }
  if (s.rot) style += `transform:rotate(${fmt(s.rot)}deg);`;
  style += `padding:${fmt(s.padT ?? 3.6)}pt ${fmt(s.padR ?? 7.2)}pt ${fmt(s.padB ?? 3.6)}pt ${fmt(s.padL ?? 7.2)}pt;`;
  if (a.kind === "anchor" && a.wrap) { cls += " om-anchor"; Object.assign(attrs, anchorAttrs(a.wrap)); }
  attrs.class = cls; attrs.style = style;
  return attrs;
}
/** SVG in a data address knows no variables of the page. */
const plain = (c: string) => (c.startsWith("var(") ? getComputedStyle(document.documentElement).getPropertyValue(c.slice(4, -1).split(",")[0]).trim() || "#000" : c);

/** A drawing that is shown and kept, but not edited. */
function artDom(a: Record<string, any>): HTMLElement {
  const art = a.art as Art, dom = document.createElement("span"), px = (n: number) => fmt(n) + "px";
  dom.className = "om-shape om-art";
  dom.contentEditable = "false";
  if (a.text) dom.title = a.text;
  if (art.rule) { dom.classList.add("om-rule"); dom.style.cssText = `height:${px(art.h)};background:${cssTextColor(art.rule)};`; return dom; }
  dom.style.cssText = `width:${px(art.w)};height:${px(art.h)};`;
  if (a.wrap) { dom.classList.add("om-anchor"); for (const [k, v] of Object.entries(anchorAttrs(a.wrap))) dom.setAttribute(k, v); }
  for (const it of art.items) {
    const e = document.createElement("span"), turn = turnCss(it.rot || it.flipH || it.flipV ? { rot: it.rot || 0, flipH: !!it.flipH, flipV: !!it.flipV } : null);
    e.style.cssText = `position:absolute;display:block;left:${px(it.x)};top:${px(it.y)};width:${px(it.w)};height:${px(it.h)};${turn}`;
    if (it.path) e.append(svgOf(it, (c, line) => plain(line ? cssTextColor(c) : cssBgColor(c))));
    else if (it.src) {
      const img = document.createElement("img");
      img.src = it.src; img.alt = ""; img.draggable = false;
      img.style.cssText = it.crop ? cropCss(it.crop) : "width:100%;height:100%;";
      e.style.overflow = "hidden"; if (it.round) e.style.borderRadius = it.round;
      e.append(img);
    } else if (it.blocks) {
      const p = it.pad || [];
      e.style.cssText += `box-sizing:border-box;display:flex;flex-direction:column;justify-content:${it.valign === "center" ? "center" : it.valign === "end" ? "flex-end" : "flex-start"};padding:${p.map((n: number) => fmt(n) + "pt").join(" ")};`;
      const to = DOMSerializer.fromSchema(schema);
      for (const b of it.blocks) { try { e.append(to.serializeNode(PMNode.fromJSON(schema, b))); } catch { /* text that cannot be shown stays in the file */ } }
    }
    dom.append(e);
  }
  return dom;
}

const opaque_inline: NodeSpec = {
  inline: true,
  group: "inline",
  marks: "_",
  atom: true,
  selectable: false,
  attrs: {
    xml: { default: "" },
    text: { default: "" },
    kind: { default: "marker" }, // marker | field | sdt | object | shape | sym (xml is the w:sym alone; its run comes from the marks)
    w: { default: null },
    h: { default: null },
    field: { default: null },   // instruction for simple fields (PAGE, NUMPAGES...)
    wrap: { default: null },    // shape: its place when it floats, as for pictures
    art: { default: null },     // shape: what to draw (docx/shapes.ts)
    inlined: { default: false },
  },
  toDOM(node): any {
    const a = node.attrs;
    if (a.kind === "marker") return ["span", { class: "om-marker" }];
    if (a.kind === "sym") return ["span", { class: "om-sym" }, a.text || ""];
    if (a.kind === "shape") {
      if (a.art) return artDom(a);
      return ["span", { class: "om-shape", style: `width:${fmt(a.w || 40)}px;height:${fmt(a.h || 20)}px;`, title: a.text || "Drawing (preserved, not editable)" }];
    }
    const cls = a.kind === "field" ? "om-field" : "om-opaque-inline";
    const attrs: Record<string, string> = { class: cls, title: a.field ? "Field: " + a.field : "Preserved content (not editable)" };
    if (a.field) attrs["data-field"] = String(a.field).split(/\s+/)[0].toUpperCase();
    return ["span", attrs, a.text || ""];
  },
};

const opaque_block: NodeSpec = {
  group: "block",
  atom: true,
  selectable: true,
  attrs: { xml: { default: "" }, label: { default: "Unsupported content (preserved)" }, sdt: { default: null } },
  toDOM(node) { return ["div", { class: "om-opaque-block", contenteditable: "false" }, node.attrs.label]; },
};

const hard_break: NodeSpec = {
  inline: true,
  group: "inline",
  marks: "_",
  selectable: false,
  attrs: { kind: { default: "textWrapping" }, clear: { default: null } },
  parseDOM: [{ tag: "br", getAttrs: () => ({ kind: "textWrapping" }) }],
  toDOM(node) {
    if (node.attrs.kind === "page") return ["span", { class: "om-pagebreak", contenteditable: "false" }, ["span", { class: "om-pagebreak-label" }, "Page Break"]];
    if (node.attrs.kind === "column") return ["span", { class: "om-colbreak", contenteditable: "false" }];
    return ["br"];
  },
};

const tab: NodeSpec = {
  inline: true,
  group: "inline",
  marks: "_",
  selectable: false,
  attrs: { raw: { default: null } }, // original w:ptab (alignment tab)
  parseDOM: [{ tag: "span.om-tab" }],
  toDOM() { return ["span", { class: "om-tab" }, "\t"]; },
};

const text: NodeSpec = { group: "inline" };

/**
 * A LaTeX formula. `display` = block math, alone in a centered paragraph. `fence` remembers the
 * Markdown spelling it came from ("$$", or a ```latex / ```math / ```tex code fence) so saving
 * writes the file back the way it was written. The editor renders it with KaTeX (MathView);
 * toDOM is the clipboard form.
 */
const math: NodeSpec = {
  inline: true,
  group: "inline",
  marks: "_",
  atom: true,
  selectable: true,
  draggable: false,
  attrs: { tex: { default: "" }, display: { default: false }, fence: { default: null } },
  leafText: (node) => (node.attrs.display ? `$$${node.attrs.tex}$$` : `$${node.attrs.tex}$`),
  parseDOM: [{
    tag: "[data-math]",
    getAttrs: (dom) => {
      const e = dom as HTMLElement;
      return { tex: e.getAttribute("data-tex") || e.textContent || "", display: e.getAttribute("data-math") === "display", fence: e.getAttribute("data-fence") || null };
    },
  }],
  toDOM(node) {
    const a = node.attrs;
    const attrs: Record<string, string> = { "data-math": a.display ? "display" : "inline", "data-tex": a.tex, class: "om-math" };
    if (a.fence) attrs["data-fence"] = a.fence;
    return ["span", attrs, a.display ? `$$${a.tex}$$` : `$${a.tex}$`];
  },
};

// ---------------------------------------------------------------------------
// Marks

const rpr: MarkSpec = {
  attrs: {
    xml: { default: null },   // original w:rPr XML
    props: { default: {} },   // RunProps
  },
  parseDOM: [
    { tag: "span[data-rpr]", getAttrs: (dom) => ({ props: JSON.parse((dom as HTMLElement).getAttribute("data-rpr") || "{}") }) },
  ],
  toDOM(mark) {
    return ["span", { class: "om-r", style: runStyle(mark) }, 0];
  },
};

const link: MarkSpec = {
  attrs: {
    href: { default: "" },
    rId: { default: null },
    anchor: { default: null },
    tooltip: { default: null },
    raw: { default: null }, // original attribute string of w:hyperlink
  },
  inclusive: false,
  parseDOM: [{ tag: "a[href]", getAttrs: (dom) => ({ href: (dom as HTMLElement).getAttribute("href") }) }],
  toDOM(mark) {
    const a = mark.attrs;
    return ["a", { href: a.href || (a.anchor ? "#" + a.anchor : "#"), class: "om-link", title: a.tooltip || a.href || "", target: "_blank", rel: "noopener" }, 0];
  },
};

/**
 * Wrappers around runs that are not shown but belong to the file: tracked insertions and moves,
 * smart tags, custom XML, text direction. `open` holds their start tags, outermost first; the
 * writer closes them.
 */
const wrap: MarkSpec = {
  attrs: { open: { default: [] } },
  inclusive: false,
  toDOM() { return ["span", { class: "om-wrap" }, 0]; },
};

export const schema = new Schema({
  nodes: {
    doc: { content: "block+", attrs: { sect: { default: DEFAULT_SECT } } },
    paragraph,
    table,
    table_row,
    table_cell,
    image,
    textbox,
    opaque_inline,
    opaque_block,
    hard_break,
    tab,
    math,
    text,
  },
  marks: { link, wrap, rpr },
});

export type OMSchema = typeof schema;

export const bulletFontStack = fontStack;
