// EditorView construction and document-level editor behaviour.
import { EditorState, Plugin, PluginKey, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { Node as PMNode, DOMParser as PMDOMParser, DOMSerializer, Slice, Fragment } from "prosemirror-model";
import { history } from "prosemirror-history";
import { dropCursor } from "prosemirror-dropcursor";
import { gapCursor } from "prosemirror-gapcursor";
import { tableEditing, columnResizing, TableView, updateColumnsOnResize } from "prosemirror-tables";

/** prosemirror-tables' TableView plus the document's table styling from the schema toDOM. */
class OMTableView extends TableView {
  private minW: number;
  constructor(node: PMNode, cellMinWidth: number) {
    super(node, cellMinWidth);
    this.minW = cellMinWidth;
    this.applyStyle(node);
  }
  private applyStyle(node: PMNode) {
    const spec = schema.nodes.table.spec.toDOM!(node) as unknown as any[];
    const attrs = spec[1] || {};
    this.table.className = attrs.class || "om-tbl";
    this.table.setAttribute("style", attrs.style || "");
    updateColumnsOnResize(node, this.colgroup, this.table, this.minW);
    // Fixed-width documents: keep the grid width, not the auto width computed by the resizer.
    if (node.attrs.grid && /table-layout:fixed/.test(attrs.style || "")) { /* width already in style */ }
  }
  update(node: PMNode): boolean {
    const ok = super.update(node);
    if (ok) this.applyStyle(node);
    return ok;
  }
}
import { schema, paragraphStyle } from "../schema";
import { ctx } from "../docx/styles";
import { buildKeymap, shortcuts, AppActions, Shortcut } from "./keymap";
import { numberingPlugin } from "./lists";
import { findPlugin } from "./find";
import { paginationPlugin } from "./pagination";
import { MathView } from "./math";
import { isPlainHtml, markdownTyping, pasteMarkdown } from "./mdtyping";
import { ImageView, TextboxView } from "./nodeviews";
import { grab } from "./floats";
import { picturePlugin } from "./pictures";
import { normalizeHtml, htmlParser } from "../md/markdown";

export interface EditorOptions {
  mount: HTMLElement;
  pagesEl: HTMLElement;
  actions: AppActions;
  onUpdate: (view: EditorView) => void;
  onPages: (count: number) => void;
  onContextMenu: (view: EditorView, event: MouseEvent) => boolean;
  openLink: (href: string) => void;
  /** Can the edges of a picture be cut off? A Markdown file has no place for that. */
  crops?: () => boolean;
}

/** What is typed in an empty paragraph looks as the paragraph says (Word: the format of its mark). */
function emptyParagraphFormat(): Plugin {
  return new Plugin({
    appendTransaction(_trs, _old, state) {
      const { $from, empty } = state.selection, p = $from.parent;
      if (!empty || state.storedMarks || p.type !== schema.nodes.paragraph || p.content.size) return null;
      const props = (p.attrs.props as { rPr?: object | null }).rPr;
      return props && Object.keys(props).length ? state.tr.setStoredMarks([schema.marks.rpr.create({ xml: null, props })]) : null;
    },
  });
}

export const pastePlainKey = new PluginKey("pastePlain");
let pastePlainNext = false;
export function requestPlainPaste() { pastePlainNext = true; }
/** True while a plain paste is armed and no paste event has consumed it yet. */
export function plainPasteArmed() { return pastePlainNext; }
/** The browser refused to paste: the next ordinary paste must not come in plain. */
export function cancelPlainPaste() { pastePlainNext = false; }

/** Plugin: Ctrl+click opens links; plain click keeps the caret behaviour. */
function linkClickPlugin(openLink: (href: string) => void) {
  return new Plugin({
    props: {
      handleClick(view, _pos, event) {
        if (!(event.ctrlKey || event.metaKey)) return false;
        const a = (event.target as HTMLElement).closest?.("a.om-link") as HTMLAnchorElement | null;
        if (!a) return false;
        const href = a.getAttribute("href") || "";
        if (href && href !== "#") { if (!href.startsWith("#")) openLink(href); return true; }
        return false;
      },
      handleDOMEvents: {
        // Never let the webview navigate away when a link is clicked.
        click(_view, e) { const a = (e.target as HTMLElement).closest?.("a"); if (a) { e.preventDefault(); } return false; },
        auxclick(_view, e) { const a = (e.target as HTMLElement).closest?.("a"); if (a && e.button === 1) { e.preventDefault(); return true; } return false; },
      },
    },
  });
}

/**
 * The last copy made in this window. HTML cannot carry all of a document (shapes, fields, section
 * breaks, the numbering of a list), so a paste of our own copy uses this instead.
 */
let copied: { id: string; slice: Slice; from: typeof ctx } | null = null;
let ownPaste: Slice | null = null;
let imageBytes: (attrs: any) => { bytes: Uint8Array; ext: string } | null = () => null;
/** main.ts knows where the pictures of the open document are. */
export function setImageBytes(fn: typeof imageBytes) { imageBytes = fn; }

class ClipboardSerializer extends DOMSerializer {
  serializeFragment(fragment: Fragment, options?: { document?: Document }, target?: HTMLElement | DocumentFragment): HTMLElement | DocumentFragment {
    const out = super.serializeFragment(fragment, options, target);
    if (target) return out;
    const first = out.firstElementChild;
    if (first && copied) first.setAttribute("data-om-copy", copied.id);
    // For another window or program: what kind of list it is, and pictures that outlive this window.
    for (const p of Array.from(out.querySelectorAll("p[data-num]"))) {
      const [numId, ilvl] = p.getAttribute("data-num")!.split("/").map(Number);
      p.setAttribute("data-list", ctx.numLevel(numId, ilvl)?.numFmt === "bullet" ? "bullet" : "decimal");
    }
    const images: PMNode[] = [];
    fragment.descendants((n) => { if (n.type === schema.nodes.image) images.push(n); });
    Array.from(out.querySelectorAll("img")).filter((img) => !img.closest(".om-art")).forEach((img, i) => {
      const m = images[i] && /^blob:/.test(img.getAttribute("src") || "") ? imageBytes(images[i].attrs) : null;
      if (!m || m.bytes.length > 8e6) return;
      let bin = "";
      for (let k = 0; k < m.bytes.length; k += 0x8000) bin += String.fromCharCode(...m.bytes.subarray(k, k + 0x8000));
      img.setAttribute("src", `data:image/${m.ext === "svg" ? "svg+xml" : m.ext === "jpg" ? "jpeg" : m.ext};base64,${btoa(bin)}`);
      img.setAttribute("width", String(Math.round(images[i].attrs.w))); img.setAttribute("height", String(Math.round(images[i].attrs.h)));
    });
    return out;
  }
}
/** normalizeHtml() leaves only the white space that counts, such as the indentation of code. */
class ClipboardParser extends PMDOMParser {
  parseSlice(dom: Node, options: any = {}) { return super.parseSlice(dom, { ...options, preserveWhitespace: "full" }); }
}

/** A copied slice, without what may exist only once and is still in the document: bookmarks, content controls, section breaks. */
function reuse(slice: Slice, doc: PMNode): Slice {
  const there = new Set<unknown>();
  const keys = (n: PMNode) => ({ src: typeof n.attrs.src === "number" ? n.attrs.src : null, sectPr: n.attrs.sectPr || null, sdt: n.attrs.sdt ? "sdt" + n.attrs.sdt.id : null });
  const isMarker = (n: PMNode) => n.type === schema.nodes.opaque_inline && n.attrs.kind === "marker";
  doc.descendants((n) => { if (isMarker(n)) there.add(n.attrs.xml); else if (!n.isText) for (const k of Object.values(keys(n))) if (k !== null) there.add(k); });
  const fix = (f: Fragment): Fragment => {
    const out: PMNode[] = [];
    f.forEach((n) => {
      if (n.isText) { out.push(n); return; }
      if (isMarker(n) && n.attrs.xml && there.has(n.attrs.xml)) return;
      const attrs = { ...n.attrs };
      for (const [k, v] of Object.entries(keys(n))) if (v !== null && there.has(v)) attrs[k] = null;
      out.push(n.type.create(attrs, fix(n.content), n.marks));
    });
    return Fragment.fromArray(out);
  };
  return new Slice(fix(slice.content), slice.openStart, slice.openEnd);
}

/** What other programs get as plain text: a line per paragraph, tabs and line breaks where they are. */
export function sliceText(slice: Slice): string {
  const inline = (n: PMNode): string => {
    let s = "";
    n.forEach((c) => {
      const t = c.type.name;
      s += c.isText ? c.text : t === "tab" ? "\t" : t === "hard_break" ? "\n" : t === "textbox" ? blocks(c.content) : c.type.spec.leafText ? c.type.spec.leafText(c) : t === "opaque_inline" ? c.attrs.text || "" : "";
    });
    return s;
  };
  const blocks = (f: Fragment): string => {
    const out: string[] = [];
    f.forEach((n) => {
      if (n.type === schema.nodes.table) out.push(blocks(n.content));
      else if (n.type === schema.nodes.table_row) { const cells: string[] = []; n.forEach((c) => { cells.push(blocks(c.content)); }); out.push(cells.join("\t")); }
      else if (n.type === schema.nodes.table_cell) out.push(blocks(n.content));
      else if (n.isTextblock) out.push(inline(n));
    });
    return out.join("\n");
  };
  return slice.content.firstChild?.isInline ? inline(schema.nodes.paragraph.create(null, slice.content)) : blocks(slice.content);
}

/** HTML that is nothing but one picture, which browsers put next to the picture itself. */
export function isImageHtml(html: string): boolean {
  if (/data-om-copy|data-pm-slice/.test(html)) return false;
  const body = new DOMParser().parseFromString(html, "text/html").body;
  return body.querySelectorAll("img").length === 1 && !body.querySelector("table") && !body.textContent!.trim();
}

/** Paste blocks into an empty paragraph: they take its place, or the first would lose its heading or list. */
function pasteBlocks(view: EditorView, slice: Slice, own: boolean): boolean {
  const { $from, empty } = view.state.selection, para = $from.parent, first = slice.content.firstChild;
  if (!empty || para.type !== schema.nodes.paragraph || para.content.size || para.attrs.sectPr || !first || first.type !== schema.nodes.paragraph) return false;
  if (!first.attrs.props.pStyle && !first.attrs.props.numId || own && slice.content.childCount < 2) return false;
  const at = $from.before(), tr = view.state.tr.replaceWith(at, $from.after(), slice.content);
  tr.setSelection(TextSelection.near(tr.doc.resolve(at + slice.content.size), -1));
  view.dispatch(tr.scrollIntoView().setMeta("paste", true).setMeta("uiEvent", "paste"));
  return true;
}

function pastePlugin() {
  let own = false;
  return new Plugin({
    props: {
      transformCopied(slice) {
        copied = { id: Math.random().toString(36).slice(2) + Date.now().toString(36), slice, from: ctx };
        return slice;
      },
      clipboardSerializer: new ClipboardSerializer(DOMSerializer.nodesFromSchema(schema), DOMSerializer.marksFromSchema(schema)),
      clipboardParser: new ClipboardParser(schema, htmlParser.rules),
      clipboardTextSerializer: sliceText,
      transformPasted(slice, view) {
        own = !!ownPaste;
        if (ownPaste) { const s = ownPaste; ownPaste = null; return reuse(s, view.state.tr.deleteSelection().doc); }
        // ProseMirror looks for a node that lets several paragraphs stand inside a paragraph, and
        // finds the text box. Nobody asked for one, and without its drawing it is not even saved.
        const only = slice.content.childCount === 1 ? slice.content.firstChild! : null;
        if (!only || only.type !== schema.nodes.textbox || only.attrs.raw !== null) return slice;
        const open = (n: PMNode) => (n.type === schema.nodes.paragraph ? 1 : 0);
        return new Slice(only.content, open(only.firstChild!), open(only.lastChild!));
      },
      handlePaste(view, event, slice) {
        const cd = event.clipboardData;
        if (!cd) return pasteBlocks(view, slice, own);   // view.pasteHTML(), from the menu
        const plain = pastePlainNext;
        pastePlainNext = false;
        // Internal copies carry a ProseMirror slice; let PM handle them unless plain paste was requested.
        const html = cd.getData("text/html");
        if (!plain && html && /data-pm-slice/.test(html)) return pasteBlocks(view, slice, own);
        const text = cd.getData("text/plain");
        if (!plain && text && (!html || isPlainHtml(html)) && pasteMarkdown(view, text)) return true;
        if (plain || !html) {
          if (!text) return false;
          insertPlainText(view, text);
          return true;
        }
        return pasteBlocks(view, slice, own);
      },
      transformPastedHTML(html) {
        const id = /data-om-copy="([^"]+)"/.exec(html)?.[1];
        ownPaste = copied && id === copied.id && copied.from === ctx ? copied.slice : null;
        return ownPaste ? "<p>.</p>" : normalizeHtml(html);
      },
    },
  });
}

export function insertPlainText(view: EditorView, text: string) {
  const lines = text.replace(/\r\n?/g, "\n").split("\n");
  const marks = view.state.storedMarks || view.state.selection.$from.marks();
  const paraAttrs = view.state.selection.$from.parent.type === schema.nodes.paragraph ? view.state.selection.$from.parent.attrs : {};
  const nodes: PMNode[] = lines.map((line) => {
    const inline: PMNode[] = [];
    line.split("\t").forEach((seg, i) => {
      if (i > 0) inline.push(schema.nodes.tab.create(null, undefined, marks));
      if (seg) inline.push(schema.text(seg, marks));
    });
    return schema.nodes.paragraph.create({ ...paraAttrs, src: null, sectPr: null }, inline);
  });
  const slice = new Slice(Fragment.from(nodes), 1, 1);
  view.dispatch(view.state.tr.replaceSelection(slice).scrollIntoView());
}

// ---------------------------------------------------------------------------
// Smart quotes and dashes while typing (Word-style AutoCorrect, toggleable).

let smartTyping = true;
export function setSmartTyping(on: boolean) { smartTyping = on; }

/** Text in a code font stays as it is typed; the font can come from the paragraph's style. */
function inCode(state: EditorState): boolean {
  const { $from } = state.selection, rpr = (state.storedMarks || $from.marks()).find((m) => m.type === schema.marks.rpr);
  const font = rpr?.attrs.props?.font || ($from.parent.type === schema.nodes.paragraph ? paragraphStyle($from.parent).rPr.font : "");
  return /consolas|courier|mono/i.test(font || "");
}

function smartTypingPlugin() {
  return new Plugin({
    props: {
      handleTextInput(view, from, to, text) {
        if (!smartTyping || text.length !== 1) return false;
        const { state } = view;
        if (inCode(state)) return false;
        const before = state.doc.textBetween(Math.max(0, from - 2), from, "\n", "￼");
        const prev = before.slice(-1);
        const opening = !prev || /[\s(\[{‘“ \-–—]/.test(prev);
        let repl: string | null = null;
        if (text === '"') repl = opening ? "“" : "”";
        else if (text === "'") repl = opening ? "‘" : "’";
        else if (text === "-" && /\p{L}-$/u.test(before)) { view.dispatch(state.tr.insertText("—", from - 1, to)); return true; }
        if (repl === null) return false;
        view.dispatch(state.tr.insertText(repl, from, to));
        return true;
      },
      // " - " between words becomes an en dash once the next word starts (Word behaviour).
      handleKeyDown(view, event) {
        if (!smartTyping || event.key !== " " || event.ctrlKey || event.altKey || event.metaKey) return false;
        const { state } = view;
        if (!state.selection.empty || inCode(state)) return false;
        const pos = state.selection.from;
        const before = state.doc.textBetween(Math.max(0, pos - 3), pos, "\n", "￼");
        if (/\S -$/.test(before) === false) return false;
        // Look back further: only when a word precedes " -".
        const ctx2 = state.doc.textBetween(Math.max(0, pos - 12), pos, "\n", "￼");
        if (!/\p{L}\s-$/u.test(ctx2)) return false;
        view.dispatch(state.tr.insertText("– ", pos - 1, pos));
        return true;
      },
    },
  });
}

export interface EditorHandle {
  view: EditorView;
  shortcuts: Shortcut[];
  setDocument(doc: PMNode): void;
}

export function createEditor(doc: PMNode, opts: EditorOptions): EditorHandle {
  const list = shortcuts(opts.actions);
  const plugins = () => [
    markdownTyping(),   // before the keymap: Enter after "---" makes a rule
    picturePlugin(opts.crops || (() => true)),
    ...buildKeymap(list),
    history({ depth: 500, newGroupDelay: 400 }),
    columnResizing({ cellMinWidth: 16, defaultCellMinWidth: 40, View: OMTableView as any }),
    tableEditing({ allowTableNodeSelection: true }),
    numberingPlugin(),
    findPlugin(),
    paginationPlugin({ pagesEl: opts.pagesEl, onPages: opts.onPages }),
    dropCursor({ width: 2, color: "#2f6fed" }),
    gapCursor(),
    linkClickPlugin(opts.openLink),
    pastePlugin(),
    smartTypingPlugin(),
    emptyParagraphFormat(),
  ];
  const state = EditorState.create({ doc, plugins: plugins() });
  const view = new EditorView(opts.mount, {
    state,
    attributes: { spellcheck: "true", class: "om-editor" },
    nodeViews: {
      image: (node, view, getPos) => new ImageView(node, view, getPos as () => number | undefined),
      math: (node, view, getPos) => new MathView(node, view, getPos as () => number | undefined),
      textbox: (node, view, getPos) => new TextboxView(node, view, getPos as () => number | undefined),
    },
    dispatchTransaction(tr) {
      const newState = view.state.apply(tr);
      view.updateState(newState);
      opts.onUpdate(view);
    },
    handleDOMEvents: {
      contextmenu(v, e) { return opts.onContextMenu(v, e as MouseEvent); },
      // Middle click: on Linux the webview pastes the primary selection natively; on Windows
      // Chromium autoscrolls. Both are native; we only make sure focus lands in the editor.
      mousedown(v, e) { if ((e as MouseEvent).button === 1) v.focus(); return grab(v, e as MouseEvent); },
    },
    scrollMargin: 40,
    scrollThreshold: 40,
  });
  return {
    view,
    shortcuts: list,
    setDocument(newDoc: PMNode) {
      const st = EditorState.create({ doc: newDoc, plugins: plugins() });
      view.updateState(st);
      opts.onUpdate(view);
    },
  };
}

/** Force a full re-render (used when the theme changes: node styles are computed in toDOM). */
export function redrawView(view: EditorView) {
  view.setProps({ nodeViews: {
    image: (node, v, getPos) => new ImageView(node, v, getPos as () => number | undefined),
    math: (node, v, getPos) => new MathView(node, v, getPos as () => number | undefined),
    textbox: (node, v, getPos) => new TextboxView(node, v, getPos as () => number | undefined),
  } });
}

/** Parse arbitrary HTML into a document fragment using the schema's parse rules. */
export function parseHtml(html: string): PMNode {
  const dom = new DOMParser().parseFromString(normalizeHtml(html), "text/html");
  return htmlParser.parse(dom.body, { preserveWhitespace: "full" });
}

export function selectPos(view: EditorView, pos: number) {
  const $pos = view.state.doc.resolve(Math.max(0, Math.min(pos, view.state.doc.content.size)));
  const sel = TextSelection.near($pos);
  view.dispatch(view.state.tr.setSelection(sel).scrollIntoView());
  view.focus();
}
