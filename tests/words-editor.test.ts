// Editing commands, keys and the clipboard, on a real editor view.
import { beforeEach, describe, expect, it } from "vitest";
import { Node as PMNode } from "prosemirror-model";
import { NodeSelection, TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import { loadDocx, LoadedDoc } from "../src/docx/parse";
import { writeDocx } from "../src/docx/write";
import { blankDocxBytes } from "../src/docx/template";
import { ctx } from "../src/docx/styles";
import { schema, paragraphStyle } from "../src/schema";
import { createEditor } from "../src/editor/editor";
import * as C from "../src/editor/commands";
import { insertTable } from "../src/editor/tables";

let loaded: LoadedDoc;
beforeEach(() => {
  (Range.prototype as any).getClientRects = () => []; (Range.prototype as any).getBoundingClientRect = () => new DOMRect();
  (globalThis as any).ClipboardEvent ??= class extends Event { clipboardData: any; constructor(t: string, o: any) { super(t, o); this.clipboardData = o?.clipboardData ?? null; } };
  document.body.innerHTML = '<div id="m"></div><div id="p"></div>';
  loaded = loadDocx(blankDocxBytes());
});

const N = schema.nodes;
const t = (s: string, props?: object) => schema.text(s, props ? [schema.marks.rpr.create({ xml: null, props })] : []);
const P = (props: object, ...c: (PMNode | string)[]) => N.paragraph.create({ props }, c.map((x) => (typeof x === "string" ? t(x) : x)));
const p = (...c: (PMNode | string)[]) => P({}, ...c);
const doc = (...b: PMNode[]) => N.doc.create(null, b);
const cell = (...b: PMNode[]) => N.table_cell.create(null, b), row = (...c: PMNode[]) => N.table_row.create(null, c), table = (...r: PMNode[]) => N.table.create(null, r);
const actions: any = new Proxy({}, { get: (_t, k) => () => { called.push(String(k)); return false; } });
let called: string[] = [];
function open(d: PMNode) {
  called = [];
  document.getElementById("m")!.innerHTML = "";
  return createEditor(d, { mount: document.getElementById("m")!, pagesEl: document.getElementById("p")!, actions, onUpdate() {}, onPages() {}, onContextMenu: () => false, openLink() {} }).view;
}
type View = ReturnType<typeof open>;
const at = (v: View, from: number, to = from) => v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, from, to)));
/** Position in front of some text. */
const pos = (v: View, text: string) => { let r = -1; v.state.doc.descendants((n, q) => { if (r < 0 && n.isText && n.text!.includes(text)) r = q + n.text!.indexOf(text); }); return r; };
const key = (v: View, k: string, mods: object = {}) => !!v.someProp("handleKeyDown", (f) => f(v, new KeyboardEvent("keydown", { key: k, ...mods })));
const type = (v: View, s: string) => { for (const c of s) { const { from, to } = v.state.selection; if (!v.someProp("handleKeyDown", (f) => f(v, new KeyboardEvent("keydown", { key: c }))) && !v.someProp("handleTextInput", (f) => f(v, from, to, c, () => v.state.tr))) v.dispatch(v.state.tr.insertText(c)); } };
const show = (n: PMNode): string => (n.isText ? n.text! : n.isTextblock || n.childCount ? `${n.type.name === "paragraph" ? "" : n.type.name}(${n.children.map(show).join("")})` : n.type.name === "paragraph" ? "()" : `<${n.type.name}>`);
const copy = (v: View) => { const { dom, text } = v.serializeForClipboard(v.state.selection.content()); return { html: dom.innerHTML, text }; };
const saved = (v: View) => loadDocx(writeDocx(loaded, v.state.doc)).doc;

describe("Tab", () => {
  it("indents the selected paragraphs instead of replacing them", () => {
    const list = ctx.createList("bullet"), L = (s: string) => P({ numId: list, ilvl: 0 }, s);
    let v = open(doc(L("one"), L("two"), L("three")));
    at(v, 2, pos(v, "three") + 2);
    expect(key(v, "Tab")).toBe(true);
    expect(show(v.state.doc)).toBe("doc((one)(two)(three))");
    expect(v.state.doc.children.map((n) => n.attrs.props.ilvl)).toEqual([1, 1, 1]);
    v = open(doc(p("one"), p("two")));
    at(v, 2, 7); key(v, "Tab");
    expect(show(v.state.doc)).toBe("doc((one)(two))");
    expect(v.state.doc.child(1).attrs.props.indLeft).toBe(720);
  });
  it("in the last cell adds a row; it never leaves the document", () => {
    const v = open(doc(table(row(cell(p("a")), cell(p("b")))), p("after")));
    at(v, pos(v, "b") + 1);
    expect(key(v, "Tab")).toBe(true);
    expect(v.state.doc.child(0).childCount).toBe(2);
    type(v, "x");
    expect(show(v.state.doc.child(0))).toBe("table(table_row(table_cell((a))table_cell((b)))table_row(table_cell((x))table_cell(())))");
    at(v, pos(v, "a"));
    expect(key(v, "Tab", { shiftKey: true })).toBe(true);
    const list = ctx.createList("bullet"), w = open(doc(P({ numId: list, ilvl: 0 }, "x"), P({ numId: list, ilvl: 8 }, "y")));
    at(w, 1); expect(key(w, "Tab", { shiftKey: true })).toBe(true);
    at(w, pos(w, "y")); expect(key(w, "Tab")).toBe(true);
    expect(show(w.state.doc)).toBe("doc((x)(y))");
  });
});

describe("lists", () => {
  const styled = () => { ctx.styles.set("ListBullet", { ...ctx.styles.get(ctx.defaultPara!)!, id: "ListBullet", name: "List Bullet", basedOn: null, pPr: { numId: ctx.createList("bullet") }, rPr: {}, numId: null } as any); return P({ pStyle: "ListBullet" }, "item"); };
  it("numbering that comes from the style can be switched off", () => {
    for (const off of [(v: View) => C.toggleList("bullet")(v.state, v.dispatch), (v: View) => { at(v, 1); key(v, "Backspace"); }]) {
      const v = open(doc(styled()));
      expect(paragraphStyle(v.state.doc.child(0)).pPr.numId).toBeTruthy();
      off(v);
      expect(paragraphStyle(v.state.doc.child(0)).pPr.numId || 0).toBe(0);
      expect(v.state.doc.textContent).toBe("item");
      expect(saved(v).child(0).attrs.props.numId).toBe(0);
    }
  });
  it("Enter on an empty item ends the list", () => {
    const v = open(doc(p("a"), P({ numId: ctx.createList("bullet"), ilvl: 0 })));
    at(v, 4); key(v, "Enter");
    expect(paragraphStyle(v.state.doc.child(1)).pPr.numId).toBeFalsy();
    expect(v.state.doc.childCount).toBe(2);
  });
});

describe("section breaks", () => {
  const SECT = "<w:sectPr/>", last = (s: string) => N.paragraph.create({ props: {}, sectPr: SECT }, t(s));
  const where = (v: View) => v.state.doc.children.map((n) => (n.attrs.sectPr ? n.textContent + "|" : n.textContent));
  it("stay at the end of their section", () => {
    let v = open(doc(last("abcd"), p("next")));
    at(v, 3); key(v, "Enter");
    expect(where(v)).toEqual(["ab", "cd|", "next"]);
    v = open(doc(p("ab"), last("cd"), p("next")));
    at(v, 5); key(v, "Backspace");
    expect(where(v)).toEqual(["abcd|", "next"]);
    v = open(doc(p("ab"), last("cd"), p("next")));
    at(v, 3); key(v, "Delete");
    expect(where(v)).toEqual(["abcd|", "next"]);
  });
  it("survive a table inserted in their empty paragraph", () => {
    const v = open(doc(p("a"), N.paragraph.create({ props: {}, sectPr: SECT }), p("b")));
    at(v, 4); insertTable(1, 1)(v.state, v.dispatch);
    expect(v.state.doc.child(2).attrs.sectPr).toBe(SECT);
  });
});

describe("text boxes and whole blocks", () => {
  it("paragraph formatting in a text box goes to the paragraph in it", () => {
    const v = open(doc(p("out", N.textbox.create({ raw: "<x/>" }, [p("in"), p("in2")]))));
    at(v, pos(v, "in") + 1); C.setAlign("center")(v.state, v.dispatch);
    expect(v.state.doc.child(0).attrs.props.jc).toBeUndefined();
    const box = v.state.doc.child(0).lastChild!;
    expect(box.children.map((n) => n.attrs.props.jc)).toEqual(["center", undefined]);
    at(v, pos(v, "in"), pos(v, "in2") + 1); C.setAlign("right")(v.state, v.dispatch);
    expect(v.state.doc.child(0).lastChild!.children.map((n) => n.attrs.props.jc)).toEqual(["right", "right"]);
    expect(v.state.doc.child(0).attrs.props.jc).toBeUndefined();
  });
  it("a table can be inserted while a whole block is selected", () => {
    const v = open(doc(p("a"), N.opaque_block.create({ xml: "<x/>" }), p("b")));
    v.dispatch(v.state.tr.setSelection(NodeSelection.create(v.state.doc, 3)));
    expect(insertTable(1, 1)(v.state, v.dispatch)).toBe(true);
    expect(v.state.doc.children.map((n) => n.type.name)).toEqual(["paragraph", "opaque_block", "table", "paragraph", "paragraph"]);
  });
  it("counts words, not runs", () => {
    expect(C.countWords(doc(p(t("Hel"), t("lo", { b: true }), " big", N.tab.create(), "world"), table(row(cell(p("x"))))))).toEqual({ words: 4, chars: 15 });
  });
});

describe("Ctrl+Shift+G", () => {
  it("goes to a page, as the menu says", () => { const v = open(doc(p("a"))); key(v, "G", { ctrlKey: true, shiftKey: true, keyCode: 71 }); expect(called).toContain("goToPage"); });
});

describe("typing", () => {
  it("quotes and dashes are left alone in code", () => {
    const code = { rpr: { font: "Consolas" } };
    for (const d of [doc(P({ pStyle: "Code" })), doc(p(t("x", code.rpr)))]) {
      if (d.child(0).attrs.props.pStyle && !ctx.style("Code")) ctx.styles.set("Code", { ...ctx.styles.get(ctx.defaultPara!)!, id: "Code", name: "Code", pPr: {}, rPr: { font: "Consolas" } } as any);
      const v = open(d); at(v, v.state.doc.content.size - 1);
      type(v, "a - b \"q\" i--");
      expect(v.state.doc.textContent.replace(/^x/, "")).toBe("a - b \"q\" i--");
    }
    const v = open(doc(p())); at(v, 1); type(v, "\"a\" b - c");
    expect(v.state.doc.textContent).toBe("\u201ca\u201d b \u2013 c");
  });
});

describe("pasting from elsewhere", () => {
  const paste = (d: PMNode, html: string, where: number) => { const v = open(d); at(v, where); v.pasteHTML(html); return v; };
  it("several paragraphs become paragraphs and are in the saved file", () => {
    expect(show(paste(doc(p()), "<p>one</p><p>two</p>", 1).state.doc)).toBe("doc((one)(two))");
    expect(show(paste(doc(p("abcd")), "<p>one</p><p>two</p>", 3).state.doc)).toBe("doc((abone)(twocd))");
    expect(show(paste(doc(p()), "<ul><li>one</li><li>two</li></ul>", 1).state.doc)).toBe("doc((one)(two))");
    const v = paste(doc(p("abcd")), "<p>x</p><table><tr><td>a</td><td>b</td></tr></table><p>y</p>", 3);
    expect(show(v.state.doc)).toBe("doc((abx)table(table_row(table_cell((a))table_cell((b))))(ycd))");
    expect(saved(v).textContent).toBe("abxabycd");
  });
  it("a heading or list pasted into an empty paragraph stays one", () => {
    const v = paste(doc(p()), "<h1>Title</h1><p>text</p>", 1);
    expect(v.state.doc.child(0).attrs.props.pStyle).toBe("Heading1");
    expect(show(v.state.doc)).toBe("doc((Title)(text))");
    expect(v.state.selection.from).toBe(v.state.doc.content.size - 1);
    expect(paste(doc(p()), "<ul><li>one</li></ul>", 1).state.doc.child(0).attrs.props.numId).toBeTruthy();
  });
  it("code keeps its indentation", () => {
    const v = paste(doc(p()), "<pre><code>if x:\n    y()\n</code></pre>", 1);
    expect(show(v.state.doc)).toBe("doc((if x:<hard_break>    y()))");
  });
});

describe("copying in the document", () => {
  it("brings back everything: shapes, tabs, lists, code, tables", () => {
    const list = ctx.createList("decimal");
    const box = N.textbox.create({ raw: "<box/>" }, [p("in the box")]), field = N.opaque_inline.create({ xml: "<w:fld/>", kind: "field", text: "3" });
    const d = doc(P({ pStyle: "Heading1" }, "Head"), P({ numId: list, ilvl: 1, jc: "center" }, t("a", { b: true, size: 40 }), N.tab.create(), "b", N.hard_break.create({ kind: "page" }), field, box), table(row(cell(p("c")), cell(p("d")))), p("last"), p());
    const v = open(d);
    at(v, 1, pos(v, "last") + 4);
    const { html, text } = copy(v);
    expect(text).toBe("Head\na\tb\n3in the box\nc\td\nlast");
    at(v, v.state.doc.content.size - 1); v.pasteHTML(html);
    const n = d.childCount - 1;
    expect(v.state.doc.childCount).toBe(2 * n);
    for (let i = 0; i < n; i++) expect(v.state.doc.child(n + i).toJSON()).toEqual(d.child(i).toJSON());
  });
  it("does not double what may exist only once, but a cut keeps it", () => {
    const mark = (x: string) => N.opaque_inline.create({ xml: x, kind: "marker" });
    const first = N.paragraph.create({ props: {}, src: 0, sectPr: "<w:sectPr/>", sdt: { id: 7, pr: "", endPr: "", parent: null } }, [mark("<b1/>"), t("one"), mark("<b2/>")]);
    const v = open(doc(first, p("x"), p()));
    at(v, 1, v.state.doc.child(0).nodeSize + 2);
    let { html } = copy(v);
    at(v, v.state.doc.content.size - 1); v.pasteHTML(html);
    const again = v.state.doc.child(2);
    expect(again.textContent).toBe("one"); expect(again.childCount).toBe(1);
    expect([again.attrs.src, again.attrs.sectPr, again.attrs.sdt]).toEqual([null, null, null]);

    const w = open(doc(first, p("x"), p()));
    at(w, 1, w.state.doc.child(0).nodeSize + 2);
    ({ html } = copy(w)); w.dispatch(w.state.tr.deleteSelection());
    at(w, w.state.doc.content.size - 1); w.pasteHTML(html);
    const markers: string[] = []; w.state.doc.descendants((n) => { if (n.type === N.opaque_inline) markers.push(n.attrs.xml); });
    expect(markers).toEqual(["<b1/>", "<b2/>"]);
  });
  it("cells go into cells", () => {
    const v = open(doc(table(row(cell(p("a")), cell(p("b"))), row(cell(p()), cell(p()))), p()));
    const c = (i: number) => { let r = -1, k = 0; v.state.doc.descendants((n, q) => { if (n.type === N.table_cell && k++ === i) r = q; }); return r; };
    v.dispatch(v.state.tr.setSelection(CellSelection.create(v.state.doc, c(0), c(1))));
    const { html, text } = copy(v);
    expect(text).toBe("a\tb");
    at(v, c(2) + 2); v.pasteHTML(html);
    expect(show(v.state.doc.child(0))).toBe("table(table_row(table_cell((a))table_cell((b)))table_row(table_cell((a))table_cell((b))))");
  });
  it("into another document the text, headings and lists still arrive", () => {
    const list = ctx.createList("decimal"), v = open(doc(P({ pStyle: "Heading2" }, "Head"), P({ numId: list, ilvl: 0 }, "a", N.tab.create(), "b"), p("end")));
    at(v, 1, v.state.doc.content.size - 1);
    const { html } = copy(v);
    loaded = loadDocx(blankDocxBytes());
    const w = open(doc(p())); at(w, 1); w.pasteHTML(html);
    expect(show(w.state.doc)).toBe("doc((Head)(a<tab>b)(end))");
    expect(w.state.doc.child(0).attrs.props.pStyle).toBe("Heading2");
    expect(ctx.numLevel(w.state.doc.child(1).attrs.props.numId, 0)!.numFmt).toBe("decimal");
  });
});
