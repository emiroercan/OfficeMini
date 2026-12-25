// Markdown typed and pasted on the page of a Markdown file.
import { beforeEach, describe, expect, it } from "vitest";
import { Node as PMNode } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { undo } from "prosemirror-history";
import { loadDocx } from "../src/docx/parse";
import { blankDocxBytes } from "../src/docx/template";
import { schema } from "../src/schema";
import { createEditor } from "../src/editor/editor";
import { isPlainHtml, looksLikeMarkdown, pasteMarkdown, setMarkdown } from "../src/editor/mdtyping";
import { docToMarkdown, markdownToDoc, parseMarkdown } from "../src/md/markdown";

let view: EditorView, isMd = true;
const actions = new Proxy({}, { get: () => () => {} }) as any;
const md = () => docToMarkdown(view.state.doc, () => null).markdown;
const open = (src = "") => {
  document.body.innerHTML = '<div id="workspace"><div id="p"></div><div id="m"></div></div>';
  view = createEditor(markdownToDoc(src), { mount: document.getElementById("m")!, pagesEl: document.getElementById("p")!, actions, onUpdate() {}, onPages() {}, onContextMenu: () => false, openLink() {} }).view;
  view.dispatch(view.state.tr.setSelection(TextSelection.atEnd(view.state.doc)));
};
const type = (text: string) => { for (const c of text) { const { from, to } = view.state.selection; if (!view.someProp("handleTextInput", (f) => f(view, from, to, c, () => view.state.tr))) view.dispatch(view.state.tr.insertText(c, from, to)); } };
const enter = () => { view.someProp("handleKeyDown", (f) => f(view, new KeyboardEvent("keydown", { key: "Enter" }))); };
const blocks = () => view.state.doc.content.content.map((n: PMNode) => (n.type.name === "paragraph" ? n.attrs.props.pStyle || "p" : n.type.name) + ":" + n.textContent);
beforeEach(() => { loadDocx(blankDocxBytes()); isMd = true; setMarkdown((t) => (isMd ? parseMarkdown(t).doc : null), () => {}); document.elementFromPoint = () => null; (Range.prototype as any).getClientRects = () => []; (Range.prototype as any).getBoundingClientRect = () => new DOMRect(); });

describe("typing", () => {
  it("headings, lists, rules and code", () => {
    open(); type("## Title"); enter(); type("text"); enter(); type("- item");
    expect(md()).toBe("## Title\n\ntext\n\n- item\n");
    open(); type("---"); enter(); type("after"); expect(md()).toBe("---\n\nafter\n");
    open(); type("```js"); enter(); type("a # b"); expect(md()).toBe("```js\na # b\n```\n");
    open(); type("1. one"); expect(md()).toBe("1. one\n");
  });
  it("formulas, but not prices", () => {
    open(); type("so $x^2$ and $a$ cost $5-$10"); expect(md()).toBe("so $x^2$ and $a$ cost $5-$10\n");
    let n = 0; view.state.doc.descendants((k) => { if (k.type === schema.nodes.math) n++; }); expect(n).toBe(2);
    open(); type("$$E = mc^2$$"); expect(view.state.doc.firstChild!.firstChild!.attrs).toMatchObject({ tex: "E = mc^2", display: true });
    expect(view.state.doc.firstChild!.attrs.props.jc).toBe("center");
  });
  it("one undo brings back what was typed", () => {
    open(); type("# "); expect(blocks()).toEqual(["Heading1:"]);
    undo(view.state, view.dispatch); expect(blocks()).toEqual(["p:# "]);
  });
  it("leaves Word documents and code alone", () => {
    isMd = false; open(); type("# x $a$"); expect(view.state.doc.textContent).toBe("# x $a$");
    isMd = true; open("```\ncode\n```\n"); type(" $a$"); expect(md()).toBe("```\ncode $a$\n```\n");
  });
});

describe("pasting", () => {
  it("text with the signs of Markdown", () => {
    open("before\n"); enter(); const src = "# A\n\nWith $x_1$ and **bold**.\n\n---\n\n- a\n- b\n\n$$\ny = 2\n$$\n";
    expect(pasteMarkdown(view, src)).toBe(true);
    expect(md()).toBe("before\n\n" + src);
  });
  it("into the middle of a sentence", () => {
    open("one two\n"); view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 5)));
    expect(pasteMarkdown(view, "**b** and $x^2$")).toBe(true); expect(md()).toBe("one **b** and $x^2$two\n");
  });
  it("ordinary text is not touched", () => {
    open(); for (const t of ["just text", "it costs $5 and $10", "a - b * c", "2 * 3 * 4", "file_name_here", "#hashtag"]) { expect(looksLikeMarkdown(t)).toBe(false); expect(pasteMarkdown(view, t)).toBe(false); }
    expect(isPlainHtml('<div style="color:red"><span># A</span><br></div>')).toBe(true);
    expect(isPlainHtml("<h1>A</h1>")).toBe(false);
  });
});

describe("formulas and page marks in files", () => {
  const kinds = (s: string) => { const out: string[] = []; markdownToDoc(s).descendants((n) => { if (n.type === schema.nodes.math) out.push((n.attrs.display ? "D " : "I ") + n.attrs.tex); if (n.type === schema.nodes.hard_break && n.attrs.kind === "page") out.push("PAGE"); }); return out; };
  it("brackets with TeX between them", () => {
    expect(kinds("a\n\n\\[\n\\frac{a}{b} = 1\n\\]\n\nwith \\(x^2\\) in it\n")).toEqual(["D \\frac{a}{b} = 1", "I x^2"]);
    expect(kinds("see \\[1\\] and \\(this\\)\n\n\\[2\\] A source\n\n\\[3\\]\n")).toEqual([]);
  });
  it("marks for a new page", () => {
    for (const m of ["<!-- pagebreak -->", "<!-- Page Break -->", "\\newpage", "\\pagebreak", '<div class="page-break"></div>', '<div style="page-break-after: always;"></div>']) {
      const src = `a\n\n${m}\n\nb\n`, { doc, source } = parseMarkdown(src);
      expect([m, kinds(src)]).toEqual([m, ["PAGE"]]);
      expect(docToMarkdown(doc, () => null, source).markdown).toBe(src);
    }
    expect(kinds("a <!-- pagebreak --> b\n\n<!-- note -->\n\nx \\newpages\n")).toEqual([]);
  });
  it("a formula of several lines stays in its table cell, list and quote", () => {
    const tex = "\\begin{aligned}\ny &= a \\\\\n&\\quad + b\n\\end{aligned}";
    const withTex = (src: string) => { const d = markdownToDoc(src); const map = (n: PMNode): PMNode => n.type === schema.nodes.math ? n.type.create({ ...n.attrs, tex }, null, n.marks) : n.isLeaf ? n : n.copy(n.content.constructor === Object ? n.content : (n.content as any).constructor.fromArray(n.content.content.map(map))); return docToMarkdown(map(d), () => null).markdown; };
    for (const src of ["| a |\n|---|\n| $x^2$ |\n", "- item $x^2$ more\n", "> $$x^2$$\n", "- a\n\n  $$\n  x^2\n  $$\n"]) {
      const out = withTex(src), back: string[] = kinds(out);
      expect([src, back.length, back[0].slice(2).replace(/\s+/g, "")]).toEqual([src, 1, tex.replace(/\s+/g, "")]);
    }
  });
});
