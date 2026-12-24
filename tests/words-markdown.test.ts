// Markdown files: what was not edited is saved as it was, what was edited keeps its meaning.
import { beforeEach, describe, expect, it } from "vitest";
import { Marked } from "marked";
import { Node as PMNode } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";
import { loadDocx } from "../src/docx/parse";
import { blankDocxBytes } from "../src/docx/template";
import { ctx } from "../src/docx/styles";
import { schema } from "../src/schema";
import { docToMarkdown, markdownToDoc, normalizeHtml, parseMarkdown } from "../src/md/markdown";

beforeEach(() => { loadDocx(blankDocxBytes()); });

const none = () => null;
const html = (s: string) => (new Marked({ gfm: true }).parse(s) as string).replace(/\s+/g, " ").replace(/> </g, "><").trim();
/** Everything written anew, as if every block had been edited. */
const rewritten = (s: string) => docToMarkdown(markdownToDoc(s), none).markdown;
/** Open, change the document, save. */
function edit(src: string, change: (s: EditorState) => EditorState): string {
  const { doc, source } = parseMarkdown(src);
  return docToMarkdown(change(EditorState.create({ doc })).doc, none, source).markdown;
}
/** Position right behind some text. */
function after(doc: PMNode, text: string): number {
  let at = -1;
  doc.descendants((n, pos) => { if (at < 0 && n.isText && n.text!.includes(text)) at = pos + n.text!.indexOf(text) + text.length; });
  if (at < 0) throw new Error("not in the document: " + text);
  return at;
}
const type = (at: string, text: string) => (s: EditorState) => s.apply(s.tr.insertText(text, after(s.doc, at)));

const FILES = [
  "# Title\n\nText with *emphasis*, __strong__ and `code`.\n", "no newline at the end", "a\n\n\n\nb\n\n\n", "\n\nstarts with blank lines\n",
  "Setext\n======\n\nTwo\n---\n\ntext\n***\ntext\n", "* star\n* list\n\n+ plus\n+ list\n\n1) one\n2) two\n", "- a\n\n    - four spaces\n\n- b\n",
  "- [ ] todo\n- [x] done\n", "```js\nlet a = `x`;\n\n\tindented();\n```\n\n~~~\na ``` b\n~~~\n", "````md\n```js\nx\n```\n````\n", "    indented code\n      two\n\ntext\n",
  "---\ntitle: Test\ntags: [a, b]\n---\n\n# Hi\n", "---\n\n# rule first\n", "| a | b |\n|---|:-:|\n| x \\| y | `p\\|q` |\n", "a | b\n--|--\n1 | 2\n",
  "<!-- a comment -->\n\ntext <!-- inside --> more\n\n<!--\nblock\n\ncomment\n-->\n", "<details>\n<summary>More</summary>\n\nHidden *text*\n\n</details>\n",
  "[a][ref] and [b]\n\n[ref]: http://x.com \"T\"\n[b]: <a b.md>\n", "text[^1]\n\n[^1]: The note.\n", "<div align=\"center\">\n\n# Logo\n\n![x](img/a.png)\n\n</div>\n",
  "<p align=\"center\">\n  <img src=\"a.png\" width=\"50%\">\n</p>\n", "a  \nb\\\nc<br>d\n", "line one\nline two\n  line three\n", "\\*lit\\* 1\\. &copy; &amp;amp; AT&T\n",
  "$x_1$ costs $5\n\n$$\n\\frac{a}{b}\n$$\n\n```math\ny\n```\n", "&nbsp;\n\n\u00a0\u00a0nbsp\n", "> a\n> b\n>\n> > c\n\n> d\n", "text\n- list\n- right after\n\nend\n", "- a\n- \n- b\n- [ ] ", "<script>alert(1)</script>\n\ntext\n", "İstanbul ığüşöç\n",
];

describe("a file that was not edited", () => {
  it.each(FILES)("is saved exactly as it was: %j", (src) => {
    const { doc, source } = parseMarkdown(src);
    expect(docToMarkdown(doc, none, source).markdown).toBe(src);
  });
  it("stays empty when it was empty", () => {
    const { doc, source } = parseMarkdown("");
    expect(docToMarkdown(doc, none, source).markdown).toBe("");
  });
  it.each(FILES)("knows the line of every block: %j", (src) => {
    const { doc, source } = parseMarkdown(src);
    const { blockLines } = docToMarkdown(doc, none, source), lines = src.split("\n");
    expect(blockLines.length).toBe(doc.childCount);
    blockLines.forEach((l, i) => { const w = /[a-zA-Zİı]{3,}/.exec(doc.child(i).textContent)?.[0]; if (w && i && blockLines[i - 1] !== l) expect(lines.slice(l).join("\n")).toContain(w); });
  });
});

describe("editing one block", () => {
  it("leaves the rest of the file alone, character for character", () => {
    const all = FILES.map((f) => f.trim()).filter((f) => !f.startsWith("---") && !f.startsWith("[a][ref]")).join("\n\n") + "\n";
    expect(edit(all + "\nlast one\n", type("last one", "!"))).toBe(all + "\nlast one!\n");
    expect(edit("first one\n\n" + all, type("first one", "!"))).toBe("first one!\n\n" + all);
  });
  it("keeps comments, link definitions and tags around it", () => {
    const src = "<!-- keep -->\n\nold\n\n[ref]: http://x.com\n\n[a][ref] stays\n\n<details>\n<summary>More</summary>\n\nHidden\n\n</details>\n";
    expect(edit(src, type("old", "er"))).toBe(src.replace("old", "older"));
    expect(edit(src, type("Hidden", "!"))).toBe(src.replace("Hidden", "Hidden!"));
    expect(edit(src, type("More", " & more"))).toBe(src.replace("More", "More &amp; more"));
  });
  it("keeps front matter first, also when it is edited", () => {
    const src = "---\ntitle: Test\n---\n\n# Hi\n";
    expect(edit(src, type("Test", " two"))).toBe("---\ntitle: Test two\n---\n\n# Hi\n");
    expect(edit(src, type("Hi", "!"))).toBe("---\ntitle: Test\n---\n\n# Hi!\n");
  });
  it("recognises a block again after undo and after moving it", () => {
    const src = "* one\n* two\n\nmid *dle*\n\nend\n";
    expect(edit(src, (s) => { const n = s.apply(s.tr.insertText("X", 3)); return n.apply(n.tr.delete(3, 4)); })).toBe(src);
    const { doc, source } = parseMarkdown("a __b__\n\nc\n\n<!-- x -->\n\nd __e__\n");
    const moved = schema.nodes.doc.create(null, [doc.child(2), doc.child(0), doc.child(1)]);
    const out = docToMarkdown(moved, none, source).markdown;
    expect(out).toContain("a __b__\n\nc"); expect(out).toContain("d __e__"); expect(out).toContain("<!-- x -->");
  });
  it("a deleted range takes the comment inside it along", () => {
    expect(edit("a\n\nb\n\n<!-- x -->\n\nc\n\nd\n", (s) => s.apply(s.tr.delete(3, 9)))).toBe("a\n\nd\n");
    expect(edit("a\n\n<!-- x -->\n\nb\n\nd\n", (s) => s.apply(s.tr.delete(3, 6)))).toBe("a\n\n<!-- x -->\n\nd\n");
  });
  it("a new item joins its list", () => {
    const split = (at: string, text: string) => (s: EditorState) => { const p = after(s.doc, at); return s.apply(s.tr.split(p).insertText(text, p + 2)); };
    expect(edit("* one\n* two\n\nend\n", split("two", "three"))).toBe("* one\n* two\n* three\n\nend\n");
    expect(edit("3) one\n4) two\n\nend\n", split("one", "new"))).toBe("3) one\n4) new\n5) two\n\nend\n");
    expect(edit("- a\n  1. x\n  2. y\n- b\n", split("x", "z"))).toBe("- a\n  1. x\n  2. z\n  3. y\n- b\n");
    expect(edit("- [x] a\n- [ ] b\n", split("b", "[ ] c"))).toBe("- [x] a\n- [ ] b\n- [ ] c\n");
  });
  it("Enter in a code block keeps one block", () => {
    expect(edit("```js\nab\n```\n\nend\n", (s) => s.apply(s.tr.split(2)))).toBe("```js\na\nb\n```\n\nend\n");
  });
});

describe("a block written anew", () => {
  // Input, and the text expected when it differs from the input.
  const CASES: [string, string?][] = [
    ["- [ ] todo\n- [x] done"], ["- a\n  1. one\n  2. two\n- b"], ["1. one\n   - nested\n   - nested2\n2. two"], ["3. three\n4. four"], ["1) one\n2) two"],
    ["1. a\n\n   ```bash\n   npm i\n   ```\n\n2. b"], ["1. a\n\n```bash\nnpm i\n```\n\n2. b"], ["- a\n\n  second para\n\n- b"], ["* a\n\n  > q\n\n* b"], ["* a\n\n+ b"], ["- # heading item"], ["+ item\n\n  | a |\n  | --- |\n  | b |"],
    ["- a\n    - b\n        - c", "- a\n  - b\n    - c"], ["> a\n>\n> b"], ["> - item\n> - two"], ["> # H\n>\n> text"], ["> a\n>\n> > nested"], ["> ```\n> code\n> ```"],
    ["```js\nlet a = 1;\n\n    x\n```"], ["````\n```js\nx\n```\n````"], ["```\n```", "```\n\n```"], ["Use `a``b` and `` ` `` here"], ["**`bold code`**"],
    ["---"], ["# a #b"], ["# C \\#"], ["#hash"], ["![alt](img/foo.png)"], ["![alt](https://x.com/a.png \"t\")"], ["![a](<b (c.png>)", "![a](<b%20(c.png>)"], ["<img src=\"a.png\" alt=\"\" width=\"50\">"], ["[![b](b.svg)](http://x.com)"],
    ["[a](http://x.com \"title\")"], ["[foo **bar** baz](http://x.com)"], ["[w](https://en.wikipedia.org/wiki/A_(b))"], ["https://example.com/a_b?x=1&y=2"], ["www.example.com, too"],
    ["Hello! C# a+b {x} | y ~ z"], ["snake_case and 2*3*4"], ["x < y > z & w"], ["a &amp;amp; b"], ["\\<div>"], ["1\\. not a list"], ["\\- not a list"], ["\\# no heading"], ["$5 and $10"], ["$x_1$ and $$y$$"], ["text[^1]\n\n[^1]: http://note.com"], ["C:\\Users\\x"],
    ["**bold** *it* ***both***"], ["a**b**c"], ["**Not:** metin"], ["a  \nb"], ["a<br><br>b"], ["&nbsp;&nbsp;indented"], ["<u>u</u> <mark>m</mark> <sup>2</sup>"], ["text <!-- c --> more"],
    ["| a | b |\n| :--- | ---: |\n| x \\| y | `p\\|q` |\n| x<br>y |  |"], ["<div style=\"page-break-after: always\"></div>"], ["<div align=\"center\">\n\ntext\n\n</div>"], ["$$\n\\frac{a}{b}\n$$"],
  ];
  it.each(CASES)("%j", (src, want) => {
    expect(rewritten(src)).toBe((want ?? src) + "\n");
    expect(rewritten(rewritten(src))).toBe((want ?? src) + "\n");
  });
  it("means the same to any other Markdown reader", () => {
    for (const [src] of CASES) if (!/&nbsp;|```\n```|page-break|^<img|C \\#|<br><br>/.test(src)) expect(html(rewritten(src)), src).toBe(html(src).replace("b (c.png", "b%20(c.png"));
  });

  const para = (...c: PMNode[]) => schema.nodes.paragraph.create({ props: {} }, c);
  const t = (s: string, props?: object) => schema.text(s, props ? [schema.marks.rpr.create({ xml: null, props })] : []);
  const save = (...b: PMNode[]) => docToMarkdown(schema.nodes.doc.create(null, b), none).markdown;
  it("typed text never turns into markup", () => {
    for (const s of ["*not* _bold_ `x`", "[x](y)", "1. one", "- dash", "+ plus", "# hash", "> quote", "---", "===", "```", "~~x~~", "<b>x</b>", "&copy; &#65;", "$x$ and $$y$$", "| a | b |", "    four spaces", "a\\*b", "\\", "[a]: http://x.com", "![x](y)", "\tx", "e-posta: a_b@c.com", "*", "2) iki", "<!-- x -->"]) {
      for (const props of [{}, { numId: ctx.createList("bullet"), ilvl: 0 }, { pStyle: "Heading2" }, { pStyle: "Quote" }]) {
        const back = markdownToDoc(save(schema.nodes.paragraph.create({ props }, s.split("\t").flatMap((x, i) => [...(i ? [schema.nodes.tab.create()] : []), ...(x ? [t(x)] : [])]))));
        expect(back.childCount, s).toBe(1);
        expect(back.textBetween(0, back.content.size, "|", (n) => (n.type === schema.nodes.tab ? "\t" : "")).replace(/\u00a0/g, " "), s).toBe(s);
      }
    }
  });
  it("bold that ends in the middle of a word or after punctuation stays bold", () => {
    const md = save(para(t("Not:", { b: true }), t("metin "), t("(x)", { i: true }), t("y")));
    const back = markdownToDoc(md).firstChild!, bold: string[] = [];
    back.forEach((n) => { const p = n.marks[0]?.attrs.props; if (p) bold.push(n.text + (p.b ? "b" : "") + (p.i ? "i" : "")); });
    expect(bold).toEqual(["Not:b", "(x)i"]);
  });
  it("table cells keep breaks, lines and nested tables", () => {
    const cell = (...b: PMNode[]) => schema.nodes.table_cell.create(null, b), row = (...c: PMNode[]) => schema.nodes.table_row.create(null, c), table = (...r: PMNode[]) => schema.nodes.table.create(null, r);
    expect(save(table(row(cell(para(t("h")))), row(cell(para(t("a"), schema.nodes.hard_break.create(), t("b")), para(t("c")), table(row(cell(para(t("in"))), cell(para(t("ner"))))))))))
      .toBe("| h |\n| --- |\n| a<br>b<br>c<br>in ner |\n");
    // A cell over two rows leaves its place in the second one empty.
    const tall = schema.nodes.table_cell.create({ rowspan: 2 }, para(t("tall")));
    expect(save(table(row(tall, cell(para(t("1")))), row(cell(para(t("2"))))))).toBe("| tall | 1 |\n| --- | --- |\n|  | 2 |\n");
  });
  it("random text with random formatting comes back whole", () => {
    let seed = 42;
    const rnd = (n: number) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return (seed >> 8) % n; };
    const bits = ["a", "foo", "İzmir", " ", " ", "*", "**", "_", "`", "``", "~~", "[", "]", "(", ")", "!", "#", "+", "-", "1.", ">", "<", "<b>", "&amp;", "$", "$$", "5", "|", "\\", ":", "http://a.com/b_c", "[x]", "=", ".", ",", "}", "a@b.com", "<!--"];
    const looks = [undefined, undefined, undefined, { b: true }, { i: true }, { strike: true }, { font: "Consolas", shd: "F2F2F2" }, { u: "single" }, { highlight: "yellow" }, { color: "FF0000" }];
    for (let k = 0; k < 250; k++) {
      const runs: PMNode[] = [];
      for (let i = 0, n = 1 + rnd(4); i < n; i++) runs.push(t(Array.from({ length: 1 + rnd(5) }, () => bits[rnd(bits.length)]).join(""), looks[rnd(looks.length)]));
      const p = para(...runs), md = save(para(t("before")), p, para(t("after"))), back = markdownToDoc(md);
      if (!p.textContent.trim()) continue;
      expect(back.childCount, md).toBe(3);
      expect(back.child(1).textContent.replace(/\u00a0/g, " ").trim(), md).toBe(p.textContent.trim());
    }
  });
});

describe("lists and pictures that were changed", () => {
  const para = (text: string, props: object) => schema.nodes.paragraph.create({ props }, schema.text(text));
  const save = (...b: PMNode[]) => docToMarkdown(schema.nodes.doc.create(null, b), none).markdown;
  it("items have the numbers the page shows", () => {
    const a = ctx.createList("decimal"), abs = ctx.nums.get(a)!.abstractNumId;
    ctx.nums.set(900, { ...ctx.nums.get(a)!, overrides: new Map() });   // another list of the same kind goes on counting
    ctx.nums.set(901, { ...ctx.nums.get(a)!, abstractNumId: abs, overrides: new Map([[0, { start: 7, lvl: null }]]) as any });
    const md = save(para("a", { numId: a, ilvl: 0 }), para("x", {}), para("b", { numId: 900, ilvl: 0 }), para("y", {}), para("c", { numId: 901, ilvl: 0 }), para("z", {}), para("d", { numId: 900, ilvl: 0 }));
    expect(md.match(/^\d+/gm)).toEqual(["1", "2", "7", "8"]);
  });
  it("an item taken out of the list is a paragraph, not part of the item above", () => {
    const out = edit("- a\n- b\n- c\n", (s) => {
      const at = s.doc.child(0).nodeSize, n = s.doc.child(1), { numId, ilvl, indLeft, indHanging, ...rest } = n.attrs.props;
      return s.apply(s.tr.setNodeMarkup(at, undefined, { ...n.attrs, props: { ...rest, pStyle: null } }));
    });
    expect(html(out)).toMatch(/<ul><li>a<\/li><\/ul><p>b<\/p><ul><li>c<\/li><\/ul>/);
  });
  it("a picture's new size is written, with its height only when the proportions changed", () => {
    const pic = (w: number, h: number) => schema.nodes.paragraph.create({ props: {} }, schema.nodes.image.create({ src: "a.png", w, h, origW: 200, origH: 100 }));
    expect(save(pic(200, 100))).toBe("![](a.png)\n");
    expect(save(pic(100, 50))).toBe('<img src="a.png" alt="" width="100">\n');
    expect(save(pic(100, 90))).toBe('<img src="a.png" alt="" width="100" height="90">\n');
  });
});

describe("pasted HTML", () => {
  const read = (h: string) => { const d = document.createElement("div"); d.innerHTML = normalizeHtml(h); return d; };
  it("a list keeps its kind and level", () => {
    const nums = Array.from(read("<ul><li>a<ol><li>b</li></ol></li><li>c</li></ul>").querySelectorAll("p")).map((p) => p.getAttribute("data-num")!.split("/").map(Number));
    expect(nums.map((n) => n[1])).toEqual([0, 1, 0]);
    expect(nums.map((n) => ctx.numLevel(n[0], n[1])!.numFmt)).toEqual(["bullet", "decimal", "bullet"]);
  });
  it("spaces that browsers write as &nbsp; are ordinary spaces", () => { expect(read("<p>a&nbsp;b</p>").textContent).toBe("a b"); });
});

it("does not take a price and a dollar sign in code for a formula", () => {
  const formulas = (s: string) => { const out: string[] = []; markdownToDoc(s).descendants((n) => { if (n.type === schema.nodes.math) out.push(n.attrs.tex); }); return out; };
  for (const s of ["$5 and $10, `$…$` text\n", "a <code>(${b}) c/${d}</code> e\n", "about $20: ``a ` $ b`` or $$ `$$`\n"]) { expect(formulas(s)).toEqual([]); expect(html(rewritten(s))).toBe(html(s)); }
  expect(formulas("$a$ `$b$` $c$, $\\text{``d\u0027\u0027}$ and `x`")).toEqual(["a", "c", "\\text{``d\u0027\u0027}"]);
});
