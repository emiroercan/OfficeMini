// Find and replace in the document and in the Markdown source box.
import { beforeEach, describe, expect, it } from "vitest";
import { Node as PMNode } from "prosemirror-model";
import { undo } from "prosemirror-history";
import { loadDocx } from "../src/docx/parse";
import { blankDocxBytes } from "../src/docx/template";
import { schema } from "../src/schema";
import { createEditor } from "../src/editor/editor";
import { DEFAULT_FIND_OPTIONS, FindOptions, findStep, getFind, replaceAll, replaceCurrent, setFindQuery, textareaFind, textareaReplace } from "../src/editor/find";

beforeEach(() => {
  (Range.prototype as any).getClientRects = () => []; (Range.prototype as any).getBoundingClientRect = () => new DOMRect();
  document.body.innerHTML = '<div id="m"></div><div id="p"></div><textarea></textarea>';
  loadDocx(blankDocxBytes());
});

const N = schema.nodes;
const t = (s: string, props?: object) => schema.text(s, props ? [schema.marks.rpr.create({ xml: null, props })] : []);
const para = (...c: (PMNode | string)[]) => N.paragraph.create({ props: {} }, c.map((x) => (typeof x === "string" ? t(x) : x)));
const marker = (xml: string) => N.opaque_inline.create({ xml, kind: "marker" });
const actions: any = new Proxy({}, { get: () => () => false });
const open = (...b: PMNode[]) => createEditor(N.doc.create(null, b), { mount: document.getElementById("m")!, pagesEl: document.getElementById("p")!, actions, onUpdate() {}, onPages() {}, onContextMenu: () => false, openLink() {} }).view;
type View = ReturnType<typeof open>;
const find = (v: View, query: string, opts: Partial<FindOptions> = {}, scope: { from: number; to: number } | null = null) => { setFindQuery(v, { query, opts: { ...DEFAULT_FIND_OPTIONS, ...opts }, scope }); return getFind(v.state).matches; };
const found = (v: View) => getFind(v.state).matches.map((m) => m.text);
/** Text with the formatting of each run: "a [b:bold]". */
const look = (n: PMNode) => { let s = ""; n.descendants((c) => { if (!c.isText) { if (c.isAtom && c.type !== N.text) s += `<${c.type.name}>`; return true; } const p = c.marks.find((m) => m.type === schema.marks.rpr)?.attrs.props; s += p ? `[${c.text}:${Object.keys(p).join()}]` : c.text; return false; }); return s; };

describe("finding", () => {
  it("does not care about case, also for the Turkish i", () => {
    const v = open(para("EMAIL email Email İSTANBUL istanbul ıspanak ISPANAK ŞIŞLI"));
    for (const regex of [false, true]) {
      expect(find(v, "email", { regex }).length).toBe(3);
      expect(find(v, "istanbul", { regex }).length).toBe(2);
      expect(find(v, "ıspanak", { regex }).length).toBe(2);
      expect(find(v, "şişli", { regex }).length).toBe(1);
      expect(find(v, "email", { regex, caseSensitive: true }).length).toBe(1);
    }
  });
  it("finds typographic quotes and non-breaking spaces from the keyboard's ones", () => {
    const v = open(para("Ankara\u2019da \u201colur\u201d dedi 10\u00a0TL"));
    expect(find(v, "ankara'da").length).toBe(1);
    expect(find(v, '"olur"').length).toBe(1);
    expect(find(v, "10 TL", { caseSensitive: true }).length).toBe(1);
  });
  it("finds a word with a bookmark in it, and text in text boxes, in order", () => {
    const box = N.textbox.create({ w: 100, h: 50 }, [para("word in a box")]);
    const v = open(para("wo", marker("<w:bookmarkStart/>"), "rd"), para("x", box, " word after"));
    const m = find(v, "word");
    expect(m.length).toBe(3);
    expect(m.map((x) => x.from)).toEqual([...m.map((x) => x.from)].sort((a, b) => a - b));
  });
  it("an empty match next to an emoji does not stop the search", () => {
    const v = open(para("a\u{1F600}bxx x"));
    expect(find(v, "x*", { regex: true }).map((m) => m.text)).toEqual(["xx", "x"]);
    const ta = document.querySelector("textarea")!; ta.value = "a\u{1F600}bxx x";
    expect(textareaFind(ta, "x*", { ...DEFAULT_FIND_OPTIONS, regex: true }, 1).count).toBe(2);
  });
  it("reports a broken pattern", () => { const v = open(para("a")); find(v, "(", { regex: true }); expect(getFind(v.state).error).toBeTruthy(); });
});

describe("replacing in the document", () => {
  it("keeps the formatting of the replaced text, not of its neighbours", () => {
    const v = open(para("a ", t("foo", { b: true }), " foo", t(" z", { i: true })));
    find(v, "foo");
    expect(replaceAll(v, "bar")).toBe(2);
    expect(look(v.state.doc)).toBe("a [bar:b] bar[ z:i]");
    undo(v.state, v.dispatch);
    expect(v.state.doc.textContent).toBe("a foo foo z");
  });
  it("one by one gives the same result and ends", () => {
    const v = open(para("a ", t("foo", { b: true }), " foo"), para("foo"));
    find(v, "foo");
    for (let i = 0; i < 4; i++) replaceCurrent(v, "x");
    expect(look(v.state.doc)).toBe("a [x:b] xx");
  });
  it("$ in the replacement", () => {
    const v = open(para("price 12 usd"));
    find(v, "12"); replaceAll(v, "$1 $& $$");
    expect(v.state.doc.textContent).toBe("price $1 $& $$ usd");
    find(v, "(p)rice", { regex: true }); replaceAll(v, "$1$2 $0 $$ $&");
    expect(v.state.doc.textContent).toBe("p$2 $0 $ price $1 $& $$ usd");
  });
  it("a group brings its formatting, tabs and pictures along", () => {
    const img = N.image.create({ src: "x.png" });
    const v = open(para("k: ", t("v1", { b: true }), N.tab.create(), "end ", img, "!"));
    find(v, "(k): (.*)!", { regex: true }); replaceAll(v, "$2=$1");
    expect(look(v.state.doc)).toBe("[v1:b]<tab>end <image>=k");
  });
  it("letters of a group stay the letters they were", () => {
    const v = open(para("ISPARTA ısı İzmir"));
    find(v, "(\\S+) (\\S+) (\\S+)", { regex: true }); replaceAll(v, "$3 $2 $1");
    expect(v.state.doc.textContent).toBe("İzmir ısı ISPARTA");
  });
  it("does not delete bookmarks and pictures inside the match", () => {
    const v = open(para("wo", marker("<b/>"), "rd"), para("foo ", N.image.create({ src: "x.png" }), " bar"));
    find(v, "word"); replaceAll(v, "text");
    find(v, "foo.*", { regex: true }); replaceAll(v, "new");
    expect(look(v.state.doc)).toBe("text<opaque_inline>new<image>");
  });
  it("only inside the selection, whose end moves with the text", () => {
    const v = open(para("aa aa"), para("aa aa"), para("aa"));
    find(v, "aa", {}, { from: 1, to: 9 });       // the first paragraph and the start of the second
    expect(found(v).length).toBe(2);
    replaceAll(v, "bbbb aa");
    expect(v.state.doc.child(1).textContent).toBe("aa aa");
    expect(found(v).length).toBe(2);
    expect(getFind(v.state).scope!.to).toBe(9 + 2 * 5);
  });
  it("preserves case", () => {
    const v = open(para("ankara Ankara ANKARA"));
    find(v, "ankara", { preserveCase: true }); replaceAll(v, "izmir");
    expect(v.state.doc.textContent).toBe("izmir Izmir IZMIR");
    const w = open(para("İstanbul İSTANBUL"));
    find(w, "istanbul", { preserveCase: true }); replaceAll(w, "izmir");
    expect(w.state.doc.textContent).toBe("İzmir İZMİR");
  });
  it("whole words", () => {
    const v = open(para("ev evde ev, şev"));
    find(v, "ev", { wholeWord: true }); expect(replaceAll(v, "x")).toBe(2);
    expect(v.state.doc.textContent).toBe("x evde x, şev");
  });
  it("replacing with nothing, and the next match after a longer text", () => {
    const v = open(para("a-b-c"));
    find(v, "-"); findStep(v, 1); replaceCurrent(v, "--");
    expect(v.state.doc.textContent).toBe("a--b-c");
    expect(v.state.selection.from).toBe(5);
    replaceAll(v, "");
    expect(v.state.doc.textContent).toBe("abc");
  });
});

describe("replacing in the source box", () => {
  const box = (text: string, s = 0, e = s) => { const ta = document.querySelector("textarea")!; ta.value = text; ta.setSelectionRange(s, e); return ta; };
  const O = DEFAULT_FIND_OPTIONS;
  it("all, one, scope and lines", () => {
    let ta = box("foo Foo\n- foo");
    expect(textareaReplace(ta, "foo", "$1", O, true)).toBe(3);
    expect(ta.value).toBe("$1 $1\n- $1");
    ta = box("foo foo foo", 4, 7);
    expect(textareaReplace(ta, "foo", "x", O, false)).toBe(1);
    expect(ta.value).toBe("foo x foo");
    ta = box("foo foo foo");
    expect(textareaReplace(ta, "foo", "x", O, true, { from: 3, to: 7 })).toBe(1);
    expect(ta.value).toBe("foo x foo");
    ta = box("- a\n- b\n- c");
    expect(textareaReplace(ta, "^- ", "* ", { ...O, regex: true }, true)).toBe(3);
    expect(ta.value).toBe("* a\n* b\n* c");
  });
  it("part of a word is not a whole word", () => {
    const ta = box("foobar", 0, 3);
    expect(textareaReplace(ta, "foo", "x", { ...O, wholeWord: true }, false)).toBe(0);
    expect(ta.value).toBe("foobar");
  });
});
