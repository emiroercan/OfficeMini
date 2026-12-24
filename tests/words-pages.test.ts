// Which page a position is on (the layout itself needs a browser).
import { expect, it } from "vitest";
import { EditorState } from "prosemirror-state";
import { schema } from "../src/schema";
import { Break, pageAt, pageStartPos, paginationKey, paginationPlugin } from "../src/editor/pagination";

const para = (s: string) => schema.nodes.paragraph.create({ props: {} }, schema.text(s));
const cell = (...b: ReturnType<typeof para>[]) => schema.nodes.table_cell.create(null, b);
const doc = schema.nodes.doc.create(null, [para("aa"), schema.nodes.table.create(null, [schema.nodes.table_row.create(null, [cell(para("bb"), para("cc")), cell(para("dd"), para("ee"))])]), para("ff"), para("gg")]);
const at = (t: string) => { let p = -1; doc.descendants((n, pos) => { if (n.text === t) p = pos; }); return p; };
const state = (breaks: Break[]) => { const s = EditorState.create({ doc, plugins: [paginationPlugin({ pagesEl: document.createElement("div") })] }); return s.apply(s.tr.setMeta(paginationKey, { breaks, pageCount: 9 })); };
const brk = (pos: number, page: number, more: Partial<Break> = {}): Break => ({ pos, page, gap: 10, inline: false, tail: 0, sheets: 1, ...more });

it("the cells of a row that goes on over pages are counted side by side", () => {
  const row = at("ff") - 2, first = at("dd") - 2;   // ends of the row and of its first cell
  const s = state([brk(at("cc") - 1, 1, { cell: first, row }), brk(at("ee") - 1, 1, { cell: row - 1, row }), brk(at("gg") - 1, 2)]);
  expect(["aa", "bb", "cc", "dd", "ee", "ff", "gg"].map((t) => pageAt(s, at(t)))).toEqual([1, 1, 2, 1, 2, 2, 3]);
  expect(pageStartPos(s, 2)).toBe(at("cc") - 1);
  expect(pageStartPos(s, 3)).toBe(at("gg") - 1);
});
it("pages that something taller than a page covers are counted", () => {
  const s = state([brk(at("ff") - 1, 3, { sheets: 3 })]);
  expect([pageAt(s, at("bb")), pageAt(s, at("ff"))]).toEqual([1, 4]);
  expect(pageStartPos(s, 3)).toBe(at("ff") - 1);
  expect(pageStartPos(s, 1)).toBe(0);
});
