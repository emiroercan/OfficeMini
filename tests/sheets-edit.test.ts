// Editing operations: insert / delete / move, sort, fill, format - and undoing them.
import { beforeEach, describe, expect, test } from "vitest";
import { insertDelete, deleteRuns, moveColsRows, structuralEntry, layoutEntry, cellsEntry, fillChanges, sortChanges, applyCellChanges, styleEntry, boundRange, renameSheet, moveCellRefs, removeSheet, History, movedLinks, sortOrder } from "../src/sheets/edit";
import { setLocale } from "../src/sheets/numfmt";
import { key, MAXR, setColWidth, Sheet } from "../src/sheets/model";
import { StyleResolver } from "../src/sheets/render-style";
import { addSheet, book, fml, grid, put, val } from "./util";

beforeEach(() => setLocale("us"));
const letters = (s: Sheet) => grid(s)[0].join("");

describe("insert, delete and undo", () => {
  test("undoing an inserted row restores formulas on the other sheets", () => {
    const { wb } = book([[1], [2], [3]]);
    const s2 = addSheet(wb, "Two", [["=Sheet1!A3"]]);
    const e = structuralEntry(wb, 0, "Insert", () => insertDelete(wb, 0, "row", 0, 1), true);
    expect(fml(s2, "A1")).toBe("Sheet1!A4");
    e.undo(); expect(fml(s2, "A1")).toBe("Sheet1!A3");
    e.redo(); expect(fml(s2, "A1")).toBe("Sheet1!A4");
    e.undo(); expect(fml(s2, "A1")).toBe("Sheet1!A3");
  });
  test("reordering the tabs before an undo does not mix up the sheets", () => {
    const { wb, s } = book([["one"]]);
    const s2 = addSheet(wb, "Two", [["two"]]), s3 = addSheet(wb, "Three", [["three"]]);
    const e = structuralEntry(wb, 0, "Insert", () => insertDelete(wb, 0, "row", 0, 1), true);
    wb.sheets.unshift(wb.sheets.pop()!);
    e.undo();
    expect([val(s, "A1"), val(s2, "A1"), val(s3, "A1")]).toEqual(["one", "two", "three"]);
    e.redo();
    expect([val(s, "A2"), val(s2, "A1"), val(s3, "A1")]).toEqual(["one", "two", "three"]);
  });
  test("names, conditional formats and validation move with their cells, and back", () => {
    const { wb, s } = book([[1], [2], [3]]);
    wb.definedNames.push({ name: "N", ref: "Sheet1!$A$2:$A$3", localSheetId: null, hidden: false, raw: "", sheet: null });
    s.rawBlocks.push({ name: "conditionalFormatting", xml: '<conditionalFormatting sqref="A2:A3 C5"><cfRule type="expression" dxfId="0" priority="1"><formula>A2&gt;1</formula></cfRule></conditionalFormatting>' });
    s.rawBlocks.push({ name: "dataValidations", xml: '<dataValidations count="1"><dataValidation type="list" sqref="A3"><formula1>$C$1:$C$4</formula1></dataValidation></dataValidations>' });
    const before = JSON.stringify([wb.definedNames.map((d) => d.ref), s.rawBlocks]);
    const e = structuralEntry(wb, 0, "Insert", () => insertDelete(wb, 0, "row", 1, 2), true);
    expect(wb.definedNames[0].ref).toBe("Sheet1!$A$4:$A$5");
    expect(s.rawBlocks[0].xml).toContain('sqref="A4:A5 C7"');
    expect(s.rawBlocks[0].xml).toContain("<formula>A4&gt;1</formula>");
    expect(s.rawBlocks[1].xml).toContain('sqref="A5"');
    expect(s.rawBlocks[1].xml).toContain("<formula1>$C$1:$C$6</formula1>");
    e.undo();
    expect(JSON.stringify([wb.definedNames.map((d) => d.ref), s.rawBlocks])).toBe(before);
    structuralEntry(wb, 0, "Delete", () => insertDelete(wb, 0, "row", 2, -1), true);
    expect(s.rawBlocks.some((b) => b.name === "dataValidations")).toBe(false);
    expect(wb.definedNames[0].ref).toBe("Sheet1!$A$2:$A$2");
  });
  test("deleting many separate rows at once equals deleting them one by one", () => {
    const make = () => { const b = book(Array.from({ length: 60 }, (_, i) => [i, `=A${((i * 7) % 60) + 1}`, `=SUM(A${(i % 20) + 1}:A${(i % 20) + 30})`])); b.s.merges.push({ r1: 10, c1: 0, r2: 14, c2: 0 }); b.s.hyperlinks.push({ ref: "A9", target: "x" }, { ref: "A31", target: "y" }); b.s.rows.set(40, { height: 30 }); b.s.autoFilter = { r1: 0, c1: 0, r2: 59, c2: 2 }; addSheet(b.wb, "Two", [["=SUM(Sheet1!A5:A50)", "=Sheet1!A9"]]); return b; };
    const runs: [number, number][] = [[3, 3], [8, 12], [20, 20], [22, 25], [59, 59]];
    const a = make(), b = make();
    for (const [x, y] of [...runs].reverse()) insertDelete(a.wb, 0, "row", x, -(y - x + 1));
    deleteRuns(b.wb, 0, "row", runs);
    const dump = (w: typeof a) => JSON.stringify(w.wb.sheets.map((s) => [[...s.cells].sort((p, q) => p[0] - q[0]), [...s.rows], s.merges, s.hyperlinks, s.autoFilter, s.maxRow, s.maxCol]));
    expect(dump(b)).toBe(dump(a));
  });
  test("resizing a column does not copy the whole sheet, and undoes", () => {
    const { s } = book([[1]]);
    const cells = s.cells;
    const e = layoutEntry(s, "Resize", () => setColWidth(s, 0, 20));
    expect(s.cells).toBe(cells);
    expect(s.cols[0].width).toBe(20);
    e.undo(); expect(s.cols.length).toBe(0);
    e.redo(); expect(s.cols[0].width).toBe(20);
  });
  test("edits, inserts and undo in a long random sequence end where they started", () => {
    let seed = 7; const rnd = (n: number) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed % n; };
    const { wb, s, engine } = book(Array.from({ length: 8 }, (_, r) => Array.from({ length: 6 }, (_, c) => (c === 5 ? `=SUM(A${r + 1}:E${r + 1})` : r * 10 + c))));
    addSheet(wb, "Two", [["=SUM(Sheet1!A1:C4)", "=Sheet1!F8"]]);
    engine.recalcAll();
    const dump = () => JSON.stringify(wb.sheets.map((x) => [x.name, [...x.cells].filter(([, c]) => c.v !== null || c.f).sort((p, q) => p[0] - q[0]).map(([k, c]) => [k, c.f ?? null, c.v]), x.merges, x.cols]));
    const h = new History(); const states = [dump()];
    for (let i = 0; i < 120; i++) {
      const k = rnd(6), axis = rnd(2) ? "row" : "col" as const;
      if (k === 0) h.push(structuralEntry(wb, 0, "i", () => insertDelete(wb, 0, axis, rnd(6), 1 + rnd(2)), true));
      else if (k === 1) h.push(structuralEntry(wb, 0, "d", () => insertDelete(wb, 0, axis, rnd(6), -1), true));
      else if (k === 2) h.push(structuralEntry(wb, 0, "m", () => moveColsRows(wb, 0, axis, rnd(4), 4 + rnd(2), 8 + rnd(3)), true));
      else if (k === 3) h.push(cellsEntry(s, [{ r: rnd(8), c: rnd(5), cell: { v: rnd(100), s: 0 } }], "e"));
      else if (k === 4) h.push(cellsEntry(s, sortChanges(s, { r1: 0, c1: 0, r2: 6, c2: 5 }, rnd(5), !!rnd(2), false), "s"));
      else h.push(cellsEntry(s, fillChanges(wb, s, { r1: 0, c1: 0, r2: 1, c2: 3 }, { r1: 0, c1: 0, r2: 5, c2: 3 }), "f"));
      engine.recalcAll();
      states.push(dump());
    }
    for (let i = states.length - 2; i >= 0; i--) { h.undo(); engine.recalcAll(); expect(dump(), "undo to " + i).toBe(states[i]); }
    for (let i = 1; i < states.length; i++) { h.redo(); engine.recalcAll(); expect(dump(), "redo to " + i).toBe(states[i]); }
  });
});

describe("dragging a column or row", () => {
  test("the filter keeps covering the whole table", () => {
    for (const [from, before, want] of [[0, 5, "BCDEA"], [2, 0, "CABDE"], [4, 1, "AEBCD"]] as [number, number, string][]) {
      const { wb, s } = book([["A", "B", "C", "D", "E"], [1, 2, 3, 4, 5]]);
      s.autoFilter = { r1: 0, c1: 0, r2: 1, c2: 4 };
      s.merges.push({ r1: 5, c1: 0, r2: 5, c2: 4 });
      moveColsRows(wb, 0, "col", from, from, before);
      expect(letters(s)).toBe(want);
      expect(s.autoFilter).toEqual({ r1: 0, c1: 0, r2: 1, c2: 4 });
      expect(s.merges).toEqual([{ r1: 5, c1: 0, r2: 5, c2: 4 }]);
    }
  });
  test("totals across the moved column still add up", () => {
    const { wb, s, engine } = book([[1, 2, 3, 4, "=SUM(A1:D1)", "=A1*10"]]);
    engine.recalcAll();
    moveColsRows(wb, 0, "col", 0, 0, 4);
    engine.recalcAll();
    expect(val(s, "E1")).toBe(10);
    expect(fml(s, "F1")).toBe("D1*10");
    expect(val(s, "F1")).toBe(10);
  });
});

describe("sorting", () => {
  test("descending reverses text and numbers but keeps blanks last", () => {
    const { s } = book([["b"], [2], [null], ["a"], [10]]);
    applyCellChanges(s, sortChanges(s, { r1: 0, c1: 0, r2: 4, c2: 0 }, 0, false, false));
    expect([0, 1, 2, 3, 4].map((r) => s.cells.get(key(r, 0))?.v ?? null)).toEqual(["b", "a", 10, 2, null]);
    applyCellChanges(s, sortChanges(s, { r1: 0, c1: 0, r2: 4, c2: 0 }, 0, true, false));
    expect([0, 1, 2, 3, 4].map((r) => s.cells.get(key(r, 0))?.v ?? null)).toEqual([2, 10, "a", "b", null]);
  });
  test("links go with their rows", () => {
    const { s } = book([["b"], ["a"]]);
    s.hyperlinks.push({ ref: "A1", target: "http://b" });
    const rg = { r1: 0, c1: 0, r2: 1, c2: 0 };
    expect(movedLinks(s, rg, sortOrder(s, rg, 0, true, false))).toEqual([{ ref: "A2", target: "http://b" }]);
  });
});

describe("filling", () => {
  const down = (rows: (string | number)[][], n: number) => { const { wb, s } = book(rows); applyCellChanges(s, fillChanges(wb, s, { r1: 0, c1: 0, r2: rows.length - 1, c2: 0 }, { r1: 0, c1: 0, r2: n - 1, c2: 0 })); return grid(s).map((r) => r[0]); };
  test("long digit strings do not lose digits", () => { expect(down([["86900000000000012345"]], 3)).toEqual(["86900000000000012345", "86900000000000012346", "86900000000000012347"]); });
  test("each kind of label counts on its own", () => { expect(down([["A1"], ["B1"]], 6)).toEqual(["A1", "B1", "A2", "B2", "A3", "B3"]); });
  test("the usual series", () => {
    expect(down([[1], [3]], 5)).toEqual([1, 3, 5, 7, 9]);
    expect(down([["Item 01"]], 3)).toEqual(["Item 01", "Item 02", "Item 03"]);
    expect(down([["Jan"]], 3)).toEqual(["Jan", "Feb", "Mar"]);
    expect(down([["x"], ["y"]], 5)).toEqual(["x", "y", "x", "y", "x"]);
    expect(down([[0.1], [0.2]], 4)).toEqual([0.1, 0.2, 0.3, 0.4]);
  });
  test("a filled series does not carry the old rich text or array info", () => {
    const { wb, s } = book([["Item 1"]]);
    s.cells.set(0, { v: "Item 1", s: 0, rich: "<is><r><t>Item 1</t></r></is>" });
    const ch = fillChanges(wb, s, { r1: 0, c1: 0, r2: 0, c2: 0 }, { r1: 0, c1: 0, r2: 1, c2: 0 });
    expect(ch[0].cell).toEqual({ v: "Item 2", s: 0 });
    s.cells.set(0, { v: 1, f: "B1", s: 0, sh: { si: 0, ref: "A1:A9", master: true }, arr: "A1:A3" });
    const c2 = fillChanges(wb, s, { r1: 0, c1: 0, r2: 0, c2: 0 }, { r1: 0, c1: 0, r2: 1, c2: 0 })[0].cell!;
    expect(c2.f).toBe("B2"); expect(c2.sh).toBeUndefined(); expect(c2.arr).toBeUndefined();
  });
});

describe("empty cells", () => {
  test("a chosen range is used in full; only whole columns stop at the data", () => {
    const { s } = book([[1]]);
    expect(boundRange(s, { r1: 1, c1: 1, r2: 9, c2: 4 })).toEqual({ r1: 1, c1: 1, r2: 9, c2: 4 });
    expect(boundRange(s, { r1: 0, c1: 0, r2: MAXR - 1, c2: 2 })).toEqual({ r1: 0, c1: 0, r2: 0, c2: 2 });
  });
  test("filling colour into empty cells colours all of them", () => {
    const { wb, s } = book();
    const e = styleEntry(wb, s, [{ r1: 1, c1: 1, r2: 3, c2: 2 }], { fill: "FFFF00" });
    const r = new StyleResolver(wb);
    for (let i = 1; i <= 3; i++) for (let c = 1; c <= 2; c++) expect(r.get(s.cells.get(key(i, c))?.s ?? 0).fill, `${i},${c}`).toBeTruthy();
    e.undo(); expect(s.cells.size).toBe(0);
  });
});

describe("moving cells", () => {
  test("undoing a block dragged onto part of itself brings every cell back", () => {
    const { s } = book([["a"], ["b"], ["c"]]);
    const e = cellsEntry(s, [0, 1, 2].map((r) => ({ r, c: 0, cell: null })).concat([0, 1, 2].map((r) => ({ r: r + 1, c: 0, cell: { v: "abc"[r], s: 0 } })) as never), "Move");
    expect(grid(s).map((r) => r[0])).toEqual([null, "a", "b", "c"]);
    e.undo(); expect(grid(s).map((r) => r[0])).toEqual(["a", "b", "c"]);
    e.redo(); expect(grid(s).map((r) => r[0])).toEqual([null, "a", "b", "c"]);
  });
  test("formulas that point at moved cells follow them", () => {
    const { wb, s, engine } = book([[5, "=A1*2"], ["=SUM(A1:A1)"]]);
    const s2 = addSheet(wb, "Two", [["=Sheet1!A1"]]);
    const src = { r1: 0, c1: 0, r2: 0, c2: 0 };
    const e1 = cellsEntry(s, [{ r: 0, c: 0, cell: null }, { r: 4, c: 3, cell: { v: 5, s: 0 } }], "move");
    const e2 = moveCellRefs(wb, s, src, s, 4, 3);
    engine.recalcAll();
    expect(val(s, "B1")).toBe(10); expect(val(s, "A2")).toBe(5); expect(val(s2, "A1")).toBe(5);
    e2!.undo(); e1.undo(); engine.recalcAll();
    expect(fml(s, "B1")).toBe("A1*2"); expect(fml(s2, "A1")).toBe("Sheet1!A1"); expect(val(s, "B1")).toBe(10);
  });
});

describe("sheets", () => {
  test("removing a sheet leaves #REF! behind, not a formula to nowhere", () => {
    const { wb, s, engine } = book([["=Two!A1+1", 3]]);
    const s2 = addSheet(wb, "Two", [[1]]);
    wb.definedNames.push({ name: "N", ref: "Two!$A$1", localSheetId: null, hidden: false, raw: "", sheet: null });
    s2.rId = "rId9"; s2.part = "xl/worksheets/sheet2.xml";
    removeSheet(wb, 1);
    engine.recalcAll();
    expect(wb.sheets.length).toBe(1);
    expect(fml(s, "A1")).toBe("#REF!+1");
    expect(wb.definedNames[0].ref).toBe("#REF!");
    expect(wb.removed).toEqual([{ part: "xl/worksheets/sheet2.xml", rId: "rId9" }]);
  });
  test("renaming keeps formulas, names and conditional formats pointing at the sheet", () => {
    const { wb } = book([[1]]);
    const s2 = addSheet(wb, "Two", [["=Sheet1!A1"]]);
    s2.rawBlocks.push({ name: "dataValidations", xml: '<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>Sheet1!$A$1:$A$4</formula1></dataValidation></dataValidations>' });
    renameSheet(wb, wb.sheets[0], "My data");
    expect(fml(s2, "A1")).toBe("'My data'!A1");
    expect(s2.rawBlocks[0].xml).toContain("<formula1>'My data'!$A$1:$A$4</formula1>");
  });
});
void put;
