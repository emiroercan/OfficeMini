// What goes to the printer: formatting, columns that do not fit, merged cells.
import { afterEach, beforeEach, expect, test, vi } from "vitest";
import { printSheet, PrintOptions } from "../src/sheets/print";
import { StyleResolver } from "../src/sheets/render-style";
import { xfWith } from "../src/sheets/edit";
import { setLocale } from "../src/sheets/numfmt";
import { key, Sheet, Workbook, Range } from "../src/sheets/model";
import { book, put } from "./util";

const options: PrintOptions = { range: "sheet", orientation: "portrait", fit: true, gridlines: false, headers: false, paper: "A4", repeatHeader: true };
/** The tables as the printer gets them. */
async function printed(wb: Workbook, s: Sheet, o: Partial<PrintOptions> = {}, range: Range | null = null): Promise<HTMLTableElement[]> {
  let tables: HTMLTableElement[] = [];
  window.print = () => { tables = Array.from(document.querySelectorAll<HTMLTableElement>("#print-sheet table")).map((t) => t.cloneNode(true) as HTMLTableElement); setTimeout(() => window.dispatchEvent(new Event("afterprint"))); };
  await printSheet(s, new StyleResolver(wb), range, { ...options, ...o }, false);
  expect(document.getElementById("print-sheet")).toBeNull();
  return tables;
}
const texts = (t: HTMLTableElement) => Array.from(t.rows).map((r) => Array.from(r.cells).map((c) => c.textContent));

beforeEach(() => {
  setLocale("us");
  window.matchMedia ??= (() => ({ matches: false, addEventListener() {}, removeEventListener() {} })) as never;
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue({ font: "", measureText: (t: string) => ({ width: t.length * 7 }) } as never);
});
afterEach(() => { vi.restoreAllMocks(); });

test("cells keep their formatting on paper", async () => {
  const { wb, s } = book([["Total", 0.5]]);
  put(s, "A1", "Total", xfWith(wb.styles, 0, { font: { bold: true }, fill: "#FFE699", halign: "center" }));
  put(s, "B1", 0.5, xfWith(wb.styles, 0, { numFmt: "0%", font: { italic: true } }));
  const [t] = await printed(wb, s), [a, b] = Array.from(t.rows[0].cells);
  expect(a.getAttribute("style")).toMatch(/^font:bold 11pt "Calibri"/);
  expect([a.style.textAlign, a.style.verticalAlign, a.style.backgroundColor]).toEqual(["center", "bottom", "rgb(255, 230, 153)"]);
  expect([b.textContent, b.style.textAlign]).toEqual(["50%", "right"]);
  expect(b.getAttribute("style")).toMatch(/^font:italic /);
});

test("columns that do not fit go on further pages, each once", async () => {
  const { wb, s } = book([Array.from({ length: 40 }, (_x, i) => "c" + i), Array.from({ length: 40 }, (_x, i) => i)]);
  const strips = await printed(wb, s, { fit: false });
  expect(strips.length).toBeGreaterThan(2);
  expect(strips.flatMap((t) => texts(t)[0])).toEqual(Array.from({ length: 40 }, (_x, i) => "c" + i));
  expect((await printed(wb, s, { fit: true })).length).toBe(1);
});

test("long text runs over empty cells and stops at a filled one", async () => {
  const long = "a text that is much longer than its cell";
  const { wb, s } = book([[long, null, null, "x"], [long, "x"], [null, null, 123456789012345]]);
  const [t] = await printed(wb, s), box = (r: number, c: number) => t.rows[r].cells[c].querySelector("div")!.style;
  const cell = parseFloat(t.querySelector("col")!.style.width);
  expect(parseFloat(box(0, 0).width)).toBeCloseTo(cell * 3 - 6, 3);
  expect(parseFloat(box(1, 0).width)).toBeCloseTo(cell - 6, 3);
  expect(t.rows[2].cells[2].style.textAlign).toBe("left");
});

test("a merged cell cut by the page edge shows its text once", async () => {
  const { wb, s } = book([Array.from({ length: 30 }, () => null), Array.from({ length: 30 }, (_x, i) => i)]);
  put(s, "A1", "Title"); s.cells.delete(key(0, 1)); s.merges = [{ r1: 0, c1: 0, r2: 0, c2: 29 }];
  const strips = await printed(wb, s, { fit: false });
  expect(strips.map((t) => texts(t)[0].join(""))).toEqual(["Title", ...strips.slice(1).map(() => "")]);
  expect(strips.map((t) => t.rows[0].cells[0].colSpan).reduce((a, b) => a + b, 0)).toBe(30);
});
