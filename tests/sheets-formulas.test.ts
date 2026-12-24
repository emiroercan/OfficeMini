// The formula engine and the reference arithmetic behind copy, fill, insert, delete and move.
import { beforeEach, describe, expect, test } from "vitest";
import { Engine } from "../src/sheets/formula/engine";
import { shiftFormula, mapFormula, moveLines, deleteLines, insertLines, adjustFormulaForInsertDelete, renameSheetInFormula, moveRefs, dropSheetRefs, formulaToFile, formulaFromFile, normalizeFormula } from "../src/sheets/formula/tokens";
import { setLocale } from "../src/sheets/numfmt";
import { addSheet, book, calc, err, fill, put, val } from "./util";

beforeEach(() => setLocale("us"));

describe("sums and aggregates", () => {
  test("text in a referenced cell is skipped, not an error", () => {
    const g = [["Price", 5, "7", true, null]];
    expect(calc("=SUM(A1,B1)", g)).toBe(5);
    expect(calc("=SUM(A1,B1,C1,D1,E1)", g)).toBe(5);
    expect(calc("=AVERAGE(A1,B1)", g)).toBe(5);
    expect(calc("=MAX(A1,B1)", g)).toBe(5);
    expect(calc('=SUM("7",1)')).toBe(8);
    expect(calc("=COUNT(A1,B1,C1)", g)).toBe(1);
  });
  test("very long columns", () => {
    const rows = Array.from({ length: 200000 }, (_, i) => [i + 1]);
    expect(calc("=MAX(A:A)", rows)).toBe(200000);
    expect(calc("=MIN(A1:A200000)", rows)).toBe(1);
    expect(calc("=SUBTOTAL(4,A:A)", rows)).toBe(200000);
  });
  test("SUBTOTAL does not count other subtotals", () => {
    const { s, engine } = book([[1], [2], ["=SUBTOTAL(9,A1:A2)"], [3], ["=SUBTOTAL(9,A1:A4)"]]);
    engine.recalcAll();
    expect(val(s, "A5")).toBe(6);
  });
  test("SUMPRODUCT passes errors on and COUNTIF wildcards only match text", () => {
    expect(calc("=SUMPRODUCT(A1:A2,B1:B2)", [[1, 2], ["=1/0", 3]])).toBe("#DIV/0!");
    expect(calc('=COUNTIF(A1:A4,"*")', [["a"], [5], [null], ["b\nc"]])).toBe(2);
    expect(calc('=COUNTIF(A1:A3,"a~*")', [["a*"], ["ab"], ["a"]])).toBe(1);
    expect(calc('=COUNTIF(A1:A3,"b*c")', [["b\nc"], ["bxc"], ["c"]])).toBe(2);
    expect(calc('=SUMIF(A1,">0",B1)', [[5, 9]])).toBe(9);
    setLocale("tr");
    expect(calc('=COUNTIF(A1:A3,">=01.09.2026")', [[46265], [46266], [46300]])).toBe(2);
    expect(calc('=COUNTIF(A1:A2,"0533*")', [["05331112233"], ["0544"]])).toBe(1);
    expect(calc('=TEXT(46274,"gg.aa.yyyy")')).toBe("09.09.2026");
  });
});

describe("arithmetic", () => {
  test("comparisons ignore binary noise, the way Excel does", () => {
    expect(calc("=0.1+0.2=0.3")).toBe(true);
    expect(calc("=0.1+0.2>0.3")).toBe(false);
    expect(calc("=1234567890123456=1234567890123457")).toBe(false);
    expect(calc("=1.0000001=1")).toBe(false);
  });
  test("rounding", () => {
    expect(calc("=ROUND(1.005,2)")).toBe(1.01);
    expect(calc("=ROUND(1234567.885,2)")).toBe(1234567.89);
    expect(calc("=ROUND(-2.5,0)")).toBe(-3);
    expect(calc("=ROUND(1250,-2)")).toBe(1300);
    expect(calc("=ROUNDDOWN(0.29*100,0)")).toBe(29);
    expect(calc("=ROUNDUP(0.1+0.2,1)")).toBe(0.3);
    expect(calc("=FLOOR(0.7,0.1)")).toBe(0.7);
    expect(calc("=CEILING(0.3,0.1)")).toBe(0.3);
  });
  test("impossible results are #NUM!, never NaN or Infinity", () => {
    expect(calc("=POWER(-1,0.5)")).toBe("#NUM!");
    expect(calc("=EXP(1000)")).toBe("#NUM!");
    expect(calc("=1E308*10")).toBe("#NUM!");
  });
  test("PROPER in Turkish", () => { setLocale("tr"); expect(calc('=PROPER("İSTANBUL ILICA")')).toBe("İstanbul Ilıca"); });
  test("TRIM keeps line breaks", () => { expect(calc('=TRIM("  a   b "&CHAR(10)&"c")')).toBe("a b \nc"); });
});

describe("lookups", () => {
  const t = [["Qty", "Price"], [1, "a"], [5, "b"], [10, "c"]];
  test("a text header above the numbers does not break an approximate match", () => {
    expect(calc("=VLOOKUP(7,A:B,2)", t)).toBe("b");
    expect(calc("=MATCH(7,A1:A4)", t)).toBe(3);
  });
  test("XLOOKUP can search from the end", () => {
    const g = [["x", 1], ["y", 2], ["x", 3]];
    expect(calc('=XLOOKUP("x",A1:A3,B1:B3)', g)).toBe(1);
    expect(calc('=XLOOKUP("x",A1:A3,B1:B3,"none",0,-1)', g)).toBe(3);
    expect(calc('=XLOOKUP("q",A1:A3,B1:B3,"none")', g)).toBe("none");
  });
  test("XMATCH modes", () => {
    const g = [[10], [20], [30]];
    expect(calc("=XMATCH(20,A1:A3)", g)).toBe(2);
    expect(calc("=XMATCH(25,A1:A3,-1)", g)).toBe(2);
    expect(calc("=XMATCH(25,A1:A3,1)", g)).toBe(3);
  });
  test("ranges larger than the data", () => {
    const g = [["x", 1], ["y", 2], ["x", 3]];
    expect(calc('=SUMPRODUCT(--(A1:A100="x"),B1:B100)', g)).toBe(4);
    expect(calc('=SUMPRODUCT((A:A="x")*(B:B))', g)).toBe(4);
    expect(calc('=SUMPRODUCT(--(A1:A100=""))', g)).toBe(97);
    expect(calc("=INDEX(A1:A100,50)&\"-\"", g)).toBe("-");
    expect(calc("=INDEX(B:B,3)", g)).toBe(3);
    expect(calc("=INDEX(A1:B3,4,1)", g)).toBe("#REF!");
    expect(calc('=COUNTIFS(A1:A50,"x",B1:B50,">1")', g)).toBe(1);
    const { wb, s, engine } = book(g);
    addSheet(wb, "Two", [["x", 5], ["x", 6], ["x", 7], ["x", 8]]);
    expect(engine.evaluateFormula('SUMIFS(Two!B:B,A:A,"x")', s, 9, 9)).toBe(12);
  });
  test("exact VLOOKUP understands wildcards", () => { expect(calc('=VLOOKUP("ap*",A1:B2,2,FALSE)', [["pear", 1], ["apple", 2]])).toBe(2); });
  test("ROWS and COLUMNS count the reference, not the data", () => { expect(calc("=ROWS(A1:A100)", [[1]])).toBe(100); expect(calc("=ROWS(A:A)", [[1]])).toBe(1048576); });
  test("ISFORMULA", () => { expect(calc("=ISFORMULA(A1)", [["=1+1", 2]])).toBe(true); expect(calc("=ISFORMULA(B1)", [["=1+1", 2]])).toBe(false); });
  test("DATEDIF units", () => { expect(calc('=DATEDIF(DATE(2024,1,15),DATE(2024,3,10),"MD")')).toBe(24); expect(calc('=DATEDIF(DATE(2020,3,10),DATE(2024,1,5),"YD")')).toBe(301); });
});

describe("recalculation", () => {
  test("a long chain that points downwards", () => {
    const n = 30000;
    const { s, engine } = book(Array.from({ length: n }, (_, i) => [i === n - 1 ? 1 : `=A${i + 2}+1`]));
    engine.recalcAll();
    expect(val(s, "A1")).toBe(n);
  });
  test("a long circle is reported, not an endless loop", () => {
    const n = 3000;
    const { s, engine } = book(Array.from({ length: n }, (_, i) => [i === n - 1 ? "=A1+1" : `=A${i + 2}+1`]));
    engine.recalcAll();
    expect(err(s, "A1")).toBe("#CIRC!");
    expect(calc("=A1", [["=B1", "=A1"]])).toBe("#CIRC!");
  });
  test("names: formulas and constants, and a sheet's own name first", () => {
    const { wb, s } = book([[2, 3]]);
    const s2 = addSheet(wb, "Two", [[7]]);
    wb.definedNames.push({ name: "VAT", ref: "0.2", localSheetId: null, hidden: false, raw: "", sheet: null });
    wb.definedNames.push({ name: "Total", ref: "SUM(Sheet1!$A$1:$B$1)", localSheetId: null, hidden: false, raw: "", sheet: null });
    wb.definedNames.push({ name: "Base", ref: "Two!$A$1", localSheetId: 1, hidden: false, raw: "", sheet: s2 }, { name: "Base", ref: "Sheet1!$A$1", localSheetId: 0, hidden: false, raw: "", sheet: s });
    const e = new Engine(wb);
    expect(e.evaluateFormula("VAT*10", s, 9, 9)).toBe(2);
    expect(e.evaluateFormula("Total", s, 9, 9)).toBe(5);
    expect(e.evaluateFormula("Base", s, 9, 9)).toBe(2);
    expect(e.evaluateFormula("Base", s2, 9, 9)).toBe(7);
  });
  test("links to other workbooks keep the value the file had", () => {
    const { s, engine } = book([[1, 2]]);
    s.cells.set(0, { v: 42, f: "'[1]My Sheet'!A1", s: 0 });
    s.cells.set(1, { v: 43, f: "[1]Sheet1!B1", s: 0 });
    engine.recalcAll();
    expect(val(s, "A1")).toBe(42);
    expect(val(s, "B1")).toBe(43);
  });
  test("Turkish function names typed in lower case", () => {
    setLocale("tr");
    expect(calc("=topla(A1:A2)", [[1], [2]])).toBe(3);
    expect(calc('=birleştir("a";"b")')).toBe("ab");
    expect(calc("=değil(TRUE)")).toBe(false);
    expect(typeof calc("=şimdi()")).toBe("number");
  });
});

describe("references", () => {
  test("moving a column inside a range keeps the whole range", () => {
    const move = (f: string, a: number, b: number, before: number) => mapFormula(f, "S", "S", "col", moveLines(a, b, before));
    expect(move("SUM(A1:E1)", 0, 0, 5)).toBe("SUM(A1:E1)");
    expect(move("SUM(A1:E1)", 2, 2, 0)).toBe("SUM(A1:E1)");
    expect(move("C1+A1", 2, 2, 0)).toBe("A1+B1");
    expect(move("SUM(A:C)", 2, 2, 0)).toBe("SUM(A:C)");
    expect(move("SUM(A1:E1)", 2, 2, 8)).toBe("SUM(A1:D1)");   // C dragged out
    expect(move("SUM(A1:E1)", 0, 0, 8)).toBe("SUM(A1:D1)");   // an end dragged out
    expect(move("SUM(A1:C1)", 6, 7, 1)).toBe("SUM(A1:E1)");   // two dropped inside
  });
  test("every map agrees with moving the lines one by one", () => {
    const lines = Array.from({ length: 24 }, (_, i) => i);
    const cases = [insertLines(5, 3), insertLines(0, 1), deleteLines([[2, 4], [7, 7], [20, 23]]), deleteLines([[0, 0]]), moveLines(2, 4, 9), moveLines(6, 7, 1), moveLines(0, 0, 24)];
    const after: (number | null)[][] = [
      [...lines.slice(0, 5), null, null, null, ...lines.slice(5)], [null, ...lines], lines.filter((v) => !(v >= 2 && v <= 4) && v !== 7 && v < 20), lines.slice(1),
      [0, 1, 5, 6, 7, 8, 2, 3, 4, ...lines.slice(9)], [0, 6, 7, 1, 2, 3, 4, 5, ...lines.slice(8)], [...lines.slice(1), 0],
    ];
    cases.forEach((m, i) => {
      for (const v of lines) { const at = after[i].indexOf(v); expect(m.to(v), `case ${i} to ${v}`).toBe(at < 0 ? null : at); }
      after[i].forEach((old, v) => expect(m.from(v), `case ${i} from ${v}`).toBe(old));
      if (m.kind !== "move") for (const lo of lines) for (let hi = lo; hi < 24; hi++) {
        const kept = lines.slice(lo, hi + 1).map((v) => m.to(v)).filter((v): v is number => v !== null);
        expect(m.range(lo, hi), `case ${i} ${lo}-${hi}`).toEqual(kept.length ? [Math.min(...kept), Math.max(...kept)] : null);
      }
    });
  });
  test("anchors stay with their own end of the range", () => {
    expect(shiftFormula("SUM(B5:B$3)", 1, 0)).toBe("SUM(B$3:B6)");
    expect(shiftFormula("SUM(B$3:B3)", 1, 0)).toBe("SUM(B$3:B4)");
  });
  test("sheet names that look like cells are quoted", () => {
    expect(renameSheetInFormula("Sheet1!A1", "Sheet1", "Q1")).toBe("'Q1'!A1");
    expect(renameSheetInFormula("Sheet1!A1", "Sheet1", "R1C1")).toBe("'R1C1'!A1");
    expect(renameSheetInFormula("Sheet1!A1", "Sheet1", "Data")).toBe("Data!A1");
    expect(renameSheetInFormula("SUM(Sheet1!1:3)", "Sheet1", "Data")).toBe("SUM(Data!1:3)");
  });
  test("inserting rows leaves other workbooks' references alone", () => {
    expect(adjustFormulaForInsertDelete("[1]Sheet1!A5+A5", "Sheet1", "Sheet1", "row", 0, 1)).toBe("[1]Sheet1!A5+A6");
  });
  test("moving cells takes references to them along", () => {
    const src = { r1: 0, c1: 0, r2: 1, c2: 0 }; // A1:A2 -> +4 rows, +2 cols
    expect(moveRefs("A1+B1+SUM(A1:A2)+SUM(A1:A3)", "S", "S", src, "S", 4, 2)).toBe("C5+B1+SUM(C5:C6)+SUM(A1:A3)");
    expect(moveRefs("$A$1", "S", "S", src, "S", 4, 2)).toBe("$C$5");
    expect(moveRefs("A1", "S", "S", src, "Other", 4, 2)).toBe("Other!C5");
    expect(moveRefs("S!A1", "Other", "S", src, "Other", 4, 2)).toBe("Other!C5");
  });
  test("deleting a sheet turns references to it into #REF!", () => {
    expect(dropSheetRefs("Gone!A1+B1+'Gone'!A1:B2", "Gone")).toBe("#REF!+B1+#REF!");
  });
});

describe("formulas in the file", () => {
  test("semicolons, Turkish names and newer functions are written the way Excel stores them", () => {
    expect(formulaToFile("SUM(A1;B1)")).toBe("SUM(A1,B1)");
    expect(formulaToFile("topla(A1:A3)")).toBe("SUM(A1:A3)");
    expect(formulaToFile("EĞER(A1>1;\"a;b\";DÜŞEYARA(A1;B:C;2;0))")).toBe("IF(A1>1,\"a;b\",VLOOKUP(A1,B:C,2,0))");
    expect(formulaToFile("XLOOKUP(A1,B:B,C:C)")).toBe("_xlfn.XLOOKUP(A1,B:B,C:C)");
    expect(formulaToFile("SUM({1,2;3,4})")).toBe("SUM({1,2;3,4})");
    expect(formulaToFile("Sheet1!A1&\"x\"")).toBe("Sheet1!A1&\"x\"");
  });
  test("and read back without the prefixes", () => {
    expect(formulaFromFile("_xlfn.XLOOKUP(A1,B:B,C:C)")).toBe("XLOOKUP(A1,B:B,C:C)");
    expect(formulaFromFile("_xlfn._xlws.SORT(A1:A3)")).toBe("SORT(A1:A3)");
    expect(formulaFromFile("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)")).toBe("LET(x,1,x+1)");
    expect(formulaFromFile("\"_xlfn.\"&A1")).toBe("\"_xlfn.\"&A1");
  });
  test("decimal commas typed in Turkish", () => {
    setLocale("tr");
    expect(normalizeFormula("A1*1,5")).toBe("A1*1.5");
    expect(normalizeFormula("(A1+2)*1,18")).toBe("(A1+2)*1.18");
    expect(normalizeFormula("IF(A1>1,5;2,5;0)")).toBe("IF(A1>1.5;2.5;0)");
    expect(normalizeFormula("ROUND(A1,2)")).toBe("ROUND(A1,2)");
    expect(normalizeFormula("MAX(1,2)")).toBe("MAX(1,2)");
    expect(normalizeFormula("A1&\"1,5\"")).toBe("A1&\"1,5\"");
    setLocale("us");
    expect(normalizeFormula("MAX(1,2)")).toBe("MAX(1,2)");
  });
});
void fill; void put;
