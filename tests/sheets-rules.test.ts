// Rules about cells: allowed values and drop-down lists, and conditional formats.
import { beforeEach, describe, expect, test } from "vitest";
import { blankWorkbook } from "../src/sheets/csv";
import { layoutEntry, structuralEntry, insertDelete } from "../src/sheets/edit";
import { setLocale } from "../src/sheets/numfmt";
import { Engine } from "../src/sheets/formula/engine";
import { accepts, listItems, ruleAt, rulesOf, setRule, Rule } from "../src/sheets/validation";
import { rangeRef, Range, parseRef } from "../src/sheets/model";
import { addCondRule, clearCondRules, CondFormats, condRules, NewRule, removeCondRule } from "../src/sheets/condformat";
import { loadXlsx } from "../src/sheets/xlsx-read";
import { writeXlsx } from "../src/sheets/xlsx-write";
import { describeCond } from "../src/sheets/condformat-ui";
import { put } from "./util";

beforeEach(() => setLocale("tr"));
const area = (r1: number, c1: number, r2 = r1, c2 = c1): Range => ({ r1, c1, r2, c2 });
const rule = (o: Partial<Rule>): Omit<Rule, "ranges"> => ({ type: "list", op: "between", f1: "", f2: "", arrow: true, strict: "stop", title: "", text: "", promptTitle: "", prompt: "", ...o });

describe("allowed values", () => {
  test("rules of a file, also those for lists on other sheets", () => {
    const wb = blankWorkbook(), s = wb.sheets[0];
    s.rawBlocks = [
      { name: "dataValidations", xml: '<dataValidations count="2"><dataValidation type="list" errorStyle="warning" allowBlank="1" showErrorMessage="1" errorTitle="No" error="a &amp; b_x000a_c" sqref="A1:A3 C1"><formula1>"x, y,&quot;&quot;"</formula1></dataValidation><dataValidation type="whole" operator="greaterThan" showInputMessage="1" prompt="p" sqref="B1"><formula1>5</formula1></dataValidation></dataValidations>' },
      { name: "extLst", xml: '<extLst><ext uri="u"><x14:dataValidations count="1"><x14:dataValidation type="list" showDropDown="1"><x14:formula1><xm:f>Two!$A$1:$A$9</xm:f></x14:formula1><xm:sqref>D1:D5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>' },
    ];
    expect(rulesOf(s).map((r) => [r.type, r.op, r.f1, r.ranges.map(rangeRef).join(" "), r.arrow, r.strict, r.text, r.prompt])).toEqual([
      ["list", "between", '"x, y,"""', "A1:A3 C1", true, "warning", "a & b\nc", ""], ["whole", "greaterThan", "5", "B1", false, null, "", "p"], ["list", "between", "Two!$A$1:$A$9", "D1:D5", false, null, "", ""],
    ]);
  });
  test("a new rule takes its cells from the old ones, whose formulas stay right", () => {
    const wb = blankWorkbook(), s = wb.sheets[0], show = () => rulesOf(s).map((r) => `${r.ranges.map(rangeRef).join(" ")} ${r.f1}`);
    setRule(s, [area(0, 0, 9)], rule({ type: "custom", f1: "B1>0" }));
    const e = layoutEntry(s, "x", () => setRule(s, [area(0, 0, 3)], rule({ f1: '"a,b"' })));
    expect(show()).toEqual(["A5:A10 B5>0", 'A1:A4 "a,b"']);
    e.undo(); expect(show()).toEqual(["A1:A10 B1>0"]); e.redo();
    const row = structuralEntry(wb, 0, "Insert", () => insertDelete(wb, 0, "row", 1, 1), true);
    expect(show()).toEqual(["A6:A11 B6>0", 'A1:A5 "a,b"']); row.undo();
    setRule(s, [area(0, 0, 99)], null); expect(s.rawBlocks.some((b) => b.name === "dataValidations")).toBe(false);
  });
  test("what is taken and what is not", () => {
    const wb = blankWorkbook(), s = wb.sheets[0], engine = new Engine(wb); put(s, "C1", 10);
    const ok = (o: Partial<Rule>, v: number | string | null, r = 0) => { setRule(s, [area(0, 0, 9)], rule(o)); return accepts(wb, engine, s, ruleAt(s, r, 0)!, r, 0, { v, s: 0 }); };
    expect([ok({ f1: '"Evet,Hayır,5"' }, "HAYIR"), ok({ f1: '"Evet,5"' }, 5), ok({ f1: '"Evet"' }, "x"), ok({ f1: '"Evet"' }, null)]).toEqual([true, true, false, true]);
    expect([ok({ type: "whole", f1: "1", f2: "$C$1" }, 10), ok({ type: "whole", f1: "1", f2: "$C$1" }, 1.5), ok({ type: "decimal", op: "lessThan", f1: "$C$1" }, 10), ok({ type: "textLength", op: "lessThanOrEqual", f1: "3" }, "abcd")]).toEqual([true, false, false, false]);
    expect([ok({ type: "custom", f1: "A1>3" }, 4, 5), ok({ type: "custom", f1: "A1>3" }, 2, 5), ok({ type: "custom", f1: "NOSUCH(A1)" }, 2)]).toEqual([true, false, true]);
    expect(s.cells.has(0)).toBe(false);
  });
  test("the choices come from a range, a name or a formula, each once and as they are shown", () => {
    const wb = blankWorkbook(), s = wb.sheets[0], engine = new Engine(wb);
    ["b", "a", "", "b"].forEach((v, i) => put(s, "B" + (i + 1), v)); put(s, "B5", 1.5);
    wb.definedNames.push({ name: "Liste", ref: "Sheet1!$B$1:$B$2", localSheetId: null, hidden: false, raw: "" }); s.name = "Sheet1";
    const items = (f1: string, r = 0) => { setRule(s, [area(0, 0, 9)], rule({ f1 })); return listItems(wb, engine, s, ruleAt(s, r, 0)!, r, 0).items.map((i) => i.text); };
    expect(items("$B$1:$B$9")).toEqual(["b", "a", "1,5"]); expect(items("B:B")).toEqual(["b", "a", "1,5"]);
    expect(items("Liste")).toEqual(["b", "a"]); expect(items('INDIRECT("B1:B2")')).toEqual(["b", "a"]); expect(items("B1", 1)).toEqual(["a"]);
  });
});

describe("conditional formats", () => {
  const book = (values: (number | string | null)[]) => {
    const wb = blankWorkbook(), s = wb.sheets[0], engine = new Engine(wb), looks = new CondFormats(wb, () => engine);
    values.forEach((v, i) => { if (v !== null) put(s, "A" + (i + 1), v); });
    /** Which of the cells a rule marks, as a row of x and dots. */
    const marks = (n: NewRule, on = area(0, 0, values.length - 1)) => { s.rawBlocks = []; addCondRule(wb, s, [on], { dxf: { fill: "FF0000" }, ...n }); looks.clear(); return values.map((_v, i) => (looks.at(s, i, 0)?.fill ? "x" : ".")).join(""); };
    return { wb, s, looks, marks };
  };
  test("which cells each kind of rule marks", () => {
    const { marks } = book([5, 10, null, "Kargo", 10, -3]);
    expect(marks({ type: "cellIs", op: "greaterThan", f: ["4"] })).toBe("xx.xx.");   // text counts as more than any number, as in Excel
    expect(marks({ type: "cellIs", op: "lessThan", f: ["1"] })).toBe("..x..x");
    expect(marks({ type: "cellIs", op: "between", f: ["10", "5"] })).toBe("xx..x.");
    expect(marks({ type: "cellIs", op: "equal", f: ['"KARGO"'] })).toBe("...x..");
    expect(marks({ type: "cellIs", op: "equal", f: ["$A$2"] })).toBe(".x..x."); expect(marks({ type: "cellIs", op: "lessThan", f: ["A2"] })).toBe("x.x..x");
    expect(marks({ type: "containsText", text: "arg", f: [] })).toBe("...x..");
    expect(marks({ type: "duplicateValues" })).toBe(".x..x."); expect(marks({ type: "uniqueValues" })).toBe("x..x.x");
    expect(marks({ type: "top10", rank: 1 })).toBe(".x..x."); expect(marks({ type: "top10", rank: 2, bottom: true })).toBe("x....x");
    expect(marks({ type: "aboveAverage" })).toBe(".x..x."); expect(marks({ type: "aboveAverage", above: false })).toBe("x....x");
    expect(marks({ type: "containsBlanks", f: ["LEN(TRIM(A1))=0"] })).toBe("..x...");
    expect(marks({ type: "expression", f: ["$A1=10"] })).toBe(".x..x."); expect(marks({ type: "expression", f: ["NOSUCH(A1)"] })).toBe("......");
  });
  test("the first rule wins, others add to it, and one can end the row", () => {
    const { wb, s, looks } = book([5]);
    addCondRule(wb, s, [area(0, 0)], { type: "cellIs", op: "greaterThan", f: ["1"], dxf: { fill: "00FF00", bold: true } });
    addCondRule(wb, s, [area(0, 0)], { type: "cellIs", op: "greaterThan", f: ["2"], dxf: { fill: "FF0000", color: "FFFFFF" } });
    expect(looks.at(s, 0, 0)).toMatchObject({ fill: "FF0000", color: "FFFFFF", bold: true });
    s.rawBlocks = s.rawBlocks.map((b) => ({ ...b, xml: b.xml.replace('priority="1"', 'priority="1" stopIfTrue="1"') }));
    expect(looks.at(s, 0, 0)!.bold).toBeUndefined();
    expect(condRules(wb, s).map(describeCond)).toEqual(["Value is greater than 2", "Value is greater than 1"]);
  });
  test("colour scales, bars and icons of a file", () => {
    const { s, looks } = book([0, 5, 10, "x"]), rule = (x: string) => { s.rawBlocks = [{ name: "conditionalFormatting", xml: `<conditionalFormatting sqref="A1:A4"><cfRule ${x}</cfRule></conditionalFormatting>` }]; return [0, 1, 2, 3].map((r) => looks.at(s, r, 0)); };
    expect(rule('type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFF8000"/></colorScale>').map((l) => l?.fill)).toEqual(["000000", "804000", "FF8000", undefined]);
    expect(rule('type="dataBar" priority="1"><dataBar showValue="0"><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>').map((l) => l?.bar && [l.bar.to.toFixed(2), l.hideValue])).toEqual([["0.10", true], ["0.50", true], ["0.90", true], undefined]);
    expect(rule('type="iconSet" priority="1"><iconSet iconSet="3Arrows" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>').map((l) => l?.icon?.i)).toEqual([2, 1, 0, undefined]);
  });
  test("made, saved, opened, removed", () => {
    const { wb, s } = book([1, 2, 3]); s.dirty = true;
    addCondRule(wb, s, [area(0, 0, 2)], { type: "cellIs", op: "greaterThan", f: ["1"], dxf: { fill: "FFC7CE", color: "9C0006" } });
    addCondRule(wb, s, [area(0, 0, 2)], { type: "expression", f: ["$A1<3"], dxf: { fill: "FFC7CE", color: "9C0006" } });
    addCondRule(wb, s, [area(0, 0, 2)], { type: "colorScale", scale: [{ type: "min", color: "FFFFFF" }, { type: "max", color: "63BE7B" }] });
    const again = loadXlsx(writeXlsx(wb), null), t = again.sheets[0], engine = new Engine(again), looks = new CondFormats(again, () => engine);
    expect(condRules(again, t).map((r) => r.type)).toEqual(["colorScale", "expression", "cellIs"]);
    expect([looks.at(t, 0, 0), looks.at(t, 2, 0)]).toMatchObject([{ fill: "FFFFFF", color: "9C0006" }, { fill: "63BE7B", color: "9C0006" }]);
    removeCondRule(t, condRules(again, t)[0]); expect(condRules(again, t).map((r) => r.type)).toEqual(["expression", "cellIs"]);
    clearCondRules(t, [area(0, 0)]); expect(condRules(again, t).map((r) => `${r.ranges.map(rangeRef)} ${r.f}`)).toEqual(["A2:A3 $A2<3", "A2:A3 1"]);
    clearCondRules(t, [parseRef("A1:A9")!]); expect(t.rawBlocks.some((b) => b.name === "conditionalFormatting")).toBe(false);
  });
});
