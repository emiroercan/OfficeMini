// Opening and saving .xlsx: what was not edited must survive, and what is written must be valid.
import { beforeEach, describe, expect, test } from "vitest";
import { Package } from "../src/docx/zip";
import { loadXlsx } from "../src/sheets/xlsx-read";
import { writeXlsx } from "../src/sheets/xlsx-write";
import { blankWorkbook } from "../src/sheets/csv";
import { cellsEntry, structuralEntry, insertDelete, deleteRuns, moveColsRows, removeSheet, renameSheet, duplicateSheet } from "../src/sheets/edit";
import { setLocale } from "../src/sheets/numfmt";
import { Engine } from "../src/sheets/formula/engine";
import { key } from "../src/sheets/model";
import { fml, put, val } from "./util";
import { addPicture, cellPicture, drawingPart, placeShape, removeShape, shapesOf } from "../src/sheets/drawings";
import { notesOf, setNote } from "../src/sheets/notes";

const SS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
interface Opt { sheets: { name: string; xml: string; rels?: string }[]; extra?: Record<string, string>; sst?: string; wbExtra?: string; mainType?: string; }
function make(o: Opt): Uint8Array {
  const p = Package.empty();
  p.setText("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${o.mainType || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"}"/>${o.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`);
  p.setText("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  p.setText("xl/workbook.xml", `<?xml version="1.0"?><workbook ${SS}><bookViews><workbookView activeTab="0"/></bookViews><sheets>${o.sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>${o.wbExtra || ""}</workbook>`);
  p.setText("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${o.sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${RT}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}${o.sst ? `<Relationship Id="rId90" Type="${RT}/sharedStrings" Target="sharedStrings.xml"/>` : ""}</Relationships>`);
  if (o.sst) p.setText("xl/sharedStrings.xml", o.sst);
  o.sheets.forEach((s, i) => { p.setText(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet ${SS}>${s.xml}</worksheet>`); if (s.rels) p.setText(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s.rels}</Relationships>`); });
  for (const [k, v] of Object.entries(o.extra || {})) p.setText(k, v);
  return p.toBytes();
}
const save = (wb: ReturnType<typeof loadXlsx>, ext?: string) => { const b = writeXlsx(wb, ext); return { pkg: Package.fromBytes(b), wb: loadXlsx(b, null) }; };
const cell = (r: string, inner: string, at = "") => `<c r="${r}"${at}>${inner}</c>`;
beforeEach(() => setLocale("us"));

test("formulas typed the Turkish way open in Excel", () => {
  const wb = blankWorkbook();
  put(wb.sheets[0], "A1", "=SUM(B1;C1)"); put(wb.sheets[0], "A2", "=XLOOKUP(B1;B:B;C:C)"); put(wb.sheets[0], "A3", "=topla(B1:C1)");
  const { pkg, wb: back } = save(wb);
  const xml = pkg.text("xl/worksheets/sheet1.xml")!;
  expect(xml).toContain("<f>SUM(B1,C1)</f>");
  expect(xml).toContain("<f>_xlfn.XLOOKUP(B1,B:B,C:C)</f>");
  expect(xml).toContain("<f>SUM(B1:C1)</f>");
  expect(fml(back.sheets[0], "A2")).toBe("XLOOKUP(B1,B:B,C:C)");
});

test("deleting a sheet leaves no dangling link in the file", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: "<sheetData/>" }, { name: "Two", xml: "<sheetData/>" }] }), null);
  removeSheet(wb, 1);
  const { pkg } = save(wb);
  const rels = pkg.text("xl/_rels/workbook.xml.rels")!;
  expect(rels).not.toContain("sheet2.xml");
  expect(rels).toContain("sheet1.xml");
  expect(pkg.has("xl/worksheets/sheet2.xml")).toBe(false);
  expect(pkg.text("[Content_Types].xml")).not.toContain("sheet2.xml");
});

test("only the active sheet is saved as selected, so Excel does not open them grouped", () => {
  const sv = (sel: boolean) => `<sheetViews><sheetView ${sel ? 'tabSelected="1" ' : ""}workbookViewId="0"/></sheetViews><sheetData/>`;
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: sv(true) }, { name: "Two", xml: sv(false) }] }), null);
  wb.sheets.forEach((s, i) => { s.view.tabSelected = i === 1; }); wb.active = 1;
  const { pkg } = save(wb);
  expect(pkg.text("xl/worksheets/sheet1.xml")).not.toMatch(/tabSelected="1"/);
  expect(pkg.text("xl/worksheets/sheet2.xml")).toMatch(/tabSelected="1"/);
});

describe("tables", () => {
  const table = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B3" totalsRowShown="0"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Qty"/></tableColumns><tableStyleInfo name="TableStyleMedium2"/></table>`;
  const sheet = `<sheetData><row r="1">${cell("A1", "<is><t>Name</t></is>", ' t="inlineStr"')}${cell("B1", "<is><t>Qty</t></is>", ' t="inlineStr"')}</row><row r="2">${cell("A2", "<v>1</v>")}${cell("B2", "<v>2</v>")}</row><row r="3">${cell("A3", "<v>3</v>")}${cell("B3", "<v>4</v>")}</row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>`;
  const open = () => loadXlsx(make({ sheets: [{ name: "One", xml: sheet, rels: `<Relationship Id="rId1" Type="${RT}/table" Target="../tables/table1.xml"/>` }], extra: { "xl/tables/table1.xml": table } }), null);
  const tbl = (wb: ReturnType<typeof open>) => save(wb).pkg.text("xl/tables/table1.xml")!;
  test("untouched tables are written byte for byte", () => { expect(tbl(open())).toBe(table); });
  test("a renamed header renames the table column", () => {
    const wb = open();
    cellsEntry(wb.sheets[0], [{ r: 0, c: 1, cell: { v: "Amount & tax", s: 0 } }], "x");
    expect(tbl(wb)).toContain('<tableColumn id="2" name="Amount &amp; tax"/>');
  });
  test("inserting a row above, or inside, moves or grows the table", () => {
    const a = open(); structuralEntry(a, 0, "i", () => insertDelete(a, 0, "row", 0, 1), true);
    expect(tbl(a)).toContain('ref="A2:B4" totals'); expect(tbl(a)).toContain('<autoFilter ref="A2:B4"/>');
    const b = open(); const e = structuralEntry(b, 0, "i", () => insertDelete(b, 0, "row", 2, 1), true);
    expect(tbl(b)).toContain('ref="A1:B4" totals');
    e.undo(); expect(tbl(b)).toContain('ref="A1:B3" totals');
  });
  test("inserting and deleting columns inside keeps headers and columns in step", () => {
    const a = open(); structuralEntry(a, 0, "i", () => insertDelete(a, 0, "col", 1, 1), true);
    const { pkg, wb } = save(a); const x = pkg.text("xl/tables/table1.xml")!;
    expect(x).toContain('ref="A1:C3" totals'); expect(x).toContain('<tableColumns count="3">');
    const names = [...x.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1]);
    expect(names.length).toBe(3); expect(new Set(names).size).toBe(3);
    expect([val(wb.sheets[0], "A1"), val(wb.sheets[0], "B1"), val(wb.sheets[0], "C1")]).toEqual(names);
    expect(new Set([...x.matchAll(/<tableColumn [^>]*\bid="(\d+)"/g)].map((m) => m[1])).size).toBe(3);
    const b = open(); structuralEntry(b, 0, "d", () => insertDelete(b, 0, "col", 0, -1), true);
    const y = tbl(b);
    expect(y).toContain('ref="A1:A3" totals'); expect(y).toContain('<tableColumns count="1"><tableColumn id="2" name="Qty"/></tableColumns>');
  });
  test("deleting the whole table removes it from the file", () => {
    const wb = open(); structuralEntry(wb, 0, "d", () => insertDelete(wb, 0, "row", 0, -3), true);
    const { pkg } = save(wb);
    expect(pkg.text("xl/worksheets/sheet1.xml")).not.toContain("tablePart");
    expect(pkg.has("xl/tables/table1.xml")).toBe(false);
    expect(pkg.text("xl/worksheets/_rels/sheet1.xml.rels")).not.toContain("table1.xml");
  });
});

test("rich text is only written while it still matches the cell", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: `<sheetData><row r="1">${cell("A1", "<v>0</v>", ' t="s"')}${cell("B1", "<v>0</v>", ' t="s"')}</row></sheetData>` }], sst: `<sst ${SS} count="2" uniqueCount="1"><si><r><rPr><b/></rPr><t xml:space="preserve">Bold &amp; </t></r><r><t>plain</t></r></si></sst>` }), null);
  const s = wb.sheets[0];
  cellsEntry(s, [{ r: 0, c: 1, cell: { ...s.cells.get(key(0, 1))!, v: "Changed" } }], "x");
  const { wb: back, pkg } = save(wb);
  expect(val(back.sheets[0], "A1")).toBe("Bold & plain");
  expect(val(back.sheets[0], "B1")).toBe("Changed");
  expect(pkg.text("xl/worksheets/sheet1.xml")).toContain("<b/>");
});

test("Excel's _x000D_ escapes are decoded and written back", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: `<sheetData><row r="1">${cell("A1", "<v>0</v>", ' t="s"')}</row></sheetData>` }], sst: `<sst ${SS} count="1" uniqueCount="1"><si><t>a_x000D_\nb _x005F_x0041_</t></si></sst>` }), null);
  expect(val(wb.sheets[0], "A1")).toBe("a\r\nb _x0041_");
  wb.sheets[0].dirty = true;
  expect(val(save(wb).wb.sheets[0], "A1")).toBe("a\r\nb _x0041_");
});

test("sheet defaults that are not modelled survive an edit", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: '<sheetFormatPr baseColWidth="10" defaultRowHeight="12.75" customHeight="1" zeroHeight="1" outlineLevelRow="2"/><sheetData/>' }] }), null);
  put(wb.sheets[0], "A1", 1); wb.sheets[0].dirty = true;
  const xml = save(wb).pkg.text("xl/worksheets/sheet1.xml")!;
  for (const a of ['baseColWidth="10"', 'defaultRowHeight="12.75"', 'zeroHeight="1"', 'outlineLevelRow="2"']) expect(xml).toContain(a);
});

test("controls wrapped in AlternateContent are not dropped", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: '<sheetData/><legacyDrawing r:id="rId1"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls/></mc:Choice></mc:AlternateContent>' }] }), null);
  wb.sheets[0].dirty = true;
  expect(save(wb).pkg.text("xl/worksheets/sheet1.xml")).toMatch(/<controls\b/);
});

test("a macro workbook saved as .xlsx is a plain workbook", () => {
  const bytes = make({ sheets: [{ name: "One", xml: "<sheetData/>" }], mainType: "application/vnd.ms-excel.sheet.macroEnabled.main+xml", extra: { "xl/vbaProject.bin": "x" } });
  const x = save(loadXlsx(bytes, null), "xlsx").pkg;
  expect(x.text("[Content_Types].xml")).toContain("spreadsheetml.sheet.main+xml");
  expect(x.has("xl/vbaProject.bin")).toBe(false);
  const m = save(loadXlsx(bytes, null), "xlsm").pkg;
  expect(m.text("[Content_Types].xml")).toContain("macroEnabled");
  expect(m.has("xl/vbaProject.bin")).toBe(true);
});

test("a duplicated sheet does not repeat the code name, and keeps its new tab colour", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: '<sheetPr codeName="Sheet1"><pageSetUpPr fitToPage="1"/></sheetPr><sheetData/>' }] }), null);
  wb.sheets[0].tabColor = "FF0000"; wb.sheets[0].tabColorChanged = true;
  duplicateSheet(wb, 0, "Copy");
  const xml = save(wb).pkg.text("xl/worksheets/sheet2.xml")!;
  expect(xml).not.toContain("codeName"); expect(xml).toContain("fitToPage"); expect(xml).toContain("FFFF0000");
});

test("formulas without a stored result are calculated on opening", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: `<sheetData><row r="1">${cell("A1", "<v>2</v>")}${cell("B1", "<f>A1*3</f>")}</row></sheetData>` }] }), null);
  const e = new Engine(wb);
  expect(e.needsCalcOnOpen()).toBe(true);
  e.recalcAll();
  expect(val(wb.sheets[0], "B1")).toBe(6);
});

test("control characters pasted into a cell cannot corrupt the file", () => {
  const wb = blankWorkbook("A & \"B\" <c>");
  put(wb.sheets[0], "A1", "x\u0001y\u000bz\uffff"); put(wb.sheets[0], "A2", "lone \ud83d surrogate");
  const { wb: back } = save(wb);
  expect(back.sheets[0].name).toBe('A & "B" <c>');
  expect(String(val(back.sheets[0], "A2"))).toMatch(/^lone . surrogate$/);
});

describe("things attached to cells", () => {
  const D = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"';
  const pos = (n: string, c: number, r: number) => `<xdr:${n}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${n}>`;
  const open = () => loadXlsx(make({
    sheets: [{ name: "One", rels: `<Relationship Id="rId1" Type="${RT}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="${RT}/comments" Target="../comments1.xml"/><Relationship Id="rId3" Type="${RT}/vmlDrawing" Target="../drawings/vml1.vml"/>`, xml: `<sheetData><row r="5">${cell("A5", "<v>1</v>")}</row></sheetData><conditionalFormatting sqref="A5:A9 C5"><cfRule type="expression" priority="1"><formula>$A5&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="B5"><formula1>Two!$A$1:$A$3</formula1></dataValidation></dataValidations><rowBreaks count="1" manualBreakCount="1"><brk id="6" man="1"/></rowBreaks><drawing r:id="rId1"/><legacyDrawing r:id="rId3"/>` }, { name: "Two", xml: "<sheetData/>" }],
    extra: {
      "xl/drawings/drawing1.xml": `<xdr:wsDr ${D}><xdr:twoCellAnchor>${pos("from", 1, 4)}${pos("to", 3, 8)}</xdr:twoCellAnchor></xdr:wsDr>`,
      "xl/drawings/_rels/drawing1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/chart" Target="../charts/chart1.xml"/></Relationships>`,
      "xl/charts/chart1.xml": "<c:chart xmlns:c='x'><c:f>One!$A$5:$A$9</c:f></c:chart>",
      "xl/comments1.xml": `<comments ${SS}><commentList><comment ref="A5" authorId="0"><text/></comment></commentList></comments>`,
      "xl/drawings/vml1.vml": '<xml xmlns:v="v" xmlns:x="x"><v:shape id="a"><x:ClientData><x:Anchor>1, 15, 3, 2, 3, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>',
    }, wbExtra: "<definedNames><definedName name=\"Total\">One!$A$5</definedName></definedNames>",
  }), null);
  const look = (wb: ReturnType<typeof open>) => {
    const { pkg } = save(wb), sheet = pkg.text("xl/worksheets/sheet1.xml")!, g = (part: string, re: RegExp) => [...(pkg.text(part) || "").matchAll(re)].map((m) => m[1]);
    return {
      cf: /<conditionalFormatting sqref="([^"]*)"/.exec(sheet)?.[1], rule: /<formula>([^<]*)</.exec(sheet)?.[1], dv: /<dataValidation [^>]*sqref="([^"]*)"/.exec(sheet)?.[1], brk: /<brk id="(\d+)"/.exec(sheet)?.[1],
      rows: g("xl/drawings/drawing1.xml", /<xdr:row>(\d+)/g), chart: g("xl/charts/chart1.xml", /<c:f>([^<]*)/g)[0], note: g("xl/comments1.xml", /ref="([^"]*)"/g)[0],
      box: g("xl/drawings/vml1.vml", /<x:Anchor>([^<]*)/g)[0], name: /<definedName\b[^>]*>([^<]*)/.exec(pkg.text("xl/workbook.xml")!)?.[1],
    };
  };
  const before = { cf: "A5:A9 C5", rule: "$A5&gt;1", dv: "B5", brk: "6", rows: ["4", "8"], chart: "One!$A$5:$A$9", note: "A5", box: "1, 15, 3, 2, 3, 15, 7, 4", name: "One!$A$5" };
  test("follow when rows are inserted above, and come back on undo", () => {
    const wb = open(); expect(look(wb)).toEqual(before);
    const e = structuralEntry(wb, 0, "i", () => insertDelete(wb, 0, "row", 0, 2), true);
    expect(look(wb)).toEqual({ cf: "A7:A11 C7", rule: "$A7&gt;1", dv: "B7", brk: "8", rows: ["6", "10"], chart: "One!$A$7:$A$11", note: "A7", box: "1, 15, 5, 2, 3, 15, 9, 4", name: "One!$A$7" });
    e.undo(); expect(look(wb)).toEqual(before);
    e.redo(); expect(look(wb).note).toBe("A7");
  });
  test("go when their rows are deleted", () => {
    const wb = open(); structuralEntry(wb, 0, "d", () => deleteRuns(wb, 0, "row", [[4, 4]]), true);
    const l = look(wb);
    expect([l.cf, l.dv, l.note, l.box, l.chart, l.name]).toEqual(["A5:A8", undefined, undefined, undefined, "One!$A$5:$A$8", "#REF!"]);
    expect(save(wb).pkg.text("xl/worksheets/sheet1.xml")).not.toContain("dataValidations");
  });
  test("follow a moved row, a renamed and a deleted sheet", () => {
    const wb = open(); structuralEntry(wb, 0, "m", () => moveColsRows(wb, 0, "row", 4, 4, 1), true);
    expect([look(wb).note, look(wb).name]).toEqual(["A2", "One!$A$2"]);
    renameSheet(wb, wb.sheets[0], "Büyük Liste"); renameSheet(wb, wb.sheets[1], "Lists");
    expect(look(wb).chart).toMatch(/^'Büyük Liste'!/);
    expect(save(wb).pkg.text("xl/worksheets/sheet1.xml")).toContain("<formula1>Lists!$A$1:$A$3</formula1>");
    removeSheet(wb, 0);
    const { pkg } = save(wb);
    expect(Array.from(pkg.parts.keys()).filter((n) => /drawing|chart|comments|sheet1/.test(n))).toEqual([]);   // nothing of the deleted sheet stays in the file
  });
});

test("links get a relationship when they are saved", () => {
  const wb = blankWorkbook(); put(wb.sheets[0], "A1", "site");
  wb.sheets[0].hyperlinks = [{ ref: "A1", target: "https://example.com/?a=1&b=2" }, { ref: "B2", location: "Sheet1!A1" }];
  const { pkg, wb: back } = save(wb);
  expect(pkg.text("xl/worksheets/_rels/sheet1.xml.rels")).toContain('Target="https://example.com/?a=1&amp;b=2" TargetMode="External"');
  expect(back.sheets[0].hyperlinks.map((h) => [h.ref, h.target, h.location])).toEqual([["A1", "https://example.com/?a=1&b=2", undefined], ["B2", undefined, "Sheet1!A1"]]);
});

test("text deleted from the sheet is not left inside the file", () => {
  const wb = loadXlsx(make({ sheets: [{ name: "One", xml: `<sheetData><row r="1">${cell("A1", "<v>0</v>", ' t="s"')}${cell("B1", "<v>1</v>", ' t="s"')}</row></sheetData>` }], sst: `<sst ${SS} count="2" uniqueCount="2"><si><t>private note</t></si><si><t>stays</t></si></sst>` }), null);
  const e = cellsEntry(wb.sheets[0], [{ r: 0, c: 0, cell: null }], "Delete");
  const { pkg, wb: back } = save(wb);
  expect(pkg.text("xl/sharedStrings.xml")).not.toContain("private");
  expect(val(back.sheets[0], "B1")).toBe("stays");
  e.undo(); expect(val(save(wb).wb.sheets[0], "A1")).toBe("private note");
});

test("an unfinished formula is saved as text, not as a formula Excel would call damaged", () => {
  const wb = blankWorkbook();
  ["=SUM(1", "=2*", "=1+2", "=A1#", "=SUM(A1:A2 A2:A3)", '="a""b"', "=5%", "=-(1)", "=1 2"].forEach((f, i) => put(wb.sheets[0], "A" + (i + 1), f));
  new Engine(wb).recalcAll();
  const { wb: back } = save(wb);
  expect(Array.from({ length: 9 }, (_, i) => fml(back.sheets[0], "A" + (i + 1)) === undefined)).toEqual([true, true, false, false, false, false, false, false, true]);
  expect(val(back.sheets[0], "A1")).toBe("=SUM(1");
});

describe("pictures", () => {
  const PNG = Uint8Array.from([137, 80, 78, 71, 1, 2, 3]), at = (c: number, r: number, w = 100, h = 50) => ({ from: { c, dx: 5, r, dy: 6 }, to: { c: c + 1, dx: 7, r: r + 2, dy: 8 }, w, h, x: c * 64, y: r * 20 });
  const RD = 'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"';
  test("one that stands in a cell is shown and stays when the sheet is changed", () => {
    const wb = loadXlsx(make({ sheets: [{ name: "S", xml: `<sheetData><row r="1">${cell("A1", "<v>#VALUE!</v>", ' t="e" vm="1"')}${cell("B1", "<v>1</v>")}</row></sheetData>` }], extra: {
      "xl/metadata.xml": `<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="1"><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="x"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>`,
      "xl/richData/rdrichvalue.xml": `<rvData ${RD} count="1"><rv s="0"><v>0</v><v>5</v></rv></rvData>`,
      "xl/richData/rdrichvaluestructure.xml": `<rvStructures ${RD} count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`,
      "xl/richData/richValueRel.xml": `<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${RT}"><rel r:id="rId1"/></richValueRels>`,
      "xl/richData/_rels/richValueRel.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/image" Target="../media/image1.png"/></Relationships>`,
      "xl/media/image1.png": "png",
    } }), null), s = wb.sheets[0];
    expect(cellPicture(wb, s.cells.get(key(0, 0)))).toBe("xl/media/image1.png");
    put(s, "B1", 2); s.dirty = true;
    expect(save(wb).pkg.text("xl/worksheets/sheet1.xml")).toContain('<c r="A1" vm="1" t="e"><v>#VALUE!</v></c>');
    put(s, "A1", "text"); s.dirty = true;
    expect(save(wb).pkg.text("xl/worksheets/sheet1.xml")).not.toContain("vm=");
  });
  test("put on a new workbook, moved, removed, and taken back step by step", () => {
    const wb = blankWorkbook(), s = wb.sheets[0], show = () => shapesOf(wb, s).map((x) => `${x.anchor.from!.c},${x.anchor.from!.r}`).join(" ");
    const steps = [addPicture(wb, s, PNG, "png", at(1, 2)), addPicture(wb, s, PNG, "png", at(3, 4)), placeShape(wb, s, 0, at(5, 6, 200, 100)), removeShape(wb, s, 1)];
    expect(show()).toBe("5,6");
    const { pkg, wb: again } = save(wb), sheet = again.sheets[0];
    expect(shapesOf(again, sheet)[0]).toMatchObject({ kind: "picture", media: "xl/media/image1.png", anchor: { from: { c: 5, dx: 5, r: 6, dy: 6 }, size: { w: 200, h: 100 } } });
    expect(pkg.text("[Content_Types].xml")).toMatch(/Extension="png"[\s\S]*PartName="\/xl\/drawings\/drawing1.xml"/);
    expect(pkg.text(sheet.part)).toMatch(/<drawing [^>]*r:id="rId1"\/>/);
    for (const e of [...steps].reverse()) e.undo();
    expect(show()).toBe(""); expect(wb.pkg.has("xl/media/image1.png")).toBe(false);
    for (const e of steps) e.redo();
    expect(show()).toBe("5,6"); expect(wb.pkg.has("xl/media/image1.png")).toBe(true);
  });
  test("an undo that goes back before the first picture does not lose the pictures put in again", () => {
    const wb = blankWorkbook(), s = wb.sheets[0], row = structuralEntry(wb, 0, "Insert", () => insertDelete(wb, 0, "row", 0, 1), true), pic = addPicture(wb, s, PNG, "png", at(1, 2));
    pic.undo(); row.undo(); row.redo(); pic.redo();
    const { wb: again } = save(wb);
    expect(shapesOf(again, again.sheets[0]).length).toBe(1);
  });
  test("a copy of the sheet has pictures of its own, which go with it", () => {
    const wb = blankWorkbook(), s = wb.sheets[0]; addPicture(wb, s, PNG, "png", at(1, 2));
    const copy = duplicateSheet(wb, 0, "Copy"); removeShape(wb, s, 0);
    expect([shapesOf(wb, s).length, shapesOf(wb, copy).length]).toEqual([0, 1]);
    const { pkg, wb: again } = save(wb);
    expect(again.sheets.map((x) => shapesOf(again, x).map((y) => y.media))).toEqual([[], ["xl/media/image1.png"]]);
    expect(pkg.has("xl/media/image1.png")).toBe(true); expect(drawingPart(again, again.sheets[0])).not.toBe(drawingPart(again, again.sheets[1]));
  });
});

describe("notes on cells", () => {
  const show = (wb: ReturnType<typeof blankWorkbook>, i = 0) => Array.from(notesOf(wb, wb.sheets[i]).values(), (n) => `${n.r},${n.c} ${n.author}|${n.text}`);
  test("written, changed, moved with the rows, saved, taken back", () => {
    const wb = blankWorkbook(), s = wb.sheets[0], steps = [setNote(wb, s, 4, 1, "a & b\nc"), setNote(wb, s, 1, 0, "first"), setNote(wb, s, 4, 1, "changed")];
    expect(show(wb)).toEqual(["1,0 |first", "4,1 |changed"]);
    const row = structuralEntry(wb, 0, "Insert", () => insertDelete(wb, 0, "row", 2, 1), true);
    expect(show(wb)).toEqual(["1,0 |first", "5,1 |changed"]);
    const { pkg, wb: again } = save(wb);
    expect(show(again)).toEqual(["1,0 |first", "5,1 |changed"]);
    expect(pkg.text(again.sheets[0].part)).toMatch(/<legacyDrawing [^>]*r:id="rId2"\/>/);
    const box = pkg.text("xl/drawings/vmlDrawing1.vml")!; expect([box.match(/<v:shape /g)!.length, /<x:Row>5<\/x:Row>/.test(box), /<x:Row>4<\/x:Row>/.test(box)]).toEqual([2, true, false]);
    expect(pkg.text("[Content_Types].xml")).toMatch(/Extension="vml"[\s\S]*comments1.xml/);
    row.undo(); for (const e of [...steps].reverse()) e.undo(); expect(show(wb)).toEqual([]);
    for (const e of steps.slice(0, 2)) e.redo(); expect(show(wb)).toEqual(["1,0 |first", "4,1 |a & b\nc"]);
    setNote(wb, s, 1, 0, null); const copy = duplicateSheet(wb, 0, "Copy"); void copy; expect([show(wb), show(wb, 1)]).toEqual([["4,1 |a & b\nc"], ["4,1 |a & b\nc"]]);
    expect(show(save(wb).wb, 1)).toEqual(["4,1 |a & b\nc"]);
  });
  test("those of Excel, with who wrote them, and conversations", () => {
    const T = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments", NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const wb = loadXlsx(make({ sheets: [{ name: "S", xml: '<sheetData/><legacyDrawing r:id="rId9"/>' }], extra: {
      "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/comments" Target="../comments1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/><Relationship Id="rId9" Type="${RT}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>`,
      "xl/comments1.xml": `<comments xmlns="${NS}"><authors><author>Ada</author><author>tc={1}</author></authors><commentList><comment ref="A1" authorId="0"><text><r><rPr><b/></rPr><t>Ada:</t></r><r><t xml:space="preserve">\nlook here</t></r></text></comment><comment ref="B2" authorId="1"><text><t>[Threaded comment]</t></text></comment></commentList></comments>`,
      "xl/threadedComments/threadedComment1.xml": `<ThreadedComments xmlns="${T}"><threadedComment ref="B2" personId="{p}" id="{1}"><text>why?</text></threadedComment><threadedComment ref="B2" personId="{q}" id="{2}" parentId="{1}"><text>so</text></threadedComment></ThreadedComments>`,
      "xl/persons/person.xml": `<personList xmlns="${T}"><person displayName="Ada" id="{p}"/><person displayName="Bo" id="{q}"/></personList>`,
      "xl/drawings/vmlDrawing1.vml": '<xml xmlns:v="v" xmlns:x="x"><v:shape id="_x0000_s1025"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape><v:shape id="_x0000_s1026"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>',
    } }), null), s = wb.sheets[0];
    expect(show(wb)).toEqual(["0,0 Ada|look here", "1,1 |Ada: why?\nBo: so"]);
    setNote(wb, s, 1, 1, null); setNote(wb, s, 0, 0, "seen");
    const { pkg, wb: again } = save(wb);
    expect(show(again)).toEqual(["0,0 Ada|seen"]);
    expect(pkg.text("xl/threadedComments/threadedComment1.xml")).not.toContain("<threadedComment ");
    expect(pkg.text("xl/drawings/vmlDrawing1.vml")!.match(/_s\d+/g)).toEqual(["_s1025"]);
  });
});
