// Tables and pictures of a document: what is done with them, and how it is written.
import { beforeEach, describe, expect, it } from "vitest";
import { Command, EditorState, TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import { Node as PMNode } from "prosemirror-model";
import { strToU8, unzipSync, zipSync, strFromU8 } from "fflate";
import { loadDocx, LoadedDoc } from "../src/docx/parse";
import { writeDocx } from "../src/docx/write";
import { blankDocxBytes } from "../src/docx/template";
import { schema } from "../src/schema";
import * as T from "../src/editor/tables";

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
let loaded: LoadedDoc, state: EditorState;
function open(body: string) {
  const files = unzipSync(blankDocxBytes());
  files["word/document.xml"] = strToU8(`<w:document ${NS}><w:body>${body}<w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);
  loaded = loadDocx(zipSync(files)); state = EditorState.create({ doc: loaded.doc });
}
const written = () => strFromU8(unzipSync(writeDocx(loaded, state.doc))["word/document.xml"]);
const run = (c: Command) => c(state, (tr) => { state = state.apply(tr); });
const cells = () => { const out: { pos: number; node: PMNode }[] = []; state.doc.descendants((node, pos) => { if (node.type === schema.nodes.table_cell) out.push({ pos, node }); }); return out; };
const into = (i: number, to = i) => { const c = cells(); state = state.apply(state.tr.setSelection(i === to ? TextSelection.create(state.doc, c[i].pos + 2) : CellSelection.create(state.doc, c[i].pos, c[to].pos) as any)); };
const text = () => { const rows: string[] = []; state.doc.child(0).forEach((r) => { const c: string[] = []; r.forEach((x) => c.push(x.textContent)); rows.push(c.join("|")); }); return rows; };
const tc = (s: string, pr = "", rPr = "") => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr>${s ? `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t>${s}</w:t></w:r>` : ""}</w:p></w:tc>`;
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => (r.startsWith("<w:tr") ? r : `<w:tr>${r}</w:tr>`)).join("")}</w:tbl>`;
const rowXml = (xml: string, i: number) => xml.match(/<w:tr>[\s\S]*?<\/w:tr>/g)![i];

describe("tables", () => {
  beforeEach(() => open(tbl(`<w:tr><w:trPr><w:trHeight w:val="600"/><w:tblHeader/></w:trPr>${tc("Name", "", "<w:b/>")}${tc("Price", "", "<w:b/>")}</w:tr>`, tc("Tea", '<w:shd w:val="clear" w:color="auto" w:fill="FFEE00"/><w:vAlign w:val="center"/>', '<w:sz w:val="40"/>') + tc("12,50"), tc("bun") + tc("9"), tc("Coffee") + tc("100"))));

  it("a new row looks like the one it was made from, without its text and without being a header", () => {
    into(2); run(T.addRowAfter);
    expect(text()).toEqual(["Name|Price", "Tea|12,50", "|", "bun|9", "Coffee|100"]);
    const xml = rowXml(written(), 2);
    expect(xml).toContain('w:fill="FFEE00"'); expect(xml).toContain('<w:vAlign w:val="center"/>'); expect(xml.match(/<w:jc w:val="center"\/>/g)).toHaveLength(2); expect(xml.match(/<w:tcW w:w="3000"/g)).toHaveLength(2);
    expect((cells()[4].node.firstChild!.attrs.props as any).rPr).toMatchObject({ size: 40 });
    into(0); run(T.addRowAfter);
    const second = rowXml(written(), 1); expect(second).toContain('<w:trHeight w:val="600"'); expect(second).not.toContain("tblHeader");
    into(0); run(T.addRowBefore); expect(text()[0]).toBe("|");
  });
  it("a new column does too, and the table still fits on the page", () => {
    into(2); run(T.addColumnAfter);
    expect(text()).toEqual(["Name||Price", "Tea||12,50", "bun||9", "Coffee||100"]);
    const xml = written(); expect(rowXml(xml, 1).match(/w:fill="FFEE00"/g)).toHaveLength(2);
    expect(xml.match(/<w:gridCol w:w="(\d+)"/g)).toHaveLength(3);
    expect(Array.from(xml.matchAll(/<w:gridCol w:w="(\d+)"/g), (m) => +m[1]).reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(9400);
  });
  it("a new row beside merged cells", () => {
    open(tbl(`<w:tr>${tc("a", '<w:vMerge w:val="restart"/>')}${tc("b")}</w:tr>`, `<w:tr>${tc("", "<w:vMerge/>")}${tc("c")}</w:tr>`, `<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr>`));
    into(1); run(T.addRowAfter); expect(text()).toEqual(["a|b", "", "c", ""]);
    const wide = cells().length - 1; into(wide); run(T.addRowAfter); expect(state.doc.child(0).lastChild!.childCount).toBe(2);
    open(strFromU8(unzipSync(writeDocx(loaded, state.doc))["word/document.xml"]).match(/<w:tbl>[\s\S]*<\/w:tbl>/)![0]); expect(text()).toEqual(["a|b", "", "c", "", "|"]);
  });
  it("rows change places and are sorted, the first one stays on top", () => {
    into(4); expect(run(T.moveRow(-1))).toBe(true); expect(text()).toEqual(["Name|Price", "bun|9", "Tea|12,50", "Coffee|100"]);
    expect(state.selection.$from.parent.textContent).toBe("bun");
    run(T.moveRow(1)); into(3); run(T.sortRows(false)); expect(text()).toEqual(["Name|Price", "bun|9", "Tea|12,50", "Coffee|100"]);
    into(3); run(T.sortRows(true)); expect(text()).toEqual(["Name|Price", "Coffee|100", "Tea|12,50", "bun|9"]);
    into(2); run(T.sortRows(false)); expect(text().slice(1).map((r) => r.split("|")[0])).toEqual(["bun", "Coffee", "Tea"]);
    into(0); expect(T.moveRow(-1)(state)).toBe(false);
  });
  it("sizes and lines reach the file", () => {
    into(2); run(T.setCellSize(100, 50));
    let xml = written(); expect(xml).toContain('<w:gridCol w:w="1500"/><w:gridCol w:w="3000"/>'); expect(rowXml(xml, 1)).toContain('<w:trHeight w:val="750" w:hRule="atLeast"/>');
    run(T.distributeColumns); expect(written()).toContain('<w:gridCol w:w="2250"/><w:gridCol w:w="2250"/>');
    into(2, 5); run(T.setCellBorders("outside")); xml = written();
    const sides = (i: number) => Array.from((xml.match(/<w:tc>[\s\S]*?<\/w:tc>/g)![i].match(/<w:tcBorders>[\s\S]*?<\/w:tcBorders>/) || [""])[0].matchAll(/<w:(top|left|bottom|right) w:val="(\w+)"/g), (m) => m[1] + ":" + m[2]).join(" ");
    expect([2, 3, 4, 5].map(sides)).toEqual(["top:single left:single", "top:single right:single", "left:single bottom:single", "bottom:single right:single"]);
    expect([0, 6].map(sides)).toEqual(["bottom:single", "top:single"]);
    into(2); run(T.setCellBorders("none")); xml = written(); expect(sides(2)).toBe("top:nil left:nil bottom:nil right:nil"); expect(sides(0)).toBe("bottom:nil");
  });
  it("nothing changes in the file when nothing was done", () => { const before = written(); into(2); expect(written()).toBe(before); });
});

describe("pictures", () => {
  it("other edges, another picture and another description reach the file, the rest stays", () => {
    open('<w:p><w:r><w:drawing><wp:inline distT="0"><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="x" descr="old"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="x"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId99"><a:extLst><a:ext uri="svg"/></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="952500" cy="952500"/></a:xfrm><a:ln w="9525"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>');
    const edit = (patch: object, edited: object) => { let pos = -1; state.doc.descendants((n, p) => { if (n.type === schema.nodes.image) pos = p; }); const n = state.doc.nodeAt(pos)!; state = state.apply(state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...patch, edited: { ...(n.attrs.edited || {}), ...edited } })); };
    edit({ crop: { l: 0.1, t: 0, r: 0, b: 0.25 }, w: 90, h: 75 }, { crop: true });
    let xml = written(); expect(xml).toMatch(/<\/a:blip><a:srcRect l="10000" b="25000"\/><a:stretch>/); expect(xml).toContain('<wp:extent cx="857250" cy="714375"/>'); expect(xml).toContain(':embed="rId99"');
    edit({ crop: null, alt: "a & b", media: { bytes: new Uint8Array([1, 2, 3]), ext: "png" }, rId: null }, { crop: true, alt: true, media: true });
    xml = written(); expect(xml).not.toContain("srcRect"); expect(xml).toContain('descr="a &amp; b"'); expect(xml).not.toContain("rId99"); expect(xml).not.toContain("svg"); expect(xml).toContain('<a:ln w="9525"/>');
    const files = unzipSync(writeDocx(loaded, state.doc)), id = /:embed="(\w+)"/.exec(xml)![1]; expect(strFromU8(files["word/_rels/document.xml.rels"])).toMatch(new RegExp(`Id="${id}"[^>]*media/image`));
  });
});
