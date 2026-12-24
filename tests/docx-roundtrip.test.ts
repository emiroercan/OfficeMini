// Opening a .docx and saving it must not change what the editor did not touch. Most tests type one
// "Q" into the paragraph (or cell) under test, which forces it through the patching writer instead
// of the verbatim one, and then compare the whole body with the original.
import { beforeAll, describe, expect, test } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { EditorState } from "prosemirror-state";
import { Node as PMNode } from "prosemirror-model";
import { CellSelection, addColumnAfter, addColumnBefore, deleteColumn, mergeCells, splitCell, TableMap, tableEditing } from "prosemirror-tables";
import { loadDocx, LoadedDoc } from "../src/docx/parse";
import { writeDocx } from "../src/docx/write";
import { schema } from "../src/schema";

beforeAll(() => { URL.createObjectURL ||= () => "blob:test/" + Math.random(); });

const OO = "http://schemas.openxmlformats.org/";
const DECLS = `xmlns:w="${OO}wordprocessingml/2006/main" xmlns:r="${OO}officeDocument/2006/relationships" xmlns:wp="${OO}drawingml/2006/wordprocessingDrawing" xmlns:a="${OO}drawingml/2006/main" xmlns:pic="${OO}drawingml/2006/picture" xmlns:mc="${OO}markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"`;
const REL = OO + "officeDocument/2006/relationships/";
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);

/** A small package around the given body XML. rId1 is a picture, rId2 a web link. */
function docx(body: string, sect = `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="${OO}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${OO}package/2006/relationships"><Relationship Id="rId1" Type="${REL}officeDocument" Target="word/document.xml"/></Relationships>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="${OO}package/2006/relationships"><Relationship Id="rId1" Type="${REL}image" Target="media/image1.png"/><Relationship Id="rId2" Type="${REL}hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`),
    "word/media/image1.png": PNG,
    "word/document.xml": strToU8(`<?xml version="1.0" encoding="UTF-8"?><w:document ${DECLS}><w:body>${body}${sect}</w:body></w:document>`),
  });
}
/** The document part's text after a save; `edit` changes the document in between. */
function save(bytes: Uint8Array, edit: (doc: PMNode, loaded: LoadedDoc) => PMNode = (d) => d): string {
  const loaded = loadDocx(bytes);
  return strFromU8(unzipSync(writeDocx(loaded, edit(loaded.doc, loaded)))["word/document.xml"]);
}
/** Type "Q" in front of `before`, with the table plugin running as it does in the app. */
const typeAt = (before: string) => (doc: PMNode): PMNode => {
  let at = -1;
  doc.descendants((n, pos) => { if (at < 0 && n.isText && n.text!.includes(before)) at = pos + n.text!.indexOf(before); return at < 0; });
  if (at < 0) throw new Error("not in the editor: " + before);
  const st = EditorState.create({ doc, plugins: [tableEditing()] });
  return st.apply(st.tr.insertText("Q", at)).doc;
};
/** Structure of an element, independent of namespace prefixes: name[attributes](children). */
function outline(e: Element): string {
  const at = Array.from(e.attributes).filter((a) => !a.name.startsWith("xmlns") && a.localName !== "space").map((a) => a.localName + "=" + a.value).sort();
  const kids = Array.from(e.children);
  const inner = kids.length ? kids.map(outline).join(" ") : e.textContent ? JSON.stringify(e.textContent) : "";
  return e.localName + (at.length ? "[" + at.join(",") + "]" : "") + (inner ? "(" + inner + ")" : "");
}
function body(documentXml: string): string {
  const d = new DOMParser().parseFromString(documentXml, "application/xml");
  const err = d.getElementsByTagName("parsererror")[0];
  if (err) throw new Error("not well-formed: " + err.textContent);
  return outline(d.documentElement.getElementsByTagName("w:body")[0]);
}
const original = (xml: string) => body(`<w:document ${DECLS}><w:body>${xml}</w:body></w:document>`).slice(5, -1);
const saved = (documentXml: string) => body(documentXml).slice(5, -1).replace(/ ?sectPr\((?!.* sectPr\().*\)$/, "").replace("Q", "");

/** The body comes back as it was, both untouched and after typing next to `at`. */
function keeps(xml: string, at: string, expected = xml) {
  expect(saved(save(docx(xml)))).toBe(original(xml));
  const out = save(docx(xml), typeAt(at));
  expect(body(out)).toContain("Q");
  expect(saved(out)).toBe(original(expected));
}

const p = (inner: string) => `<w:p>${inner}</w:p>`;
const r = (inner: string, rPr = "") => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}${inner}</w:r>`;
const t = (s: string) => `<w:t xml:space="preserve">${s}</w:t>`;
const extent = `<wp:extent cx="952500" cy="476250"/>`;
const picture = (ext = extent) => `<w:drawing><wp:inline>${ext}<wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="${OO}drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const shape = (inner: string) => `<w:drawing><wp:inline>${extent}<wp:docPr id="2" name="s"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>${inner}</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;

describe("inside an edited paragraph", () => {
  test("a link keeps its attributes, escaped", () => {
    keeps(p(`<w:hyperlink r:id="rId2" w:tooltip="Q&amp;A &lt;here&gt; &quot;now&quot;">${r(t("link"))}</w:hyperlink>${r(t("text"))}`).replace("Q&amp;A", "R&amp;D"), "text");
  });
  test("what stands in a link stays in the link", () => {
    keeps(p(`<w:hyperlink w:anchor="_Toc1">${r(t("Chapter"))}<w:bookmarkStart w:id="1" w:name="x"/><w:bookmarkEnd w:id="1"/>${r(`<w:br/>`)}${r(picture())}${r(`<w:fldChar w:fldCharType="begin"/>`)}${r(`<w:instrText>PAGEREF _Toc1</w:instrText>`)}${r(`<w:fldChar w:fldCharType="separate"/>`)}${r(t("7"))}${r(`<w:fldChar w:fldCharType="end"/>`)}</w:hyperlink>`), "apter");
  });
  test("a note reference inside a run does not duplicate the run's text", () => {
    keeps(p(r(t("before") + `<w:footnoteReference w:id="2"/>` + t("after"), `<w:b/>`)),
      "before", p(r(t("before"), `<w:b/>`) + r(`<w:footnoteReference w:id="2"/>`, `<w:b/>`) + r(t("after"), `<w:b/>`)));
  });
  test("shapes and lines stay inside a run", () => {
    keeps(p(r(t("text")) + r(`<w:pict><v:rect style="width:0;height:1.5pt" o:hr="t"/></w:pict>`, `<w:sz w:val="20"/>`)), "text");
    keeps(p(r(t("text")) + r(`<mc:AlternateContent><mc:Choice Requires="wps">${shape("<wps:spPr/>")}</mc:Choice><mc:Fallback><w:pict><v:rect style="width:10pt;height:10pt"/></w:pict></mc:Fallback></mc:AlternateContent>`)), "text");
  });
  test("an embedded object is not wrapped in a second run", () => {
    keeps(p(r(t("text")) + r(`<w:object w:dxaOrig="100" w:dyaOrig="100"><v:shape id="s1" style="width:50pt;height:20pt"><v:imagedata r:id="rId1"/></v:shape><o:OLEObject Type="Embed" ProgID="Equation.3" ShapeID="s1" r:id="rId1"/></w:object>`, `<w:position w:val="-10"/>`)), "text");
  });
  test("symbol characters stay symbols", () => {
    keeps(p(r(`<w:sym w:font="Wingdings" w:char="F028"/>`, `<w:sz w:val="40"/>`) + r(t("phone"))), "one");
    const bold = save(docx(p(r(`<w:sym w:font="Wingdings" w:char="F028"/>`) + r(t("phone")))), (doc) => EditorState.create({ doc }).tr.addMark(1, 3, schema.marks.rpr.create({ props: { b: true } })).doc);
    expect(saved(bold)).toContain("r(rPr(b bCs) sym[char=F028,font=Wingdings])");
  });
  test("alignment tabs and ruby text", () => {
    keeps(p(r(t("left")) + r(`<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>`) + r(t("right"))), "left", p(r(t("left") + `<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>` + t("right"))));
    keeps(p(r(t("text")) + r(`<w:ruby><w:rubyPr/><w:rt>${r(t("kan"))}</w:rt><w:rubyBase>${r(t("K"))}</w:rubyBase></w:ruby>`)), "text");
  });
  test("equations are kept, and show their text", () => {
    const xml = p(r(t("so ")) + `<m:oMath xmlns:m="${OO}officeDocument/2006/math"><m:r><m:t>E=mc</m:t></m:r></m:oMath>`);
    keeps(xml, "so");
    expect(loadDocx(docx(xml)).doc.child(0).child(1).attrs.text).toBe("E=mc");
  });
  test("breaks and pictures keep the run formatting they carry", () => {
    keeps(p(r(t("one"), `<w:sz w:val="40"/>`) + r(`<w:br/>`, `<w:sz w:val="40"/>`) + r(picture(), `<w:vanish/>`)), "one");
  });
  test("tracked insertions, moves and other wrappers", () => {
    keeps(p(r(t("old ")) + `<w:ins w:id="5" w:author="A &amp; B" w:date="2024-01-01T00:00:00Z">${r(t("inserted"), `<w:b/>`)}<w:del w:id="6" w:author="C">${r(`<w:delText>gone</w:delText>`)}</w:del></w:ins>`), "old");
    keeps(p(`<w:moveTo w:id="7" w:author="A">${r(t("moved"))}</w:moveTo>` + r(t("text"))), "text");
    keeps(p(`<w:smartTag w:uri="urn:x" w:element="place"><w:smartTagPr><w:attr w:name="a" w:val="b"/></w:smartTagPr>${r(t("Paris"))}</w:smartTag>` + r(t("text"))), "text");
    keeps(p(`<w:bdo w:val="rtl"><w:dir w:val="ltr">${r(t("abc"))}</w:dir></w:bdo>` + r(t("text"))), "text");
    keeps(p(`<w:hyperlink r:id="rId2"><w:ins w:id="8" w:author="A">${r(t("new"))}</w:ins>${r(t("link"))}</w:hyperlink>` + r(t("text"))), "text");
  });
  test("a field written as a single run ends there", () => {
    const f = r(`<w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/>${t("3")}<w:fldChar w:fldCharType="end"/>`);
    const xml = p(r(t("Page ")) + f + r(t(" of many")));
    keeps(xml, "Page");
    expect(loadDocx(docx(xml)).doc.textContent).toBe("Page  of many");
    // Word puts every run of a field that was inserted with tracking on in a w:ins of its own.
    const ins = (id: number, inner: string) => `<w:ins w:id="${id}" w:author="A">${r(inner)}</w:ins>`;
    keeps(p(ins(1, `<w:fldChar w:fldCharType="begin"/>`) + ins(2, `<w:instrText>PAGE</w:instrText>`) + ins(3, `<w:fldChar w:fldCharType="end"/>`) + r(t("rest"))), "est");
    // The end can also sit in a tracked insertion.
    const xml2 = p(r(`<w:fldChar w:fldCharType="begin"/>`) + `<w:ins w:id="1" w:author="A">${r(`<w:instrText>PAGE</w:instrText>`)}${r(`<w:fldChar w:fldCharType="end"/>`)}</w:ins>` + r(t("rest")));
    keeps(xml2, "rest");
  });
  test("a section break keeps its place in the paragraph properties", () => {
    keeps(p(`<w:pPr><w:keepNext/><w:sectPr><w:pgSz w:w="100" w:h="200"/></w:sectPr><w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange></w:pPr>${r(t("text"))}`), "text");
  });
  test("direct autospacing survives a change of the spacing", () => {
    const out = save(docx(p(`<w:pPr><w:spacing w:before="100" w:beforeAutospacing="0" w:after="100" w:afterAutospacing="0"/></w:pPr>${r(t("text"))}`)),
      (doc) => EditorState.create({ doc }).tr.setNodeMarkup(0, undefined, { ...doc.child(0).attrs, props: { ...doc.child(0).attrs.props, spBefore: 240 } }).doc);
    expect(saved(out)).toContain("spacing[after=100,afterAutospacing=0,before=240,beforeAutospacing=0]");
  });
});

describe("text boxes", () => {
  const box = (inner: string) => p(r(t("text")) + r(`<mc:AlternateContent><mc:Choice Requires="wps">${shape(`<wps:spPr/><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr/>`)}</mc:Choice><mc:Fallback><w:pict><v:shape style="width:75pt;height:37.5pt"><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>`, `<w:noProof/>`));
  test("dollar signs in the text are only text", () => { keeps(box(p(r(t("costs $&amp; or $$ or $' each")))), "text"); });
  test("two boxes in one drawing are not overwritten with the first", () => {
    const one = (s: string) => `<v:shape style="width:50pt;height:20pt"><v:textbox><w:txbxContent>${p(r(t(s)))}</w:txbxContent></v:textbox></v:shape>`;
    keeps(p(r(t("text")) + r(`<w:pict><v:group style="width:100pt;height:50pt">${one("first")}${one("second")}</v:group></w:pict>`)), "text");
  });
});

describe("content controls", () => {
  const sdt = (id: number, inner: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  test("one inside another", () => { keeps(sdt(1, p(r(t("title"))) + sdt(2, p(r(t("inner")))) + p(r(t("end")))) + p(r(t("after"))), "inner"); });
  test("a bookmark between its paragraphs does not split it", () => {
    keeps(sdt(1, `<w:bookmarkStart w:id="1" w:name="x"/>` + p(r(t("one"))) + `<w:bookmarkEnd w:id="1"/>` + p(r(t("two")))), "two");
  });
  test("cut in two, only one half keeps the id", () => {
    const out = save(docx(sdt(77, p(r(t("one"))) + p(r(t("two"))))), (doc) => EditorState.create({ doc }).tr.insert(doc.child(0).nodeSize, schema.nodes.paragraph.create(null, schema.text("between"))).doc);
    expect(out.match(/<w:sdt>/g)).toHaveLength(2);
    expect(out.match(/<w:id\b/g)).toHaveLength(1);
  });
  const tbl = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${inner}</w:tbl>`;
  const tc = (s: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(t(s)))}</w:tc>`;
  test("around table rows and cells, also nested (repeating sections)", () => {
    const xml = tbl(sdt(1, sdt(2, `<w:tr>${tc("one")}</w:tr>`) + sdt(3, `<w:tr>${sdt(4, tc("two"))}</w:tr>`)) + `<w:tr>${tc("three")}</w:tr>`) + p("");
    expect(loadDocx(docx(xml)).doc.textContent).toBe("onetwothree");
    for (const at of ["one", "two", "three"]) keeps(xml, at);
  });
});

describe("tables", () => {
  const tcPr = (w: number, more = "") => `<w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${more}</w:tcPr>`;
  const tc = (s: string, w = 1000, more = "") => `<w:tc>${tcPr(w, more)}${p(s ? r(t(s)) : "")}</w:tc>`;
  const tbl = (rows: string, grid = [1000, 1000], pr = "") => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${pr}</w:tblPr><w:tblGrid>${grid.map((g) => `<w:gridCol w:w="${g}"/>`).join("")}</w:tblGrid>${rows}</w:tbl>${p("")}`;
  const tr = (inner: string) => `<w:tr>${inner}</w:tr>`;

  test("typing in a cell does not resize the row's cells to an outdated grid", () => {
    keeps(tbl(tr(tc("a", 3000) + tc("b", 5000)) + tr(tc("c", 3000) + tc("d", 5000)), [4000, 4000]), "c");
  });
  test("cells without a width do not get one", () => { keeps(tbl(tr(["a", "b"].map((s) => `<w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr>${p(r(t(s)))}</w:tc>`).join(""))), "a"); });
  test("the hidden part of a merged cell keeps its formatting", () => {
    const cont = `<w:tc>${tcPr(1000, "<w:vMerge/>")}<w:p><w:pPr><w:spacing w:after="0"/><w:rPr><w:sz w:val="4"/></w:rPr></w:pPr></w:p></w:tc>`;
    keeps(tbl(tr(tc("a", 1000, `<w:vMerge w:val="restart"/>`) + tc("b")) + tr(cont + tc("c")) + tr(cont + tc("d"))), "b");
  });
  test("row exceptions and markers between rows and cells", () => {
    const xml = tbl(`<w:bookmarkStart w:id="1" w:name="x"/><w:tr><w:tblPrEx><w:tblCellMar><w:left w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr>${tc("a")}<w:commentRangeStart w:id="3"/>${tc("b")}<w:commentRangeEnd w:id="3"/></w:tr><w:bookmarkEnd w:id="1"/>` + tr(tc("c") + tc("d")));
    keeps(xml, "a");
    keeps(xml, "c");
  });
  test("borders the editor cannot show in full", () => {
    keeps(tbl(tr(tc("a") + tc("b")), undefined, `<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="4472C4" w:themeColor="accent1"/><w:start w:val="single" w:sz="4" w:space="0" w:color="auto" w:shadow="1"/></w:tblBorders>`), "a");
  });
  test("inserting a column inside a merged area keeps every row the same width", () => {
    const wide = (merge: string, s: string) => `<w:tc>${tcPr(2000, `<w:gridSpan w:val="2"/>${merge}`)}${p(s ? r(t(s)) : "")}</w:tc>`;
    const xml = tbl(tr(wide(`<w:vMerge w:val="restart"/>`, "a") + tc("b")) + tr(wide(`<w:vMerge/>`, "") + tc("c")) + tr(tc("d") + tc("e") + tc("f")), [1000, 1000, 1000]);
    const out = save(docx(xml), (doc) => {
      let at = 0;
      doc.descendants((n, pos) => { if (n.isText && n.text === "d") at = pos; return true; });
      const st = EditorState.create({ doc, plugins: [tableEditing()] });
      let next = st.apply(st.tr.setSelection(CellSelection.create(doc, at - 2)));
      addColumnAfter(next, (tr2) => { next = next.apply(tr2); });
      return next.doc;
    });
    const rows = new DOMParser().parseFromString(out, "application/xml").getElementsByTagName("w:tr");
    const width = (row: Element) => Array.from(row.getElementsByTagName("w:tc")).reduce((n, c) => n + parseInt(/gridSpan\[val=(\d+)\]/.exec(outline(c))?.[1] || "1", 10), 0);
    expect(Array.from(rows).map(width)).toEqual([4, 4, 4]);
  });
  test("markers next to the hidden part of a merged cell are kept", () => {
    const mark = (n: number) => `<w:bookmarkStart w:id="${n}" w:name="m${n}"/><w:bookmarkEnd w:id="${n}"/>`;
    const top = `<w:vMerge w:val="restart"/>`, hidden = tc("", 1000, "<w:vMerge/>");
    const xml = tbl(tr(tc("a", 1000, top) + tc("b", 1000, top) + tc("x") + tc("z", 1000, top)) + tr(hidden + mark(1) + hidden + mark(2) + tc("y") + mark(3) + hidden + mark(4)), [1000, 1000, 1000, 1000]);
    const kept = (doc: string) => [...doc.matchAll(/bookmarkStart w:id="(\d)"/g)].map((m) => m[1]);
    expect(kept(save(docx(xml), typeAt("a")))).toEqual(["1", "2", "3", "4"]);
    // A row in which every cell is hidden.
    expect(kept(save(docx(tbl(tr(tc("a", 1000, top) + tc("b", 1000, top)) + tr(hidden + mark(1) + hidden + mark(2)))), typeAt("a")))).toEqual(["1", "2"]);
  });
  /** Run a table command on the cells at these places of the table's grid; how many cells each saved row has. */
  const cellsAfter = (xml: string, from: number, to: number, command: typeof mergeCells) => {
    const out = save(docx(xml), (doc) => {
      const map = TableMap.get(doc.child(0)).map;
      let st = EditorState.create({ doc, plugins: [tableEditing()] });
      st = st.apply(st.tr.setSelection(CellSelection.create(doc, 1 + map[from], 1 + map[to])));
      expect(command(st, (tr2) => { st = st.apply(tr2); })).toBe(true);
      return st.doc;
    });
    return /<w:tbl>.*<\/w:tbl>/s.exec(out)![0].split("</w:tr>").slice(0, -1).map((x) => x.split("<w:tc>").length - 1);
  };
  test("deleting the column of a merged cell takes its hidden part along", () => {
    // The second row is itself unchanged by the deletion: the hidden cell is not part of it.
    const xml = tbl(tr(tc("a", 1000, `<w:vMerge w:val="restart"/>`) + tc("b") + tc("c")) + tr(tc("", 1000, "<w:vMerge/>") + tc("d") + tc("e")), [1000, 1000, 1000]);
    expect(cellsAfter(xml, 0, 0, deleteColumn)).toEqual([2, 2]);
  });
  test("a gap in front of a merged cell is filled", () => {
    // The gap of the short second row is one wide filler cell: split it, then merge its right half with "c".
    const xml = tbl(tr(tc("a") + tc("b") + tc("c")) + tr(tc("d")), [1000, 1000, 1000]);
    expect(cellsAfter(xml, 4, 4, (state, dispatch) => {
      let st = state;
      splitCell(st, (tr2) => { st = st.apply(tr2); });
      const map = TableMap.get(st.doc.child(0)).map;
      return mergeCells(st.apply(st.tr.setSelection(CellSelection.create(st.doc, 1 + map[2], 1 + map[5]))), (tr2) => {
        dispatch!(state.tr.replaceWith(0, state.doc.content.size, tr2.doc.content));
      });
    })).toEqual([3, 3]);
  });
  test("whole rows can be merged into one cell and saved", () => {
    const out = save(docx(tbl(tr(tc("a") + tc("b")) + tr(tc("c") + tc("d")))), (doc) => {
      const cells: number[] = [];
      doc.descendants((n, pos) => { if (n.type === schema.nodes.table_cell) cells.push(pos); return true; });
      let st = EditorState.create({ doc, plugins: [tableEditing()] });
      st = st.apply(st.tr.setSelection(CellSelection.create(doc, cells[0], cells[3])));
      mergeCells(st, (tr2) => { st = st.apply(tr2); });
      return st.doc;
    });
    const again = loadDocx(docx(/<w:tbl>.*<\/w:tbl>/s.exec(out)![0])).doc;
    expect(again.child(0).childCount).toBe(2);
    expect(again.child(0).child(0).child(0).attrs).toMatchObject({ colspan: 2, rowspan: 2 });
    expect(again.child(0).textContent).toBe("abcd");
  });
  test("a cell never ends with a table", () => {
    const xml = tbl(tr(`<w:tc>${tcPr(1000)}${tbl(tr(tc("in")), [1000])}</w:tc>` + tc("b")));
    const out = save(docx(xml), (doc) => { let at = 0; doc.descendants((n, pos, parent) => { if (n.type === schema.nodes.paragraph && parent!.type === schema.nodes.table_cell && !n.content.size && !at) at = pos; return true; }); return EditorState.create({ doc }).tr.delete(at, at + 2).doc; });
    expect(saved(out)).toMatch(/tbl\(.*in.*\)\) p\) tc/);
  });
  test("text typed into the gap before an indented row becomes a cell", () => {
    const xml = tbl(tr(tc("a") + tc("b")) + `<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="1000" w:type="dxa"/></w:trPr>${tc("c")}</w:tr>`);
    keeps(xml, "c");
    const out = save(docx(xml), (doc) => { let at = 0; doc.descendants((n, pos) => { if (n.type === schema.nodes.paragraph && !n.content.size && !at) at = pos + 1; return true; }); return EditorState.create({ doc }).tr.insertText("new", at).doc; });
    expect(out).not.toContain("gridBefore");
    expect(loadDocx(docx(/<w:tbl>.*<\/w:tbl>/s.exec(out)![0])).doc.textContent).toBe("abnewc");
    // A column inserted at the far left: the gap is now in the middle of the row.
    const wider = save(docx(xml), (doc) => {
      const st = EditorState.create({ doc, plugins: [tableEditing()] });
      let next = st.apply(st.tr.setSelection(CellSelection.create(doc, 2)));
      addColumnBefore(next, (tr2) => { next = next.apply(tr2); });
      return next.doc;
    });
    expect(loadDocx(docx(/<w:tbl>.*<\/w:tbl>/s.exec(wider)![0])).doc.child(0).child(1).child(2).textContent).toBe("c");
  });
  test("short rows are filled up in the editor, not in the file", () => {
    const xml = tbl(tr(tc("a") + tc("b", 1000, `<w:vMerge w:val="restart"/>`)) + tr(tc("c")));
    const row = loadDocx(docx(xml)).doc.child(0).child(1);
    expect(row.childCount).toBe(2);
    keeps(xml, "c", tbl(tr(tc("a") + tc("b", 1000, "")) + tr(tc("c"))).replace(tc("b", 1000, ""), tc("b", 1000, `<w:vMerge w:val="restart"/>`)));
  });
  test("a table without a grid is laid out from its cell widths", () => {
    const xml = `<w:tbl><w:tblPr/>${tr(tc("a", 1500) + tc("b", 4500))}</w:tbl>${p("")}`;
    expect(loadDocx(docx(xml)).doc.child(0).attrs.grid).toEqual([1500, 4500]);
  });
});

describe("page setup", () => {
  const margins = (top: number) => `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="${top}" w:right="1000" w:bottom="1000" w:left="1000"/><w:titlePg w:val="0"/></w:sectPr>`;
  test("is written back as it was", () => {
    const out = save(docx(p(r(t("text"))), margins(-1417)), typeAt("text"));
    expect(body(out)).toContain("sectPr(pgSz[h=16838,w=11906] pgMar[bottom=1000,left=1000,right=1000,top=-1417] titlePg[val=0])");
    expect(body(save(docx(p(r(t("text"))), "")))).toBe('body(p(r(t("text"))))');
  });
  test("changes only what the dialog changed", () => {
    const out = save(docx(p(r(t("text"))), margins(-1417)), (doc) => schema.nodes.doc.create({ sect: { ...doc.attrs.sect, marL: 500, orient: "landscape" } }, doc.content));
    expect(body(out)).toContain("sectPr(pgSz[h=16838,orient=landscape,w=11906] pgMar[bottom=1000,left=500,right=1000,top=-1417] titlePg[val=0])");
  });
  test("of a file that has none is written in full once it is changed", () => {
    const out = save(docx(p(r(t("text"))), ""), (doc) => schema.nodes.doc.create({ sect: { ...doc.attrs.sect, marL: 500 } }, doc.content));
    expect(body(out)).toMatch(/sectPr\(pgMar\[bottom=\d+,footer=\d+,gutter=0,header=\d+,left=500,right=\d+,top=\d+\]\)\)$/);
  });
  test("a switched-off title page is off", () => {
    expect(loadDocx(docx(p(""), margins(1))).doc.attrs.sect.titlePg).toBe(false);
  });
});

describe("pictures", () => {
  test("one without a size is not given one", () => { keeps(p(r(t("text")) + r(picture(`<wp:extent cx="0" cy="0"/>`))), "text"); });
  test("resizing works whatever the order of the attributes", () => {
    const out = save(docx(p(r(picture(`<wp:extent cy="476250" cx="952500"/>`)))), (doc) => EditorState.create({ doc }).tr.setNodeMarkup(1, undefined, { ...doc.child(0).child(0).attrs, w: 200, h: 100 }).doc);
    expect(out).toContain(`<wp:extent cy="952500" cx="1905000"/>`);
  });
});
