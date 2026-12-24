// The package around the document (relationships, content types, media, numbering), several saves
// in a row, and less common but legal input files.
import { beforeAll, describe, expect, test } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { EditorState } from "prosemirror-state";
import { Node as PMNode } from "prosemirror-model";
import { loadDocx, LoadedDoc } from "../src/docx/parse";
import { writeDocx } from "../src/docx/write";
import { blankDocxBytes } from "../src/docx/template";
import { ctx } from "../src/docx/styles";
import { paragraphStyle, schema } from "../src/schema";

let urls = 0;
beforeAll(() => { URL.createObjectURL = () => "blob:test/" + ++urls; });

const OO = "http://schemas.openxmlformats.org/";
const W = `xmlns:w="${OO}wordprocessingml/2006/main" xmlns:r="${OO}officeDocument/2006/relationships"`;
const REL = OO + "officeDocument/2006/relationships/";
const MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const PNG = (n: number, size = 8) => { const b = new Uint8Array(size).fill(n); b.set([0x89, 0x50, 0x4e, 0x47]); return b; };
const p = (text: string, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r><w:t>${text}</w:t></w:r></w:p>`;

type Parts = Record<string, string | Uint8Array>;
function docx(body: string, parts: Parts = {}): Uint8Array {
  const all: Parts = {
    "[Content_Types].xml": `<Types xmlns="${OO}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="${OO}package/2006/relationships"><Relationship Id="rId1" Type="${REL}officeDocument" Target="word/document.xml"/></Relationships>`,
    "word/document.xml": `<w:document ${W}><w:body>${body}</w:body></w:document>`,
    ...parts,
  };
  return zipSync(Object.fromEntries(Object.entries(all).map(([n, d]) => [n, typeof d === "string" ? strToU8(d) : d])));
}
const rels = (inner: string) => `<Relationships xmlns="${OO}package/2006/relationships">${inner}</Relationships>`;
const unzip = (bytes: Uint8Array) => { const parts = unzipSync(bytes); return { parts, names: Object.keys(parts), text: (n: string) => strFromU8(parts[n]) }; };
const type = (doc: PMNode, s: string, at = 1) => EditorState.create({ doc }).tr.insertText(s, at).doc;
const image = (bytes: Uint8Array, ext = "png") => schema.nodes.image.create({ src: "blob:new", w: 10, h: 10, name: "pic", alt: "pic", media: { ext, bytes }, ext, origW: 10, origH: 10 });
const insert = (doc: PMNode, node: PMNode, at = 1) => EditorState.create({ doc }).tr.insert(at, node).doc;
const linked = (doc: PMNode, href: string) => EditorState.create({ doc }).tr.addMark(1, 3, schema.marks.link.create({ href })).doc;
/** Ids in the document that the relationships part does not have, and ids it has twice. */
function brokenRels(bytes: Uint8Array): string[] {
  const z = unzip(bytes), ids = [...z.text("word/_rels/document.xml.rels").matchAll(/\sId="([^"]*)"/g)].map((m) => m[1]);
  const used = [...z.text("word/document.xml").matchAll(/\s\w+:(?:id|embed|link)="(rId[^"]*)"/g)].map((m) => m[1]);
  new DOMParser().parseFromString(z.text("word/_rels/document.xml.rels"), "application/xml").querySelectorAll("parsererror").forEach(() => used.push("not well-formed"));
  return [...used.filter((i) => !ids.includes(i)), ...ids.filter((i, n) => ids.indexOf(i) !== n)];
}
const media = (bytes: Uint8Array) => unzip(bytes).names.filter((n) => n.startsWith("word/media/"));

describe("saving more than once", () => {
  test("an inserted picture and link are stored once, however often the file is saved", () => {
    let loaded = loadDocx(docx(p("text")));
    const doc = linked(insert(insert(loaded.doc, image(PNG(1))), image(PNG(1))), "https://example.com/?a=1&b=2");
    const first = writeDocx(loaded, doc);
    expect(media(first)).toEqual(["word/media/image1.png"]);
    expect(writeDocx(loaded, doc)).toEqual(first);
    // The app reloads the written package after each save and goes on with the nodes on screen.
    for (let i = 0; i < 3; i++) loaded = { ...loadDocx(writeDocx(loaded, doc)), doc };
    const last = writeDocx(loaded, doc);
    expect(media(last)).toHaveLength(1);
    expect(unzip(last).text("word/_rels/document.xml.rels").match(/<Relationship /g)).toHaveLength(2);
  });
  test("a save that failed on disk does not leave duplicate relationship ids behind", () => {
    const loaded = loadDocx(docx(p("text")));
    writeDocx(loaded, linked(loaded.doc, "https://one.example/")); // written, but the disk said no
    const again = writeDocx(loaded, insert(linked(loaded.doc, "https://two.example/"), image(PNG(2))));
    expect(brokenRels(again)).toEqual([]);
  });
  test("a new picture never takes the name of a large one that is still compressed", () => {
    const big = PNG(7, 500_000);
    const loaded = loadDocx(docx(p("text"), { "word/media/image1.png": big, "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="${REL}image" Target="media/image1.png"/>`) }));
    expect(loaded.pkg.isDeferred("word/media/image1.png")).toBe(true);
    const out = writeDocx(loaded, insert(loaded.doc, image(PNG(1))));
    expect(media(out).sort()).toEqual(["word/media/image1.png", "word/media/image2.png"]);
    expect(unzip(out).parts["word/media/image1.png"]).toEqual(big);
  });
  test("paragraphs below an inserted one stay as they were, save after save", () => {
    const body = p("one") + `<w:p><w:ins w:id="1" w:author="A"><w:r><w:t>two</w:t></w:r></w:ins><w:r><w:sym w:font="Wingdings" w:char="F028"/></w:r></w:p>`;
    let loaded = loadDocx(docx(body));
    const doc = insert(loaded.doc, schema.nodes.paragraph.create(null, schema.text("new")), 0);
    for (let i = 0; i < 3; i++) {
      const out = writeDocx(loaded, doc);
      expect(unzip(out).text("word/document.xml")).toMatch(/<w:ins [^>]*><w:r><w:t[^>]*>two<\/w:t><\/w:r><\/w:ins><w:r><w:sym /);
      loaded = { ...loadDocx(out), doc };
    }
  });
});

describe("relationships and content types", () => {
  test("links with & $ and spaces, into a relationships part that is empty", () => {
    const loaded = loadDocx(docx(p("text"), { "word/_rels/document.xml.rels": `<Relationships xmlns="${OO}package/2006/relationships"/>` }));
    const out = writeDocx(loaded, linked(loaded.doc, "https://example.com/a b?price=$&x=$$1"));
    expect(brokenRels(out)).toEqual([]);
    const re = loadDocx(out);
    expect(re.doc.child(0).child(0).marks[0].attrs.href).toBe("https://example.com/a%20b?price=$&x=$$1");
  });
  test("a link to a place in the document is not an external one", () => {
    const loaded = loadDocx(docx(p("text")));
    const out = unzip(writeDocx(loaded, linked(loaded.doc, "#chapter")));
    expect(out.text("word/document.xml")).toContain(`<w:hyperlink w:anchor="chapter"`);
  });
  test("a picture type that is already declared is not declared again", () => {
    const loaded = loadDocx(docx(p("text"), { "[Content_Types].xml": `<Types xmlns="${OO}package/2006/content-types"><Default ContentType="image/png" Extension="png"/><Default ContentType="application/xml" Extension="xml"/><Override ContentType="${MAIN}" PartName="/word/document.xml"/></Types>` }));
    const ct = unzip(writeDocx(loaded, insert(loaded.doc, image(PNG(1))))).text("[Content_Types].xml");
    expect(ct.match(/image\/png/g)).toHaveLength(1);
  });
  test("drawing ids are unique also when the name comes first, and stay in range", () => {
    const pic = (at: string) => `<w:r><w:drawing><wp:inline xmlns:wp="${OO}drawingml/2006/wordprocessingDrawing"><wp:docPr ${at}/></wp:inline></w:drawing></w:r>`;
    const loaded = loadDocx(docx(`<w:p>${pic(`name="a" id="1"`)}${pic(`id="2147483647" name="b"`)}</w:p>`));
    const xml = unzip(writeDocx(loaded, insert(loaded.doc, image(PNG(1))))).text("word/document.xml");
    const ids = [...xml.matchAll(/docPr\b[^>]*?\sid="(\d+)"/g)].map((m) => +m[1]);
    expect(new Set(ids).size).toBe(3);
    expect(Math.max(...ids)).toBeLessThan(2 ** 31);
  });
  test("a picture copied inside the document is saved with the original's data", () => {
    const loaded = loadDocx(docx(p("text"), { "word/media/image1.png": PNG(5), "word/_rels/document.xml.rels": rels(`<Relationship Id="rId9" Type="${REL}image" Target="media/image1.png"/>`) }));
    // What the clipboard leaves of it: address and size.
    const copy = schema.nodes.image.create({ src: loaded.media.get("rId9")!.url, w: 20, h: 20 });
    expect(unzip(writeDocx(loaded, insert(loaded.doc, copy))).text("word/document.xml")).toContain(`r:embed="rId9"`);
    const web = schema.nodes.image.create({ src: "https://example.com/x.png", w: 20, h: 20 });
    const out = writeDocx(loaded, insert(loaded.doc, web));
    expect(unzip(out).text("word/document.xml")).toMatch(/<a:blip r:link="rId\d+"/);
    expect(brokenRels(out)).toEqual([]);
  });
  test("a template saved as a document is declared as one, without its macros", () => {
    const loaded = loadDocx(docx(p("text"), {
      "[Content_Types].xml": `<Types xmlns="${OO}package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/><Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/></Types>`,
      "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`), "word/vbaProject.bin": PNG(1), "word/vbaData.xml": "<a/>",
    }));
    const same = unzip(writeDocx(loaded, loaded.doc, "docm"));
    expect(same.names).toContain("word/vbaProject.bin");
    const out = unzip(writeDocx(loaded, loaded.doc, "docx"));
    expect(out.text("[Content_Types].xml")).toContain(MAIN);
    expect(out.names.join() + out.text("[Content_Types].xml") + out.text("word/_rels/document.xml.rels")).not.toMatch(/vba/i);
  });
});

describe("numbering", () => {
  const withList = (loaded: LoadedDoc) => { const numId = ctx.createList("bullet"); return { numId, doc: EditorState.create({ doc: loaded.doc }).tr.setNodeMarkup(0, undefined, { ...loaded.doc.child(0).attrs, props: { numId, ilvl: 0 } }).doc }; };
  const NUM = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
  test("a new list is stored whatever the numbering part looks like", () => {
    for (const xml of [null, `<w:numbering ${W}/>`, `<n:numbering xmlns:n="${OO}wordprocessingml/2006/main"><n:abstractNum n:abstractNumId="0"/><n:num n:numId="1"><n:abstractNumId n:val="0"/></n:num><n:numIdMacAtCleanup n:val="1"/></n:numbering>`]) {
      const loaded = loadDocx(docx(p("text"), xml === null ? {} : {
        "word/numbering.xml": xml, "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="${REL}numbering" Target="numbering.xml"/>`),
        "[Content_Types].xml": `<Types xmlns="${OO}package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}"/><Override PartName="/word/numbering.xml" ContentType="${NUM}"/></Types>`,
      }));
      const { numId, doc } = withList(loaded);
      const bytes = writeDocx(loaded, doc), out = unzip(bytes);
      expect(out.text("[Content_Types].xml").split(NUM)).toHaveLength(2);
      expect(out.text("word/_rels/document.xml.rels").match(/numbering"/g)).toHaveLength(1);
      const order = Array.from(new DOMParser().parseFromString(out.text("word/numbering.xml"), "application/xml").documentElement.children).map((c) => c.localName);
      expect(order).toEqual(xml?.includes("Mac") ? ["abstractNum", "abstractNum", "num", "num", "numIdMacAtCleanup"] : ["abstractNum", "num"]);
      loadDocx(bytes);
      expect(ctx.isBulletList(numId)).toBe(true);
    }
  });
  test("indents: the style that brings the numbering beats its level, other styles do not", () => {
    loadDocx(docx(p("x"), {
      "word/styles.xml": `<w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="N"/><w:style w:type="paragraph" w:styleId="H"><w:basedOn w:val="N"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="L"><w:pPr><w:ind w:left="99"/></w:pPr></w:style></w:styles>`,
      "word/numbering.xml": `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:pPr><w:ind w:left="432" w:hanging="432"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    }));
    expect(ctx.effectivePara({ pStyle: "H" }, null, false).pPr).toMatchObject({ indLeft: 0, indHanging: null, indFirstLine: 0 });
    expect(ctx.effectivePara({ pStyle: "L", numId: 1, ilvl: 0 }, null, false).pPr).toMatchObject({ indLeft: 432, indHanging: 432 });
  });
});

describe("fields over several paragraphs", () => {
  const chr = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
  const toc = `<w:p>${chr("begin")}<w:r><w:instrText>TOC</w:instrText></w:r>${chr("separate")}<w:r><w:t>first</w:t></w:r></w:p>` + p("second") + `<w:p>${chr("end")}</w:p>` + p("after");
  const kinds = (bytes: Uint8Array) => [...unzip(bytes).text("word/document.xml").matchAll(/fldCharType="(\w+)"|<w:t[^>]*>(\w+)/g)].map((m) => m[1] || m[2]).join(" ");
  test("deleting the last or first paragraph of a table of contents leaves whole fields", () => {
    const loaded = loadDocx(docx(toc));
    const at = (i: number) => { let n = 0; for (let k = 0; k < i; k++) n += loaded.doc.child(k).nodeSize; return n; };
    const without = (i: number) => writeDocx(loaded, EditorState.create({ doc: loaded.doc }).tr.delete(at(i), at(i + 1)).doc);
    expect(kinds(writeDocx(loaded, loaded.doc))).toBe("begin separate first second end after");
    expect(kinds(without(2))).toBe("begin separate first end second after");
    expect(kinds(without(0))).toBe("second after");
  });
});

describe("less common files", () => {
  test("another prefix for the main namespace can be edited and saved", () => {
    const ns0 = `<ns0:document xmlns:ns0="${OO}wordprocessingml/2006/main"><ns0:body><ns0:p ns0:x="a&amp;b"><ns0:r><ns0:t>one</ns0:t></ns0:r></ns0:p><ns0:p/></ns0:body></ns0:document>`;
    const loaded = loadDocx(docx("", { "word/document.xml": ns0 }));
    const re = loadDocx(writeDocx(loaded, type(loaded.doc, "Q")));
    expect(re.doc.textContent).toBe("Qone");
  });
  test("a document part in the root of the package, without styles", () => {
    const loaded = loadDocx(zipSync({
      "[Content_Types].xml": strToU8(`<Types xmlns="${OO}package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`),
      "_rels/.rels": strToU8(rels(`<Relationship Id="rId1" Type="${REL}officeDocument" Target="/document.xml"/>`)),
      "_rels/document.xml.rels": strToU8(rels(`<Relationship Id="rId1" Type="${REL}hyperlink" Target="https://example.com/" TargetMode="External"/>`)),
      "document.xml": strToU8(`<w:document ${W}><w:body><w:p><w:hyperlink r:id="rId1"><w:r><w:t>text</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`),
    }));
    expect(loaded.doc.child(0).child(0).marks[0].attrs.href).toBe("https://example.com/");
    expect(paragraphStyle(loaded.doc.child(0)).css).toContain('font-family:"Times New Roman"');
    const out = unzip(writeDocx(loaded, insert(loaded.doc, image(PNG(1)))));
    expect(out.names.sort()).toEqual(["[Content_Types].xml", "_rels/.rels", "_rels/document.xml.rels", "document.xml", "media/image1.png"]);
    expect(out.text("_rels/document.xml.rels").match(/<Relationship /g)).toHaveLength(2);
  });
  test("strict files open, and are saved the usual way", () => {
    const S = "http://purl.oclc.org/ooxml/";
    const loaded = loadDocx(docx("", {
      "_rels/.rels": rels(`<Relationship Id="rId1" Type="${S}officeDocument/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="${S}officeDocument/relationships/extendedProperties" Target="docProps/app.xml"/>`),
      "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="${S}officeDocument/relationships/styles" Target="s.xml"/>`),
      "word/s.xml": `<w:styles xmlns:w="${S}wordprocessingml/main"><w:style w:type="paragraph" w:default="1" w:styleId="N"><w:pPr><w:spacing w:after="8pt"/></w:pPr><w:rPr><w:sz w:val="12pt"/></w:rPr></w:style></w:styles>`,
      "word/document.xml": `<w:document xmlns:w="${S}wordprocessingml/main" xmlns:r="${S}officeDocument/relationships" w:conformance="strict"><w:body>${p("text")}<w:tbl><w:tblPr><w:tblW w:w="50%" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="72pt"/></w:tblGrid><w:tr><w:tc>${p("cell")}</w:tc></w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="612pt" w:h="11in"/></w:sectPr></w:body></w:document>`,
    }));
    expect(loaded.doc.textContent).toBe("textcell");
    expect(loaded.doc.attrs.sect).toMatchObject({ pgW: 12240, pgH: 15840 });
    expect(loaded.doc.child(1).attrs).toMatchObject({ grid: [1440], props: { width: { w: 2500, type: "pct" } } });
    expect(paragraphStyle(loaded.doc.child(0))).toMatchObject({ pPr: { spAfter: 160 }, rPr: { size: 24 } });
    const out = unzip(writeDocx(loaded, type(loaded.doc, "Q")));
    expect(["_rels/.rels", "word/_rels/document.xml.rels", "word/s.xml", "word/document.xml"].map(out.text).join()).not.toMatch(/purl|strict/);
    expect(out.text("_rels/.rels")).toContain(REL + "extended-properties");
  });
  test("white space in the XML around text is not part of it", () => {
    const loaded = loadDocx(docx(`<w:p><w:r><w:t>\n  one\n  two </w:t></w:r><w:r><w:t xml:space="preserve"> three </w:t></w:r></w:p>`));
    expect(loaded.doc.textContent).toBe("one   two three ");
  });
  test("an absurd column span does not hang", () => {
    const loaded = loadDocx(docx(`<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2000000000"/></w:tcPr>${p("a")}</w:tc></w:tr></w:tbl><w:p/>`));
    expect(loaded.doc.textContent).toBe("a");
  });
  test("a switched-off setting is off, and fonts for other scripts do not change Latin text", () => {
    loadDocx(docx(p("x"), { "word/settings.xml": `<w:settings ${W}><w:evenAndOddHeaders w:val="0"/></w:settings>` }));
    expect(ctx.evenOddHeaders).toBe(false);
    const run = loadDocx(docx(`<w:p><w:r><w:rPr><w:rFonts w:cs="Arial" w:eastAsia="Arial"/></w:rPr><w:t>x</w:t></w:r></w:p>`)).doc.child(0).child(0);
    expect(run.marks[0].attrs.props.font).toBeUndefined();
  });
});

describe("the editor side", () => {
  test("the built-in styles list their properties in the order Word asks for", () => {
    // Only what the template uses, in the order of CT_PPr / CT_RPr.
    const order = ["keepNext", "keepLines", "pBdr", "shd", "spacing", "ind", "contextualSpacing", "jc", "outlineLvl"];
    const styles = new DOMParser().parseFromString(unzip(blankDocxBytes()).text("word/styles.xml"), "application/xml");
    for (const pPr of Array.from(styles.getElementsByTagName("w:pPr"))) {
      const at = Array.from(pPr.children).map((c) => order.indexOf(c.localName));
      expect(at).toEqual([...at].sort((a, b) => a - b));
      expect(at).not.toContain(-1);
    }
  });
  test("formatting added to text that has some in the file shows", () => {
    const xml = `<w:rPr><w:sz w:val="28"/></w:rPr>`;
    const css = (props: object) => (schema.marks.rpr.spec.toDOM!(schema.marks.rpr.create({ xml, props }), true) as any)[1].style as string;
    expect(css({ size: 28 })).not.toContain("bold");
    expect(css({ size: 28, b: true })).toContain("font-weight:bold");
  });
  test("a new document is written with its page setup", () => {
    const loaded = loadDocx(blankDocxBytes());
    const doc = schema.nodes.doc.create(null, schema.nodes.paragraph.create(null, schema.text("from Markdown")));
    expect(unzip(writeDocx(loaded, doc)).text("word/document.xml")).toMatch(/<w:sectPr><w:pgSz w:w="11906" w:h="16838"\/><w:pgMar w:top="1417"/);
  });
});
