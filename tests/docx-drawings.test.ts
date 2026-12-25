// Pictures, text boxes and shapes in .docx files: what is read from them, and what is written back
// after one was moved, resized or given another text wrapping.
import { beforeAll, describe, expect, test } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { EditorState, NodeSelection } from "prosemirror-state";
import { DOMSerializer, Node as PMNode } from "prosemirror-model";
import { loadDocx, LoadedDoc } from "../src/docx/parse";
import { writeDocx } from "../src/docx/write";
import { schema } from "../src/schema";
import { floatTr } from "../src/editor/floats";
import { currentAlign, setAlign } from "../src/editor/commands";

beforeAll(() => { URL.createObjectURL ||= () => "blob:test/" + Math.random(); });

const OO = "http://schemas.openxmlformats.org/", MS = "http://schemas.microsoft.com/office/word/2010/";
const DECLS = `xmlns:w="${OO}wordprocessingml/2006/main" xmlns:r="${OO}officeDocument/2006/relationships" xmlns:wp="${OO}drawingml/2006/wordprocessingDrawing" xmlns:a="${OO}drawingml/2006/main" xmlns:pic="${OO}drawingml/2006/picture" xmlns:mc="${OO}markup-compatibility/2006" xmlns:wps="${MS}wordprocessingShape" xmlns:wpg="${MS}wordprocessingGroup" xmlns:wp14="${MS}wordprocessingDrawing" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"`;
const REL = OO + "officeDocument/2006/relationships/";

function docx(body: string, extra: Record<string, Uint8Array> = {}, rels = "", sect = ""): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="${OO}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${OO}package/2006/relationships"><Relationship Id="rId1" Type="${REL}officeDocument" Target="word/document.xml"/></Relationships>`),
    "word/_rels/document.xml.rels": strToU8(`<Relationships xmlns="${OO}package/2006/relationships"><Relationship Id="rId1" Type="${REL}image" Target="media/image1.png"/>${rels}</Relationships>`),
    "word/media/image1.png": new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]),
    "word/document.xml": strToU8(`<?xml version="1.0" encoding="UTF-8"?><w:document ${DECLS}><w:body>${body}<w:sectPr>${sect}<w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`),
    ...extra,
  });
}
const PX = 9525;
const p = (inner: string, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${inner}</w:p>`;
const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const picture = (blipFill = "", xfrm = "") => `<wp:docPr id="7" name="Photo"/><a:graphic><a:graphicData uri="${OO}drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/>${blipFill}</pic:blipFill><pic:spPr><a:xfrm ${xfrm}><a:ext cx="${100 * PX}" cy="${50 * PX}"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
const wsp = (spPr: string, rest = "") => `<wp:docPr id="8" name="Shape"/><a:graphic><a:graphicData uri="${MS}wordprocessingShape"><wps:wsp><wps:spPr><a:xfrm><a:ext cx="${100 * PX}" cy="${50 * PX}"/></a:xfrm>${spPr}</wps:spPr>${rest}</wps:wsp></a:graphicData></a:graphic>`;
const STAR = wsp(`<a:prstGeom prst="star5"/><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill>`);
const box = (text: string, bodyPr = "<wps:bodyPr/>") => wsp(`<a:prstGeom prst="rect"/>`, `<wps:txbx><w:txbxContent>${p(t(text))}</w:txbxContent></wps:txbx>${bodyPr}`);
const inline = (what: string) => `<w:drawing><wp:inline><wp:extent cx="${100 * PX}" cy="${50 * PX}"/>${what}</wp:inline></w:drawing>`;
const POS = `<wp:positionH relativeFrom="page"><wp:posOffset>${30 * PX}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:align>top</wp:align></wp:positionV>`;
const anchor = (what: string, wrap = `<wp:wrapSquare wrapText="bothSides"/>`, pos = POS, attrs = `behindDoc="0"`) =>
  `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="5" ${attrs}><wp:simplePos x="0" y="0"/>${pos}<wp:extent cx="${100 * PX}" cy="${50 * PX}"/><wp:effectExtent l="1" t="2" r="3" b="4"/>${wrap}${what}</wp:anchor></w:drawing>`;
const run = (inner: string) => `<w:r>${inner}</w:r>`;

/** The first picture, box or drawing of the document. */
function object(doc: PMNode): { node: PMNode; pos: number } {
  let hit: { node: PMNode; pos: number } | null = null;
  doc.descendants((node, pos) => { if (!hit && ["image", "textbox", "opaque_inline"].includes(node.type.name)) hit = { node, pos }; return !hit; });
  if (!hit) throw new Error("no object");
  return hit;
}
const open = (xml: string) => object(loadDocx(docx(xml)).doc).node.attrs as Record<string, any>;
const parse = (xml: string) => { const d = new DOMParser().parseFromString(xml, "application/xml"); if (d.getElementsByTagName("parsererror").length) throw new Error("not well-formed"); return d; };
function save(xml: string, edit: (state: EditorState, pos: number, loaded: LoadedDoc) => PMNode): Document {
  const loaded = loadDocx(docx(xml)), state = EditorState.create({ doc: loaded.doc });
  return parse(strFromU8(unzipSync(writeDocx(loaded, edit(state, object(loaded.doc).pos, loaded)))["word/document.xml"]));
}
const float = (xml: string, patch: Record<string, unknown> | null) => save(xml, (s, pos) => floatTr(s, pos, patch)!.doc);
const one = (d: Document, name: string) => d.getElementsByTagName(name)[0];
/** An element as `name[attributes](children or text)`. */
const say = (e: Element | undefined): string => {
  if (!e) return "-";
  const at = Array.from(e.attributes).filter((a) => !a.name.startsWith("xmlns")).map((a) => a.localName + "=" + a.value).join(",");
  return e.localName + (at ? `[${at}]` : "") + (e.children.length ? "(" + Array.from(e.children).map(say).join(" ") + ")" : e.textContent ? `(${e.textContent})` : "");
};

describe("reading", () => {
  test("cropped, rotated and mirrored pictures", () => {
    const a = open(p(run(inline(picture(`<a:srcRect l="25000" t="10000" r="25000"/>`, `rot="5400000" flipH="1"`)))));
    expect(a.crop).toEqual({ l: 0.25, t: 0.1, r: 0.25, b: 0 });
    expect(a.turn).toEqual({ rot: 90, flipH: true, flipV: false });
    const dom = DOMSerializer.fromSchema(schema).serializeNode(object(loadDocx(docx(p(run(inline(picture(`<a:srcRect l="25000" t="10000" r="25000"/>`)))))).doc).node) as HTMLElement;
    expect(dom.querySelector("img")!.style.width).toBe("200%");   // half of it is left
    expect(dom.querySelector("img")!.style.left).toBe("-50%");
  });
  test("a place in per cent of the page is taken from the fixed one beside it", () => {
    const pct = `<mc:AlternateContent><mc:Choice Requires="wp14"><wp:positionH relativeFrom="page"><wp14:pctPosHOffset>5000</wp14:pctPosHOffset></wp:positionH></mc:Choice><mc:Fallback><wp:positionH relativeFrom="page"><wp:posOffset>${40 * PX}</wp:posOffset></wp:positionH></mc:Fallback></mc:AlternateContent><wp:positionV relativeFrom="page"><wp:posOffset>${9 * PX}</wp:posOffset></wp:positionV>`;
    expect(open(p(run(anchor(picture(), undefined, pct)))).wrap).toMatchObject({ relH: "page", offH: 40, relV: "page", offV: 9 });
  });
  test("old style (VML) boxes and pictures stand where the file says", () => {
    const style = "position:absolute;margin-left:30pt;margin-top:-6pt;width:75pt;height:37.5pt;z-index:-5;mso-position-horizontal-relative:margin;mso-position-vertical:top;mso-position-vertical-relative:page;mso-wrap-distance-left:9pt";
    const a = open(p(run(`<w:pict><v:shape style="${style}"><v:textbox style="mso-fit-shape-to-text:t"><w:txbxContent>${p(t("in"))}</w:txbxContent></v:textbox><w10:wrap type="square"/></v:shape></w:pict>`)));
    expect(a).toMatchObject({ kind: "anchor", w: 100, h: 50, style: { auto: true } });
    expect(a.wrap).toMatchObject({ type: "square", behind: true, relH: "margin", offH: 40, alignH: null, relV: "page", alignV: "top", distL: 12 });
    expect(open(p(run(`<w:pict><v:shape style="width:75pt;height:37.5pt"><v:imagedata r:id="rId1"/></v:shape></w:pict>`)))).toMatchObject({ kind: "inline", wrap: null });
  });
  test("a box that follows its text has no height of its own", () => {
    expect(open(p(run(anchor(box("in", `<wps:bodyPr anchor="ctr" lIns="0"><a:spAutoFit/></wps:bodyPr>`))))).style).toMatchObject({ auto: true, valign: "center", padL: 0, padR: 7.2 });
    expect(open(p(run(anchor(box("in"))))).style.auto).toBeUndefined();
  });
  test("shapes and groups are drawn from the file", () => {
    const line = open(p(run(inline(wsp(`<a:prstGeom prst="line"/><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>`)))));
    expect(line.art.items).toEqual([expect.objectContaining({ path: "M0 0L100 50", line: { color: "FF0000", alpha: 1 }, lineW: 2, tail: true, fill: null })]);
    // The group is twice as large inside as on the page.
    const child = (x: number, inner: string) => `<wps:wsp><wps:spPr><a:xfrm><a:off x="${x}" y="100"/><a:ext cx="200" cy="100"/></a:xfrm><a:prstGeom prst="ellipse"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wps:spPr>${inner}</wps:wsp>`;
    const group = open(p(run(inline(`<wp:docPr id="9" name="G"/><a:graphic><a:graphicData uri="${MS}wordprocessingGroup"><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * PX}" cy="${50 * PX}"/><a:chOff x="0" y="100"/><a:chExt cx="1000" cy="500"/></a:xfrm></wpg:grpSpPr>${child(500, `<wps:txbx><w:txbxContent>${p(t("Cover"))}</w:txbxContent></wps:txbx>`)}</wpg:wgp></a:graphicData></a:graphic>`))));
    expect(group.art.items).toHaveLength(2);
    expect(group.art.items[0]).toMatchObject({ x: 50, y: 0, w: 20, h: 10, fill: { color: "00FF00" } });
    const dom = DOMSerializer.fromSchema(schema).serializeNode(schema.nodes.opaque_inline.create(group)) as HTMLElement;
    expect(dom.querySelector("svg path")).toBeTruthy();
    expect(dom.textContent).toBe("Cover");
  });
  test("the horizontal line Word makes of three dashes", () => {
    const a = open(p(run(`<w:pict><v:rect style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" fillcolor="#a0a0a0" stroked="f"/></w:pict>`)));
    expect(a.art).toMatchObject({ rule: "A0A0A0", h: 2 });
  });
  test("a large picture in a header is there at once", () => {
    const big = new Uint8Array(500_000).map((_v, i) => (i * 7919) % 251);
    const loaded = loadDocx(docx(p(t("text")), {
      "word/header1.xml": strToU8(`<w:hdr ${DECLS}>${p(run(inline(picture())))}</w:hdr>`), "word/media/image2.png": big,
      "word/_rels/header1.xml.rels": strToU8(`<Relationships xmlns="${OO}package/2006/relationships"><Relationship Id="rId1" Type="${REL}image" Target="media/image2.png"/></Relationships>`),
    }, `<Relationship Id="rId5" Type="${REL}header" Target="header1.xml"/>`, `<w:headerReference w:type="default" r:id="rId5"/>`));
    expect(object(loaded.headers.get("rId5")!.doc).node.attrs.src).not.toMatch(/^data:/);
  });
});

describe("writing", () => {
  test("nothing changes without a change, and undoing one leaves nothing", () => {
    for (const xml of [p(run(anchor(picture()))), p(run(anchor(box("in")))), p(run(anchor(STAR)))]) {
      const before = say(one(parse(`<w:document ${DECLS}>${xml}</w:document>`), "w:p"));
      expect(say(one(save(xml, (s) => s.doc), "w:p"))).toBe(before);
      expect(say(one(save(xml, (s, pos) => { const tr = floatTr(s, pos, { offH: 5 })!; return tr.step(tr.steps[0].invert(s.doc)).doc; }), "w:p"))).toBe(before);
    }
  });
  test("a moved picture keeps everything else", () => {
    const d = float(p(run(anchor(picture(), `<wp:wrapTight wrapText="left"><wp:wrapPolygon><wp:start x="0" y="0"/><wp:lineTo x="1" y="1"/></wp:wrapPolygon></wp:wrapTight>`))), { relH: "column", offH: 12, alignV: null, offV: -3 }), a = one(d, "wp:anchor");
    expect(say(one(d, "wp:positionH"))).toBe(`positionH[relativeFrom=column](posOffset(${12 * PX}))`);
    expect(say(one(d, "wp:positionV"))).toBe(`positionV[relativeFrom=paragraph](posOffset(${-3 * PX}))`);
    expect(say(one(d, "wp:wrapTight"))).toContain("wrapPolygon");
    expect(a.getAttribute("relativeHeight")).toBe("5");
    // The order the schema asks for; Word calls the file damaged otherwise.
    expect(Array.from(a.children, (c) => c.localName)).toEqual(["simplePos", "positionH", "positionV", "extent", "effectExtent", "wrapTight", "docPr", "graphic"]);
  });
  test("aligned, with text above and below, behind the text", () => {
    const d = float(p(run(anchor(picture()))), { relH: "margin", alignH: "center", type: "topAndBottom" });
    expect(say(one(d, "wp:positionH"))).toBe("positionH[relativeFrom=margin](align(center))");
    expect(one(d, "wp:wrapTopAndBottom")).toBeTruthy();
    const b = float(p(run(anchor(picture()))), { type: "none", behind: true });
    expect(one(b, "wp:anchor").getAttribute("behindDoc")).toBe("1");
    expect(one(b, "wp:wrapNone")).toBeTruthy();
  });
  test("out of the line and back into it", () => {
    const out = float(p(run(inline(picture()))), { type: "square", offH: 4 });
    expect(one(out, "wp:inline")).toBeUndefined();
    expect(Array.from(one(out, "wp:anchor").children, (c) => c.localName)).toEqual(["simplePos", "positionH", "positionV", "extent", "effectExtent", "wrapSquare", "docPr", "graphic"]);
    const back = float(p(run(anchor(picture()))), null);
    expect(one(back, "wp:anchor")).toBeUndefined();
    expect(Array.from(one(back, "wp:inline").children, (c) => c.localName)).toEqual(["extent", "effectExtent", "docPr", "graphic"]);
  });
  test("a text box keeps its text; its older copy, which would disagree, goes", () => {
    const xml = p(run(`<mc:AlternateContent><mc:Choice Requires="wps">${anchor(box("inside", `<wps:bodyPr><a:spAutoFit/></wps:bodyPr>`))}</mc:Choice><mc:Fallback><w:pict><v:shape style="width:75pt;height:20pt"><v:textbox><w:txbxContent>${p(t("inside"))}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>`));
    const d = save(xml, (s, pos) => { const n = s.doc.nodeAt(pos)!; return s.tr.setNodeMarkup(pos, undefined, { ...n.attrs, w: 200, h: 80, sized: true, style: { ...n.attrs.style, auto: false }, wrap: { ...n.attrs.wrap, offH: 1, edited: true } }).doc; });
    expect(one(d, "mc:Fallback")).toBeUndefined();
    expect(one(d, "w:txbxContent").textContent).toBe("inside");
    expect(say(one(d, "wp:extent"))).toBe(`extent[cx=${200 * PX},cy=${80 * PX}]`);
    expect(say(one(d, "a:ext"))).toBe(`ext[cx=${200 * PX},cy=${80 * PX}]`);
    expect(say(one(d, "wps:bodyPr"))).toBe("bodyPr(noAutofit)");
  });
  test("old style (VML) boxes", () => {
    const vml = p(run(`<w:pict><v:shape id="s" style="position:absolute;margin-left:30pt;margin-top:6pt;width:75pt;height:20pt;z-index:7"><v:textbox><w:txbxContent>${p(t("in"))}</w:txbxContent></v:textbox><w10:wrap type="tight"/></v:shape></w:pict>`));
    const style = (d: Document) => Object.fromEntries(one(d, "v:shape").getAttribute("style")!.split(";").map((s) => s.split(":")));
    const d = float(vml, { type: "square", offH: 8, offV: 16, behind: true });
    expect(style(d)).toMatchObject({ position: "absolute", "margin-left": "6pt", "margin-top": "12pt", width: "75pt", "z-index": "-7", "mso-position-horizontal-relative": "text" });
    expect(Array.from(d.getElementsByTagName("w10:wrap"), (e) => e.getAttribute("type"))).toEqual(["square"]);
    const back = float(vml, null);
    expect(style(back)).toEqual({ width: "75pt", height: "20pt" });
    expect(back.getElementsByTagName("w10:wrap")).toHaveLength(0);
  });
  test("a drawing is moved inside its run", () => {
    const d = float(p(t("a") + `<w:r><w:rPr><w:noProof/></w:rPr>${anchor(STAR)}</w:r>`), { relH: "column", offH: 3 });
    expect(say(one(d, "wp:positionH"))).toContain(String(3 * PX));
    expect(one(d, "wp:anchor").parentElement!.parentElement!.tagName).toBe("w:r");
  });
  test("a picture inserted here can float", () => {
    const d = save(p(run(inline(picture()))), (s, pos) => s.tr.replaceWith(pos, pos + 1, schema.nodes.image.create({ src: "blob:x", w: 40, h: 20, kind: "anchor", wrap: { type: "square", relH: "margin", alignH: "right", relV: "paragraph", offV: 0 }, media: { ext: "png", bytes: new Uint8Array([1, 2, 3]) } })).doc);
    expect(say(one(d, "wp:positionH"))).toBe("positionH[relativeFrom=margin](align(right))");
    expect(say(one(d, "wp:extent"))).toBe(`extent[cx=${40 * PX},cy=${20 * PX}]`);
  });
});

describe("alignment", () => {
  const para = (pPr: string) => EditorState.create({ doc: loadDocx(docx(p(t("text"), pPr))).doc });
  const css = (s: EditorState) => (DOMSerializer.fromSchema(schema).serializeNode(s.doc.child(0)) as HTMLElement).style;
  test("right to left paragraphs: the file's left is the right", () => {
    expect(css(para(`<w:bidi/><w:jc w:val="left"/>`)).textAlign).toBe("right");
    expect(css(para(`<w:bidi/><w:jc w:val="right"/>`)).textAlign).toBe("left");
    expect(css(para(`<w:bidi/><w:ind w:left="720"/>`)).marginRight).toBe("36pt");
    expect(currentAlign(para(`<w:bidi/>`))).toBe("right");
    let s = para(`<w:bidi/>`);
    setAlign("left")(s, (tr) => { s = s.apply(tr); });
    expect([currentAlign(s), s.doc.child(0).attrs.props.jc]).toEqual(["left", "right"]);
  });
  test("a floating picture is aligned itself, one in the text with its paragraph", () => {
    const pick = (xml: string) => { const doc = loadDocx(docx(xml)).doc; return EditorState.create({ doc, selection: NodeSelection.create(doc, object(doc).pos) }); };
    let s = pick(p(run(anchor(picture())) + t("text")));
    expect(currentAlign(s)).toBeNull();
    setAlign("center")(s, (tr) => { s = s.apply(tr); });
    expect(object(s.doc).node.attrs.wrap).toMatchObject({ relH: "margin", alignH: "center" });
    expect([currentAlign(s), s.doc.child(0).attrs.props.jc, s.selection instanceof NodeSelection]).toEqual(["center", undefined, true]);
    s = pick(p(run(inline(picture()))));
    setAlign("right")(s, (tr) => { s = s.apply(tr); });
    expect(s.doc.child(0).attrs.props.jc).toBe("right");
  });
});
