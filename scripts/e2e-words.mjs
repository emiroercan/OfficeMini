// End-to-end test of the Words editor: what only a real browser can lay out. Pictures and text boxes
// at their place with the text going round them, moved and resized with the mouse, and the same on paper.
//
//   npm run test:words           (OM_CHROME = path to chrome)
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { createServer } from "vite";
import { strToU8, zipSync } from "fflate";
import { launch, targets, connect, attach, sleep } from "./cdp.mjs";

const exe = [process.env.OM_CHROME, "C:/Program Files/Google/Chrome/Application/chrome.exe", path.join(process.env.LOCALAPPDATA || "/nonexistent", "Google/Chrome/Application/chrome.exe"),
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", "/usr/bin/google-chrome"].find((p) => p && fs.existsSync(p));
if (!exe) { console.error("Chrome not found; set OM_CHROME"); process.exit(2); }

// ---- the documents
const OO = "http://schemas.openxmlformats.org/", MS = "http://schemas.microsoft.com/office/word/2010/", REL = OO + "officeDocument/2006/relationships/", PX = 9525;
const NS = `xmlns:w="${OO}wordprocessingml/2006/main" xmlns:r="${OO}officeDocument/2006/relationships" xmlns:wp="${OO}drawingml/2006/wordprocessingDrawing" xmlns:a="${OO}drawingml/2006/main" xmlns:pic="${OO}drawingml/2006/picture" xmlns:wps="${MS}wordprocessingShape"`;
const TEXT = "The quick brown fox jumps over the lazy dog while the band plays on and the evening light falls slowly over the quiet harbour. ";
const run = (s) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`, para = (inner, pPr = "") => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`;
const size = (w, h) => `cx="${w * PX}" cy="${h * PX}"`;
const graphic = (kind, inner) => `<wp:docPr id="1" name="x"/><a:graphic><a:graphicData uri="${kind}">${inner}</a:graphicData></a:graphic>`;
const picture = (w, h) => graphic(OO + "drawingml/2006/picture", `<pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr><a:xfrm><a:ext ${size(w, h)}/></a:xfrm></pic:spPr></pic:pic>`);
const box = (w, h, text) => graphic(MS + "wordprocessingShape", `<wps:wsp><wps:spPr><a:xfrm><a:ext ${size(w, h)}/></a:xfrm><a:prstGeom prst="rect"/><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent>${para(run(text))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`);
const pos = (axis, [from, v]) => `<wp:position${axis} relativeFrom="${from}">${typeof v === "string" ? `<wp:align>${v}</wp:align>` : `<wp:posOffset>${v * PX}</wp:posOffset>`}</wp:position${axis}>`;
const anchor = (w, h, what, H, V, wrap = "wrapSquare", behind = 0) => `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="${12 * PX}" distR="${12 * PX}" simplePos="0" relativeHeight="2" behindDoc="${behind}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${pos("H", H)}${pos("V", V)}<wp:extent ${size(w, h)}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:${wrap}${wrap === "wrapSquare" ? ' wrapText="bothSides"' : ""}/>${what}</wp:anchor></w:drawing></w:r>`;
const inline = (w, h) => `<w:r><w:drawing><wp:inline><wp:extent ${size(w, h)}/>${picture(w, h)}</wp:inline></w:drawing></w:r>`;
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==", "base64");
function docx(body) {
  const rels = (list) => strToU8(`<Relationships xmlns="${OO}package/2006/relationships">${list}</Relationships>`), type = (n, t) => `<Override PartName="/word/${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${t}+xml"/>`;
  return Buffer.from(zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="${OO}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${type("document", "document.main")}${type("header1", "header")}${type("footer1", "footer")}</Types>`),
    "_rels/.rels": rels(`<Relationship Id="rId1" Type="${REL}officeDocument" Target="word/document.xml"/>`),
    "word/_rels/document.xml.rels": rels(`<Relationship Id="rId1" Type="${REL}image" Target="media/image1.png"/><Relationship Id="rId2" Type="${REL}header" Target="header1.xml"/><Relationship Id="rId3" Type="${REL}footer" Target="footer1.xml"/>`),
    "word/_rels/header1.xml.rels": rels(`<Relationship Id="rId1" Type="${REL}image" Target="media/image1.png"/>`),
    "word/media/image1.png": new Uint8Array(PNG),
    "word/header1.xml": strToU8(`<w:hdr ${NS}>${para(anchor(90, 40, picture(90, 40), ["page", "right"], ["page", 10], "wrapNone") + run("Header"))}</w:hdr>`),
    "word/footer1.xml": strToU8(`<w:ftr ${NS}>${para(run("Left") + "<w:r><w:tab/></w:r>" + run("Right"), '<w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs>')}</w:ftr>`),
    "word/document.xml": strToU8(`<w:document ${NS}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/><w:pgSz w:w="12000" w:h="15000"/><w:pgMar w:top="1500" w:right="1500" w:bottom="1500" w:left="1500" w:header="700" w:footer="700" w:gutter="0"/></w:sectPr></w:body></w:document>`),
  }));
}
const files = new Map([
  ["objects", docx([
    para(anchor(150, 110, picture(150, 110), ["margin", "left"], ["paragraph", 5]) + run("ONE " + TEXT.repeat(3))),
    para(anchor(150, 100, box(150, 100, "in the box"), ["column", 440], ["paragraph", 10]) + run("TWO " + TEXT.repeat(3))),
    para(anchor(200, 80, picture(200, 80), ["margin", "center"], ["paragraph", 5], "wrapTopAndBottom")),
    para(run("THREE " + TEXT)),
    para(anchor(300, 40, picture(300, 40), ["column", 50], ["paragraph", 0], "wrapNone", 1) + run("FOUR short")),
    para(inline(900, 90)),
  ].join(""))],
  // A picture above its paragraph pushes that down, and so itself: this has to come to rest.
  ["loop", docx(Array.from({ length: 6 }, (_v, i) => para(run(`P${i} ` + TEXT.repeat(2)) + (i % 2 ? anchor(300, 120, picture(300, 120), ["column", 120 + i * 20], ["paragraph", -40]) : ""))).join(""))],
  // Filled to the last line of the page, then a picture higher than one.
  ["pages", docx(para(run("start")) + para(inline(200, 2000)) + para(run("after")) + para(anchor(2000, 60, picture(2000, 60), ["page", 300], ["paragraph", 20], "wrapNone") + run("end")))],
]);

// ---- the browser
const WEB = 1437, PORT = 9237, own = new Map();
const server = await createServer({ mode: "web", logLevel: "error", cacheDir: path.join(os.tmpdir(), "officemini-e2e-words-vite"), server: { port: WEB, host: "127.0.0.1", hmr: false },
  plugins: [{ name: "documents", configureServer(s) { s.middlewares.use("/e2e-docs/", (req, res) => { const f = files.get(path.basename(req.url.split("?")[0], ".docx")); res.statusCode = f ? 200 : 404; res.end(f); }); } }] });
await server.listen();
const b = await launch({ exe, port: PORT, profile: path.join(os.tmpdir(), "officemini-e2e-words"), url: "about:blank" });
const cdp = connect(b.version.webSocketDebuggerUrl);
await cdp.ready;
const page = await attach(cdp, (await targets(PORT)).find((t) => t.type === "page").id), errors = [];
cdp.on((m) => {
  if (m.method === "Runtime.exceptionThrown") errors.push(m.params.exceptionDetails.exception?.description || m.params.exceptionDetails.text);
  if (m.method === "Runtime.consoleAPICalled" && m.params.type === "error") errors.push(m.params.args.map((a) => a.value ?? a.description).join(" "));
  if (m.method === "Page.javascriptDialogOpening") page.send("Page.handleJavaScriptDialog", { accept: true }).catch(() => {});
});
const giveUp = setTimeout(() => { console.log("FAIL: not finished after 80 s"); b.proc.kill(); process.exit(1); }, 80000);
await page.send("Runtime.enable"); await page.send("Page.enable");
const js = (f, ...args) => page.evaluate(`(${f})(...${JSON.stringify(args)})`);
const until = async (f, what) => { for (let i = 0; i < 200; i++) { try { if (await f()) return; } catch { /* loading */ } await sleep(25); } throw new Error("waited in vain for " + what); };
/** The layout has come to rest: the same places in several frames. */
const rest = async () => { let last = "", same = 0; for (let i = 0; i < 100 && same < 4; i++) { const now = JSON.stringify(await places()); same = now === last ? same + 1 : 0; last = now; await sleep(30); } if (same < 4) throw new Error("the layout does not come to rest"); };
/** Every floating object: its corner from that of the sheet it is on, and its size. */
const places = () => js(() => { const o = om.view().dom.getBoundingClientRect(); return [...om.view().dom.querySelectorAll(".om-anchor")].map((e) => { const r = e.getBoundingClientRect(); return [r.left - o.left, r.top - o.top, r.width, r.height].map((n) => Math.round(n * 10) / 10); }); });
async function open(name) {
  await page.send("Page.navigate", { url: `http://127.0.0.1:${WEB}/?file=/e2e-docs/${name}.docx` });
  await until(() => js((n) => !!(window.om && om.app.path?.includes(n) && !om.app.loading), name), name + " to open");
  await rest();
}
/** Is any text of the document under one of the objects that keep it away? */
const covered = () => js(() => {
  const dom = om.view().dom, objects = [...dom.querySelectorAll(".om-anchor")].filter((e) => e.dataset.wrap !== "none").map((e) => e.getBoundingClientRect()), hits = [], range = document.createRange();
  const w = document.createTreeWalker(dom, NodeFilter.SHOW_TEXT);
  while (w.nextNode()) { if (w.currentNode.parentElement.closest(".om-anchor")) continue; range.selectNodeContents(w.currentNode); for (const r of range.getClientRects()) if (r.width > 1 && objects.some((o) => r.left < o.right - 1 && r.right > o.left + 1 && r.top + 3 < o.bottom && r.bottom - 3 > o.top)) hits.push(w.currentNode.data.slice(0, 12)); }
  return hits;
});
const lineOf = (word) => js((word) => { const o = om.view().dom.getBoundingClientRect(), w = document.createTreeWalker(om.view().dom, NodeFilter.SHOW_TEXT), range = document.createRange(); while (w.nextNode()) { const i = w.currentNode.data.indexOf(word); if (i < 0) continue; range.setStart(w.currentNode, i); range.setEnd(w.currentNode, i + word.length); const r = range.getBoundingClientRect(); return [r.left - o.left, r.top - o.top].map(Math.round); } return null; }, word);
const mouse = (type, x, y, o = {}) => page.send("Input.dispatchMouseEvent", { type, x, y, button: "left", buttons: type === "mouseReleased" ? 0 : 1, clickCount: 1, ...o });
async function drag(x, y, dx, dy) { await mouse("mouseMoved", x, y, { buttons: 0, button: "none" }); await mouse("mousePressed", x, y); for (let i = 1; i <= 4; i++) await mouse("mouseMoved", x + (dx * i) / 4, y + (dy * i) / 4); await mouse("mouseReleased", x + dx, y + dy); await sleep(60); await rest(); }
const key = async (k, code) => { for (const type of ["rawKeyDown", "keyUp"]) await page.send("Input.dispatchKeyEvent", { type, key: k, code: "Key" + k.toUpperCase(), windowsVirtualKeyCode: code, modifiers: 2 }); await sleep(60); await rest(); };
const press = async (k, code) => { for (const type of ["rawKeyDown", "keyUp"]) await page.send("Input.dispatchKeyEvent", { type, key: k, code: k, windowsVirtualKeyCode: code }); await sleep(20); };
/** Middle of the n-th object in the window, or a point from its corner. */
const at = (n, dx, dy) => js((n, dx, dy) => { const r = om.view().dom.querySelectorAll(".om-anchor")[n].getBoundingClientRect(); return [r.left + (dx ?? r.width / 2), r.top + (dy ?? r.height / 2)]; }, n, dx, dy);
const selected = () => js(() => { const s = om.view().state.selection; return s.node ? { type: s.node.type.name, ...s.node.attrs.wrap } : null; });
/** What would be printed: for each sheet the places of pictures and the words that begin a paragraph. */
async function paper() {
  await page.evaluate("window.print = () => { window.__print = true; }; window.__print = false; void om.print()");
  await until(() => page.evaluate("!!window.__print"), "printing");
  const { data } = await page.send("Page.printToPDF", { preferCSSPageSize: true, printBackground: true });
  await page.evaluate("window.dispatchEvent(new Event('afterprint')); void 0");
  return (Buffer.from(data, "base64").toString("latin1").match(/\/Type\s*\/Page\b(?!s)/g) || []).length;
}

// ---- the tests
const near = (a, b, what, by = 1.5) => { if (!(Math.abs(a - b) <= by)) throw new Error(`${what}: ${a}, not ${b}`); };
const equal = (a, b, what) => { if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error(`${what}: ${JSON.stringify(a)}, not ${JSON.stringify(b)}`); };
let failed = 0;
async function test(name, f) { const t = Date.now(); errors.length = 0; try { await f(); if (errors.length) throw new Error("console: " + errors[0].slice(0, 300)); console.log(`ok    ${name} (${Date.now() - t} ms)`); } catch (e) { failed++; console.log(`FAIL  ${name}\n      ${e.message}`); } }

await test("objects stand where the file says, the text beside them", async () => {
  await open("objects");
  const p = await places(), one = await lineOf("ONE"), two = await lineOf("TWO"), three = await lineOf("THREE");
  near(p[0][0], 100, "picture 1 x"); near(one[0], 100 + 150 + 12, "text right of it");
  near(p[1][0], 540, "box x"); near(p[1][2], 150, "box width");
  near(p[2][0], 100 + (600 - 200) / 2, "centred picture x");
  if (three[1] < p[2][1] + 80) throw new Error("the text is not below the picture");
  if (two[0] < 100) throw new Error("text outside the margin");
  equal(await covered(), [], "text under an object");
});
await test("header and footer: picture at the edge of the paper, tab at its stop", async () => {
  const [pic, right] = await js(() => { const s = document.querySelector(".page-bg").getBoundingClientRect(), i = document.querySelector(".page-hf.header .om-anchor").getBoundingClientRect(), r = document.createRange(), w = document.createTreeWalker(document.querySelector(".page-hf.footer"), NodeFilter.SHOW_TEXT); let x = 0; while (w.nextNode()) if (w.currentNode.data === "Right") { r.selectNode(w.currentNode); x = r.getBoundingClientRect().right - s.left; } return [[s.right - i.right, i.top - s.top], x]; });
  near(pic[0], 0, "distance from the right edge"); near(pic[1], 10, "distance from the top"); near(right, 700, "end of the text at the tab");
});
await test("a picture wider than the text is made smaller, not squeezed", async () => {
  const [w, h] = await js(() => { const r = om.view().dom.querySelector(".om-img-wrap:not(.om-anchor)").getBoundingClientRect(); return [r.width, r.height]; });
  near(w, 600, "width"); near(h, 60, "height");
});
await test("a picture is dragged, undone, and kept by saving", async () => {
  const before = await places();
  await drag(...(await at(0)), 180, 60);
  const after = await places();
  near(after[0][0] - before[0][0], 180, "moved right"); near(after[0][1] - before[0][1], 60, "moved down");
  equal(await covered(), [], "text under an object");
  files.set("saved", Buffer.from(await js(() => { let s = ""; for (const c of om.writeDocx(om.app.loaded, om.view().state.doc)) s += String.fromCharCode(c); return btoa(s); }), "base64"));
  await key("z", 90);
  equal(await places(), before, "after undo");
  await open("saved");
  equal(await places(), after, "after opening again");
});
await test("a floating picture is cropped with the mouse, turned, moved with the arrow keys, and saved so", async () => {
  await open("objects");
  const [x, y] = await at(0), [before] = await places();
  const picture = () => js(() => { let a; om.view().state.doc.descendants((n) => { if (!a && n.type.name === "image") a = n.attrs; }); return { w: a.w, h: a.h, crop: a.crop }; });
  for (const clickCount of [1, 2]) { await mouse("mousePressed", x, y, { clickCount }); await mouse("mouseReleased", x, y, { clickCount }); }
  await until(() => js(() => !!document.querySelector(".om-crop")), "the frame");
  const grip = (side) => js((s) => { const r = document.querySelector(".om-crop-handle." + s).getBoundingClientRect(); return [r.x + r.width / 2, r.y + r.height / 2]; }, side);
  await drag(...(await grip("w")), 30, 0); await drag(...(await grip("se")), -15, -22);
  await press("Enter", 13); await rest();
  let now = await picture(); near(now.w, 105, "width"); near(now.h, 88, "height"); near(now.crop.l * 100, 20, "left"); near(now.crop.r * 100, 10, "right"); near(now.crop.b * 100, 20, "bottom");
  for (const [k, c] of [["ArrowRight", 39], ["ArrowDown", 40]]) await press(k, c); await rest();
  let [at1] = await places(); near(at1[0] - before[0], 1, "moved with the key", 0.6); near(at1[1] - before[1], 1, "moved down with the key", 0.6);
  await js(async () => { const P = await import("/src/editor/pictures.ts"), v = om.view(); await P.turnPicture(v, v.state.selection.from, "right"); }); await rest();
  now = await picture(); near(now.w, 88, "turned width"); near(now.h, 105, "turned height"); near(now.crop.t * 100, 20, "turned crop"); near(now.crop.l * 100, 20, "turned crop, bottom to left");
  files.set("cropped", Buffer.from(await js(() => { let s = ""; for (const c of om.writeDocx(om.app.loaded, om.view().state.doc)) s += String.fromCharCode(c); return btoa(s); }), "base64"));
  const shown = await places(); await open("cropped"); equal(await places(), shown, "after opening again");
  const again = await picture(); near(again.crop.t * 100, 20, "crop kept"); near(again.w, 88, "size kept");
});
await test("a text box is moved by its edge, resized, and typed in", async () => {
  await open("objects");
  const before = await places();
  await drag(...(await at(1, 40, 2)), -60, 20);
  const moved = await places();
  near(moved[1][0] - before[1][0], -60, "moved left"); near(moved[1][1] - before[1][1], 20, "moved down");
  await drag(...(await at(1, 150, 100)), 30, 25);
  const sized = await places();
  near(sized[1][2], 180, "width"); near(sized[1][3], 125, "height");
  const [x, y] = await at(1, 60, 14);
  await mouse("mousePressed", x, y); await mouse("mouseReleased", x, y);
  await page.send("Input.insertText", { text: "XYZ" });
  const text = await js(() => om.view().dom.querySelector(".om-textbox-content").textContent);
  if (!/XYZ/.test(text)) throw new Error("typed beside the box: " + text);
});
await test("align buttons move a floating picture; behind the text it can be picked where there is none", async () => {
  await mouse("mousePressed", ...(await at(0))); await mouse("mouseReleased", ...(await at(0)));
  await key("r", 82);
  const p = await places();
  near(p[0][0] + p[0][2], 700, "right edge"); equal((await selected()).alignH, "right", "alignment");
  await mouse("mousePressed", ...(await at(3, 280, 8))); await mouse("mouseReleased", ...(await at(3, 280, 8)));
  equal((await selected())?.behind, true, "selected");
});
await test("the same on paper", async () => {
  await open("objects");
  equal(await paper(), await js(() => om.app.pages), "sheets");
});
await test("without pages the same places from the left, also after a move", async () => {
  await open("objects");
  const left = async () => (await places()).map((p) => Math.round(p[0])), pages = await left();
  await page.evaluate("om.setMode('continuous')"); await sleep(60); await rest();
  equal(await left(), pages, "left edges"); equal(await covered(), [], "text under an object");
  const before = await places();
  await drag(...(await at(0)), 60, 20);
  near((await places())[0][0], before[0][0] + 60, "moved to"); near((await places())[0][1], before[0][1] + 20, "moved down to");
  await page.evaluate("om.setMode('page')"); await sleep(60); await rest();
  near((await places())[0][0], pages[0] + 60, "on the page again");
});
await test("a picture that pushes its own paragraph comes to rest", async () => {
  await open("loop");
  equal((await places()).length, 3, "pictures");
  equal(await paper(), await js(() => om.app.pages), "sheets");
});
await test("a picture higher than the page, a full page and one wider than the paper", async () => {
  await open("pages");
  const h = await js(() => om.view().dom.querySelector(".om-img-wrap:not(.om-anchor)").getBoundingClientRect().height);
  if (h > 800) throw new Error("higher than the page: " + h);
  equal(await paper(), await js(() => om.app.pages), "sheets");
});

clearTimeout(giveUp); cdp.close(); b.proc.kill(); await server.close();
console.log(failed ? `${failed} failed` : "all passed");
process.exit(failed ? 1 : 0);
