// End-to-end test of the Sheets editor: the web build in real Chrome, worked with genuine key
// presses and mouse drags over the DevTools protocol. It covers the wiring between the grid, the
// cell editor, menus and undo, which the unit tests (npm test) cannot see.
//
//   npm run test:sheets          (OM_CHROME = path to chrome, OM_HEADED=1 to watch)
//
// The cases do not depend on each other: two browsers share them. A name (or part of one) as the
// argument runs only the cases that have it.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";
import { createServer } from "vite";
import { launch, targets, connect, attach, sleep } from "./cdp.mjs";

const exe = [process.env.OM_CHROME, "C:/Program Files/Google/Chrome/Application/chrome.exe", path.join(process.env.LOCALAPPDATA || "/nonexistent", "Google/Chrome/Application/chrome.exe"),
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", "/usr/bin/google-chrome"].find((p) => p && fs.existsSync(p));
if (!exe) { console.error("Chrome not found; set OM_CHROME"); process.exit(2); }
const only = process.argv[2], PART = process.env.OM_PART;
if (!only && PART === undefined) {
  const codes = await Promise.all([0, 1].map((n) => new Promise((done) => spawn(process.execPath, [fileURLToPath(import.meta.url)], { stdio: "inherit", windowsHide: true, env: { ...process.env, OM_PART: String(n) } }).on("exit", (c) => done(c ?? 1)))));
  process.exit(Math.max(...codes));
}
const part = Number(PART || 0), WEB = 1434 + part * 10, PORT = 9234 + part * 10, own = part ? "-" + part : "";
const server = await createServer({ mode: "web", logLevel: "error", cacheDir: path.join(os.tmpdir(), "officemini-e2e-sheets-vite" + own), server: { port: WEB, host: "127.0.0.1", hmr: false } });
await server.listen();
const b = await launch({ exe, port: PORT, profile: path.join(os.tmpdir(), "officemini-e2e-sheets" + own), url: "about:blank" });
const cdp = connect(b.version.webSocketDebuggerUrl);
await cdp.ready;
const page = await attach(cdp, (await targets(PORT)).find((t) => t.type === "page").id);
const errors = [];
cdp.on((m) => {
  if (m.method === "Runtime.exceptionThrown") errors.push(m.params.exceptionDetails.exception?.description || m.params.exceptionDetails.text);
  if (m.method === "Runtime.consoleAPICalled" && m.params.type === "error") errors.push(m.params.args.map((a) => a.value ?? a.description).join(" "));
});
// an edited workbook asks before the page is left; a dialog nobody answers would stop everything
cdp.on((m) => { if (m.method === "Page.javascriptDialogOpening") page.send("Page.handleJavaScriptDialog", { accept: true }).catch(() => {}); });
const giveUp = setTimeout(() => { console.log("FAIL: not finished after 90 s"); b.proc.kill(); process.exit(1); }, 90000);
await page.send("Runtime.enable"); await page.send("Page.enable");
await cdp.send("Browser.grantPermissions", { permissions: ["clipboardReadWrite", "clipboardSanitizedWrite"], origin: `http://127.0.0.1:${WEB}` });

const js = (f, ...args) => page.evaluate(`(${f})(...${JSON.stringify(args)})`);
// ---- keyboard and mouse
const CODES = { Enter: 13, Escape: 27, Tab: 9, Delete: 46, Backspace: 8, ArrowUp: 38, ArrowDown: 40, ArrowLeft: 37, ArrowRight: 39, F2: 113, Home: 36, End: 35, PageUp: 33, PageDown: 34 };
async function press(k, mods = "") {
  const modifiers = (/alt/.test(mods) ? 1 : 0) | (/ctrl/.test(mods) ? 2 : 0) | (/shift/.test(mods) ? 8 : 0);
  const letter = /^[a-z]$/i.test(k), digit = /^\d$/.test(k);
  const code = letter ? "Key" + k.toUpperCase() : digit ? "Digit" + k : k, windowsVirtualKeyCode = CODES[k] || (letter || digit ? k.toUpperCase().charCodeAt(0) : 0);
  const text = k.length === 1 && !(modifiers & 3) ? k : k === "Enter" ? "\r" : undefined;
  const commands = modifiers === 2 ? { c: ["copy"], x: ["cut"], v: ["paste"] }[k.toLowerCase()] : undefined;
  await page.send("Input.dispatchKeyEvent", { type: text ? "keyDown" : "rawKeyDown", key: k, code, windowsVirtualKeyCode, modifiers, text, commands });
  await page.send("Input.dispatchKeyEvent", { type: "keyUp", key: k, code, windowsVirtualKeyCode, modifiers });
}
const type = async (text) => { for (const ch of text) await press(ch); };
const mouse = (type, x, y, o = {}) => page.send("Input.dispatchMouseEvent", { type, x, y, button: "left", buttons: type === "mouseReleased" ? 0 : 1, clickCount: 1, ...o });
async function click(x, y, o = {}) { await mouse("mousePressed", x, y, o); await mouse("mouseReleased", x, y, o); }
async function drag(a, z) { await mouse("mouseMoved", ...a, { buttons: 0, button: "none" }); await mouse("mousePressed", ...a); for (let i = 1; i <= 6; i++) { await mouse("mouseMoved", a[0] + ((z[0] - a[0]) * i) / 6, a[1] + ((z[1] - a[1]) * i) / 6); await sleep(15); } await mouse("mouseReleased", ...z); await sleep(60); }
/** Middle of a cell, or (dx, dy) of its size from its corner. */
const at = (ref, dx = 0.5, dy = 0.5) => js((ref, dx, dy) => { const g = om.grid(), m = /([A-Z]+)(\d+)/.exec(ref), q = g.cellRect(+m[2] - 1, m[1].charCodeAt(0) - 65), o = g.canvas.getBoundingClientRect(); return [o.left + q.x + q.w * dx, o.top + q.y + q.h * dy]; }, ref, dx, dy);
const header = (h) => js((h) => { const g = om.grid(), o = g.canvas.getBoundingClientRect(), row = /\d/.test(h), q = g.cellRect(row ? +h - 1 : 0, row ? 0 : h.charCodeAt(0) - 65); return row ? [o.left + 12, o.top + q.y + q.h / 2] : [o.left + q.x + q.w / 2, o.top + 8]; }, h);
const select = async (ref) => { const [a, z = a] = ref.split(":"); if (a === z) await click(...(await at(a))); else await drag(await at(a), await at(z)); };
/** Open a menu path: point at each submenu until its items are there, click the last. */
async function menu(...labels) {
  for (const [i, l] of labels.entries()) {
    let p = null;
    for (let n = 0; n < 40 && !p; n++) {
      p = await js((l) => { const e = [...document.querySelectorAll(".menu-item, .item")].reverse().find((e) => e.offsetParent && e.textContent.trim().startsWith(l)); if (!e) return null; const q = e.getBoundingClientRect(); return [q.x + q.width / 2, q.y + q.height / 2]; }, l);
      if (!p) await sleep(25);
    }
    if (!p) throw new Error("no menu item " + l);
    await mouse("mouseMoved", ...p, { buttons: 0, button: "none" });
    if (i === labels.length - 1) await click(...p);
    await sleep(80);
  }
}
const rightClick = async (p) => { await click(...p, { button: "right", buttons: 2 }); await sleep(80); };
// ---- the workbook
const get = (...refs) => js((refs) => refs.map((ref) => { const [sh, r] = ref.includes("!") ? ref.split("!") : [null, ref], m = /([A-Z]+)(\d+)/.exec(r); const s = sh ? om.wb().sheets.find((x) => x.name === sh) : om.sheet(); const c = s.cells.get((+m[2] - 1) * 16384 + m[1].charCodeAt(0) - 65); return !c ? null : c.f !== undefined ? "=" + c.f : c.v; }), refs);
const vals = (...refs) => js((refs) => refs.map((r) => { const m = /([A-Z]+)(\d+)/.exec(r), c = om.sheet().cells.get((+m[2] - 1) * 16384 + m[1].charCodeAt(0) - 65); return c ? (c.v && c.v.e) || c.v : null; }), refs);
/** A new workbook: { Sheet1: [["a", 1], ...], Two: [...] }. */
async function fresh(sheets, locale = "tr") {
  await page.send("Page.navigate", { url: `http://127.0.0.1:${WEB}/?new=xlsx` });
  for (let i = 0; i < 300; i++) { try { if (await page.evaluate("!!(window.om && om.grid() && om.app.shown)")) break; } catch { /* loading */ } await sleep(50); }
  await js((sheets, locale) => {
    window.onbeforeunload = null; om.setLocaleId(locale, false);
    const w = om.wb(), base = w.sheets[0]; w.sheets.length = 0;
    Object.entries(sheets).forEach(([name, rows], i) => {
      const s = { ...base, name, sheetId: i + 1, rId: "", part: "", cells: new Map(), rows: new Map(), cols: [], merges: [], hyperlinks: [], rawBlocks: [], view: { ...base.view }, hiddenRowsByFilter: new Set(), dirtyRows: new Set(), maxRow: -1, maxCol: -1, dirty: true, formulaKeys: undefined };
      rows.forEach((row, r) => row.forEach((v, c) => { if (v === null) return; s.cells.set(r * 16384 + c, typeof v === "string" && v[0] === "=" ? { v: null, f: v.slice(1), s: 0 } : { v, s: 0 }); s.maxRow = Math.max(s.maxRow, r); s.maxCol = Math.max(s.maxCol, c); }));
      w.sheets.push(s);
    });
    w.active = 0; om.app.engine.recalcAll(); om.grid().setSheet(0); om.grid().invalidate();
  }, sheets, locale);
  await sleep(120);
  if (Object.keys(sheets).length > 1) { await press("PageDown", "ctrl"); await press("PageUp", "ctrl"); }   // draws the tabs of the sheets put in above
  await click(...(await at("A1")));
}
const undo = async (n = 1) => { for (let i = 0; i < n; i++) await press("z", "ctrl"); await sleep(40); };

let failed = 0, passed = 0;
let turn = 0;
async function check(name, f) {
  if (only && !name.includes(only)) return;
  // The clipboard belongs to the computer: what uses it stays in one browser.
  if (!only && PART !== undefined && (/cop(y|ied)|paste/.test(name) ? 0 : turn++ % 3 ? 1 : 0) !== part) return;
  const before = errors.length;
  try {
    await f((got, want, what = "") => { if (JSON.stringify(got) !== JSON.stringify(want)) throw new Error(`${what} got ${JSON.stringify(got)}, wanted ${JSON.stringify(want)}`); });
    if (errors.length > before) throw new Error("console: " + errors.slice(before).join(" | "));
    passed++; console.log("  ok   " + name);
  } catch (e) { failed++; console.log("  FAIL " + name + "\n       " + String(e.message).slice(0, 600)); }
}

try {
  await check("typing: formulas with ; and Turkish names, phone numbers, plus signs", async (eq) => {
    await fresh({ Sheet1: [] });
    for (const t of ["=TOPLA(1,5;2)", "+90 555 010 20 30", "+A1*2", "+5"]) { await type(t); await press("Enter"); }
    eq(await get("A1", "A2", "A3", "A4"), ["=TOPLA(1.5;2)", "+90 555 010 20 30", "=A1*2", 5]);
    eq(await vals("A1", "A3"), [3.5, 7]);
  });
  // The pointer over the corner of the selection while selecting, on a sheet with merged cells, was an endless loop.
  await check("selecting across the fill handle on a sheet with merged cells", async (eq) => {
    await fresh({ Sheet1: [[1, 2, 3], [4, 5, 6], ["merged"]] });
    await js(() => { om.sheet().merges = [{ r1: 2, c1: 0, r2: 2, c2: 1 }]; om.grid().invalidate(); });
    const sel = () => js(() => { const { r1, c1, r2, c2 } = om.grid().selection.ranges[0]; return [r1, c1, r2, c2]; });
    await select("A1");
    await mouse("mousePressed", ...(await at("A1"))); await mouse("mouseMoved", ...(await at("A1", 0.98, 0.9))); eq(await sel(), [0, 0, 0, 0], "on the handle");
    await mouse("mouseMoved", ...(await at("B2"))); await mouse("mouseMoved", ...(await at("B2", 0.98, 0.9))); eq(await sel(), [0, 0, 1, 1], "on the next one");
    await mouse("mouseMoved", ...(await at("A3"))); await mouse("mouseReleased", ...(await at("A3"))); eq(await sel(), [0, 0, 2, 1], "with the merged cell");
  });
  await check("F2 and Enter leave a cell as it was", async (eq) => {
    await fresh({ Sheet1: [["0555"], ["+A1 note"], ["1/2"], ["1234567890123"]] });
    for (let i = 0; i < 4; i++) { await press("F2"); await press("Enter"); }
    eq(await get("A1", "A2", "A3", "A4"), ["0555", "+A1 note", "1/2", "1234567890123"]);
    eq(await js(() => om.app.history.canUndo()), false, "undo");
  });
  await check("copy moves relative references, cut keeps them and takes others along", async (eq) => {
    await fresh({ Sheet1: [[1, "=A1*2"], [2], ["=A1+1"]], Two: [["=Sheet1!A1"]] });
    await select("B1"); await press("c", "ctrl"); await sleep(80); await select("B2"); await press("v", "ctrl"); await sleep(150);
    eq(await get("B2"), ["=A2*2"], "copy");
    await select("A1"); await press("x", "ctrl"); await sleep(80); await select("D5"); await press("v", "ctrl"); await sleep(150);
    eq(await get("A1", "D5", "B1", "A3", "Two!A1"), [null, 1, "=D5*2", "=D5+1", "=Sheet1!D5"], "cut");
    await undo();
    eq(await get("A1", "D5", "B1", "A3", "Two!A1"), [1, null, "=A1*2", "=A1+1", "=Sheet1!A1"], "undo");
  });
  await check("inserting and deleting rows: other sheets follow, undo restores them", async (eq) => {
    await fresh({ Sheet1: [[1], [2], [3], [4], [5]], Two: [["=Sheet1!A3"], ["=SUM(Sheet1!A1:A5)"]] });
    await click(...(await header("2"))); await press("=", "ctrl alt"); await sleep(80);
    eq(await get("A2", "A3", "Two!A1", "Two!A2"), [null, 2, "=Sheet1!A4", "=SUM(Sheet1!A1:A6)"], "insert");
    await undo();
    eq(await get("A2", "A3", "Two!A1", "Two!A2"), [2, 3, "=Sheet1!A3", "=SUM(Sheet1!A1:A5)"], "undo");
    await click(...(await header("1"))); await click(...(await header("3")), { modifiers: 2 }); await click(...(await header("5")), { modifiers: 2 });
    await rightClick(await header("5")); await menu("Delete 3 rows");
    eq(await get("A1", "A2", "A3", "Two!A1", "Two!A2"), [2, 4, null, "=#REF!", "=SUM(Sheet1!A1:A2)"], "delete");
    await undo();
    eq(await get("A1", "A3", "A5", "Two!A1", "Two!A2"), [1, 3, 5, "=Sheet1!A3", "=SUM(Sheet1!A1:A5)"], "undo delete");
  });
  await check("undo still finds its sheet after the tabs were reordered", async (eq) => {
    await fresh({ Sheet1: [["one"]], Two: [["two"]] });
    await type("x"); await press("Enter");
    await rightClick(await js(() => { const q = document.querySelector('.sheet-tab[data-idx="0"]').getBoundingClientRect(); return [q.x + q.width / 2, q.y + q.height / 2]; })); await menu("Move right");
    await undo();
    eq(await get("Sheet1!A1", "Two!A1"), ["one", "two"]);
  });
  await check("dragging: a block, a column header, the fill handle", async (eq) => {
    await fresh({ Sheet1: [["a", "b", "c", "=A1"], ["1", "2", "3"]] });
    await select("A1:A2"); await drag(await at("A1", 0.5, 0), await at("A4", 0.5, 0.2));
    eq(await get("A1", "A4", "A5", "D1"), [null, "a", "1", "=A4"], "block"); await undo();
    eq(await get("A1", "A4", "D1"), ["a", null, "=A1"], "undo");
    await click(...(await header("A"))); await drag(await header("A"), (await at("C1", 0.9)).map((v, i, a) => (i ? a[1] - 18 : v)));
    eq(await get("A1", "B1", "C1", "D1"), ["b", "c", "a", "=C1"], "header"); await undo();
    eq(await get("A1", "B1", "C1", "D1"), ["a", "b", "c", "=A1"], "undo header");
    await fresh({ Sheet1: [[1], [2]] });
    await select("A1:A2"); await drag(await at("A2", 1, 1), await at("A5", 0.9, 0.9));
    eq(await get("A3", "A4", "A5"), [3, 4, 5], "fill");
  });
  await check("sorting keeps rows whole and leaves blanks last", async (eq) => {
    await fresh({ Sheet1: [["name", "n"], ["b", 2], ["ç", null], ["a", 9], ["c", 1]] });
    await select("B2"); await rightClick(await at("B2")); await menu("Sort range Z → A");
    eq(await get("A1", "A2", "B2", "A3", "B3", "A4", "B4", "A5", "B5"), ["name", "a", 9, "b", 2, "c", 1, "ç", null]);
    await undo(); eq(await get("A2", "A5"), ["b", "c"], "undo");
    await click(...(await header("A"))); await rightClick(await header("A")); await menu("Sort sheet A → Z");
    eq(await get("A1", "A2", "A3", "A4", "A5"), ["name", "a", "b", "c", "ç"]);
  });
  await check("filter: values, sort inside, insert a column, clear", async (eq) => {
    await fresh({ Sheet1: [["city", "n"], ["İzmir", 3], ["Ankara", 1], ["İzmir", 2]] });
    await press("L", "ctrl shift"); await sleep(60);
    const btn = await js(() => { const g = om.grid(), q = g.cellRect(0, 0), b = g.filterBtnRect(q.x, q.y, q.w, q.h), o = g.canvas.getBoundingClientRect(); return [o.left + b.x + b.s / 2, o.top + b.y + b.s / 2]; });
    await click(...btn); await sleep(120);
    await type("IZM"); await press("Enter"); await sleep(120);
    eq(await js(() => [...om.sheet().hiddenRowsByFilter]), [2], "hidden rows");
    await click(...(await header("A"))); await press("=", "ctrl alt"); await sleep(80);
    eq(await js(() => [[...om.sheet().hiddenRowsByFilter], om.sheet().autoFilter.c1]), [[2], 1], "after inserting a column");
    await undo(); eq(await js(() => [[...om.sheet().hiddenRowsByFilter], om.sheet().autoFilter.c1]), [[2], 0], "undo");
    await press("L", "ctrl shift"); eq(await js(() => [om.sheet().hiddenRowsByFilter.size, om.sheet().autoFilter]), [0, null], "removed");
  });
  await check("find: any of the i's, and replace keeps formulas and ids", async (eq) => {
    await fresh({ Sheet1: [["INFO"], ["ILIK bilgi"], ["=1+1"], ["0555 1"]], Two: [["info"], ["info"], ["info"]] });
    await press("h", "ctrl"); await sleep(80); await press("a", "ctrl"); await type("info"); await sleep(250);
    eq(await js(() => document.querySelector("#findbar .count").textContent), "1 of 1");
    const tab = (i) => js((i) => { const q = document.querySelector(`.sheet-tab[data-idx="${i}"]`).getBoundingClientRect(); return [q.x + q.width / 2, q.y + q.height / 2]; }, i);
    await click(...(await tab(1))); eq(await js(() => document.querySelector("#findbar .count").textContent), "1 of 3", "other tab"); await click(...(await tab(0)));
    await click(...(await js(() => { const q = document.querySelector('#findbar input[aria-label="Find"]').getBoundingClientRect(); return [q.x + 20, q.y + q.height / 2]; })));
    await press("a", "ctrl"); await type("ilik"); await sleep(250);
    eq(await js(() => document.querySelector("#findbar .count").textContent), "1 of 1", "ilik");
    await press("a", "ctrl"); await type(" 1"); await press("Tab"); await sleep(250);
    await js(() => { const r = document.querySelector('#findbar input[aria-label="Replace with"]'); r.focus(); r.value = "2"; });
    await press("a", "alt"); await sleep(100);
    eq(await get("A3", "A4"), ["=1+1", "05552"], "replace");
  });
  await check("paste from a web page and from text", async (eq) => {
    await fresh({ Sheet1: [] });
    const paste = (html, text) => js((html, text) => { const d = new DataTransfer(); if (html) d.setData("text/html", html); d.setData("text/plain", text); document.getElementById("keyproxy").dispatchEvent(new ClipboardEvent("paste", { clipboardData: d, bubbles: true, cancelable: true })); }, html, text);
    await paste('<table><tr><td rowspan=2>a</td><td>b\n     c</td></tr><tr><td>d<br>e</td></tr></table>', "x");
    eq(await get("A1", "B1", "A2", "B2"), ["a", "b c", null, "d\ne"], "html");
    await select("D1"); await paste(null, '12" pipe\t5\n"x\ny"\t"q\n');
    eq(await get("D1", "E1", "D2", "E2"), ['12" pipe', 5, "x\ny", '"q'], "text");
  });
  await check("sheets: rename, duplicate and delete keep formulas right", async (eq) => {
    await fresh({ Sheet1: [[7]], Two: [["=Sheet1!A1"]] });
    const tab = (i) => js((i) => { const q = document.querySelector(`.sheet-tab[data-idx="${i}"]`).getBoundingClientRect(); return [q.x + q.width / 2, q.y + q.height / 2]; }, i);
    await rightClick(await tab(0)); await menu("Rename"); await press("a", "ctrl"); await type("Q1 plan"); await press("Enter"); await sleep(60);
    eq(await get("Two!A1"), ["='Q1 plan'!A1"], "rename");
    await rightClick(await tab(0)); await menu("Duplicate"); await sleep(60);
    eq(await js(() => om.wb().sheets.map((s) => s.name)), ["Q1 plan", "Copy of Q1 plan", "Two"], "duplicate");
    await js(() => { window.confirm = () => true; });
    await rightClick(await tab(0)); await menu("Delete"); await sleep(80);
    eq(await get("Two!A1"), ["=#REF!"], "delete");
  });
  await check("widths, freezing and hiding undo one by one and keep the data", async (eq) => {
    await fresh({ Sheet1: [["a", "b"], ["c", "d"]] });
    const state = () => js(() => { const s = om.sheet(); return [s.freeze?.rows ?? 0, !!s.rows.get(1)?.hidden, s.cells.size]; });
    await js(() => { om.sheet().freeze = null; om.sheet().autoFreeze = false; });
    await click(...(await header("2"))); await rightClick(await header("2")); await menu("Hide row"); eq(await state(), [0, true, 4], "hide");
    await click(...(await at("A1"))); await rightClick(await at("A1")); await menu("Freeze", "1 row"); eq(await state(), [1, true, 4], "freeze");
    await undo(); eq(await state(), [0, true, 4], "undo freeze"); await undo(); eq(await state(), [0, false, 4], "undo hide");
  });
  await check("drop-down lists: made, chosen from, typed, refused, from a range, saved", async (eq) => {
    const button = (t) => js((t) => { const e = [...document.querySelectorAll(".dialog button")].find((e) => e.textContent === t); if (!e) throw new Error("no button " + t); e.click(); }, t), dialog = () => js(() => document.querySelector(".dialog")?.textContent || null);
    const arrow = (ref) => js((ref) => { const g = om.grid(), m = /([A-Z]+)(\d+)/.exec(ref), q = g.cellRect(+m[2] - 1, m[1].charCodeAt(0) - 65), o = g.canvas.getBoundingClientRect(); return [o.left + q.x + q.w - 9, o.top + q.y + q.h - 9]; }, ref);
    const fill = async (values) => { await menu2("Data", "Drop-down list"); await js((v) => { const t = document.querySelector(".rule-dialog textarea"); t.value = v; }, values); await button("Apply"); await sleep(60); };
    const menu2 = async (title, item) => { await click(...(await js((t) => { const e = [...document.querySelectorAll(".menu-title")].find((e) => e.textContent === t).getBoundingClientRect(); return [e.x + 8, e.y + 8]; }, title))); await sleep(60); await menu(item); await sleep(60); };
    await fresh({ Sheet1: [["State", "No"]], Two: [["Kargo"], ["İade"], ["Stok"], ["Kargo"]] });
    await select("A2:A5"); await fill("Açık\nKapalı\n5");
    await click(...(await arrow("A3"))); await sleep(60); eq(await js(() => [...document.querySelectorAll(".cell-list .item")].map((e) => e.textContent)), ["Açık", "Kapalı", "5"], "choices");
    await press("ArrowDown"); await press("Enter"); await sleep(40); eq(await get("A3"), ["Kapalı"], "chosen with the keys");
    await press("ArrowDown", "alt"); await sleep(60); await press("5"); await sleep(30); await press("Enter"); await sleep(40); eq(await get("A3"), [5], "a number is a number");
    await select("A2"); await type("KAPALI"); await press("Enter"); eq(await get("A2"), ["Kapalı"], "typed in capitals");
    await select("A4"); await type("else"); await press("Enter"); await sleep(60); eq([await get("A4"), /Açık, Kapalı, 5/.test(await dialog())], [[null], true], "refused");
    await button("Try again"); await sleep(60); await press("Backspace"); for (let i = 0; i < 3; i++) await press("Backspace"); await type("5"); await press("Enter"); eq([await get("A4"), await dialog()], [[5], null], "tried again");
    await select("B2"); await fill("=Two!A1:A4"); await press("ArrowDown", "alt"); await sleep(60); eq(await js(() => [...document.querySelectorAll(".cell-list .item")].map((e) => e.textContent)), ["Kargo", "İade", "Stok"], "from another sheet");
    await type("iade"); await sleep(30); await press("Enter"); await sleep(40); eq(await get("B2"), ["İade"], "narrowed down");
    await click(...(await header("2"))); await press("=", "ctrl alt"); await sleep(80);
    await js(() => { om.app.wb = om.loadXlsx(om.writeXlsx(om.wb()), null); om.grid().wb = om.app.wb; om.grid().setSheet(0); });
    eq(await js(async () => { const V = await import("/src/sheets/validation.ts"); return V.rulesOf(om.sheet()).map((r) => [r.type, r.f1, r.arrow, r.strict, JSON.stringify(r.ranges[0])].join(" ")); }), ['list "Açık,Kapalı,5" true stop {"r1":2,"c1":0,"r2":5,"c2":0}', 'list Two!A1:A4 true stop {"r1":2,"c1":1,"r2":2,"c2":1}'], "saved, after a row was put in");
  });
  await check("conditional formats: made in the dialog, follow the values, undone, removed", async (eq) => {
    const look = (ref) => js((ref) => { const g = om.grid(), m = /([A-Z]+)(\d+)/.exec(ref); return g.looks.at(om.sheet(), +m[2] - 1, m[1].charCodeAt(0) - 65)?.fill || null; }, ref), looks = async () => { const out = []; for (const r of ["A2", "A3", "A4"]) out.push(await look(r)); return out; };
    const pixel = (ref) => js((ref) => { const g = om.grid(), m = /([A-Z]+)(\d+)/.exec(ref), q = g.cellRect(+m[2] - 1, m[1].charCodeAt(0) - 65), d = g.dpr; return [...g.canvas.getContext("2d").getImageData((q.x + 4) * d, (q.y + 4) * d, 1, 1).data].slice(0, 3); }, ref);
    const openDialog = async () => { await click(...(await js(() => { const e = [...document.querySelectorAll(".menu-title")].find((e) => e.textContent === "Format").getBoundingClientRect(); return [e.x + 8, e.y + 8]; }))); await sleep(60); await menu("Conditional formatting"); await sleep(60); };
    const button = (t) => js((t) => [...document.querySelectorAll(".dialog button")].find((e) => e.textContent === t).click(), t);
    await fresh({ Sheet1: [["n"], [5], [50], [500]] });
    await select("A2:A4"); await openDialog(); await js(() => { document.querySelector(".rule-dialog input[type=text]").value = "40"; }); await button("Add rule"); await sleep(60);
    eq(await js(() => [...document.querySelectorAll(".cond-item")].map((e) => e.textContent)), ["AbcValue is greater than 40A2:A4✕"], "listed"); await button("Close"); await sleep(60);
    eq(await looks(), [null, "FFC7CE", "FFC7CE"], "marked"); await select("C1"); await sleep(60); eq(await pixel("A3"), [255, 199, 206], "drawn");
    await select("A2"); await type("41"); await press("Enter"); await sleep(40); eq(await looks(), ["FFC7CE", "FFC7CE", "FFC7CE"], "follows the value");
    await press("z", "ctrl"); await press("z", "ctrl"); await sleep(40); eq(await looks(), [null, null, null], "undone"); await press("y", "ctrl"); await sleep(40); eq(await looks(), [null, "FFC7CE", "FFC7CE"], "again");
    await openDialog(); await js(() => document.querySelector(".cond-del").click()); await sleep(40); eq(await js(() => document.querySelector(".cond-list").textContent), "This sheet has no rules yet.", "removed"); await button("Close"); eq(await looks(), [null, null, null], "gone");
  });
  await check("notes: written with the keyboard, shown under the mouse, deleted, undone", async (eq) => {
    const notes = () => js(async () => { const N = await import("/src/sheets/notes.ts"); return [...N.notesOf(om.wb(), om.sheet()).values()].map((n) => n.text); }), tip = () => js(() => document.querySelector(".cell-tip")?.textContent || null);
    const over = async (ref) => { await mouse("mouseMoved", ...(await at(ref)), { buttons: 0, button: "none" }); await sleep(260); };
    await fresh({ Sheet1: [["a", "b"]] });
    await select("B1"); await press("F2", "shift"); await sleep(60); await type("ask"); await press("Enter"); await type("again"); await press("Escape"); await sleep(60);
    eq([await notes(), await get("B1")], [["ask\nagain"], ["b"]], "written"); await type("x"); await press("Enter"); eq(await get("B1"), ["x"], "the keys go to the cells again");
    await over("B1"); eq(await tip(), "ask\nagain", "shown"); await over("A1"); eq(await tip(), null, "hidden");
    await rightClick(await at("B1")); await menu("Delete note"); await sleep(60); eq(await notes(), [], "deleted"); await press("z", "ctrl"); await sleep(60); eq(await notes(), ["ask\nagain"], "undone");
  });
  await check("pictures: put in, dragged, resized, copied, deleted, undone, saved", async (eq) => {
    await fresh({ Sheet1: [[1, 2], [3, 4]] });
    // kind and place of each: cell of the corner, size in px
    const list = () => js(async () => { const D = await import("/src/sheets/drawings.ts"), g = om.grid(); return D.shapesOf(om.wb(), om.sheet()).map((s) => { const b = g.objectBox(s), p = g.placement(b); return `${s.kind} ${p.from.r},${p.from.c} ${Math.round(b.w)}x${Math.round(b.h)}`; }); });
    const mid = (i, fx = 0.5, fy = 0.5) => js(async (i, fx, fy) => { const D = await import("/src/sheets/drawings.ts"), g = om.grid(), b = g.objectBox(D.shapesOf(om.wb(), om.sheet())[i]), o = g.canvas.getBoundingClientRect(), z = g.cellRect(0, 0), c = g.boxOf(0, 0); return [o.left + z.x - c.x + b.x + b.w * fx, o.top + z.y - c.y + b.y + b.h * fy]; }, i, fx, fy);
    await select("B3");
    await js(async () => { const c = document.createElement("canvas"); c.width = 200; c.height = 100; const g = c.getContext("2d"); g.fillStyle = "#c64"; g.fillRect(0, 0, 200, 100); const b = await new Promise((r) => c.toBlob(r)); await om.pictures.insert(new Uint8Array(await b.arrayBuffer()), "png", "red.png"); });
    eq(await list(), ["picture 2,1 200x100"], "put in");
    let p = await mid(0); await drag(p, [p[0] + 64 * 3, p[1] + 20 * 4]); eq(await list(), ["picture 6,4 200x100"], "dragged");
    p = await mid(0, 1, 1); await drag(p, [p[0] + 100, p[1] + 10]); eq(await list(), ["picture 6,4 300x150"], "resized in proportion");
    await press("c", "ctrl"); await sleep(250); await press("v", "ctrl"); await sleep(300); eq((await list()).length, 2, "pasted"); eq((await list())[1].split(" ")[2], "300x150", "size of the copy");
    await press("Delete"); await sleep(50); eq((await list()).length, 1, "deleted");
    await select("A1"); await press("Delete"); eq(await get("A1"), [null], "Delete is for the cell again"); await undo(2); eq((await list()).length, 2, "delete undone"); await undo(); eq((await list()).length, 1, "paste undone");
    await click(...(await header("2"))); await press("=", "ctrl alt"); await sleep(80); eq(await list(), ["picture 7,4 300x150"], "a row put in above");
    await js(() => { om.app.wb = om.loadXlsx(om.writeXlsx(om.wb()), null); om.grid().wb = om.app.wb; om.grid().setSheet(0); om.grid().invalidate(); }); eq(await list(), ["picture 7,4 300x150"], "saved and opened");
    await undo(4);
  });
  await check("a saved workbook opens again as it was", async (eq) => {
    await fresh({ Sheet1: [["=TODAY()", "x\ny"], [1.5, "=A2*2"]] });
    await select("A2"); await press("4", "ctrl shift"); await sleep(50);
    eq(await js(() => { const w = om.loadXlsx(om.writeXlsx(om.wb(), "xlsx"), null), c = (k) => w.sheets[0].cells.get(k); return [c(0).f, c(1).v, c(16384).v, c(16385).f, c(16385).v, w.styles.xfs.length > 1]; }), ["TODAY()", "x\ny", 1.5, "A2*2", 3, true]);
  });
  await check("printing: every column, and text runs over empty cells only", async (eq) => {
    await fresh({ Sheet1: [["a title longer than one cell", null, null, "x"], ["a text cut by the cell beside it", "x"], Array.from({ length: 30 }, (_x, i) => "c" + i)] });
    await page.evaluate("window.print = () => { window.__print = true; }; void 0");
    await press("p", "ctrl"); await sleep(120);
    await js(() => { const d = document.querySelector(".dialog"); d.querySelector("input[type=checkbox]").checked = false; [...d.querySelectorAll("button")].find((b) => b.textContent.trim() === "Print").click(); });
    for (let i = 0; i < 40 && !(await page.evaluate("!!window.__print")); i++) await sleep(50);
    await page.send("Emulation.setEmulatedMedia", { media: "print" });
    eq(await js(() => {
      const t = [...document.querySelectorAll("#print-sheet table")], box = (r) => t[0].rows[r].cells[0].querySelector("div");
      return [t.flatMap((x) => [...x.rows[2].cells].map((c) => c.textContent)).join() === Array.from({ length: 30 }, (_x, i) => "c" + i).join(), t.every((x) => x.offsetWidth <= 720), box(0).scrollWidth <= box(0).clientWidth, box(1).scrollWidth > box(1).clientWidth, getComputedStyle(t[0].rows[0].cells[0]).fontFamily.includes("Calibri")];
    }), [true, true, true, true, true]);
    await page.send("Emulation.setEmulatedMedia", { media: "" });
    await page.evaluate("window.dispatchEvent(new Event('afterprint')); void 0");
  });
} finally {
  clearTimeout(giveUp); cdp.close(); b.proc.kill(); await server.close();
}
console.log(`${passed} passed, ${failed} failed`);
process.exit(failed ? 1 : 0);
