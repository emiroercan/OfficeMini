// Sheets application shell: menus, toolbar, formula bar, cell editing,
// clipboard, rows/columns, sorting, filtering, find/replace, sheet tabs,
// files, recovery and printing. Mirrors the Words shell in main.ts.
import { Grid, GridEvents, Hit } from "./grid";
import {
  Workbook, Sheet, Range, Cell, key, rowOf, colOf, cellRef, rangeRef, rangeRefShort, parseRef, colName, MAXR, MAXC, newSheet, setColWidth, setRowHeight, pxToChars,
  charsToPx, colWidthChars, colHidden, rowHeightPx, mergeAt, inRange, normRange, quoteSheet, isError, Hyperlink, Value,
  rowHidden, hidesRows, colHiddenTest, visibleRows, visibleCols, visibleParts, visibleRowsFrom, visibleColsFrom, runsOf,
} from "./model";
import { loadXlsx } from "./xlsx-read";
import { writeXlsx } from "./xlsx-write";
import { csvToWorkbook, blankWorkbook, sheetToCsv, encodeCsv, csvCellText, isIdText, CsvOptions } from "./csv";
import { StyleResolver } from "./render-style";
import { Engine } from "./formula/engine";
import {
  History, Entry, CellChange, cellsEntry, styleEntry, StylePatch, ValueConverter, inputCell, structuralEntry, layoutEntry, linksEntry, combine, insertDelete, deleteRuns, moveColsRows, moveCellRefs,
  renameSheet, removeSheet, duplicateSheet as copySheet, fillChanges, sortChanges, sortOrder, movedLinks, hasMerges, clearChanges, boundRange, emptyStyle, xfWith, SelSnapshot, movedCell,
} from "./edit";
import { copyRange, pasteInternal, pasteExternal, parseExternal, parseFormulas, isOurHtml, isSheetHtml, internalClip, clearInternalClip, cancelCut, PasteMode } from "./clipboard";
import { setLocale, locale, detectLocale, LOCALES, presets, formatValue, editText, parseInput, todaySerial, nowSerial, isDateFormat, foldText } from "./numfmt";
import { CellEditor } from "./celledit";
import { dataBlock, looksLikeHeader, applyFilters, filterState, setFilterState, mapFilterState, clearFilterState, filterBottom, showFilterPopup, displayOf, columnFiltered, FormulaRowTest } from "./filter";
import { shiftFormula, LineMap, insertLines, deleteLines, moveLines } from "./formula/tokens";
import { printDialog, printSheet } from "./print";
import { pictureTools, PICTURE_TYPES } from "./pictures";
import { cellPicture, releasePictures } from "./drawings";
import { Rule, ListItem, ruleAt, hasList, listItems, sameItem, accepts, setRule } from "./validation";
import { showChoices, refuse, ruleDialog, cellTip } from "./validation-ui";
import { CondFormats, addCondRule, removeCondRule, clearCondRules } from "./condformat";
import { condDialog } from "./condformat-ui";
import { notesOf, setNote } from "./notes";
import { pivotDialog, computePivot, pivotDefs, PivotDef } from "./pivot";
import { setDarkMode } from "../docx/props";
import { el, showMenu, MenuItem, tooltip, closeAllPopups, icon, showPopup } from "../ui/widgets";
import { showDialog, promptDialog, closeDialog, dialogOpen } from "../ui/dialog-core";
import { checkForUpdates, onBeforeUpdate } from "../updater";
import { recoveryIdFor, claimRecovery, recoveriesInUse, copyBeforeClose } from "../recovery";
import { installNativeMenu, refreshNativeMenu, MenuSpec } from "../native-menu";
import * as F from "../files";

type Kind = "xlsx" | "csv" | "new";
const SHEET_EXT = ["xlsx", "xlsm", "xltx", "xltm", "csv", "tsv"];
const TEXT_EXT = ["csv", "tsv", "txt"];
const isMac = /Mac|iPhone|iPad/.test(navigator.platform);
const MOD = isMac ? "⌘" : "Ctrl";

const app = {
  wb: null as Workbook | null,
  grid: null as Grid | null,
  styles: null as StyleResolver | null,
  engine: null as Engine | null,
  history: new History(),
  editor: null as CellEditor | null,
  editSheet: -1,
  path: null as string | null,
  kind: "new" as Kind,
  dirty: false,
  /** Counts edits, so that one made while a save is still being written keeps the document unsaved. */
  rev: 0,
  zoom: 1,
  theme: "light" as "light" | "dark",
  settings: {} as F.Settings,
  welcome: false,
  recoveryId: null as string | null,
  shown: false,
  tabStartCol: null as number | null,
  toolbar: null as ReturnType<typeof buildToolbar> | null,
  status: null as ReturnType<typeof buildStatusbar> | null,
  findbar: null as ReturnType<typeof buildFindbar> | null,
};

const $ = (id: string) => document.getElementById(id)!;
const wb = () => app.wb!;
const grid = () => app.grid!;
const sheet = () => grid().sheet();
const styles = () => app.styles!;

// DOM pieces created in buildWorkspace()
let namebox: HTMLInputElement, finput: HTMLTextAreaElement, gridHost: HTMLElement, celled: HTMLTextAreaElement, tabsEl: HTMLElement;
/** The menu-bar definitions, captured so the macOS native menu bar can mirror them (native-menu.ts). */
let menuSpec: MenuSpec[] = [];
/**
 * Invisible textarea that holds keyboard focus while the grid is "focused". Copy / cut / paste
 * then arrive as native clipboard events in every webview (Chromium, WebKitGTK, WebKit) without
 * needing the async clipboard API or permissions, and typing starts a cell edit from keydown.
 */
let keyProxy: HTMLTextAreaElement;
function focusGrid() { keyProxy.focus({ preventScroll: true }); keyProxy.select(); }

// ---------------------------------------------------------------------------
// Title / dirty

function docName(): string { return app.path ? F.basename(app.path) : app.kind === "csv" ? "Untitled.csv" : "Untitled.xlsx"; }
function updateTitle() {
  const t = `${docName()}${app.dirty ? " •" : ""} - OfficeMini`;
  document.title = t;
  F.setWindowTitle(t);
}
function setDirty(d: boolean) {
  if (d) app.rev++;
  if (app.dirty === d) return;
  app.dirty = d;
  updateTitle();
  updateStatus();
}
function flash(msg: string) { app.status?.flash(msg); }

// ---------------------------------------------------------------------------
// Workspace DOM

function buildWorkspace() {
  const ws = $("workspace");
  ws.classList.add("sheets");
  $("pagearea").style.display = "none";
  $("source").style.display = "none";
  namebox = el("input", { class: "namebox", type: "text", spellcheck: "false", autocomplete: "off", "aria-label": "Name box" });
  tooltip(namebox, "Name box: type a cell or range (e.g. B3 or A1:C10) and press Enter");
  finput = el("textarea", { class: "finput", rows: "1", spellcheck: "false", "aria-label": "Formula bar" });
  const fbar = el("div", { id: "fbar" }, el("span", { class: "fx" }, "fx"), finput);
  gridHost = el("div", { tabindex: "-1" });
  celled = el("textarea", { id: "celled", spellcheck: "false", "aria-label": "Cell editor" });
  keyProxy = el("textarea", { id: "keyproxy", "aria-label": "Spreadsheet", spellcheck: "false", autocomplete: "off", tabindex: "0", style: { position: "absolute", left: "0", top: "0", width: "1px", height: "1px", opacity: "0", padding: "0", border: "0", resize: "none", overflow: "hidden", zIndex: "-1" } });
  keyProxy.value = " ";
  keyProxy.addEventListener("focus", () => keyProxy.select());
  keyProxy.addEventListener("input", () => { keyProxy.value = " "; keyProxy.select(); });
  const gridwrap = el("div", { id: "gridwrap" }, keyProxy, gridHost, celled);
  tabsEl = el("div", { id: "tabs" });
  const welcome = $("welcome");
  // One compact row: sheet tabs (left), the formula bar and the name box at the far right. (The
  // menus and filename live in the custom titlebar above the toolbar.)
  const toprow = el("div", { id: "sheet-toprow" }, tabsEl, fbar, namebox);
  ws.insertBefore(toprow, welcome);
  ws.insertBefore(gridwrap, welcome);
  namebox.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); goToRef(namebox.value.trim()); focusGrid(); }
    else if (e.key === "Escape") { e.preventDefault(); updateNameBox(); focusGrid(); }
    e.stopPropagation();
  });
  namebox.addEventListener("focus", () => namebox.select());
}

function goToRef(text: string) {
  if (!text) return;
  let ref = parseRef(text) || parseRef(text.replace(/[ıİ]/g, "I"));   // the I column, typed on a Turkish keyboard
  if (!ref) {
    const dn = wb().definedNames.find((d) => d.name.toLowerCase() === text.toLowerCase());
    if (dn) ref = parseRef(dn.ref);
  }
  if (!ref) { flash("Not a valid reference: " + text); return; }
  if (ref.sheet) {
    const i = wb().sheets.findIndex((s) => s.name.toLowerCase() === ref!.sheet!.toLowerCase());
    if (i < 0) { flash("No sheet named " + ref.sheet); return; }
    if (i !== grid().sheetIdx()) switchSheet(i);
  }
  grid().setRanges([{ r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 }], { r: ref.r1, c: ref.c1 });
  grid().ensureVisible(ref.r1, ref.c1);
}

// ---------------------------------------------------------------------------
// Workbook lifecycle

function installWorkbook(wbk: Workbook, path: string | null, kind: Kind) {
  if (app.editor?.active) app.editor.finish(null, false);
  releasePictures();
  app.wb = wbk; app.path = path; app.kind = kind;
  app.styles = new StyleResolver(wbk);
  app.engine = new Engine(wbk);
  if (app.engine.needsCalcOnOpen()) app.engine.recalcAll();
  app.history.clear();
  app.recoveryId = null;
  app.tabStartCol = null;
  app.editSheet = -1;
  clearInternalClip();
  if (!app.grid) {
    app.grid = new Grid(gridHost, wbk, app.styles, gridEvents);
    app.grid.zoom = app.zoom;
    app.grid.hidePageBreaks = true;
    installGridExtras();
  } else {
    app.grid.wb = wbk; app.grid.styles = app.styles; app.grid.clipRange = null;
    app.grid.setSheet(wbk.active);
  }
  app.grid.looks = new CondFormats(wbk, () => app.engine!);
  app.grid.invalidate();
  app.dirty = false;
  updateTitle();
  renderTabs();
  updateFbar();
  updateStatus();
  updateToolbarState();
  hideWelcome();
}

function untouched(): boolean { return !app.dirty && app.kind === "new" && !app.path; }

/** Open a file in this window. False when it did not get here: opened elsewhere, or could not be read. */
async function openPath(path: string): Promise<boolean> {
  const ext = F.extname(path);
  if (!SHEET_EXT.includes(ext) && ext !== "txt") {
    // Word / Markdown files belong to the Words editor.
    if (untouched()) { location.search = "?file=" + encodeURIComponent(path); } else F.openInNewWindow(path);
    return false;
  }
  const t0 = performance.now();
  try {
    const bytes = await F.readFile(path);
    const t1 = performance.now();
    let w: Workbook;
    let kind: Kind;
    if (TEXT_EXT.includes(ext)) { w = csvToWorkbook(bytes, F.basename(path)); kind = "csv"; }
    else { w = loadXlsx(bytes, path); kind = "xlsx"; }
    w.path = path;
    const t2 = performance.now();
    installWorkbook(w, path, kind);
    const t3 = performance.now();
    addRecent(path);
    flash(`Opened in ${Math.round(t3 - t0)} ms (read ${Math.round(t1 - t0)}, parse ${Math.round(t2 - t1)}, show ${Math.round(t3 - t2)})`);
    if (F.isTauri) offerRecoveryFor(path);
    return true;
  } catch (e) {
    console.error(e);
    await F.showMessage("Could not open the file.\n\n" + (e as Error).message, "OfficeMini", "error");
    return false;
  }
}

function newWorkbook(kind: "xlsx" | "csv" = "xlsx") {
  const w = blankWorkbook();
  if (kind === "csv") { w.kind = "csv"; w.csvOptions = { delimiter: locale().decimal === "," ? ";" : ",", encoding: "utf-8", bom: true }; }
  installWorkbook(w, null, "new");
  if (kind === "csv") app.kind = "csv";
  updateTitle();
  focusGrid();
}

async function newSpreadsheet() {
  if (untouched()) { newWorkbook(); return; }
  F.openInNewWindow("new:xlsx");
}

const SHEET_FILTERS: F.FileFilter[] = [
  { name: "Spreadsheets", extensions: ["xlsx", "xlsm", "csv", "tsv", "txt"] },
  { name: "Excel Workbook", extensions: ["xlsx", "xlsm"] },
  { name: "CSV", extensions: ["csv", "tsv", "txt"] },
  { name: "Documents", extensions: ["docx", "md", "markdown"] },
  { name: "All files", extensions: ["*"] },
];

async function openFile() {
  const paths = await F.openDialog(SHEET_FILTERS, true);
  if (!paths || !paths.length) return;
  const [first, ...rest] = paths;
  if (untouched()) await openPath(first); else F.openInNewWindow(first);
  for (const p of rest) F.openInNewWindow(p);
}

async function save(): Promise<boolean> {
  // A document the extension opened from a link has no file behind it: Ctrl+S has to ask where.
  // __WEB_BUILD__ is the compile-time flag itself, so the test folds away in the desktop build;
  // F.isWeb would not - it is an import from another chunk, and survives as a call.
  if (!app.path || app.kind === "new" || (__WEB_BUILD__ && F.isRemote(app.path))) return saveAs();
  return writeTo(app.path);
}

async function saveAs(): Promise<boolean> {
  const isCsv = app.kind === "csv" || (app.kind === "new" && wb().kind === "csv");
  const defaultName = app.path ? F.basename(app.path) : isCsv ? "Untitled.csv" : "Untitled.xlsx";
  const filters = isCsv
    ? [{ name: "CSV", extensions: ["csv"] }, { name: "Excel Workbook", extensions: ["xlsx"] }]
    : [{ name: "Excel Workbook", extensions: ["xlsx"] }, { name: "Excel Workbook with macros", extensions: ["xlsm"] }, { name: "CSV (current sheet)", extensions: ["csv"] }];
  const target = await F.saveDialog(app.path ? app.path : defaultName, filters);
  if (!target) return false;
  const ok = await writeTo(target);
  if (ok) {
    app.path = target; wb().path = target;
    app.kind = wb().kind = TEXT_EXT.includes(F.extname(target)) ? "csv" : "xlsx";
    updateTitle(); addRecent(target);
  }
  return ok;
}

function csvText(ext = "csv"): string {
  const s = sheet(), opts = wb().csvOptions;
  const delim = opts?.delimiter || (ext === "tsv" ? "\t" : locale().decimal === "," ? ";" : ",");
  return sheetToCsv(s, delim, (r, c) => csvCellText(s.cells.get(key(r, c)), styles()), opts);
}

/** File and sheet the "only this sheet" question was last answered for. */
let oneSheetOk = "";
async function writeTo(path: string): Promise<boolean> {
  if (app.editor?.active) app.editor.finish(null, true);
  const ext = F.extname(path);
  const w = wb();
  if (TEXT_EXT.includes(ext) && w.sheets.length > 1 && oneSheetOk !== path + "|" + sheet().name) {
    if (!(await F.askYesNo(`A ${ext.toUpperCase()} file holds one sheet. Only "${sheet().name}" will be saved, without the other ${w.sheets.length - 1}. Save it anyway?`))) return false;
    oneSheetOk = path + "|" + sheet().name;
  }
  const t0 = performance.now();
  try {
    let note = "";
    let bytes: Uint8Array;
    if (TEXT_EXT.includes(ext)) {
      const opts = w.csvOptions;
      bytes = encodeCsv(csvText(ext), opts?.encoding || "utf-8", opts ? opts.bom : true);
      if (opts?.encoding === "windows-1254" && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) { opts.encoding = "utf-8"; opts.bom = true; note = " as UTF-8 (it has characters the old encoding lacks)"; }
    } else {
      w.pkg.materialize();
      if ((ext === "xlsx" || ext === "xltx") && Array.from(w.pkg.parts.keys()).some((n) => /vbaProject\.bin$/i.test(n))) note = " without its macros (.xlsm keeps them)";
      bytes = writeXlsx(w, ext);
    }
    const rev = app.rev;
    await F.writeFile(path, bytes);
    if (app.rev === rev) { setDirty(false); clearRecovery(); }   // edits made meanwhile are not in the file yet
    flash(`Saved in ${Math.round(performance.now() - t0)} ms${note}`);
    return true;
  } catch (e) {
    console.error(e);
    await F.showMessage("Could not save the file.\n\n" + (e as Error).message, "OfficeMini", "error");
    return false;
  }
}

async function confirmDiscard(): Promise<boolean> {
  if (!app.dirty) return true;
  return new Promise((resolve) => {
    let decided = false;
    showDialog("Save changes?", el("div", null, el("p", null, `Save changes to "${docName()}"?`), el("p", { style: { color: "var(--ui-muted)" } }, "Your changes will be lost if you don't save them.")), [
      { label: "Cancel", action: () => { decided = true; resolve(false); } },
      { label: "Don't Save", action: () => { decided = true; clearRecovery().catch(() => {}).then(() => resolve(true)); } },
      { label: "Save", primary: true, action: () => { decided = true; save().then(resolve); } },
    ], { onClose: () => { if (!decided) resolve(false); } });
  });
}

/** Closing never asks: unsaved work is kept as a recovery copy, which is offered when the file is opened again. */
async function leaving() { if (app.dirty) await copyBeforeClose(writeRecoveryCopy); }

/** Close from the menu or the keyboard. In a browser, where there may be no copy, it asks first. */
async function closeWindowRequest() { if (F.isTauri || await confirmDiscard()) F.closeWindow(); }

function addRecent(path: string) {
  if (__WEB_BUILD__ && F.isRemote(path)) return;   // a link, not a file: Recent cannot reopen it
  const list = (app.settings.recent || []).filter((p) => p !== path);
  list.unshift(path);
  app.settings.recent = list.slice(0, 12);
  F.saveSettings(app.settings);
}

// ---------------------------------------------------------------------------
// Recovery (autosave copies) and welcome screen

interface RecoveryEntry { id: string; path: string | null; name: string; file: string; savedAt: number; kind: string; csv?: CsvOptions;
  /** The original was changed after this copy was made. */
  behind?: boolean; }

/** Write a recovery copy of the current workbook; rejects when it cannot be written. */
async function writeRecoveryCopy(): Promise<void> {
  const dir = await F.recoveryDir();
  if (!dir) throw new Error("no recovery directory");
  const id = app.recoveryId ||= recoveryIdFor(app.path);
  const kind = app.kind === "csv" ? "csv" : "xlsx";
  const meta = JSON.stringify({ path: app.path, name: docName(), savedAt: Date.now(), kind, csv: kind === "csv" ? wb().csvOptions : undefined });
  const bytes = kind === "csv" ? new TextEncoder().encode(csvText()) : (wb().pkg.materialize(), writeXlsx(wb()));
  // One after the other, and not once the workbook has been saved in the meantime.
  const write = recoveryWrite.then(async () => {
    if (app.recoveryId !== id) return;
    await F.writeFile(F.joinPath(dir, id + "." + kind), bytes);
    await F.writeFile(F.joinPath(dir, id + ".json"), new TextEncoder().encode(meta));
  });
  recoveryWrite = write.catch(() => {});
  return write;
}
let recoveryWrite: Promise<void> = Promise.resolve();

async function autosaveTick() {
  if ((!F.isTauri && !F.isWeb) || !app.dirty || app.settings.autosave === false || !app.wb) return;
  try { await writeRecoveryCopy(); flash("Recovery copy saved"); }
  catch (e) { console.warn("autosave failed", e); }
}

async function clearRecovery() {
  const id = app.recoveryId;
  if ((!F.isTauri && !F.isWeb) || !id) return;
  app.recoveryId = null;
  await recoveryWrite;   // a copy being written now would otherwise stay behind
  await discardRecovery(id);
}

async function discardRecovery(id: string) {
  const dir = await F.recoveryDir();
  if (!dir) return;
  // The description goes first: without it the rest is not offered any more.
  for (const ext of ["json", "xlsx", "csv"]) await F.deleteFile(F.joinPath(dir, id + "." + ext));
}

/** Copies left by a window that is gone. */
async function findRecoveries(): Promise<RecoveryEntry[]> {
  if (!F.isTauri && !F.isWeb) return [];
  const dir = await F.recoveryDir();
  if (!dir) return [];
  const files = await F.listFiles(dir);
  const out: RecoveryEntry[] = [];
  for (const f of files) {
    if (!f.name.endsWith(".json")) continue;
    try {
      const meta = JSON.parse(await F.readTextFile(f.path));
      if (meta.kind !== "xlsx" && meta.kind !== "csv") continue;
      const id = f.name.slice(0, -5);
      const data = files.find((x) => x.name === id + "." + meta.kind);
      if (!data) { await F.deleteFile(f.path); continue; }
      // Saving removes the copy. If the original is newer all the same, something else wrote it: the copy may hold the only version of the work.
      const mt = meta.path ? await F.fileMtime(meta.path) : null;
      out.push({ id, path: meta.path || null, name: meta.name || data.name, file: data.path, savedAt: meta.savedAt || f.mtime * 1000, kind: meta.kind, csv: meta.csv, behind: mt !== null && mt * 1000 >= meta.savedAt - 1500 });
    } catch { /* ignore */ }
  }
  if (!out.length) return out;
  const used = await recoveriesInUse();
  return out.filter((r) => !used.has(r.id)).sort((a, b) => b.savedAt - a.savedAt);
}

async function openRecovered(r: RecoveryEntry) {
  // if the copy cannot be read, what is open now must not take over the original's name: the next save would replace it
  if (!(await openPath(r.file))) return;
  app.path = r.path;
  app.kind = r.path || r.kind === "csv" ? (r.kind as Kind) : "new";
  wb().path = r.path;
  if (r.csv) wb().csvOptions = r.csv;   // the copy is always UTF-8; the file it goes back to may not be
  app.recoveryId = r.id;
  app.settings.recent = (app.settings.recent || []).filter((p) => p !== r.file); F.saveSettings(app.settings);
  setDirty(true);
  updateTitle();
  flash("Recovered copy opened - save to keep it");
}

async function offerRecoveryFor(path: string) {
  const entries = await findRecoveries();
  const r = entries.find((e) => e.path === path);
  if (!r || app.path !== path) return;
  showDialog("Recovered version found", el("div", null,
    el("p", null, `An autosaved copy of "${F.basename(path)}" from ${new Date(r.savedAt).toLocaleString()} ${r.behind ? "was never saved. The file on disk has been changed since then." : "is newer than the file on disk."}`),
    el("p", { style: { color: "var(--ui-muted)" } }, "Open the recovered copy, or discard it and keep the file as it is.")), [
    { label: "Discard copy", action: () => { discardRecovery(r.id); } },
    { label: "Open recovered copy", primary: true, action: () => { openRecovered(r); } },
  ]);
}

function iconFor(path: string): { cls: string; letter: string } {
  const ext = F.extname(path);
  if (ext === "docx") return { cls: "docx", letter: "W" };
  if (ext === "md" || ext === "markdown") return { cls: "md", letter: "M" };
  if (ext === "csv" || ext === "tsv" || ext === "txt") return { cls: "csv", letter: "C" };
  return { cls: "xlsx", letter: "S" };
}

async function buildWelcome(recovered: RecoveryEntry[]) {
  const w = $("welcome");
  w.innerHTML = "";
  const card = el("div", { class: "welcome-card" });
  card.append(el("h1", null, "OfficeMini Sheets"), el("div", { class: "sub" }, "Open a spreadsheet or start a new one. Excel and CSV files, fast."));
  const actions = el("div", { class: "welcome-actions" });
  const newBtn = el("button", { class: "primary" }, icon("new"), "New spreadsheet");
  newBtn.addEventListener("click", () => { hideWelcome(); focusGrid(); });
  const newDoc = el("button", null, icon("new"), "New document");
  newDoc.addEventListener("click", () => { location.search = "?file=new%3Adocx"; });
  const openBtn = el("button", null, icon("open"), "Open…");
  openBtn.addEventListener("click", () => openFile());
  actions.append(newBtn, newDoc, openBtn);
  card.append(actions);
  if (recovered.length) {
    const box = el("div", { class: "welcome-recovery" });
    box.append(el("h2", null, "Recovered spreadsheets"));
    for (const r of recovered) {
      const item = el("div", { class: "recent-item", title: r.path || "Unsaved spreadsheet" });
      const ic = iconFor(r.path || r.name);
      const x = el("span", { class: "ri-x", title: "Discard recovered copy" }, "✕");
      x.addEventListener("click", async (e) => { e.stopPropagation(); await discardRecovery(r.id); item.remove(); if (!box.querySelector(".recent-item")) box.remove(); });
      item.append(el("span", { class: "ri-icon " + ic.cls }, ic.letter), el("span", { class: "ri-name" }, r.name), el("span", { class: "ri-path", style: { direction: "ltr" } }, "autosaved " + new Date(r.savedAt).toLocaleString() + (r.behind ? " (the file is newer)" : "")), x);
      item.addEventListener("click", () => openRecovered(r));
      box.append(item);
    }
    card.append(box);
  }
  const recent = app.settings.recent || [];
  if (recent.length) {
    card.append(el("h2", null, "Recent"));
    const list = el("div", { class: "recent-list" });
    for (const p of recent) {
      const exists = F.isTauri ? await F.fileExists(p) : true;
      const item = el("div", { class: "recent-item" + (exists ? "" : " missing"), title: p });
      const ic = iconFor(p);
      const x = el("span", { class: "ri-x", title: "Remove from list" }, "✕");
      x.addEventListener("click", (e) => { e.stopPropagation(); app.settings.recent = (app.settings.recent || []).filter((q) => q !== p); F.saveSettings(app.settings); item.remove(); });
      item.append(el("span", { class: "ri-icon " + ic.cls }, ic.letter), el("span", { class: "ri-name" }, F.basename(p)), el("span", { class: "ri-path" }, F.dirname(p)), x);
      item.addEventListener("click", () => { if (exists) openPath(p); else flash("File not found: " + p); });
      list.append(item);
    }
    card.append(list);
  }
  card.append(el("div", { class: "welcome-hint" }, `${MOD}+O open · ${MOD}+N new · ${MOD}+/ all shortcuts · drop a file on the window to open it`));
  w.append(card);
}
function showWelcome() { app.welcome = true; $("welcome").hidden = false; }
function hideWelcome() { if (!app.welcome) return; app.welcome = false; $("welcome").hidden = true; }

// ---------------------------------------------------------------------------
// Theme / zoom / locale

function setTheme(theme: "light" | "dark", persist = true) {
  app.theme = theme;
  document.documentElement.setAttribute("data-theme", theme);
  setDarkMode(theme === "dark");
  if (app.grid) { styles().invalidate(); app.grid.readColors(); app.grid.invalidate(); }
  if (persist) { app.settings.theme = theme; F.saveSettings(app.settings); }
  updateStatus();
}
function toggleTheme() { setTheme(app.theme === "dark" ? "light" : "dark"); }

let zoomSaveTimer: ReturnType<typeof setTimeout> | null = null;
function setZoom(z: number, fine = false) {
  z = Math.max(0.5, Math.min(3, fine ? Math.round(z * 1000) / 1000 : Math.round(z * 100) / 100));
  if (z === app.zoom) return;
  app.zoom = z;
  grid().zoom = z;
  grid().invalidate();
  app.editor?.placeOverlay();
  updateStatus();
  if (zoomSaveTimer) clearTimeout(zoomSaveTimer);
  zoomSaveTimer = setTimeout(() => { app.settings.sheetZoom = app.zoom; F.saveSettings(app.settings); }, 400);
}

function setLocaleId(id: string, persist = true) {
  setLocale(id);
  if (persist) { app.settings.locale = id; F.saveSettings(app.settings); }
  if (app.grid) { styles().invalidate(); grid().invalidate(); updateFbar(); }
  updateStatus();
}

function scrollSpeed(): number {
  const s = app.settings.scrollSpeed;
  if (typeof s === "number" && s > 0) return s;
  return /Linux/.test(navigator.platform) ? 2 : 1;
}

// ---------------------------------------------------------------------------
// Grid events, selection helpers

function selSnapshot(): SelSnapshot { const s = grid().selection; return { sheet: sheet(), ranges: s.ranges.map((r) => ({ ...r })), active: { ...s.active } }; }
function restoreSel(s: SelSnapshot) {
  const i = wb().sheets.indexOf(s.sheet);
  if (i < 0) return;
  if (i !== grid().sheetIdx()) switchSheet(i);
  grid().setRanges(s.ranges.map((r) => ({ ...r })), { ...s.active });
  grid().ensureVisible(s.active.r, s.active.c);
}

/** The current selection, whole-row/column selections bounded to the used area. */
function selRange(): Range { const s = grid().selection; return boundRange(sheet(), s.ranges[s.ranges.length - 1]); }
function selRanges(): Range[] { return grid().selection.ranges.map((r) => boundRange(sheet(), r)); }
function isWholeCols(rg: Range) { return rg.r1 === 0 && rg.r2 >= MAXR - 1; }
function isWholeRows(rg: Range) { return rg.c1 === 0 && rg.c2 >= MAXC - 1; }
function rawSel(): Range { const s = grid().selection; return s.ranges[s.ranges.length - 1]; }

const gridEvents: GridEvents = {
  onSelect() { if (!app.grid) return; updateCellTip(); if (!app.editor?.active) updateFbar(); updateNameBox(); updateStatus(); updateToolbarState(); if (app.findbar?.visible) app.findbar.moved(); },
  onEdit(seed) { beginEdit(seed, seed !== null); },
  onContextMenu(e, hit) { showContextMenu(e, hit); },
  onColResize(c, w, all) { layout("Resize column", () => { for (const cc of all) setColWidth(sheet(), cc, pxToChars(w)); }); void c; },
  onRowResize(r, h, all) { layout("Resize row", () => { for (const rr of all) setRowHeight(sheet(), rr, Math.round((h * 72) / 96 * 100) / 100); }); void r; },
  onAutoFit(kind, index) {
    // double-clicking the edge of one of several selected headers fits all of them
    const heads = grid().selection.ranges.some((rg) => (kind === "col" ? isWholeCols(rg) && index >= rg.c1 && index <= rg.c2 : isWholeRows(rg) && index >= rg.r1 && index <= rg.r2));
    autoFit(kind, heads ? pickedLines(kind) : [index]);
  },
  onFill(src, dst) { const ch = fillChanges(wb(), sheet(), src, dst); applyChanges(ch, "Fill"); grid().setRanges([{ r1: Math.min(src.r1, dst.r1), c1: Math.min(src.c1, dst.c1), r2: Math.max(src.r2, dst.r2), c2: Math.max(src.c2, dst.c2) }], { ...grid().selection.active }); },
  onLink(hl) { openLink(hl); },
  onFilterButton(c, r, x, y) { filterPopup(c, r, x, y); },
  onListButton(r, c) { openList(r, c); },
  onHover(at) { noteHover(at); },
  onMoveRange(src, dst, copy) { moveRange(src, dst, copy); },
  onMoveHeader(axis, from1, from2, before) { moveHeader(axis, from1, from2, before); },
  onPlaceObject(i, p) { pictures.place(i, p, "Move or resize"); },
};

/** Drag a column/row header to reorder it (insert, sliding the others over). */
function moveHeader(axis: "row" | "col", from1: number, from2: number, before: number) {
  const a = Math.min(from1, from2), b = Math.max(from1, from2), n = b - a + 1;
  if (before >= a && before <= b + 1) return;   // put back where it was
  structural(axis === "col" ? "Move column" : "Move row", () => moveColsRows(wb(), grid().sheetIdx(), axis, a, b, before), true, axis === "col" ? moveLines(a, b, before) : undefined);
  const start = before <= a ? before : before - n;
  if (axis === "col") grid().selectCols(start, start + n - 1); else grid().selectRows(start, start + n - 1);
}

function installGridExtras() {
  const g = grid();
  // Overlay follows scrolling; Ctrl+wheel zooms (passive so scrolling never waits).
  g.host.addEventListener("scroll", () => { cellTip(null); if (app.editor?.active) app.editor.placeOverlay(); }, { passive: true });
  g.host.addEventListener("wheel", (e) => {
    if (!e.ctrlKey) {
      const f = scrollSpeed();
      if (f !== 1 && e.deltaMode === 0 && !e.shiftKey) { g.host.scrollTop += e.deltaY * (f - 1); g.host.scrollLeft += e.deltaX * (f - 1); }
      return;
    }
    const pinch = e.deltaMode === 0 && Math.abs(e.deltaY) < 40;
    if (pinch) setZoom(app.zoom * Math.exp(-e.deltaY * 0.01), true); else setZoom(app.zoom + (e.deltaY < 0 ? 0.1 : -0.1));
  }, { passive: true });
  // Formula reference pointing: clicks on the grid insert references while a formula is being typed.
  g.host.addEventListener("mousedown", (e) => {
    const ed = app.editor;
    if (!ed || !ed.active || e.button !== 0 || !ed.canPointNow()) return;
    const hit = g.hitTest(e, true);
    if (hit.type !== "cell" && hit.type !== "colHeader" && hit.type !== "rowHeader") return;
    e.preventDefault(); e.stopPropagation();
    ed.suppressBlur = true;
    const other = grid().sheetIdx() !== app.editSheet ? sheet().name : null;
    const rangeFor = (h: Hit, start: Hit): Range => {
      if (h.type === "colHeader" || start.type === "colHeader") { const c1 = (start as any).c, c2 = (h as any).c ?? c1; return { r1: 0, c1: Math.min(c1, c2), r2: MAXR - 1, c2: Math.max(c1, c2) }; }
      if (h.type === "rowHeader" || start.type === "rowHeader") { const r1 = (start as any).r, r2 = (h as any).r ?? r1; return { r1: Math.min(r1, r2), c1: 0, r2: Math.max(r1, r2), c2: MAXC - 1 }; }
      return normRange({ r: (start as any).r, c: (start as any).c }, { r: (h as any).r, c: (h as any).c });
    };
    const start = hit;
    ed.pointWithMouse(rangeFor(hit, start), other);
    const mm = (ev: MouseEvent) => { const h = g.hitTest(ev, true); if (h.type === "cell" || h.type === "colHeader" || h.type === "rowHeader") ed.pointWithMouse(rangeFor(h, start), other); };
    const mu = () => { window.removeEventListener("mousemove", mm); window.removeEventListener("mouseup", mu); ed.suppressBlur = false; ed.endPointing(); };
    window.addEventListener("mousemove", mm);
    window.addEventListener("mouseup", mu);
  }, true);
  g.host.addEventListener("dragover", (e) => e.preventDefault());
  // The grid host is not the keyboard target: clicks and Tab-focus land on the proxy textarea.
  g.host.addEventListener("mousedown", () => { if (!app.editor?.active && !dialogOpen()) focusGrid(); });
  g.host.addEventListener("focusin", (e) => { if (e.target === g.host) focusGrid(); });
  g.filteredCols = (c) => columnFiltered(sheet(), c);
}

function updateNameBox() {
  if (document.activeElement === namebox) return;
  const rg = rawSel();
  const s = grid().selection;
  let text: string;
  if (isWholeCols(rg) && isWholeRows(rg)) text = "A1:" + colName(MAXC - 1) + MAXR;
  else if (isWholeCols(rg)) text = colName(rg.c1) + ":" + colName(rg.c2);
  else if (isWholeRows(rg)) text = (rg.r1 + 1) + ":" + (rg.r2 + 1);
  else if (rg.r1 !== rg.r2 || rg.c1 !== rg.c2) text = `${rg.r2 - rg.r1 + 1}R × ${rg.c2 - rg.c1 + 1}C  ${rangeRefShort(rg)}`;
  else text = cellRef(s.active.r, s.active.c);
  namebox.value = text;
}

function cellEditText(cell: Cell | undefined): string {
  if (!cell) return "";
  if (cell.f !== undefined) return "=" + cell.f;
  if (cellPicture(wb(), cell)) return "";
  return editText(cell.v, styles().get(cell.s).numFmt, wb().date1904);
}

function updateFbar() {
  if (!app.grid || app.editor?.active) return;
  const { r, c } = grid().selection.active;
  const cell = sheet().cells.get(key(r, c));
  finput.value = cellPicture(wb(), cell) ? "Picture" : cellEditText(cell);
  updateNameBox();
}

// ---------------------------------------------------------------------------
// Editing

function beginEdit(seed: string | null, arrowsNavigate: boolean) {
  const ed = app.editor!;
  if (ed.active) return;
  if (app.welcome) hideWelcome();
  const { r, c } = grid().selection.active;
  app.editSheet = grid().sheetIdx();
  ed.arrowsNavigate = arrowsNavigate;
  ed.begin(seed, false, cellEditText(sheet().cells.get(key(r, c))));
}

const editorHost = {
  get grid() { return grid(); },
  onBegin() { app.editSheet = grid().sheetIdx(); },
  pointSheetName() { return app.editSheet >= 0 && app.editSheet !== grid().sheetIdx() ? sheet().name : null; },
  commit(text: string, move: { dr: number; dc: number } | null) {
    const ed = app.editor!;
    const pos = ed.pos!;
    if (app.editSheet >= 0 && app.editSheet !== grid().sheetIdx()) switchSheet(app.editSheet);
    const s = sheet();
    const old = s.cells.get(key(pos.r, pos.c)) || null;
    const untouchedText = text === ed.initial;   // opened and left as it was: a phone number kept as text stays text
    const cell = untouchedText ? old : inputCell(wb(), s, pos.r, pos.c, text);
    const rule = !untouchedText && cell ? ruleAt(s, pos.r, pos.c) : null;
    if (rule && cell && cell.f === undefined) {
      const items = rule.type === "list" ? listItems(wb(), app.engine!, s, rule, pos.r, pos.c).items : [], known = items.find((i) => i.v === cell.v) || items.find((i) => sameItem(i, cell.v));
      if (known && typeof known.v === "string" && typeof cell.v === "string") cell.v = known.v;   // "evet" for a list that says "Evet"
      else if (!known && rule.strict && !accepts(wb(), app.engine!, s, rule, pos.r, pos.c, cell)) {
        if (rule.strict === "information") flash(rule.text || rule.title || "This value is not one the cell asks for");
        else { void refused(rule, items, pos, text, cell); return; }
      }
    }
    const same = untouchedText || (!old && !cell) || (!!old && !!cell && old.s === cell.s && old.f === cell.f && (old.f !== undefined || old.v === cell.v));
    if (!same) applyChanges([{ r: pos.r, c: pos.c, cell }], "Edit " + cellRef(pos.r, pos.c));
    focusGrid();
    if (move) {
      // Enter / Tab / arrows leave the cell the same way the arrow keys do: over hidden and
      // filtered-out rows and columns, on to the next cell that can be seen.
      const g = grid();
      if (move.dr === 1 && move.dc === 0 && app.tabStartCol !== null) { g.setActive(pos.r, app.tabStartCol); app.tabStartCol = null; g.moveActive(1, 0, false, false); }
      else { if (move.dc) { if (app.tabStartCol === null) app.tabStartCol = pos.c; } else app.tabStartCol = null; g.setActive(pos.r, pos.c); g.moveActive(move.dr, move.dc, false, false); }
    } // no move (blur / click elsewhere): the grid already holds the selection the user chose
    updateFbar();
    app.status?.update();
  },
  cancel() { if (app.editSheet >= 0 && app.editSheet !== grid().sheetIdx()) switchSheet(app.editSheet); focusGrid(); updateFbar(); app.status?.update(); },
  onInput(text: string) {
    // live formula preview in the status bar
    if (text.startsWith("=") && text.length > 1 && app.editor?.pos && app.editSheet >= 0) {
      try {
        const v = app.engine!.evaluateFormula(text.slice(1), wb().sheets[app.editSheet], app.editor.pos.r, app.editor.pos.c);
        app.status?.preview(v === null ? "" : isError(v) ? v.e : typeof v === "number" ? formatValue(v, "General").text : String(v));
      } catch { app.status?.preview(""); }
    } else app.status?.preview("");
  },
};

function pushEntry(e: Entry, before: SelSnapshot) { e.before = before; e.after = selSnapshot(); app.history.push(e); }

/** Make a change that is ready as a step to undo: pictures, notes. */
function applyEntry(make: () => Entry) { const before = selSnapshot(); pushEntry(make(), before); grid().invalidate(); setDirty(true); updateToolbarState(); }

function applyChanges(changes: CellChange[], label: string) {
  if (!changes.length) return;
  const before = selSnapshot();
  const e = cellsEntry(sheet(), changes, label);
  pushEntry(e, before);
  afterModel();
}

/** Cells of a range that can be seen: the selection as every command should treat it. */
function visibleSel(): Range[] { const s = sheet(); return selRanges().flatMap((rg) => visibleParts(s, rg)); }

function afterModel() {
  app.engine!.recalcAll();
  grid().invalidate();
  setDirty(true);
  updateFbar();
  updateStatus();
  updateToolbarState();
  if (app.findbar?.visible) app.findbar.refresh();
}

/**
 * A change that moves cells around on the sheet. `refs`: it goes through insertDelete, deleteRuns or
 * moveColsRows, so references everywhere follow. `cols`: how the columns moved, for the filter.
 */
function structural(label: string, mutate: () => void, refs = false, cols?: LineMap) {
  const before = selSnapshot(), s = sheet();
  const entry = structuralEntry(wb(), grid().sheetIdx(), label, mutate, refs);
  const old = filterState(s), now = cols ? mapFilterState(old, cols) : old;
  setFilterState(s, now);
  const e: Entry = { label, undo() { entry.undo(); setFilterState(s, old); }, redo() { entry.redo(); setFilterState(s, now); } };
  e.refilter = true;   // undo / redo move the rows back, so they re-filter too
  pushEntry(e, before);
  styles().invalidate();
  // Inserting, deleting or sorting rows moves them under the filter, and the hidden set is a
  // set of row numbers - it has to be rebuilt or the wrong rows stay hidden. Plain cell edits
  // deliberately do not do this: see reapplyFilter().
  reapplyFilter();
  afterModel();
}

/** A change of widths, heights, panes or what is hidden: no cell changes. */
function layout(label: string, mutate: () => void) {
  const before = selSnapshot();
  pushEntry(layoutEntry(sheet(), label, mutate), before);
  grid().invalidate();
  setDirty(true);
  updateStatus();
  updateToolbarState();
}

/** A value the rule of its cell does not take: nothing is entered until the user has said what to do. */
async function refused(rule: Rule, items: ListItem[], pos: { r: number; c: number }, text: string, cell: Cell) {
  const s = sheet(), answer = await refuse(rule, items);
  if (sheet() !== s) return;
  grid().setActive(pos.r, pos.c); focusGrid();
  if (answer === "keep") applyChanges([{ ...pos, cell }], "Edit " + cellRef(pos.r, pos.c));
  else if (answer === "retry") { app.editSheet = grid().sheetIdx(); app.editor!.arrowsNavigate = false; app.editor!.begin(text); }
  updateFbar();
}
/** Show the drop-down list of a cell. */
function openList(r: number, c: number) {
  const s = sheet(), g = grid(), rule = ruleAt(s, r, c);
  if (!rule || rule.type !== "list") return;
  if (app.editor?.active) app.editor.finish(null, false);
  cellTip(null);
  const { items, typed } = listItems(wb(), app.engine!, s, rule, r, c), b = g.cellOnScreen(r, c), old = s.cells.get(key(r, c));
  showChoices({
    x: b.x, y: b.y + b.h, top: b.y, width: b.w, items, current: (i) => !!old && sameItem(i, old.v), onClose: () => focusGrid(),
    onPick(i) {
      if (sheet() !== s) return;
      applyChanges([{ r, c, cell: typed ? inputCell(wb(), s, r, c, i.text) : { v: i.v, s: old ? old.s : emptyStyle(s, r, c) } }], "Choose " + i.text.slice(0, 30));
    },
  });
}
function validationDialog() {
  const s = sheet(), ranges = grid().selection.ranges.map((r) => ({ ...r })), { r, c } = grid().selection.active;
  ruleDialog(ranges, ruleAt(s, r, c), (rule) => { layout(rule ? "Allowed values" : "Remove rule", () => setRule(s, ranges, rule)); focusGrid(); }, flash);
}
let noteTimer = 0;
/** The note of the cell under the mouse, after it rests there for a moment. */
function noteHover(at: { r: number; c: number } | null) {
  clearTimeout(noteTimer);
  const s = sheet(), n = at && !document.querySelector(".popup, .dialog") ? notesOf(wb(), s).get(key(at.r, at.c)) : null;
  if (!n) { updateCellTip(); return; }
  noteTimer = window.setTimeout(() => { if (sheet() === s) cellTip(grid().cellOnScreen(n.r, n.c), n.author, n.text); }, 180);
}
/** Write the note of the active cell, or change it. It is kept when the box closes. */
function editNote() {
  const s = sheet(), g = grid(), { r, c } = g.selection.active, old = notesOf(wb(), s).get(key(r, c)), b = g.cellOnScreen(r, c);
  if (old?.thread) { flash("This is a conversation from Excel: it can be read and deleted here, not changed"); return; }
  if (app.editor?.active) app.editor.finish(null, false);
  g.ensureVisible(r, c); clearTimeout(noteTimer); cellTip(null);
  const text = el("textarea", { rows: "5", placeholder: "Note", "aria-label": "Note on " + cellRef(r, c) }); text.value = old?.text || "";
  let gone = false;
  showPopup({ x: b.x + b.w + 6, y: b.y }, (popup, close) => {
    popup.classList.add("note-box"); popup.append(text);
    if (old) { const del = el("button", { type: "button", class: "note-del" }, "Delete note"); del.addEventListener("click", () => { gone = true; close(); deleteNote(); }); popup.append(del); }
    text.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); close(); } });
    setTimeout(() => { text.focus(); text.setSelectionRange(text.value.length, text.value.length); }, 0);
  }, { onClose() {
    const v = text.value.replace(/\s+$/, "");
    if (!gone && wb().sheets.includes(s) && v !== (old?.text || "")) applyEntry(() => setNote(wb(), s, r, c, v || null));
    focusGrid();
  } });
}
function deleteNote() { const { r, c } = grid().selection.active; if (notesOf(wb(), sheet()).has(key(r, c))) applyEntry(() => setNote(wb(), sheet(), r, c, null)); }

function condFormatDialog() {
  const s = sheet(), ranges = grid().selection.ranges.map((r) => ({ ...r }));
  condDialog({
    wb: wb(), sheet: s, ranges, first: cellRef(Math.min(...ranges.map((r) => r.r1)), Math.min(...ranges.map((r) => r.c1))), flash,
    add: (n) => layout("Conditional format", () => addCondRule(wb(), s, ranges, n)), remove: (r) => layout("Remove conditional format", () => removeCondRule(s, r)),
  });
}
/** The hint a rule has for its cell, shown while the cell is selected. */
function updateCellTip() {
  cellTip(null);
  if (!app.grid || app.welcome || app.editor?.active) return;
  const { r, c } = grid().selection.active, rule = ruleAt(sheet(), r, c);
  if (rule && (rule.prompt || rule.promptTitle)) cellTip(grid().cellOnScreen(r, c), rule.promptTitle, rule.prompt);
}

/** Pictures, shapes and charts over the cells. */
const pictures = pictureTools({
  wb, sheet, grid, flash, mod: MOD,
  apply: applyEntry,
});

function undo() {
  if (app.editor?.active) { app.editor.finish(null, false); }
  const e = app.history.undo();
  if (!e) { flash("Nothing to undo"); return; }
  styles().invalidate();
  if (e.before) restoreSel(e.before);
  if (e.refilter) reapplyFilter();
  afterModel();
  flash("Undo: " + e.label);
}
function redo() {
  if (app.editor?.active) { app.editor.finish(null, false); }
  const e = app.history.redo();
  if (!e) { flash("Nothing to redo"); return; }
  styles().invalidate();
  if (e.after) restoreSel(e.after);
  if (e.refilter) reapplyFilter();
  afterModel();
  flash("Redo: " + e.label);
}

function activeCell(): Cell | undefined { const { r, c } = grid().selection.active; return sheet().cells.get(key(r, c)); }
function activeStyle() { const cell = activeCell(); const { r, c } = grid().selection.active; return styles().get(cell ? cell.s : emptyStyle(sheet(), r, c)); }

/**
 * Choosing a number format re-types the values under it, which is what people mean by it:
 * "Plain text" turns 1234,5 into the text they would have typed (locale decimal separator,
 * dates as dates), and any other format parses text back into a number or date through the
 * same locale-aware reader the cell editor uses. Formulas and blanks are never touched.
 */
function formatConverter(code: string): ValueConverter | undefined {
  const c = code.trim();
  if (!c) return undefined;
  const toText = c === "@";
  const d1904 = wb().date1904;
  return (cell) => {
    if (cell.f !== undefined || cell.v === null || isError(cell.v)) return null;
    if (toText) {
      if (typeof cell.v === "string") return null;
      return { ...cell, v: editText(cell.v, styles().get(cell.s).numFmt, d1904) };
    }
    if (typeof cell.v !== "string" || cell.v === "") return null;
    const p = parseInput(cell.v, locale(), d1904);
    if (typeof p.value === "number" || typeof p.value === "boolean") return { ...cell, v: p.value, rich: undefined };
    return null;
  };
}

function applyStyle(patch: StylePatch, label = "Format") {
  if (app.editor?.active && !app.editor.isFormula()) { /* formatting while editing applies to the cell being edited */ }
  const before = selSnapshot();
  const e = styleEntry(wb(), sheet(), grid().selection.ranges, patch, label, patch.numFmt !== undefined ? formatConverter(patch.numFmt) : undefined);
  pushEntry(e, before);
  styles().invalidate();
  afterModel();
}

function toggleFont(prop: "bold" | "italic" | "strike" | "underline") {
  const cs = activeStyle();
  if (prop === "underline") applyStyle({ font: { underline: cs.underline ? null : "single" } }, "Underline");
  else applyStyle({ font: { [prop]: !cs[prop] } }, prop[0].toUpperCase() + prop.slice(1));
}

function currencyCode(dec = 2): string {
  const l = locale();
  const num = dec ? "#,##0.00" : "#,##0";
  return l.currencyPos === "prefix" ? `"${l.currency}"${num}` : `${num} "${l.currency}"`;
}
function dateCode(): string { const l = locale(); return l.dateOrder === "mdy" ? "m/d/yyyy" : l.dateOrder === "ymd" ? "yyyy-mm-dd" : `dd${l.dateSep}mm${l.dateSep}yyyy`; }

function changeDecimals(delta: number) {
  const code = activeStyle().numFmt;
  let out: string;
  const secs = code.split(";");
  const first = secs[0];
  if (code === "General") {
    const v = activeCell()?.v;
    const cur = typeof v === "number" ? Math.min(10, (String(v).split(".")[1] || "").length) : 0;
    const n = Math.max(0, cur + delta);
    out = n ? "0." + "0".repeat(n) : "0";
  } else {
    const adjust = (sec: string) => {
      const m = /(#|0)(\.(0+|#+))?(?=[^0#.]*(%|E\+|E-|$|"|\)|_|\\| ))/.exec(sec);
      if (!m) return sec;
      const digits = m[3] ? m[3].length : 0;
      const n = Math.max(0, digits + delta);
      const rep = m[1] + (n ? "." + "0".repeat(n) : "");
      return sec.slice(0, m.index) + rep + sec.slice(m.index + m[0].length);
    };
    out = secs.map(adjust).join(";");
    if (out === code && delta > 0 && !/[0#]\.[0#]/.test(first)) out = first.replace(/([0#])(?![0#.])/, "$1.0");
  }
  applyStyle({ numFmt: out }, "Decimals");
}

function clearFormat() { applyStyle({ reset: true }, "Clear formatting"); }

/** Border presets need per-cell patches (outer edges differ per cell). */
function applyBorders(kind: "all" | "outer" | "inner" | "top" | "bottom" | "left" | "right" | "none" | "thickOuter", color = "000000") {
  const st = wb().styles;
  const changes: CellChange[] = [];
  const side = (style: string) => ({ style, color: { rgb: "FF" + color } });
  for (const rg of selRanges()) {
    // The box is drawn around what can be seen: its edges are the first and last visible row
    // and column, and hidden cells inside it are not touched.
    const rows = visibleRows(sheet(), rg.r1, rg.r2), cols = visibleCols(sheet(), rg.c1, rg.c2);
    if (!rows.length || !cols.length) continue;
    const rTop = rows[0], rBottom = rows[rows.length - 1], cLeft = cols[0], cRight = cols[cols.length - 1];
    for (const r of rows) for (const c of cols) {
      const cell = sheet().cells.get(key(r, c));
      const p: StylePatch = { border: {} };
      const b = p.border!;
      const top = r === rTop, bottom = r === rBottom, left = c === cLeft, right = c === cRight;
      const thin = side("thin"), medium = side("medium");
      switch (kind) {
        case "all": b.top = thin; b.bottom = thin; b.left = thin; b.right = thin; break;
        case "outer": if (top) b.top = thin; if (bottom) b.bottom = thin; if (left) b.left = thin; if (right) b.right = thin; break;
        case "thickOuter": if (top) b.top = medium; if (bottom) b.bottom = medium; if (left) b.left = medium; if (right) b.right = medium; break;
        case "inner": if (!top) b.top = thin; if (!bottom) b.bottom = thin; if (!left) b.left = thin; if (!right) b.right = thin; break;
        case "top": if (top) b.top = thin; break;
        case "bottom": if (bottom) b.bottom = thin; break;
        case "left": if (left) b.left = thin; break;
        case "right": if (right) b.right = thin; break;
        case "none": b.top = null; b.bottom = null; b.left = null; b.right = null; break;
      }
      if (!Object.keys(b).length) continue;
      const s = xfWith(st, cell ? cell.s : emptyStyle(sheet(), r, c), p);
      if (cell) { if (cell.s !== s) changes.push({ r, c, cell: { ...cell, s } }); }
      else if (kind !== "none") changes.push({ r, c, cell: { v: null, s } });
    }
  }
  styles().invalidate();
  applyChanges(changes, "Borders");
}

function insertDateTime(time: boolean) {
  const { r, c } = grid().selection.active;
  const d1904 = wb().date1904;
  const v = time ? nowSerial(d1904) - todaySerial(d1904) : todaySerial(d1904);
  const base = activeCell()?.s ?? emptyStyle(sheet(), r, c);
  const s = isDateFormat(styles().get(base).numFmt) ? base : xfWith(wb().styles, base, { numFmt: time ? "hh:mm" : dateCode() });
  styles().invalidate();
  applyChanges([{ r, c, cell: { v, s } }], time ? "Insert time" : "Insert date");
}

// ---------------------------------------------------------------------------
// Clipboard

let pendingCopy: { text: string; html: string } | null = null;
let pendingPasteMode: PasteMode = "all";
/** Native clipboard events: the grid proxy (or a menu-triggered fallback) supplies the data synchronously. */
function onCopyCut(e: ClipboardEvent, cut: boolean) {
  if (!e.clipboardData) return;
  const t = e.target as HTMLElement;
  if (pendingCopy) { e.preventDefault(); e.clipboardData.setData("text/plain", pendingCopy.text); e.clipboardData.setData("text/html", pendingCopy.html); pendingCopy = null; return; }
  if (t !== keyProxy || !app.grid || app.editor?.active) return; // find bar, name box, cell editor: native behaviour
  e.preventDefault();
  if (pictures.picked()) { pictures.copy(cut); return; }
  const clip = prepareCopy(cut);
  if (clip) {
    e.clipboardData.setData("text/plain", clip.text); e.clipboardData.setData("text/html", clip.html);
    // Some webviews accept the setData above but never hand it to the Windows clipboard; a deferred
    // async write (after this event, so no concurrent write) makes sure it lands there too.
    setTimeout(() => { void writeOsClipboard(clip.text, clip.html); }, 0);
  }
}
document.addEventListener("copy", (e) => onCopyCut(e, false));
document.addEventListener("cut", (e) => onCopyCut(e, true));
document.addEventListener("paste", (e) => {
  const t = e.target as HTMLElement;
  if (t !== keyProxy && (t instanceof HTMLInputElement || t instanceof HTMLTextAreaElement)) return;
  if (!app.grid || app.welcome || app.editor?.active) return;
  e.preventDefault();
  const cd = e.clipboardData;
  if (!cd) return;
  if (pictures.pasteFrom(cd)) return;
  const mode = pendingPasteMode; pendingPasteMode = "all";
  doPaste(cd.getData("text/html") || null, cd.getData("text/plain") || "", mode);
});

/** Snapshot the selection into the internal clipboard; returns the system-clipboard payload. */
function prepareCopy(cut: boolean): { text: string; html: string } | null {
  const brs = selRanges();
  const multi = brs.length > 1;
  // Bounding box of the whole selection (one area, or several with Ctrl).
  const bounded: Range = brs.reduce((a, b) => ({ r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) }), { ...brs[0] });
  if ((bounded.r2 - bounded.r1 + 1) * (bounded.c2 - bounded.c1 + 1) > 2_000_000) { flash("Selection too large to copy"); return null; }
  // Multiple areas: copy the box, blanking cells outside the selection. Cut applies to a single area only.
  const sel = multi ? (r: number, c: number) => brs.some((rg) => inRange(rg, r, c)) : undefined;
  const res = copyRange(wb(), sheet(), bounded, cut && !multi, styles(), sel);
  grid().clipRange = { ...bounded };
  grid().schedule();
  flash(multi ? "Copied" : cut ? "Cut - paste to move" : "Copied");
  return res;
}

/**
 * Best-effort write to the OS clipboard, tried on every copy so the cells also paste into other
 * apps (Excel, Notepad). The internal clip already drives in-app paste; this is on top of it. The
 * async API is preferred (full text + html); writeText and a hidden-textarea execCommand are
 * fallbacks for webviews that block it. All async, so it never runs inside a native copy event.
 */
async function writeOsClipboard(text: string, html: string) {
  try {
    await navigator.clipboard.write([new ClipboardItem({ "text/plain": new Blob([text], { type: "text/plain" }), "text/html": new Blob([html], { type: "text/html" }) })]);
    return;
  } catch { /* try a plainer path */ }
  try { await navigator.clipboard.writeText(text); return; } catch { /* fall through */ }
  try {
    pendingCopy = { text, html };
    const ta = el("textarea", { style: { position: "fixed", left: "-1000px", top: "0" } });
    ta.value = text || " ";
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand("copy"); } catch { /* ignore */ }
    ta.remove();
    focusGrid();
  } catch { /* internal paste still works */ }
}

/** Menu / context-menu copy: no native event fires, so write the OS clipboard ourselves. */
function copySelection(cut: boolean) {
  if (app.editor?.active) return; // textarea handles its own copy
  if (pictures.picked()) { pictures.copy(cut); return; }
  const clip = prepareCopy(cut);
  if (clip) void writeOsClipboard(clip.text, clip.html);
}

async function pasteFromSystem(mode: PasteMode = "all") {
  if (app.editor?.active) return;
  let html: string | null = null, text = "";
  try {
    const items: ClipboardItem[] = await (navigator.clipboard as any).read();
    if (await pictures.pasteItems(items)) return;
    for (const it of items) {
      if (it.types.includes("text/html")) html = await (await it.getType("text/html")).text();
      if (it.types.includes("text/plain")) text = await (await it.getType("text/plain")).text();
    }
  } catch {
    try { text = await navigator.clipboard.readText(); }
    catch {
      // No clipboard API: try the native paste command on the proxy; if nothing arrives, use what we copied ourselves.
      pendingPasteMode = mode; focusGrid();
      let ok = false;
      try { ok = document.execCommand("paste"); } catch { /* ignore */ }
      if (!ok && internalClip()) { pendingPasteMode = "all"; doPaste(null, "", mode); }
      return;
    }
  }
  doPaste(html, text, mode);
}

function doPaste(html: string | null, text: string, mode: PasteMode) {
  const target = rawSel();
  const bounded: Range = { r1: target.r1, c1: target.c1, r2: isWholeCols(target) ? target.r1 : target.r2, c2: isWholeRows(target) ? target.c1 : target.c2 };
  const clip = internalClip();
  // Is the clipboard still holding what this window copied? Then paste the cells themselves -
  // formulas (references moved along), formats and all. Three signs, in order of trust: our
  // marker in the HTML; nothing on the clipboard at all; or the very text we put there. The
  // text test matters because the marker does not always come back (a webview may rewrite the
  // HTML, or hand over the text alone), and without it a formula would paste as its value.
  // HTML marked by *another* OfficeMini window is never ours, whatever its text says.
  const sameText = !!clip && clip.text !== undefined && text.replace(/\r\n?/g, "\n").replace(/\n$/, "") === clip.text.replace(/\n$/, "");
  const ours = !!clip && (isOurHtml(html) || (!html && !text) || (sameText && !(isSheetHtml(html) && !isOurHtml(html))));
  if (clip && ours) {
    const res = pasteInternal(wb(), sheet(), bounded, mode);
    const before = selSnapshot();
    const entries: Entry[] = [];
    const cut = mode === "formats" ? null : res.cutSource;
    const from = cut && wb().sheets.includes(cut.sheet) ? cut.sheet : null;
    if (cut && from) {
      const rg = cut.range;
      const clear: CellChange[] = [];
      for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
        if (from === sheet() && inRange(res.resultRange, r, c)) continue; // overwritten by the paste anyway
        if (from.cells.has(key(r, c))) clear.push({ r, c, cell: null });
      }
      if (clear.length) entries.push(cellsEntry(from, clear, "Cut"));
    }
    entries.push(cellsEntry(sheet(), res.changes, "Paste"));
    if (cut) {
      if (from && mode === "all") entries.push(...movedRefs(from, cut.range, sheet(), res.resultRange));
      clearInternalClip();
      grid().clipRange = null;
    }
    pushEntry(combine("Paste", entries), before);
    styles().invalidate();
    afterModel();
    grid().setRanges([res.resultRange], { r: res.resultRange.r1, c: res.resultRange.c1 });
    return;
  }
  if (!text && !html) return;
  if (mode === "formats") { flash("Only formats copied in this window can be pasted"); return; }
  let rows = parseExternal(html, text);
  if (!rows.length) return;
  if (mode === "transpose") rows = Array.from({ length: Math.max(...rows.map((r) => r.length)) }, (_, c) => rows.map((r) => r[c] ?? ""));
  const single = rows.length === 1 && rows[0].length === 1;
  // cells copied in another OfficeMini window bring their formulas along ("values only" leaves them out)
  const formulas = mode === "all" || mode === "formulas" ? parseFormulas(html) : null;
  const res = pasteExternal(wb(), sheet(), { r: bounded.r1, c: bounded.c1 }, rows, single && (bounded.r1 !== bounded.r2 || bounded.c1 !== bounded.c2) ? bounded : null, formulas);
  styles().invalidate();
  applyChanges(res.changes, "Paste");
  grid().setRanges([res.resultRange], { r: res.resultRange.r1, c: res.resultRange.c1 });
}

/** After a block of cells moved: the formulas, names and links that pointed at it follow. */
function movedRefs(from: Sheet, src: Range, to: Sheet, dst: Range): Entry[] {
  const dr = dst.r1 - src.r1, dc = dst.c1 - src.c1;
  // something hidden in between: the cells did not land as one block, so no single distance is right
  if (dst.r2 - dst.r1 !== src.r2 - src.r1 || dst.c2 - dst.c1 !== src.c2 - src.c1) return [];
  const out: Entry[] = [];
  const at = (h: Hyperlink, rg: Range) => { const p = parseRef(h.ref); return !!p && p.r1 >= rg.r1 && p.r2 <= rg.r2 && p.c1 >= rg.c1 && p.c2 <= rg.c2; };
  const links = from.hyperlinks.filter((h) => at(h, src));
  if (links.length) {
    const moved = links.map((h) => { const p = parseRef(h.ref)!; return { ...h, rId: from === to ? h.rId : undefined, ref: rangeRef({ r1: p.r1 + dr, r2: p.r2 + dr, c1: p.c1 + dc, c2: p.c2 + dc }) }; });
    if (from !== to) out.push(linksEntry(from, from.hyperlinks.filter((h) => !links.includes(h))));
    out.push(linksEntry(to, [...to.hyperlinks.filter((h) => !links.includes(h) && !at(h, dst)), ...moved]));
  }
  const refs = moveCellRefs(wb(), from, src, to, dr, dc);
  if (refs) out.push(refs);
  return out;
}

function moveRange(src: Range, dst: Range, copy: boolean) {
  const s = sheet();
  const changes: CellChange[] = [];
  const moved = new Map<number, Cell | null>();
  // Only the visible cells travel, and they land on visible cells: hidden rows and columns stay
  // where they are on both sides.
  const srcRows = visibleRows(s, src.r1, src.r2), srcCols = visibleCols(s, src.c1, src.c2);
  const dstRows = visibleRowsFrom(s, dst.r1, srcRows.length), dstCols = visibleColsFrom(s, dst.c1, srcCols.length);
  srcRows.forEach((r, i) => srcCols.forEach((c, j) => {
    const cell = s.cells.get(key(r, c)) || null;
    if (dstRows[i] !== undefined && dstCols[j] !== undefined) {
      const out = cell && { ...cell };
      if (out) { delete out.sh; delete out.arr; delete out.rawF; if (copy && out.f) out.f = shiftFormula(out.f, dstRows[i] - r, dstCols[j] - c); }
      moved.set(key(dstRows[i], dstCols[j]), out);
    }
    if (!copy && cell) changes.push({ r, c, cell: null });
  }));
  for (const [k, cell] of moved) { const r = rowOf(k), c = colOf(k); if (r >= MAXR || c >= MAXC) continue; changes.push({ r, c, cell }); }
  if (!changes.length) return;
  const before = selSnapshot();
  const entries = [cellsEntry(s, changes, "Move cells")];
  const landed: Range = { r1: dstRows[0] ?? dst.r1, c1: dstCols[0] ?? dst.c1, r2: dstRows[dstRows.length - 1] ?? dst.r2, c2: dstCols[dstCols.length - 1] ?? dst.c2 };
  if (!copy) entries.push(...movedRefs(s, src, s, landed));
  pushEntry(combine(copy ? "Copy cells" : "Move cells", entries), before);
  afterModel();
  grid().setRanges([landed], { r: landed.r1, c: landed.c1 });
}

function fillDirection(dir: "down" | "right") {
  const rg = selRange();
  const s = sheet();
  // "The row above" and "the first row" are the ones that can be seen: a filtered list fills
  // from the visible row above, not from a filtered-out one in between.
  if (dir === "down") {
    const rows = visibleRows(s, rg.r1, rg.r2);
    if (!rows.length) return;
    if (rows.length === 1) { let a = rows[0] - 1; while (a >= 0 && rowHidden(s, a)) a--; if (a < 0) return; applyChanges(fillChanges(wb(), s, { ...rg, r1: a, r2: a }, { ...rg, r1: rows[0], r2: rows[0] }), "Fill down"); return; }
    applyChanges(fillChanges(wb(), s, { ...rg, r1: rows[0], r2: rows[0] }, { ...rg, r1: rows[0] + 1 }), "Fill down");
  } else {
    const cols = visibleCols(s, rg.c1, rg.c2);
    if (!cols.length) return;
    const hid = colHiddenTest(s);
    if (cols.length === 1) { let a = cols[0] - 1; while (a >= 0 && hid(a)) a--; if (a < 0) return; applyChanges(fillChanges(wb(), s, { ...rg, c1: a, c2: a }, { ...rg, c1: cols[0], c2: cols[0] }), "Fill right"); return; }
    applyChanges(fillChanges(wb(), s, { ...rg, c1: cols[0], c2: cols[0] }, { ...rg, c1: cols[0] + 1 }), "Fill right");
  }
}

function clearSelection(what: "contents" | "formats" | "all") {
  const ch = clearChanges(sheet(), grid().selection.ranges, what);
  applyChanges(ch, what === "contents" ? "Delete" : what === "formats" ? "Clear formatting" : "Clear");
}

// ---------------------------------------------------------------------------
// Rows / columns / merge / freeze

function selectedRows(): [number, number] { const rg = rawSel(); return [rg.r1, isWholeCols(rg) ? rg.r1 : rg.r2]; }
function selectedCols(): [number, number] { const rg = rawSel(); return [rg.c1, isWholeRows(rg) ? rg.c1 : rg.c2]; }
/** How many rows / columns of a span can be seen: what "insert 3 rows" and "delete 3 rows" count. */
function rowCount(r1: number, r2: number): number { return Math.max(1, hidesRows(sheet()) ? visibleRows(sheet(), r1, r2).length : r2 - r1 + 1); }
function colCount(c1: number, c2: number): number { return Math.max(1, visibleCols(sheet(), c1, c2).length); }

/**
 * The rows (or columns) a command on the headers acts on: those of every selected range that can be
 * seen. With whole columns selected, "the row" is just the first one, and the other way around.
 */
function pickedLines(axis: "row" | "col"): number[] {
  const s = sheet(), out = new Set<number>();
  for (const all of grid().selection.ranges) {
    const cols = isWholeCols(all), rows = isWholeRows(all), rg = boundRange(s, all);
    if (axis === "row") for (const r of visibleRows(s, rg.r1, cols && !rows ? rg.r1 : rg.r2)) out.add(r);
    else for (const c of visibleCols(s, rg.c1, rows && !cols ? rg.c1 : rg.c2)) out.add(c);
  }
  return Array.from(out).sort((a, b) => a - b);
}
/** "row 5", "rows 3–7", "4 rows": how a menu names them. */
function linesLabel(axis: "row" | "col", lines: number[]): string {
  const name = (i: number) => (axis === "row" ? String(i + 1) : colName(i)), word = axis === "row" ? "row" : "column";
  if (lines.length === 1) return `${word} ${name(lines[0])}`;
  return runsOf(lines).length === 1 ? `${word}s ${name(lines[0])}–${name(lines[lines.length - 1])}` : `${lines.length} ${word}s`;
}

function insertLinesAt(axis: "row" | "col", at: number, count: number) {
  const s = sheet(), row = axis === "row";
  if ((row ? s.maxRow : s.maxCol) >= at && (row ? s.maxRow : s.maxCol) + count >= (row ? MAXR : MAXC)) { flash("There is no room: this would push data off the end of the sheet"); return; }
  const word = row ? "row" : "column";
  structural(`Insert ${count} ${word}${count > 1 ? "s" : ""}`, () => insertDelete(wb(), grid().sheetIdx(), axis, at, count), true, row ? undefined : insertLines(at, count));
  if (row) grid().selectRows(at, at + count - 1); else grid().selectCols(at, at + count - 1);
}
function insertRows(at: number, count: number) { insertLinesAt("row", at, count); }
function insertCols(at: number, count: number) { insertLinesAt("col", at, count); }
/**
 * Delete rows or columns. Only the ones that can be seen are ever passed in: rows in between that
 * are filtered out or hidden were never part of what was selected, and deleting them would lose data
 * nobody looked at.
 */
function deletePicked(axis: "row" | "col", lines = pickedLines(axis)) {
  const runs = runsOf(lines);
  if (!runs.length) { flash("Nothing visible to delete"); return; }
  const active = grid().selection.active;
  structural(`Delete ${axis === "row" ? "row" : "column"}${lines.length > 1 ? "s" : ""}`, () => deleteRuns(wb(), grid().sheetIdx(), axis, runs), true, axis === "col" ? deleteLines(runs) : undefined);
  const at = axis === "row" ? grid().nearestVisible(runs[0][0], active.c) : grid().nearestVisible(active.r, runs[0][0]);
  grid().setActive(at.r, at.c);
}

function hidePicked(kind: "row" | "col") {
  const lines = pickedLines(kind);
  layout(`Hide ${kind === "row" ? "row" : "column"}s`, () => { for (const i of lines) { if (kind === "row") setRowHeight(sheet(), i, undefined, true); else setColWidth(sheet(), i, undefined, true); } });
  afterModel();   // SUBTOTAL(109) leaves hidden rows out
}
function unhideAll(kind: "row" | "col") {
  layout(`Unhide all ${kind === "row" ? "row" : "column"}s`, () => {
    if (kind === "row") unhideRows(sheet(), 0, MAXR);
    else sheet().cols = sheet().cols.map((c) => ({ ...c, hidden: false }));
    sheet().dirty = true;
  });
  afterModel();
}
function unhideRows(s: Sheet, r1: number, r2: number) { for (const [r, info] of s.rows) if (info.hidden && r >= r1 && r <= r2) s.rows.set(r, { ...info, hidden: false }); }

function autoFit(kind: "col" | "row", indices: number[]) {
  layout(kind === "col" ? "Autofit column" : "Autofit row", () => {
    for (const i of indices) {
      if (kind === "col") { const px = grid().measureColumn(i); if (px > 0) setColWidth(sheet(), i, pxToChars(Math.min(1200, px + 6))); }
      else { const px = grid().measureRow(i); if (px > 0) setRowHeight(sheet(), i, Math.round((px * 72) / 96 * 100) / 100); }
    }
  });
}

async function columnWidthDialog() {
  const cols = pickedLines("col");
  if (!cols.length) return;
  const v = await promptDialog("Column width", `Width in pixels for ${linesLabel("col", cols)}`, String(Math.round(charsToPx(colWidthChars(sheet(), cols[0])))));
  const px = parseFloat((v || "").replace(",", "."));
  if (px > 0) layout("Column width", () => { for (const c of cols) setColWidth(sheet(), c, pxToChars(Math.min(px, 1790))); });   // Excel's limit: 255 characters
}
async function rowHeightDialog() {
  const rows = pickedLines("row");
  if (!rows.length) return;
  const v = await promptDialog("Row height", `Height in pixels for ${linesLabel("row", rows)}`, String(Math.round(rowHeightPx(sheet(), rows[0]))));
  const px = parseFloat((v || "").replace(",", "."));
  if (px > 0) layout("Row height", () => { for (const r of rows) setRowHeight(sheet(), r, Math.min(409, Math.round((px * 72) / 96 * 100) / 100)); });
}

function toggleMerge() {
  const rg = selRange();
  const s = sheet();
  const existing = s.merges.find((m) => m.r1 === rg.r1 && m.c1 === rg.c1 && m.r2 === rg.r2 && m.c2 === rg.c2);
  if (existing || (rg.r1 === rg.r2 && rg.c1 === rg.c2)) {
    const hits = s.merges.filter((m) => !(m.r2 < rg.r1 || m.r1 > rg.r2 || m.c2 < rg.c1 || m.c1 > rg.c2));
    if (!hits.length) { flash("Select two or more cells to merge"); return; }
    structural("Unmerge cells", () => { s.merges = s.merges.filter((m) => !hits.includes(m)); s.dirty = true; });
    return;
  }
  let lost = 0;
  structural("Merge cells", () => {
    s.merges = s.merges.filter((m) => m.r2 < rg.r1 || m.r1 > rg.r2 || m.c2 < rg.c1 || m.c1 > rg.c2);
    s.merges.push({ ...rg });
    // keep the top-left value only
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) { if (r === rg.r1 && c === rg.c1) continue; const k = key(r, c); const cell = s.cells.get(k); if (cell && (cell.v !== null || cell.f)) { s.cells.set(k, { v: null, s: cell.s }); lost++; } }
    s.formulaKeys = undefined;
    s.dirty = true;
  });
  grid().setRanges([rg], { r: rg.r1, c: rg.c1 });
  if (lost) flash(`Merged: only the top-left value was kept (${MOD}+Z brings the others back)`);
}

function setFreeze(rows: number, cols: number) {
  const s = sheet();
  layout("Freeze", () => { s.freeze = rows || cols ? { rows, cols } : null; s.autoFreeze = false; s.dirty = true; });
  flash(rows || cols ? `Frozen: ${rows} row${rows === 1 ? "" : "s"}, ${cols} column${cols === 1 ? "" : "s"}` : "Panes unfrozen");
}

// ---------------------------------------------------------------------------
// Sort / filter

/** The rows and columns the filter covers, including rows added below since it was made. */
function filterRange(s: Sheet): Range | null { return s.autoFilter ? boundRange(s, { ...s.autoFilter, r2: filterBottom(s, s.autoFilter) }) : null; }

/** Does the range start with the header of its table? Not when the table goes on above it. */
function hasHeaderRow(s: Sheet, rg: Range): boolean {
  if (s.autoFilter && s.autoFilter.r1 === rg.r1 && rg.c1 <= s.autoFilter.c2 && rg.c2 >= s.autoFilter.c1) return true;
  for (let c = rg.c1; rg.r1 > 0 && c <= rg.c2; c++) { const v = s.cells.get(key(rg.r1 - 1, c))?.v ?? null; if (v !== null && v !== "") return false; }
  return looksLikeHeader(s, rg);
}

/** Range to sort/filter: the selection when it spans cells, else the data block around the active cell. */
function tableRange(): Range {
  const rg = rawSel();
  const s = sheet();
  const af = filterRange(s);
  if (af && inRange(af, grid().selection.active.r, grid().selection.active.c)) return af;
  if (rg.r1 !== rg.r2 || rg.c1 !== rg.c2) return boundRange(s, rg);
  return dataBlock(s, rg.r1, rg.c1);
}

/**
 * Range a row-wise operation (sort, remove duplicates) works on. Rows move whole: a selection
 * narrower than its table (say column A, rows 1-9999, of a table spanning A:K) is widened to the
 * table's full width for the selected rows, like Excel's "Expand the selection" - moving one column
 * on its own tears every row apart (and leaves moved formulas pointing at the wrong rows). The
 * table is the data block around the selection, so a column with a header but no data yet comes
 * along, while a separate table beyond a blank column is left alone. An active filter's range wins;
 * a single cell uses its block. selectionOnlyRange() is the opt-out ("only the selected cells").
 */
function rowTableRange(): Range {
  const s = sheet();
  const a = grid().selection.active;
  const rg = rawSel();
  const af = filterRange(s);
  if (af && inRange(af, a.r, a.c)) return af;
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return dataBlock(s, rg.r1, rg.c1);
  const sel = boundRange(s, rg);
  // Find the table from a filled cell of the selection (the active cell may sit past the data,
  // e.g. after clicking a column header).
  const has = (r: number, c: number) => { const v = s.cells.get(key(r, c))?.v; return v !== null && v !== undefined && v !== ""; };
  let ar = a.r, ac = a.c;
  if (!inRange(sel, ar, ac) || !has(ar, ac)) {
    find: for (let r = sel.r1; r <= sel.r2; r++) for (let c = sel.c1; c <= sel.c2; c++) if (has(r, c)) { ar = r; ac = c; break find; }
  }
  const block = dataBlock(s, ar, ac);
  return { r1: sel.r1, c1: Math.min(sel.c1, block.c1), r2: sel.r2, c2: Math.max(sel.c2, block.c2) };
}

/**
 * The selection on its own, for "only the selected cells" - null when that would be the same as
 * the whole-row range (a single cell, or a selection already as wide as its table).
 */
function selectionOnlyRange(): Range | null {
  const rg = rawSel();
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return null;
  const sel = boundRange(sheet(), rg);
  const wide = rowTableRange();
  return sel.c1 === wide.c1 && sel.c2 === wide.c2 ? null : sel;
}

/** Sort the rows of a range by one or more columns, most important first. Links go with their cells. */
function sortRows(rg: Range, keys: { col: number; ascending: boolean }[], header: boolean): boolean {
  const s = sheet();
  if (hasMerges(s, { ...rg, r1: rg.r1 + (header ? 1 : 0) })) { flash("There are merged cells in this range: unmerge them before sorting"); return false; }
  const before = selSnapshot();
  const entries: Entry[] = [];
  for (const k of [...keys].reverse()) {
    const ch = sortChanges(s, rg, k.col, k.ascending, header);
    if (!ch.length) continue;
    const links = movedLinks(s, rg, sortOrder(s, rg, k.col, k.ascending, header));
    if (links.some((l, i) => l !== s.hyperlinks[i])) entries.push(linksEntry(s, links));
    entries.push(cellsEntry(s, ch, "Sort"));
  }
  if (!entries.length) { flash("Already sorted"); return false; }
  pushEntry(combine("Sort", entries), before);
  afterModel();
  return true;
}
function sortBy(col: number, ascending: boolean, range?: Range, header?: boolean) {
  const rg = range || rowTableRange();
  if (!sortRows(rg, [{ col, ascending }], header ?? hasHeaderRow(sheet(), rg))) return;
  grid().setRanges([rg], { r: rg.r1, c: col });
  flash(`Sorted ${rangeRefShort(rg)} by column ${colName(col)}`);
}

/** Sort entries shared by the toolbar, the Data menu and the cell menu. */
function sortItems(): MenuItem[] {
  const c = grid().selection.active.c;
  const rg = rawSel();
  // Cheap check (menus are rebuilt often, e.g. for the macOS menu bar); the action re-reads the selection.
  const multi = rg.r1 !== rg.r2 || rg.c1 !== rg.c2;
  const only = (asc: boolean) => () => sortBy(c, asc, boundRange(sheet(), rawSel()));
  return [
    { label: "Sort range A → Z", action: () => sortBy(c, true) },
    { label: "Sort range Z → A", action: () => sortBy(c, false) },
    ...(multi ? [
      { label: "Sort selection only A → Z", action: only(true) },
      { label: "Sort selection only Z → A", action: only(false) },
    ] : []),
    { label: "Sort range…", action: () => sortDialog() },
  ];
}

async function sortDialog() {
  const s = sheet();
  const wide = rowTableRange();
  const narrow = selectionOnlyRange();
  let rg = wide;
  const headerCb = el("input", { type: "checkbox" });
  headerCb.checked = hasHeaderRow(s, wide);
  const what = el("p", { style: { color: "var(--ui-muted)", margin: "0 0 8px" } });
  const colSel = el("select", null);
  const col2 = el("select", null);
  const dirSel = el("select", null, el("option", { value: "asc" }, "A → Z (ascending)"), el("option", { value: "desc" }, "Z → A (descending)"));
  const dir2 = el("select", null, el("option", { value: "asc" }, "A → Z"), el("option", { value: "desc" }, "Z → A"));
  // Column choices follow the range being sorted (whole rows, or only the selected cells).
  const fill = () => {
    const options = () => { const out: HTMLElement[] = []; for (let c = rg.c1; c <= rg.c2; c++) { const t = headerCb.checked ? displayOf(s.cells.get(key(rg.r1, c)), styles()) : ""; out.push(el("option", { value: String(c) }, `${colName(c)}${t ? " - " + t : ""}`)); } return out; };
    const p1 = parseInt(colSel.value, 10), p2 = parseInt(col2.value, 10), a = grid().selection.active.c;
    const inR = (c: number) => c >= rg.c1 && c <= rg.c2;
    colSel.replaceChildren(...options());
    col2.replaceChildren(el("option", { value: "-1" }, "(none)"), ...options());
    colSel.value = String(inR(p1) ? p1 : inR(a) ? a : rg.c1);
    col2.value = String(inR(p2) ? p2 : -1);
    what.textContent = `Sort ${rangeRefShort(rg)}`;
  };
  fill();
  headerCb.addEventListener("change", fill);
  const onlyCb = el("input", { type: "checkbox" });
  onlyCb.addEventListener("change", () => { rg = onlyCb.checked && narrow ? narrow : wide; fill(); });
  const line = (input: HTMLElement, text: string) => el("label", { style: { display: "flex", alignItems: "center", gap: "6px", color: "var(--ui-fg)", margin: "4px 0" } }, input, text);
  const body = el("div", null,
    what,
    line(headerCb, "Data has a header row"),
    ...(narrow ? [line(onlyCb, "Sort only the selected cells (the rest of each row stays put)")] : []),
    el("div", { class: "grid2", style: { marginTop: "8px" } }, el("label", null, "Sort by"), colSel, el("label", null, "Order"), dirSel, el("label", null, "Then by"), col2, el("label", null, "Order"), dir2));
  showDialog("Sort range", body, [
    { label: "Cancel" },
    { label: "Sort", primary: true, action: () => {
      const c2 = parseInt(col2.value, 10);
      const keys = [{ col: parseInt(colSel.value, 10), ascending: dirSel.value === "asc" }, ...(c2 >= 0 ? [{ col: c2, ascending: dir2.value === "asc" }] : [])];
      if (sortRows(rg, keys, headerCb.checked)) grid().setRanges([rg], { r: rg.r1, c: rg.c1 });
    } },
  ]);
}

/**
 * Evaluator for "Custom formula is". The formula is written against the first data row and
 * shifted down for every other row, the way Sheets does it, so `=$B2>100` tests each row's
 * own B. Anything that is not TRUE (including an error) hides the row.
 */
function formulaRowTest(): FormulaRowTest {
  const s = sheet(), anchor = (s.autoFilter?.r1 ?? 0) + 1;
  return (formula, row) => {
    const f = formula.replace(/^=/, "").trim();
    if (!f) return true;
    try {
      const shifted = row === anchor ? f : shiftFormula(f, row - anchor, 0);
      const v = app.engine!.evaluateFormula(shifted, s, row, s.autoFilter?.c1 ?? 0);
      return v === true || (typeof v === "number" && v !== 0);
    } catch { return false; }
  };
}

/**
 * Recompute which rows the filter hides. This is *not* run after every edit on purpose: a
 * filtered sheet is a working view, and re-filtering on each keystroke makes the row you are
 * typing in vanish mid-edit and pastes land on rows that moved under the cursor. Excel behaves
 * the same way - criteria apply when you set them, and Data > Reapply refreshes them. Rows
 * added or changed while a filter is on therefore stay visible until you ask.
 */
function reapplyFilter() {
  const s = sheet();
  if (s.autoFilter) applyFilters(s, styles(), formulaRowTest());
}

function toggleFilter() {
  const s = sheet();
  if (s.autoFilter) {
    clearFilterState(s);
    layout("Remove filter", () => { releaseFileFilter(s); s.autoFilter = null; s.dirty = true; });
    afterModel();
    flash("Filter removed");
  } else {
    const rg = tableRange();
    if (rg.r1 === rg.r2 && rg.c1 === rg.c2 && !s.cells.get(key(rg.r1, rg.c1))) { flash("Select the data to filter first"); return; }
    layout("Create filter", () => { s.autoFilter = { ...rg }; s.dirty = true; });
    flash("Filter added - click the ▾ in a header cell");
  }
}

/** A file saved with an active filter has its rows hidden and its criteria in a part we only carry along: undo both. */
function releaseFileFilter(s: Sheet) {
  const af = filterRange(s);
  if (!af || !s.rawBlocks.some((b) => b.name === "autoFilter" && b.xml.includes("filterColumn"))) return;
  unhideRows(s, af.r1 + 1, af.r2);
  s.rawBlocks = s.rawBlocks.filter((b) => b.name !== "autoFilter");
  s.dirty = true;
}

function clearFilters() {
  const s = sheet();
  if (!s.autoFilter) return;
  clearFilterState(s);
  layout("Clear filter", () => releaseFileFilter(s));
  afterModel();
  flash("Filters cleared");
}

function filterPopup(c: number, r: number, x: number, y: number) {
  const s = sheet();
  if (!s.autoFilter) return;
  const header = displayOf(s.cells.get(key(r, c)), styles());
  showFilterPopup({ sheet: s, col: c, styles: styles(), x, y, header, firstDataRow: s.autoFilter!.r1 + 1, test: formulaRowTest(), onApply: () => { grid().invalidate(); updateStatus(); const n = s.hiddenRowsByFilter.size; flash(n ? `${n} row${n === 1 ? "" : "s"} hidden by filter` : "Showing all rows"); }, onSort: (asc) => sortBy(c, asc, filterRange(s)!, true) });
}

/**
 * Remove duplicates. You pick which columns make a row a duplicate (Excel's checklist; the selected
 * columns are ticked when the selection is narrower than the table, else all of them) and what goes:
 * the whole duplicate rows (the default - the table closes up, rows stay intact), or only the cells
 * of the ticked columns (a unique list in those columns; the rest of each row stays put). It works on
 * the same whole-row range as sorting. Rows empty in every ticked column are kept by default, so
 * e.g. de-duplicating customers by e-mail doesn't throw away everyone without an e-mail.
 */
function removeDuplicatesDialog() {
  const s = sheet();
  const rg = rowTableRange();
  const narrow = selectionOnlyRange();
  const line = (input: HTMLElement, text: string | HTMLElement) => el("label", { style: { display: "flex", alignItems: "center", gap: "6px", color: "var(--ui-fg)", margin: "3px 0" } }, input, text);
  const headerCb = el("input", { type: "checkbox" });
  headerCb.checked = hasHeaderRow(s, rg);
  const name = (c: number) => { const t = headerCb.checked ? displayOf(s.cells.get(key(rg.r1, c)), styles()) : ""; return `${colName(c)}${t ? " - " + t : ""}`; };
  const list = el("div", { style: { maxHeight: "200px", overflow: "auto", border: "1px solid var(--ui-border)", borderRadius: "4px", padding: "2px 8px", margin: "4px 0 8px" } });
  const boxes: { c: number; cb: HTMLInputElement; text: HTMLElement }[] = [];
  for (let c = rg.c1; c <= rg.c2; c++) {
    const cb = el("input", { type: "checkbox" });
    cb.checked = narrow ? c >= narrow.c1 && c <= narrow.c2 : true;
    const text = el("span", null, name(c));
    list.appendChild(line(cb, text));
    boxes.push({ c, cb, text });
  }
  headerCb.addEventListener("change", () => { for (const b of boxes) b.text.textContent = name(b.c); });
  const setAll = (on: boolean) => { for (const b of boxes) b.cb.checked = on; };
  const allBtn = el("button", { type: "button" }, "All"); allBtn.addEventListener("click", () => setAll(true));
  const noneBtn = el("button", { type: "button" }, "None"); noneBtn.addEventListener("click", () => setAll(false));
  const wholeRb = el("input", { type: "radio", name: "om-dup-mode" }); wholeRb.checked = true;
  const onlyRb = el("input", { type: "radio", name: "om-dup-mode" });
  const blankCb = el("input", { type: "checkbox" }); blankCb.checked = true;
  const body = el("div", null,
    el("p", { style: { color: "var(--ui-muted)", margin: "0 0 8px" } }, `Remove duplicates in ${rangeRefShort(rg)}`),
    line(headerCb, "Data has a header row"),
    el("div", { style: { display: "flex", alignItems: "center", gap: "6px", marginTop: "10px" } }, el("span", { style: { flex: "1", color: "var(--ui-muted)" } }, "A row is a duplicate when these columns match:"), allBtn, noneBtn),
    list,
    line(wholeRb, "Remove the whole duplicate rows"),
    line(onlyRb, "Only in the ticked columns (the rest of each row stays put)"),
    line(blankCb, "Keep rows that are empty in the ticked columns"));
  showDialog("Remove duplicates", body, [
    { label: "Cancel" },
    { label: "Remove", primary: true, action: () => {
      const cols = boxes.filter((b) => b.cb.checked).map((b) => b.c);
      if (!cols.length) { flash("Tick at least one column to compare"); return false; }
      const all: number[] = [];
      for (let c = rg.c1; c <= rg.c2; c++) all.push(c);
      removeDuplicatesIn(rg, headerCb.checked, cols, wholeRb.checked ? all : cols, blankCb.checked);
    } },
  ], { width: "460px" });
}

/** Rows of `rg` whose `compare` columns repeat an earlier row are removed; `move` columns close up. */
function removeDuplicatesIn(rg: Range, hasHeader: boolean, compare: number[], move: number[], keepBlank: boolean) {
  const s = sheet();
  if (hasMerges(s, { ...rg, r1: rg.r1 + (hasHeader ? 1 : 0) })) { flash("There are merged cells in this range: unmerge them first"); return; }
  // Case does not count. Words follow Turkish (KIZ is kız, not kiz); addresses are the same in every language.
  const fold = (v: string) => (/@|:\/\/|^www\./i.test(v) ? foldText(v) : v.toLocaleLowerCase("tr"));
  const seen = new Set<string>();
  const keep: number[] = [];
  let removed = 0;
  // Only the rows that can be seen are compared and closed up; filtered-out rows stay put.
  const rows = visibleRows(s, rg.r1 + (hasHeader ? 1 : 0), rg.r2);
  for (const r of rows) {
    let blank = true;
    const k = compare.map((c) => {
      const v = s.cells.get(key(r, c))?.v ?? null;
      if (v !== null && v !== "") blank = false;
      return v === null ? "" : typeof v === "string" ? "s" + fold(v) : typeof v + ":" + String(isError(v) ? v.e : v);
    }).join("\u0001");
    if (blank && keepBlank) { keep.push(r); continue; }
    if (seen.has(k)) { removed++; continue; }
    seen.add(k); keep.push(r);
  }
  const whole = move.length === rg.c2 - rg.c1 + 1;
  if (!removed) { flash(whole ? "No duplicate rows found" : "No duplicates found"); return; }
  const changes: CellChange[] = [];
  keep.forEach((r, i) => {
    const target = rows[i];
    if (r !== target) for (const c of move) { const cell = s.cells.get(key(r, c)); changes.push({ r: target, c, cell: cell ? movedCell(cell, target - r) : null }); }
  });
  for (const r of rows.slice(keep.length)) for (const c of move) if (s.cells.has(key(r, c))) changes.push({ r, c, cell: null });
  applyChanges(changes, "Remove duplicates");
  const where = whole ? "" : ` from column${move.length === 1 ? "" : "s"} ${move.map((c) => colName(c)).join(", ")}`;
  flash(`${removed} duplicate${whole ? " row" : ""}${removed === 1 ? "" : "s"} removed${where}`);
}

function trimWhitespace() {
  const changes: CellChange[] = [];
  for (const rg of visibleSel()) for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
    const cell = sheet().cells.get(key(r, c));
    if (cell && typeof cell.v === "string" && !cell.f) { const t = cell.v.replace(/[^\S\n]+/g, " ").replace(/ ?\n ?/g, "\n").trim(); if (t !== cell.v) changes.push({ r, c, cell: { v: t, s: cell.s } }); }
  }
  applyChanges(changes, "Trim whitespace");
  flash(changes.length ? `${changes.length} cell${changes.length === 1 ? "" : "s"} trimmed` : "Nothing to trim");
}

// ---------------------------------------------------------------------------
// Pivot tables

async function createPivot(refreshSheet?: Sheet) {
  const existing = refreshSheet ? pivotDefs.get(refreshSheet) : undefined;
  let srcSheet = sheet();
  if (existing) { const found = wb().sheets.find((s) => s.name.toLowerCase() === existing.sourceSheet.toLowerCase()); if (!found) { flash(`Pivot source sheet "${existing.sourceSheet}" no longer exists`); return; } srcSheet = found; }
  const def = await pivotDialog(wb(), srcSheet, existing ? existing.source : rawSel(), styles(), existing);
  if (!def) return;
  writePivot(def, refreshSheet);
}

function writePivot(def: PivotDef, target?: Sheet) {
  const res = computePivot(wb(), def, styles());
  let out = target;
  if (!out) { out = addSheet(uniqueSheetName("Pivot")); }
  const idx = wb().sheets.indexOf(out);
  if (idx !== grid().sheetIdx()) switchSheet(idx);
  const st = wb().styles;
  const boldXf = xfWith(st, 0, { font: { bold: true } });
  const fmtXf = new Map<string, number>();
  structural("Pivot table", () => {
    out!.cells.clear(); out!.formulaKeys = undefined;
    for (const c of res.cells) {
      if (c.v === null && !c.bold) continue;
      let s = c.bold ? boldXf : 0;
      if (c.fmt && !c.bold) { let x = fmtXf.get(c.fmt); if (x === undefined) { x = xfWith(st, 0, { numFmt: c.fmt }); fmtXf.set(c.fmt, x); } s = x; }
      else if (c.fmt && c.bold) { let x = fmtXf.get("b" + c.fmt); if (x === undefined) { x = xfWith(st, boldXf, { numFmt: c.fmt }); fmtXf.set("b" + c.fmt, x); } s = x; }
      out!.cells.set(key(c.r, c.c), { v: c.v, s });
    }
    out!.maxRow = res.height - 1; out!.maxCol = res.width - 1;
    out!.freeze = { rows: def.cols.length ? 2 : 1, cols: def.rows.length }; out!.autoFreeze = false;
    out!.dirty = true;
  });
  pivotDefs.set(out, def);
  for (let c = 0; c < res.width; c++) { const px = grid().measureColumn(c); if (px > 0) setColWidth(out, c, pxToChars(Math.min(400, px + 10))); }
  grid().invalidate();
  grid().setActive(0, 0);
  flash(`Pivot table written to "${out.name}" (Data → Refresh pivot table to update)`);
}

// ---------------------------------------------------------------------------
// Links

async function openLink(hl: Hyperlink) {
  if (hl.target) {
    const problem = await F.followLink(hl.target, app.path);
    if (problem) flash(problem);
    return;
  }
  if (hl.location) {
    goToRef(hl.location);
  }
}

async function insertLink() {
  const cell = activeCell();
  const { r, c } = grid().selection.active;
  const existing = grid().hyperlinkAt(r, c);
  const curUrl = existing?.target || (cell?.f && /^HYPERLINK\("([^"]*)"/i.exec(cell.f)?.[1]) || "";
  const curText = cell ? displayOf(cell, styles()) : "";
  const urlIn = el("input", { type: "text", value: curUrl, placeholder: "https://…", style: { width: "100%" } });
  const textIn = el("input", { type: "text", value: curText, style: { width: "100%" } });
  const style = cell ? cell.s : emptyStyle(sheet(), r, c);
  const set = (next: Cell | null, label: string, link?: Hyperlink) => {
    const s = sheet(), before = selSnapshot(), entries: Entry[] = [];
    const rest = s.hyperlinks.filter((h) => { const p = parseRef(h.ref); return !p || !inRange({ r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }, r, c); });
    if (link || rest.length !== s.hyperlinks.length) entries.push(linksEntry(s, link ? [...rest, link] : rest));
    if (next !== (cell || null)) entries.push(cellsEntry(s, [{ r, c, cell: next }], label));
    if (!entries.length) return;
    pushEntry(combine(label, entries), before);
    afterModel();
  };
  showDialog("Insert link", el("div", null, el("label", null, "Link"), urlIn, el("label", null, "Text"), textIn), [
    { label: "Cancel" },
    ...(curUrl ? [{ label: "Remove link", action: () => set(cell?.f && /^HYPERLINK\(/i.test(cell.f) ? { v: curText, s: style } : cell || null, "Remove link") }] : []),
    { label: "OK", primary: true, action: () => {
      let url = urlIn.value.trim();
      if (!url) { urlIn.focus(); return false; }
      if (/^[^\s@/:]+@[^\s@/]+\.[^\s@/]+$/.test(url)) url = "mailto:" + url;
      else if (!/^[a-z][a-z\d+.-]*:/i.test(url) || /^[\w.-]+:\d/.test(url)) url = "https://" + url;
      const text = textIn.value || url;
      // Excel allows 255 characters of text in a formula; a longer address goes in as a link of the cell itself
      if (url.length > 255 || text.length > 255) set({ v: text, s: style }, "Insert link", { ref: cellRef(r, c), target: url });
      else set({ v: text, f: `HYPERLINK("${url.replace(/"/g, '""')}","${text.replace(/"/g, '""')}")`, s: style }, "Insert link");
    } },
  ]);
}

// ---------------------------------------------------------------------------
// Sheet tabs

function uniqueSheetName(base: string): string {
  const names = new Set(wb().sheets.map((s) => s.name.toLowerCase()));
  if (base === "Sheet") { let n = wb().sheets.length + 1; while (names.has(`sheet${n}`)) n++; return `Sheet${n}`; }
  base = base.slice(0, 31).trim();   // Excel's limit
  if (!names.has(base.toLowerCase())) return base;
  for (let n = 2; ; n++) { const name = `${base.slice(0, 31 - ` ${n}`.length)} ${n}`; if (!names.has(name.toLowerCase())) return name; }
}

function addSheet(name?: string, at?: number): Sheet {
  const w = wb();
  const id = Math.max(0, ...w.sheets.map((s) => s.sheetId)) + 1;
  const s = newSheet(name || uniqueSheetName("Sheet"), id, "", "");
  s.dirty = true;
  const idx = at ?? w.sheets.length;
  w.sheets.splice(idx, 0, s);
  setDirty(true);
  switchSheet(idx);
  renderTabs();
  return s;
}

/** Index of the nearest visible sheet at or after i (or before it). */
function nearestVisible(i: number): number {
  const w = wb();
  for (let k = i; k < w.sheets.length; k++) if (w.sheets[k].state === "visible") return k;
  for (let k = i - 1; k >= 0; k--) if (w.sheets[k].state === "visible") return k;
  return i;
}

function switchSheet(i: number) {
  const w = wb();
  if (i < 0 || i >= w.sheets.length) return;
  if (w.sheets[i].state !== "visible") { w.sheets[i].state = "visible"; w.sheets[i].dirty = true; }
  const wasEditing = app.editor?.active;
  if (wasEditing && !app.editor!.isFormula()) app.editor!.finish(null, true);
  w.sheets.forEach((s, j) => { s.view.tabSelected = j === i; });
  w.active = i;
  grid().clipRange = null;   // the marching copy outline belongs to the sheet it was made on
  grid().setSheet(i);
  renderTabs();
  updateFbar();
  updateStatus();
  updateToolbarState();
  if (app.editor?.active) app.editor.placeOverlay();
}

async function deleteSheet(i: number) {
  const w = wb();
  const s = w.sheets[i];
  if (w.sheets.filter((x) => x.state === "visible" && x !== s).length < 1) { flash("A workbook needs at least one visible sheet"); return; }
  if (s.cells.size && !(await F.askYesNo(`Delete sheet "${s.name}"? This cannot be undone.`))) return;
  if (app.editor?.active) app.editor.finish(null, false);
  removeSheet(w, w.sheets.indexOf(s));
  if (internalClip()?.sheet === s) clearInternalClip();
  app.history.clear();
  // the grid may still point at the removed index: switch before anything reads sheet()
  switchSheet(nearestVisible(Math.min(i, w.sheets.length - 1)));
  afterModel();   // formulas that used the sheet now say #REF!
}

function duplicateSheet(i: number) {
  copySheet(wb(), i, uniqueSheetName("Copy of " + wb().sheets[i].name));
  setDirty(true);
  switchSheet(i + 1);
}

function moveSheet(from: number, to: number) {
  const w = wb();
  if (to < 0 || to >= w.sheets.length || from === to) return;
  const [s] = w.sheets.splice(from, 1);
  w.sheets.splice(to, 0, s);
  setDirty(true);
  switchSheet(to);
}

function renameSheetInline(i: number, tab: HTMLElement) {
  const w = wb();
  const s = w.sheets[i];
  const input = el("input", { type: "text", value: s.name });
  tab.innerHTML = "";
  tab.appendChild(input);
  input.focus(); input.select();
  let done = false;
  const finish = (commit: boolean) => {
    if (done) return; done = true;
    const name = input.value.trim();
    if (commit && name && name !== s.name) {
      if (/[\[\]:*?/\\]|^'|'$/.test(name) || name.length > 31) flash("Sheet names cannot contain [ ] : * ? / \\, start or end with ', or be longer than 31 characters");
      else if (w.sheets.some((x, j) => j !== i && x.name.toLowerCase() === name.toLowerCase())) flash("A sheet with that name already exists");
      else {
        const old = s.name;
        const before = selSnapshot();
        const apply = (from: string, to: string) => { renameSheet(w, s, to); for (const sh of w.sheets) { const pd = pivotDefs.get(sh); if (pd && pd.sourceSheet === from) pd.sourceSheet = to; } renderTabs(); updateStatus(); updateFbar(); };
        apply(old, name);
        pushEntry({ label: "Rename sheet", undo() { apply(name, old); }, redo() { apply(old, name); } }, before);
        setDirty(true);
      }
    }
    renderTabs();
    focusGrid();
  };
  input.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter") { e.preventDefault(); finish(true); } else if (e.key === "Escape") { e.preventDefault(); finish(false); } });
  input.addEventListener("blur", () => finish(true));
}

const TAB_COLORS = ["", "C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "7030A0", "7F7F7F"];

function tabMenu(i: number, anchor: HTMLElement | { x: number; y: number }) {
  const w = wb();
  const s = w.sheets[i];
  const hidden = w.sheets.filter((x) => x.state !== "visible");
  const items: MenuItem[] = [
    { label: "Rename", action: () => { const tab = tabsEl.querySelector<HTMLElement>(`[data-idx="${i}"]`); if (tab) renameSheetInline(i, tab); } },
    { label: "Duplicate", action: () => duplicateSheet(i) },
    { label: "Delete", action: () => deleteSheet(i), disabled: w.sheets.length <= 1 },
    { sep: true },
    { label: "Move left", action: () => moveSheet(i, i - 1), disabled: i === 0 },
    { label: "Move right", action: () => moveSheet(i, i + 1), disabled: i >= w.sheets.length - 1 },
    { sep: true },
    { label: "Tab colour", submenu: TAB_COLORS.map((c) => ({ label: c ? "#" + c : "None", checked: (s.tabColor || "") === c, action: () => { s.tabColor = c || null; s.tabColorChanged = true; s.dirty = true; setDirty(true); renderTabs(); } })) },
    { label: "Hide sheet", action: () => { if (w.sheets.filter((x) => x.state === "visible").length <= 1) { flash("Cannot hide the only visible sheet"); return; } s.state = "hidden"; s.dirty = true; setDirty(true); switchSheet(nearestVisible(i)); } },
    { label: "Unhide sheet", submenu: hidden.length ? hidden.map((h) => ({ label: h.name, action: () => { h.state = "visible"; h.dirty = true; setDirty(true); switchSheet(w.sheets.indexOf(h)); } })) : [{ label: "(none hidden)", disabled: true }] },
    { sep: true },
    ...(pivotDefs.get(s) ? [{ label: "Refresh pivot table", action: () => createPivot(s) }] : []),
    { label: "Insert sheet", action: () => addSheet(undefined, i + 1) },
  ];
  showMenu(anchor, items);
}

function renderTabs() {
  const w = wb();
  tabsEl.innerHTML = "";
  const active = grid().sheetIdx();
  w.sheets.forEach((s, i) => {
    if (s.state !== "visible") return;
    const tab = el("div", { class: "sheet-tab" + (i === active ? " active" : ""), "data-idx": String(i), title: s.name }, s.name);
    if (s.tabColor) tab.appendChild(el("span", { class: "tab-color", style: { background: "#" + s.tabColor } }));
    tab.addEventListener("mousedown", (e) => { if ((e.target as HTMLElement).tagName === "INPUT") return; if (e.button === 0) { tabDragFrom = i; e.preventDefault(); if (i !== active) switchSheet(i); } });
    tab.addEventListener("mouseup", (e) => { if (e.button === 0 && tabDragFrom >= 0 && tabDragFrom !== i) { const from = tabDragFrom; tabDragFrom = -1; moveSheet(from, i); } tabDragFrom = -1; });
    tab.addEventListener("dblclick", () => renameSheetInline(i, tab));
    tab.addEventListener("contextmenu", (e) => { e.preventDefault(); tabMenu(i, { x: e.clientX, y: e.clientY }); });
    tabsEl.appendChild(tab);
  });
  const add = el("span", { class: "tab-add" }, "+");
  tooltip(add, "Add sheet", "Shift+F11");
  add.addEventListener("click", () => addSheet());
  tabsEl.appendChild(add);
  const hiddenCount = w.sheets.filter((s) => s.state !== "visible").length;
  if (hiddenCount) { const h = el("span", { class: "tab-add", style: { fontSize: "12px" } }, `${hiddenCount} hidden`); h.addEventListener("click", (e) => tabMenu(active, { x: e.clientX, y: e.clientY })); tabsEl.appendChild(h); }
  tabsEl.querySelector(".active")?.scrollIntoView({ inline: "nearest", block: "nearest" });
}
let tabDragFrom = -1;
window.addEventListener("mouseup", () => { setTimeout(() => { tabDragFrom = -1; }, 0); });

// ---------------------------------------------------------------------------
// Number formats

function formatPopup(anchor: HTMLElement) {
  showPopup(anchor, (popup, close) => {
    popup.style.minWidth = "260px";
    const cur = activeStyle().numFmt;
    for (const g of presets()) {
      popup.appendChild(el("div", { class: "item", style: { color: "var(--ui-muted)", fontSize: "11px", padding: "6px 10px 2px" } }, g.group));
      for (const p of g.items) {
        const sample = p.sample !== undefined ? formatValue(p.sample, p.code, wb().date1904).text : "";
        const row = el("div", { class: "item" + (cur === p.code ? " sel" : ""), style: { display: "flex", gap: "12px" } }, el("span", { style: { flex: "1" } }, p.label), el("span", { style: { color: "var(--ui-muted)", fontFamily: "Consolas, monospace", fontSize: "12px" } }, sample));
        row.addEventListener("click", () => { close(); applyStyle({ numFmt: p.code }, "Number format"); });
        popup.appendChild(row);
      }
    }
    popup.appendChild(el("div", { class: "menu-sep" }));
    const custom = el("div", { class: "item" }, "Custom number format…");
    custom.addEventListener("click", () => { close(); customFormatDialog(); });
    popup.appendChild(custom);
  });
}

function customFormatDialog() {
  const cur = activeStyle().numFmt;
  const input = el("input", { type: "text", value: cur, style: { width: "100%", fontFamily: "Consolas, monospace" } });
  const preview = el("div", { style: { marginTop: "8px", color: "var(--ui-muted)" } });
  const sampleV = (() => { const v = activeCell()?.v; return typeof v === "number" ? v : 1234.5678; })();
  const upd = () => { try { preview.textContent = "Preview: " + formatValue(sampleV, input.value || "General", wb().date1904).text; } catch { preview.textContent = "Invalid format"; } };
  input.addEventListener("input", upd); upd();
  const examples = ['#,##0.00', '0.0%', '"₺"#,##0.00', '#,##0.00 "€"', 'dd.mm.yyyy', 'd mmmm yyyy', 'hh:mm', '[h]:mm', '0.00E+00', '#,##0;[Red]-#,##0', '@'];
  const ex = el("div", { style: { display: "flex", flexWrap: "wrap", gap: "4px", marginTop: "8px" } });
  for (const e of examples) { const b = el("button", { type: "button", style: { fontFamily: "Consolas, monospace", fontSize: "12px" } }, e); b.addEventListener("click", () => { input.value = e; upd(); }); ex.appendChild(b); }
  showDialog("Custom number format", el("div", null, el("label", null, "Format code (Excel syntax)"), input, preview, ex), [
    { label: "Cancel" },
    { label: "Apply", primary: true, action: () => { applyStyle({ numFmt: input.value || "General" }, "Number format"); } },
  ], { width: "460px" });
}

// ---------------------------------------------------------------------------
// Colours

const PALETTE = [
  ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"],
  ["F2F2F2", "808080", "D0CECE", "D6DCE4", "D9E2F3", "FBE5D5", "EDEDED", "FFF2CC", "DEEBF6", "E2EFD9"],
  ["D8D8D8", "595959", "AEABAB", "ADB9CA", "B4C6E7", "F7CBAC", "DBDBDB", "FFE599", "BDD7EE", "C5E0B3"],
  ["BFBFBF", "3F3F3F", "757070", "8496B0", "8EAADB", "F4B183", "C9C9C9", "FFD965", "9DC3E6", "A8D08D"],
  ["A5A5A5", "262626", "3A3838", "323F4F", "2F5496", "C55A11", "7B7B7B", "BF9000", "2E75B5", "538135"],
  ["7F7F7F", "0C0C0C", "171616", "222A35", "1F3864", "833C0B", "525252", "7F6000", "1E4E79", "375623"],
];
const STANDARD = ["C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "7030A0"];

function colorPopup(anchor: HTMLElement, onPick: (hex: string | null) => void, autoLabel: string) {
  showPopup(anchor, (popup, close) => {
    const pick = (hex: string | null) => { close(); onPick(hex); };
    popup.appendChild(el("div", { class: "item", onclick: () => pick(null) }, autoLabel));
    const grid = el("div", { class: "color-grid" });
    for (const row of PALETTE) for (const c of row) grid.appendChild(el("div", { class: "color-cell", style: { background: "#" + c }, title: "#" + c, onclick: () => pick(c) }));
    popup.appendChild(grid);
    popup.appendChild(el("div", { class: "item", style: { color: "var(--ui-muted)", fontSize: "11px", padding: "2px 10px" } }, "Standard colours"));
    const std = el("div", { class: "color-grid" });
    for (const c of STANDARD) std.appendChild(el("div", { class: "color-cell", style: { background: "#" + c }, title: "#" + c, onclick: () => pick(c) }));
    popup.appendChild(std);
    const input = el("input", { type: "color", value: "#000000" });
    input.addEventListener("change", () => pick(input.value.slice(1).toUpperCase()));
    popup.appendChild(el("div", { class: "row" }, el("span", null, "More colours…"), input));
  });
}

// ---------------------------------------------------------------------------
// Find / replace

function buildFindbar() {
  const bar = $("findbar");
  bar.innerHTML = "";
  const opts = { caseSensitive: false, wholeCell: false, regex: false, formulas: false, allSheets: false, inSelection: false, ...(app.settings.sheetFind || {}) };
  const input = el("input", { type: "text", placeholder: "Find", "aria-label": "Find" });
  const count = el("span", { class: "count" }, "");
  const prev = el("button", { class: "tb-btn", type: "button" }, "▲");
  const next = el("button", { class: "tb-btn", type: "button" }, "▼");
  tooltip(prev, "Previous match", "Shift+Enter / Shift+F3");
  tooltip(next, "Next match", "Enter / F3");
  const cb = (label: string, k: string, get: () => boolean, set: (v: boolean) => void) => {
    const c = el("input", { type: "checkbox" });
    c.checked = get();
    c.addEventListener("change", () => { set(c.checked); persist(); refresh(); });
    const l = el("label", null, c, label);
    tooltip(l, label, k);
    return { el: l, input: c };
  };
  const caseCb = cb("Match case", "Alt+C", () => opts.caseSensitive, (v) => (opts.caseSensitive = v));
  const cellCb = cb("Entire cell", "Alt+W", () => opts.wholeCell, (v) => (opts.wholeCell = v));
  const regexCb = cb("Regex", "Alt+R", () => opts.regex, (v) => (opts.regex = v));
  const formCb = cb("In formulas", "Alt+F", () => opts.formulas, (v) => (opts.formulas = v));
  const allCb = cb("All sheets", "Alt+S", () => opts.allSheets, (v) => (opts.allSheets = v));
  const selCb = cb("In selection", "Alt+E", () => opts.inSelection, (v) => { opts.inSelection = v; lockScope(); });
  const close = el("button", { class: "tb-btn", type: "button" }, "✕");
  tooltip(close, "Close", "Esc");
  const replaceIn = el("input", { type: "text", placeholder: "Replace with", "aria-label": "Replace with" });
  const replBtn = el("button", { class: "tb-btn textbtn", type: "button" }, "Replace");
  const replAllBtn = el("button", { class: "tb-btn textbtn", type: "button" }, "Replace all");
  tooltip(replBtn, "Replace this match and go to the next", "Enter (in the replace box)");
  tooltip(replAllBtn, "Replace every match", `${MOD}+Enter / Alt+A`);
  const replaceRow = el("span", { style: { display: "inline-flex", gap: "6px", alignItems: "center" } }, replaceIn, replBtn, replAllBtn);
  const hint = el("span", { class: "hint" }, "");
  bar.append(input, prev, next, count, caseCb.el, cellCb.el, regexCb.el, formCb.el, allCb.el, selCb.el, replaceRow, hint, el("span", { style: { flex: "1" } }), close);
  const persist = () => { app.settings.sheetFind = { ...opts }; F.saveSettings(app.settings); };

  let matches: { sheet: number; r: number; c: number }[] = [];
  let cur = -1;
  let matcher: ((text: string) => boolean) | null = null;
  // "In selection" searches the range the user picked, not whatever is selected at the moment
  // the box is ticked: stepping through matches collapses the selection to one cell, so the
  // scope comes from the last selection that covered more than a single cell.
  let scope: { sheet: number; ranges: Range[] } | null = null;
  let userRanges: Range[] = [];
  const snapRanges = () => {
    const rs = grid().selection.ranges;
    if (rs.length > 1 || (rs[0] && (rs[0].r1 !== rs[0].r2 || rs[0].c1 !== rs[0].c2))) userRanges = rs.map((r) => ({ ...r }));
  };
  const lockScope = () => {
    snapRanges();
    const ranges = userRanges.length ? userRanges : grid().selection.ranges.map((r) => ({ ...r }));
    scope = opts.inSelection ? { sheet: grid().sheetIdx(), ranges } : null;
  };
  const inScope = (si: number, r: number, c: number) =>
    !scope || (si === scope.sheet && scope.ranges.some((rg) => r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2));
  const buildMatcher = (): boolean => {
    const q = input.value;
    if (!q) { matcher = null; return true; }
    try {
      if (opts.regex) { const re = new RegExp(opts.wholeCell ? `^(?:${q})$` : q, opts.caseSensitive ? "u" : "iu"); matcher = (t) => re.test(t); }
      else {
        const fold = (s: string) => opts.caseSensitive ? s : foldText(s);
        const fq = fold(q);
        matcher = opts.wholeCell ? (t) => fold(t) === fq : (t) => fold(t).includes(fq);
      }
      input.classList.remove("invalid");
      return true;
    } catch { input.classList.add("invalid"); matcher = null; return false; }
  };
  const cellText = (s: Sheet, cell: Cell): string => opts.formulas && cell.f !== undefined ? "=" + cell.f : (typeof cell.v === "string" ? cell.v : displayOf(cell, styles()));
  let scanned: Sheet | null = null;
  const scan = () => {
    matches = []; scanned = sheet();
    if (!matcher) return;
    const sheets = opts.allSheets && !scope ? wb().sheets.map((s, i) => [s, i] as const) : [[sheet(), grid().sheetIdx()] as const];
    for (const [s, i] of sheets) {
      if (s.state !== "visible") continue;
      // Cells in filtered-out or hidden rows and columns are not searched: a match nobody can
      // see cannot be stepped to, and Replace all must not rewrite it behind the filter.
      const anyRows = hidesRows(s), colHid = colHiddenTest(s);
      const keys = Array.from(s.cells.keys()).sort((a, b) => a - b);
      for (const k of keys) { const cell = s.cells.get(k)!; if (cell.v === null && cell.f === undefined) continue; if (cell.f !== undefined && !opts.formulas) continue; const r = rowOf(k), c = colOf(k); if ((anyRows && rowHidden(s, r)) || colHid(c)) continue; if (inScope(i, r, c) && matcher(cellText(s, cell))) matches.push({ sheet: i, r, c }); }
    }
  };
  const showCount = () => {
    count.textContent = input.classList.contains("invalid") ? "Invalid pattern" : matches.length ? `${cur + 1} of ${matches.length}` : input.value ? "No results" : "";
  };
  const goTo = (i: number) => {
    if (!matches.length) { cur = -1; showCount(); return; }
    cur = (i + matches.length) % matches.length;
    const m = matches[cur];
    if (m.sheet !== grid().sheetIdx()) switchSheet(m.sheet);
    grid().setActive(m.r, m.c);
    showCount();
  };
  const refresh = () => { buildMatcher(); scan(); moved(); };
  /** The selection moved: which match it is at, without searching the sheet again on every arrow key. */
  const moved = () => {
    if (scanned !== sheet() && !opts.allSheets) { refresh(); return; }   // another tab: its own matches
    // keep position: the match at/after the active cell
    const a = grid().selection.active, si = grid().sheetIdx();
    const idx = matches.findIndex((m) => m.sheet > si || (m.sheet === si && (m.r > a.r || (m.r === a.r && m.c >= a.c))));
    cur = matches.length ? (idx >= 0 ? idx : 0) : -1;
    showCount();
    hint.textContent = "";
  };
  const step = (dir: 1 | -1) => {
    if (!matches.length) { refresh(); if (!matches.length) return; goTo(cur < 0 ? 0 : cur); return; }
    const a = grid().selection.active, si = grid().sheetIdx();
    const at = matches.findIndex((m) => m.sheet === si && m.r === a.r && m.c === a.c);
    let ni: number;
    if (at >= 0) ni = at + dir;
    else { const idx = matches.findIndex((m) => m.sheet > si || (m.sheet === si && (m.r > a.r || (m.r === a.r && m.c > a.c)))); ni = dir > 0 ? (idx >= 0 ? idx : 0) : (idx >= 0 ? idx - 1 : matches.length - 1); }
    const wrapped = ni >= matches.length || ni < 0;
    goTo(ni);
    hint.textContent = wrapped ? (dir > 0 ? "Wrapped to start" : "Wrapped to end") : "";
  };
  const replacement = (text: string): string => {
    const q = input.value, rep = replaceIn.value;
    if (opts.regex) { const re = new RegExp(opts.wholeCell ? `^(?:${q})$` : q, (opts.caseSensitive ? "" : "i") + "gu"); return text.replace(re, rep); }
    if (opts.wholeCell) return rep;
    const fold = (s: string) => opts.caseSensitive ? s : foldText(s);
    let out = "", i = 0; const ft = fold(text), fq = fold(q);
    while (i <= text.length) { const j = ft.indexOf(fq, i); if (j < 0 || !fq) { out += text.slice(i); break; } out += text.slice(i, j) + rep; i = j + q.length; }
    return out;
  };
  const replaceAt = (m: { sheet: number; r: number; c: number }): CellChange | null => {
    const s = wb().sheets[m.sheet];
    const cell = s.cells.get(key(m.r, m.c));
    if (!cell) return null;
    if (rowHidden(s, m.r) || colHidden(s, m.c)) return null;  // filtered out since the search ran
    if (cell.f !== undefined && !opts.formulas) return null; // never turn a formula into a constant silently
    const text = cellText(s, cell);
    if (!matcher || !matcher(text)) return null;
    const nt = replacement(text);
    if (nt === text) return null;
    const isFormula = opts.formulas && cell.f !== undefined;
    if (!isFormula && typeof cell.v === "string" && isIdText(nt)) return { r: m.r, c: m.c, cell: { v: nt, s: cell.s } };   // 0555… stays the text it was
    const nc = isFormula ? inputCell(wb(), s, m.r, m.c, nt) : inputCell(wb(), s, m.r, m.c, typeof cell.v === "string" && /^[=+\-@']/.test(nt) ? "'" + nt : nt);
    return { r: m.r, c: m.c, cell: nc };
  };
  const replaceOne = () => {
    if (!matches.length) { refresh(); if (!matches.length) return; }
    const a = grid().selection.active, si = grid().sheetIdx();
    let at = matches.findIndex((m) => m.sheet === si && m.r === a.r && m.c === a.c);
    if (at < 0) { step(1); return; }
    const m = matches[at];
    const ch = replaceAt(m);
    if (ch) { if (m.sheet !== grid().sheetIdx()) switchSheet(m.sheet); applyChanges([ch], "Replace"); }
    refresh();
    // move to the next match after the current cell
    const idx = matches.findIndex((x) => x.sheet > si || (x.sheet === si && (x.r > a.r || (x.r === a.r && x.c > a.c))));
    if (matches.length) goTo(idx >= 0 ? idx : 0);
  };
  const replaceAll = () => {
    refresh();
    if (!matches.length) return;
    const bySheet = new Map<number, CellChange[]>();
    for (const m of matches) { const ch = replaceAt(m); if (ch) { let l = bySheet.get(m.sheet); if (!l) { l = []; bySheet.set(m.sheet, l); } l.push(ch); } }
    let n = 0;
    const before = selSnapshot();
    const entries: Entry[] = [];
    for (const [si, list] of bySheet) { n += list.length; entries.push(cellsEntry(wb().sheets[si], list, "Replace all")); }
    if (!n) { flash("Nothing replaced"); return; }
    pushEntry(combine("Replace all", entries), before);
    afterModel();
    refresh();
    flash(`Replaced ${n} cell${n === 1 ? "" : "s"}`);
  };
  let timer = 0;
  input.addEventListener("input", () => { clearTimeout(timer); timer = window.setTimeout(() => { refresh(); if (matches.length) goTo(cur < 0 ? 0 : cur); }, 120); });
  const keyHandler = (e: KeyboardEvent) => {
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === "Enter" && e.target === input) { e.preventDefault(); step(e.shiftKey ? -1 : 1); }
    else if (e.key === "Enter" && e.target === replaceIn) { e.preventDefault(); if (mod) replaceAll(); else replaceOne(); }
    else if (e.key === "Escape") { e.preventDefault(); handle.hide(); }
    else if (e.altKey && !mod) {
      const k = e.key.toLowerCase();
      const map: Record<string, HTMLInputElement | (() => void)> = { c: caseCb.input, w: cellCb.input, r: regexCb.input, f: formCb.input, s: allCb.input, e: selCb.input, a: replaceAll };
      const t = map[k];
      if (t) { e.preventDefault(); if (typeof t === "function") t(); else { t.checked = !t.checked; t.dispatchEvent(new Event("change")); } }
    } else if (e.key === "F3") { e.preventDefault(); step(e.shiftKey ? -1 : 1); }
    else if (mod && e.key.toLowerCase() === "h") { e.preventDefault(); handle.show(true); }
    else if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); handle.show(false); }
    e.stopPropagation();
  };
  bar.addEventListener("keydown", keyHandler);
  prev.addEventListener("click", () => step(-1));
  next.addEventListener("click", () => step(1));
  replBtn.addEventListener("click", replaceOne);
  replAllBtn.addEventListener("click", replaceAll);
  close.addEventListener("click", () => handle.hide());
  const handle = {
    visible: false,
    show(replace: boolean) {
      lockScope();                 // before anything moves the selection
      bar.hidden = false; this.visible = true;
      replaceRow.style.display = "inline-flex";   // replace options are always available
      void replace;
      // seed with the active cell's text when the box is empty
      if (!input.value) { const cell = activeCell(); if (cell && typeof cell.v === "string" && cell.v.length < 60) input.value = cell.v; }
      input.focus(); input.select();
      refresh();
    },
    hide() { bar.hidden = true; this.visible = false; focusGrid(); },
    step, refresh, moved,
  };
  return handle;
}

// ---------------------------------------------------------------------------
// Context menus

function pasteSpecialMenu(): MenuItem[] {
  return [
    { label: "Paste values only", key: `${MOD}+Shift+V`, action: () => pasteFromSystem("values") },
    { label: "Paste format only", action: () => pasteFromSystem("formats") },
    { label: "Paste formulas only", action: () => pasteFromSystem("formulas") },
    { label: "Paste transposed", action: () => pasteFromSystem("transpose") },
  ];
}
function freezeMenu(): MenuItem[] {
  const s = sheet();
  const f = s.freeze || { rows: 0, cols: 0 };
  const { r, c } = grid().selection.active;
  return [
    { label: "No rows", checked: !f.rows, action: () => setFreeze(0, f.cols) },
    { label: "1 row", checked: f.rows === 1, action: () => setFreeze(1, f.cols) },
    { label: "2 rows", checked: f.rows === 2, action: () => setFreeze(2, f.cols) },
    { label: `Up to row ${r + 1}`, action: () => setFreeze(r + 1, f.cols) },
    { sep: true },
    { label: "No columns", checked: !f.cols, action: () => setFreeze(f.rows, 0) },
    { label: "1 column", checked: f.cols === 1, action: () => setFreeze(f.rows, 1) },
    { label: "2 columns", checked: f.cols === 2, action: () => setFreeze(f.rows, 2) },
    { label: `Up to column ${colName(c)}`, action: () => setFreeze(f.rows, c + 1) },
  ];
}
function numberFormatMenu(): MenuItem[] {
  const cur = activeStyle().numFmt;
  const out: MenuItem[] = [];
  for (const g of presets()) {
    out.push({ label: g.group, disabled: true });
    for (const p of g.items) out.push({ label: "   " + p.label, checked: cur === p.code, action: () => applyStyle({ numFmt: p.code }, "Number format") });
  }
  out.push({ sep: true }, { label: "Custom format…", action: () => customFormatDialog() });
  return out;
}

function showContextMenu(e: MouseEvent, hit: Hit) {
  closeAllPopups();
  const at = { x: e.clientX, y: e.clientY };
  if (hit.type === "object") { grid().pick(hit.i); pictures.menu(at); return; }
  const s = sheet();
  if (hit.type === "colHeader") {
    if (!grid().selection.ranges.some((rg) => isWholeCols(rg) && hit.c >= rg.c1 && hit.c <= rg.c2)) grid().selectCols(hit.c, hit.c);
    const [c1, c2] = selectedCols(); const n = colCount(c1, c2);
    const picked = pickedLines("col"), many = picked.length > 1 ? "s" : "";
    showMenu(at, [
      { label: "Cut", key: `${MOD}+X`, action: () => copySelection(true) }, { label: "Copy", key: `${MOD}+C`, action: () => copySelection(false) }, { label: "Paste", key: `${MOD}+V`, action: () => pasteFromSystem() },
      { sep: true },
      { label: `Insert ${n} column${n > 1 ? "s" : ""} left`, action: () => insertCols(c1, n) },
      { label: `Insert ${n} column${n > 1 ? "s" : ""} right`, action: () => insertCols(c2 + 1, n) },
      { label: "Delete " + linesLabel("col", picked), action: () => deletePicked("col") },
      { label: `Clear column${many}`, action: () => clearSelection("all") },
      { sep: true },
      { label: `Hide column${many}`, action: () => hidePicked("col") },
      { label: "Unhide all columns", action: () => unhideAll("col") },
      { label: "Resize column…", action: () => columnWidthDialog() },
      { label: "Fit to data", action: () => autoFit("col", picked) },
      { sep: true },
      { label: "Sort sheet A → Z", action: () => sortBy(hit.c, true, dataBlock(s, s.autoFilter ? s.autoFilter.r1 : 0, hit.c)) },
      { label: "Sort sheet Z → A", action: () => sortBy(hit.c, false, dataBlock(s, s.autoFilter ? s.autoFilter.r1 : 0, hit.c)) },
      { label: s.autoFilter ? "Remove filter" : "Create a filter", action: () => toggleFilter() },
      { label: `Freeze up to column ${colName(hit.c)}`, action: () => setFreeze(s.freeze?.rows || 0, hit.c + 1) },
      { sep: true },
      { label: "Number format", submenu: numberFormatMenu() },
    ]);
    return;
  }
  if (hit.type === "rowHeader") {
    if (!grid().selection.ranges.some((rg) => isWholeRows(rg) && hit.r >= rg.r1 && hit.r <= rg.r2)) grid().selectRows(hit.r, hit.r);
    const [r1, r2] = selectedRows(); const n = rowCount(r1, r2);
    const picked = pickedLines("row"), many = picked.length > 1 ? "s" : "";
    showMenu(at, [
      { label: "Cut", key: `${MOD}+X`, action: () => copySelection(true) }, { label: "Copy", key: `${MOD}+C`, action: () => copySelection(false) }, { label: "Paste", key: `${MOD}+V`, action: () => pasteFromSystem() },
      { sep: true },
      { label: `Insert ${n} row${n > 1 ? "s" : ""} above`, action: () => insertRows(r1, n) },
      { label: `Insert ${n} row${n > 1 ? "s" : ""} below`, action: () => insertRows(r2 + 1, n) },
      { label: "Delete " + linesLabel("row", picked), action: () => deletePicked("row") },
      { label: `Clear row${many}`, action: () => clearSelection("all") },
      { sep: true },
      { label: `Hide row${many}`, action: () => hidePicked("row") },
      { label: "Unhide all rows", action: () => unhideAll("row") },
      { label: "Resize row…", action: () => rowHeightDialog() },
      { label: "Fit to data", action: () => autoFit("row", picked) },
      { sep: true },
      { label: `Freeze up to row ${hit.r + 1}`, action: () => setFreeze(hit.r + 1, s.freeze?.cols || 0) },
    ]);
    return;
  }
  if (hit.type !== "cell" && hit.type !== "listBtn") return;
  const rg = rawSel();
  const nr = isWholeCols(rg) ? 1 : rowCount(rg.r1, rg.r2), nc = isWholeRows(rg) ? 1 : colCount(rg.c1, rg.c2);
  const merged = s.merges.some((m) => m.r1 === rg.r1 && m.c1 === rg.c1 && m.r2 === rg.r2 && m.c2 === rg.c2);
  const link = grid().hyperlinkAt(hit.r, hit.c);
  showMenu(at, [
    { label: "Cut", key: `${MOD}+X`, action: () => copySelection(true) },
    { label: "Copy", key: `${MOD}+C`, action: () => copySelection(false) },
    { label: "Paste", key: `${MOD}+V`, action: () => pasteFromSystem() },
    { label: "Paste special", submenu: pasteSpecialMenu() },
    { sep: true },
    { label: `Insert ${nr} row${nr > 1 ? "s" : ""} above`, action: () => insertRows(rg.r1, nr) },
    { label: `Insert ${nc} column${nc > 1 ? "s" : ""} left`, action: () => insertCols(rg.c1, nc) },
    { label: "Delete " + linesLabel("row", pickedLines("row")), action: () => deletePicked("row") },
    { label: "Delete " + linesLabel("col", pickedLines("col")), action: () => deletePicked("col") },
    { sep: true },
    { label: "Delete contents", key: "Delete", action: () => clearSelection("contents") },
    { label: "Clear formatting", key: `${MOD}+\\`, action: () => clearSelection("formats") },
    { sep: true },
    { label: link ? "Edit link…" : "Insert link…", key: `${MOD}+K`, action: () => insertLink() },
    ...(link ? [{ label: "Open link", action: () => openLink(link) }] : []),
    { sep: true },
    ...sortItems(),
    { label: s.autoFilter ? "Remove filter" : "Create a filter", key: `${MOD}+Shift+L`, action: () => toggleFilter() },
    { sep: true },
    { label: merged ? "Unmerge cells" : "Merge cells", action: () => toggleMerge() },
    { label: "Freeze", submenu: freezeMenu() },
    { label: "Number format", submenu: numberFormatMenu() },
    ...(notesOf(wb(), sheet()).has(key(grid().selection.active.r, grid().selection.active.c)) ? [{ label: "Edit note", key: "Shift+F2", action: () => editNote() }, { label: "Delete note", action: () => deleteNote() }] : [{ label: "Add note", key: "Shift+F2", action: () => editNote() }]),
    { label: "Conditional formatting…", action: () => condFormatDialog() },
    { label: "Drop-down list and allowed values…", action: () => validationDialog() },
    { sep: true },
    { label: "Column width…", action: () => columnWidthDialog() },
    { label: "Row height…", action: () => rowHeightDialog() },
  ]);
}

// ---------------------------------------------------------------------------
// Menu bar

function buildMenubar() {
  const bar = $("menubar");
  bar.innerHTML = "";
  const menus: { title: string; alt: string; items: () => MenuItem[] }[] = [
    { title: "File", alt: "f", items: () => [
      { label: "New spreadsheet", key: `${MOD}+N`, action: () => newSpreadsheet() },
      { label: "New document (Words)", action: () => F.openInNewWindow("new:docx") },
      { label: "New window", action: () => F.openInNewWindow("new:xlsx") },
      { label: "Open…", key: `${MOD}+O`, action: () => openFile() },
      { label: "Open recent", submenu: (app.settings.recent || []).length ? (app.settings.recent || []).map((p) => ({ label: F.basename(p), action: () => (untouched() ? openPath(p) : F.openInNewWindow(p)) })) : [{ label: "(empty)", disabled: true }] },
      { sep: true },
      { label: "Save", key: `${MOD}+S`, action: () => save() },
      { label: "Save as…", key: `${MOD}+Shift+S`, action: () => saveAs() },
      { label: "Export current sheet as CSV…", action: async () => { const t = await F.saveDialog((app.path ? app.path.replace(/\.[^.]+$/, "") : sheet().name) + ".csv", [{ name: "CSV", extensions: ["csv"] }]); if (t) { const text = csvText(); await F.writeFile(t, encodeCsv(text, "utf-8", true)); flash("Exported " + F.basename(t)); } } },
      { sep: true },
      { label: "Print…", key: `${MOD}+P`, action: () => print() },
      { sep: true },
      { label: "Close window", key: `${MOD}+W`, action: () => closeWindowRequest() },
    ] },
    { title: "Edit", alt: "e", items: () => [
      { label: "Undo" + (app.history.undoLabel() ? " " + app.history.undoLabel() : ""), key: `${MOD}+Z`, action: () => undo(), disabled: !app.history.canUndo() },
      { label: "Redo" + (app.history.redoLabel() ? " " + app.history.redoLabel() : ""), key: `${MOD}+Y`, action: () => redo(), disabled: !app.history.canRedo() },
      { sep: true },
      { label: "Cut", key: `${MOD}+X`, action: () => copySelection(true), nativeRole: "cut" },
      { label: "Copy", key: `${MOD}+C`, action: () => copySelection(false), nativeRole: "copy" },
      { label: "Paste", key: `${MOD}+V`, action: () => pasteFromSystem(), nativeRole: "paste" },
      { label: "Paste special", submenu: pasteSpecialMenu() },
      { sep: true },
      { label: "Fill down", key: `${MOD}+D`, action: () => fillDirection("down") },
      { label: "Fill right", key: `${MOD}+R`, action: () => fillDirection("right") },
      { label: "Insert date", key: `${MOD}+;`, action: () => insertDateTime(false) },
      { label: "Insert time", key: `${MOD}+Shift+;`, action: () => insertDateTime(true) },
      { sep: true },
      { label: "Delete contents", key: "Delete", action: () => clearSelection("contents") },
      { label: "Clear formatting", key: `${MOD}+\\`, action: () => clearSelection("formats") },
      { label: "Clear all", action: () => clearSelection("all") },
      { sep: true },
      { label: "Select all", key: `${MOD}+A`, action: () => selectAllSmart() },
      { sep: true },
      { label: "Find…", key: `${MOD}+F`, action: () => app.findbar!.show(false) },
      { label: "Find and replace…", key: `${MOD}+H`, action: () => app.findbar!.show(true) },
    ] },
    { title: "View", alt: "v", items: () => [
      { label: "Freeze", submenu: freezeMenu() },
      { label: "Unfreeze", action: () => setFreeze(0, 0), disabled: !sheet().freeze },
      { sep: true },
      { label: "Show gridlines", checked: sheet().view.showGridLines, action: () => { sheet().view.showGridLines = !sheet().view.showGridLines; sheet().dirty = true; setDirty(true); grid().invalidate(); } },
      { label: "Show formulas", checked: grid().showFormulas, action: () => { grid().showFormulas = !grid().showFormulas; grid().invalidate(); } },
      { label: "Hidden rows and columns", submenu: [{ label: "Unhide all rows", action: () => unhideAll("row") }, { label: "Unhide all columns", action: () => unhideAll("col") }] },
      { sep: true },
      { label: "Zoom in", key: `${MOD}++`, action: () => setZoom(app.zoom + 0.1) },
      { label: "Zoom out", key: `${MOD}+-`, action: () => setZoom(app.zoom - 0.1) },
      { label: "Zoom 100%", key: `${MOD}+0`, action: () => setZoom(1) },
      { label: "Zoom", submenu: [50, 75, 90, 100, 125, 150, 200].map((z) => ({ label: z + "%", checked: Math.round(app.zoom * 100) === z, action: () => setZoom(z / 100) })) },
      { sep: true },
      { label: "Dark mode", key: `${MOD}+Shift+D`, checked: app.theme === "dark", action: () => toggleTheme() },
      { label: "Full screen", key: "F11", action: () => F.toggleFullscreen() },
    ] },
    { title: "Insert", alt: "i", items: () => {
      const [r1, r2] = selectedRows(); const [c1, c2] = selectedCols();
      const nr = rowCount(r1, r2), nc = colCount(c1, c2);
      return [
        { label: `${nr} row${nr > 1 ? "s" : ""} above`, key: `${MOD}+Alt+=`, action: () => insertRows(r1, nr) },
        { label: `${nr} row${nr > 1 ? "s" : ""} below`, action: () => insertRows(r2 + 1, nr) },
        { label: `${nc} column${nc > 1 ? "s" : ""} left`, action: () => insertCols(c1, nc) },
        { label: `${nc} column${nc > 1 ? "s" : ""} right`, action: () => insertCols(c2 + 1, nc) },
        { sep: true },
        { label: "Sheet", key: "Shift+F11", action: () => addSheet() },
        { label: "Picture…", action: () => { void pictures.insertFromFile(); } },
        { label: "Link…", key: `${MOD}+K`, action: () => insertLink() },
        { label: "Note", key: "Shift+F2", action: () => editNote() },
        { label: "Function", submenu: ["SUM", "AVERAGE", "COUNT", "MAX", "MIN", "IF", "XLOOKUP", "VLOOKUP", "CONCAT", "LEFT", "RIGHT", "TEXT", "TODAY", "SUMIF", "COUNTIF"].map((f) => ({ label: f, action: () => insertFunction(f) })) },
        { sep: true },
        { label: "Pivot table…", action: () => createPivot() },
      ];
    } },
    { title: "Format", alt: "o", items: () => {
      const cs = activeStyle();
      return [
        { label: "Number", submenu: numberFormatMenu() },
        { label: "Currency", key: `${MOD}+Shift+4`, action: () => applyStyle({ numFmt: currencyCode() }, "Currency") },
        { label: "Percent", key: `${MOD}+Shift+5`, action: () => applyStyle({ numFmt: "0.00%" }, "Percent") },
        { label: "Date", key: `${MOD}+Shift+3`, action: () => applyStyle({ numFmt: dateCode() }, "Date") },
        { label: "Plain text", action: () => applyStyle({ numFmt: "@" }, "Plain text") },
        { label: "Automatic", action: () => applyStyle({ numFmt: "General" }, "Automatic") },
        { sep: true },
        { label: "Bold", key: `${MOD}+B`, checked: cs.bold, action: () => toggleFont("bold") },
        { label: "Italic", key: `${MOD}+I`, checked: cs.italic, action: () => toggleFont("italic") },
        { label: "Underline", key: `${MOD}+U`, checked: cs.underline, action: () => toggleFont("underline") },
        { label: "Strikethrough", key: `${MOD}+5`, checked: cs.strike, action: () => toggleFont("strike") },
        { sep: true },
        { label: "Conditional formatting…", action: () => condFormatDialog() },
        { label: "Clear conditional formats", action: () => { const rs = grid().selection.ranges.map((r) => ({ ...r })); layout("Clear conditional formats", () => clearCondRules(sheet(), rs)); } },
        { sep: true },
        { label: "Align", submenu: [
          { label: "Left", key: `${MOD}+L`, checked: cs.halign === "left", action: () => applyStyle({ halign: "left" }, "Align left") },
          { label: "Centre", key: `${MOD}+Shift+E`, checked: cs.halign === "center", action: () => applyStyle({ halign: "center" }, "Align centre") },
          { label: "Right", key: `${MOD}+Shift+R`, checked: cs.halign === "right", action: () => applyStyle({ halign: "right" }, "Align right") },
          { label: "General", checked: cs.halign === "general", action: () => applyStyle({ halign: null }, "Align") },
          { sep: true },
          { label: "Top", checked: cs.valign === "top", action: () => applyStyle({ valign: "top" }, "Align top") },
          { label: "Middle", checked: cs.valign === "center", action: () => applyStyle({ valign: "center" }, "Align middle") },
          { label: "Bottom", checked: cs.valign === "bottom", action: () => applyStyle({ valign: null }, "Align bottom") },
        ] },
        { label: "Wrap text", checked: cs.wrap, action: () => applyStyle({ wrap: !cs.wrap }, "Wrap") },
        { label: "Increase indent", action: () => applyStyle({ indent: cs.indent + 1 }, "Indent") },
        { label: "Decrease indent", action: () => applyStyle({ indent: Math.max(0, cs.indent - 1) }, "Indent") },
        { sep: true },
        { label: "Merge cells", action: () => toggleMerge() },
        { label: "Borders", submenu: bordersMenu() },
        { sep: true },
        { label: "Column width…", action: () => columnWidthDialog() },
        { label: "Row height…", action: () => rowHeightDialog() },
        { label: "Fit columns to data", action: () => autoFit("col", pickedLines("col")) },
        { sep: true },
        { label: "Clear formatting", key: `${MOD}+\\`, action: () => clearFormat() },
      ];
    } },
    { title: "Data", alt: "d", items: () => [
      ...sortItems(),
      { sep: true },
      { label: sheet().autoFilter ? "Remove filter" : "Create a filter", key: `${MOD}+Shift+L`, action: () => toggleFilter() },
      { label: "Reapply filter", action: () => { reapplyFilter(); grid().invalidate(); updateStatus(); const n = sheet().hiddenRowsByFilter.size; flash(n ? `${n} row${n === 1 ? "" : "s"} hidden by filter` : "Showing all rows"); }, disabled: !sheet().autoFilter },
      { label: "Clear filter criteria", action: () => clearFilters(), disabled: !sheet().autoFilter },
      { sep: true },
      { label: "Pivot table…", action: () => createPivot() },
      { label: "Refresh pivot table", action: () => createPivot(sheet()), disabled: !pivotDefs.get(sheet()) },
      { sep: true },
      { label: "Drop-down list and allowed values…", action: () => validationDialog() },
      { label: "Remove duplicates…", action: () => removeDuplicatesDialog() },
      { label: "Trim whitespace", action: () => trimWhitespace() },
      { sep: true },
      { label: "Number locale", submenu: Object.values(LOCALES).map((l) => ({ label: localeLabel(l.id), checked: locale().id === l.id, action: () => setLocaleId(l.id) })) },
      { label: "Recalculate now", key: "F9", action: () => { const n = app.engine!.recalcAll(); grid().invalidate(); flash(`Recalculated (${n} changed)`); } },
    ] },
    { title: "Help", alt: "h", items: () => [
      { label: "Keyboard shortcuts", key: `${MOD}+/`, action: () => shortcutsDialog() },
      { label: "Check for updates…", action: () => { checkForUpdates(true); } },
      { label: "Check for updates automatically", checked: app.settings.autoUpdate !== false, action: () => { app.settings.autoUpdate = app.settings.autoUpdate === false; F.saveSettings(app.settings); } },
      { sep: true },
      { label: "About OfficeMini", action: () => aboutDialog() },
    ] },
  ];
  menuSpec = menus;   // macOS native menu bar mirrors these (native-menu.ts)
  let openIdx = -1;
  const titles: HTMLElement[] = [];
  const openMenu = (i: number) => {
    closeAllPopups();
    openIdx = i;
    titles.forEach((t, j) => t.classList.toggle("open", j === i));
    showMenu(titles[i], menus[i].items(), { onClose: () => { if (openIdx === i) { openIdx = -1; titles[i].classList.remove("open"); } } });
  };
  menus.forEach((m, i) => {
    const t = el("div", { class: "menu-title" }, m.title);
    t.addEventListener("mousedown", (e) => { e.preventDefault(); if (openIdx === i) closeAllPopups(); else openMenu(i); });
    t.addEventListener("mouseenter", () => { if (openIdx >= 0 && openIdx !== i) openMenu(i); });
    titles.push(t);
    bar.appendChild(t);
  });
  window.addEventListener("keydown", (e) => {
    if (e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey && !app.editor?.active && !dialogOpen()) {
      const i = menus.findIndex((m) => m.alt === e.key.toLowerCase());
      if (i >= 0) { e.preventDefault(); openMenu(i); }
    }
    if (openIdx >= 0 && (e.key === "ArrowLeft" || e.key === "ArrowRight")) { e.preventDefault(); openMenu((openIdx + (e.key === "ArrowRight" ? 1 : menus.length - 1)) % menus.length); }
  });
}

function localeLabel(id: string): string { return { tr: "Turkish (1.234,56 ₺ · 09.09.2026)", us: "US (1,234.56 $ · 9/9/2026)", eu: "European (1.234,56 € · 09.09.2026)", uk: "UK (1,234.56 £ · 09/09/2026)" }[id] || id; }

function bordersMenu(): MenuItem[] {
  return [
    { label: "All borders", action: () => applyBorders("all") },
    { label: "Outer borders", action: () => applyBorders("outer") },
    { label: "Thick outer border", action: () => applyBorders("thickOuter") },
    { label: "Inner borders", action: () => applyBorders("inner") },
    { sep: true },
    { label: "Top border", action: () => applyBorders("top") },
    { label: "Bottom border", action: () => applyBorders("bottom") },
    { label: "Left border", action: () => applyBorders("left") },
    { label: "Right border", action: () => applyBorders("right") },
    { sep: true },
    { label: "Clear borders", action: () => applyBorders("none") },
  ];
}

function insertFunction(name: string) {
  const rg = selRange();
  // Σ on a column/row of numbers: put the formula below/right of the selection
  if (["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].includes(name) && (rg.r1 !== rg.r2 || rg.c1 !== rg.c2)) {
    const changes: CellChange[] = [];
    const filled = (r: number, c: number) => { const cell = sheet().cells.get(key(r, c)); return !!cell && (cell.v !== null || cell.f !== undefined); };
    // the first row (or column) after the selection with room: what stands there already is not overwritten
    let r = rg.r2 + 1, at = rg.c2 + 1;
    for (let c = rg.c1; c <= rg.c2; c++) while (r < MAXR - 1 && filled(r, c)) { r++; c = rg.c1; }
    while (at < MAXC - 1 && filled(rg.r1, at)) at++;
    if (rg.r2 > rg.r1) { for (let c = rg.c1; c <= rg.c2; c++) changes.push({ r, c, cell: inputCell(wb(), sheet(), r, c, `=${name}(${cellRef(rg.r1, c)}:${cellRef(rg.r2, c)})`) }); }
    else { changes.push({ r: rg.r1, c: at, cell: inputCell(wb(), sheet(), rg.r1, at, `=${name}(${cellRef(rg.r1, rg.c1)}:${cellRef(rg.r1, rg.c2)})`) }); }
    applyChanges(changes, name);
    return;
  }
  if (["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].includes(name)) {
    // guess the block of numbers above (or left of) the cell
    const { r, c } = grid().selection.active;
    const has = (rr: number, cc: number) => { const cell = sheet().cells.get(key(rr, cc)); return !!cell && typeof cell.v === "number"; };
    let r0 = r - 1; while (r0 >= 0 && has(r0, c)) r0--;
    if (r0 < r - 1) { beginEdit(`=${name}(${cellRef(r0 + 1, c)}:${cellRef(r - 1, c)})`, true); return; }
    let c0 = c - 1; while (c0 >= 0 && has(r, c0)) c0--;
    if (c0 < c - 1) { beginEdit(`=${name}(${cellRef(r, c0 + 1)}:${cellRef(r, c - 1)})`, true); return; }
  }
  beginEdit(`=${name}(`, true);
}

function selectAllSmart() {
  const s = sheet();
  const { r, c } = grid().selection.active;
  const block = dataBlock(s, r, c);
  const cur = rawSel();
  if (cur.r1 === block.r1 && cur.c1 === block.c1 && cur.r2 === block.r2 && cur.c2 === block.c2 || (block.r1 === block.r2 && block.c1 === block.c2)) grid().selectAll();
  else grid().setRanges([block], { r, c });
}

// ---------------------------------------------------------------------------
// Toolbar

const FONTS = ["Aptos", "Arial", "Calibri", "Cambria", "Consolas", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Verdana"];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

function buildToolbar() {
  const tb = $("toolbar");
  tb.innerHTML = "";
  const buttons = new Map<string, HTMLButtonElement>();
  const btn = (id: string, label: string, content: Node | string, onClick: (b: HTMLButtonElement) => void, keyHint?: string) => {
    const b = el("button", { class: "tb-btn" + (typeof content === "string" ? " textsm" : ""), type: "button", tabindex: -1 }, content);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => onClick(b));
    tooltip(b, label, keyHint);
    buttons.set(id, b);
    tb.appendChild(b);
    return b;
  };
  const sep = () => tb.appendChild(el("div", { class: "tb-sep" }));
  btn("new", "New spreadsheet", icon("new"), () => newSpreadsheet(), `${MOD}+N`);
  btn("open", "Open", icon("open"), () => openFile(), `${MOD}+O`);
  btn("save", "Save", icon("save"), () => save(), `${MOD}+S`);
  btn("print", "Print", icon("print"), () => print(), `${MOD}+P`);
  sep();
  btn("undo", "Undo", icon("undo"), () => undo(), `${MOD}+Z`);
  btn("redo", "Redo", icon("redo"), () => redo(), `${MOD}+Y`);
  sep();
  btn("fmt", "Number formats", "123 ▾", (b) => formatPopup(b));
  btn("cur", "Currency (uses the number locale)", "₺", () => applyStyle({ numFmt: currencyCode() }, "Currency"), `${MOD}+Shift+4`);
  btn("pct", "Percent", "%", () => applyStyle({ numFmt: "0.00%" }, "Percent"), `${MOD}+Shift+5`);
  btn("decm", "Decrease decimal places", ".0", () => changeDecimals(-1));
  btn("decp", "Increase decimal places", ".00", () => changeDecimals(1));
  sep();
  // font family
  const fontInput = el("input", { type: "text", spellcheck: "false", autocomplete: "off" });
  const fontBtn = el("button", { type: "button", tabindex: -1 }, "▾");
  const fontCombo = el("div", { class: "tb-combo", id: "font-family" }, fontInput, fontBtn);
  tooltip(fontCombo, "Font");
  tb.appendChild(fontCombo);
  const applyFont = () => { const v = fontInput.value.trim(); if (v) applyStyle({ font: { name: v } }, "Font"); focusGrid(); };
  fontInput.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter") { e.preventDefault(); applyFont(); } else if (e.key === "Escape") focusGrid(); });
  fontInput.addEventListener("focus", () => fontInput.select());
  const fontList = () => { const used = new Set<string>(FONTS); for (const f of wb().styles.fonts) if (f.name) used.add(f.name); return Array.from(used).sort((a, b) => a.localeCompare(b)); };
  fontBtn.addEventListener("mousedown", (e) => e.preventDefault());
  fontBtn.addEventListener("click", () => showPopup(fontCombo, (popup, close) => { for (const f of fontList()) popup.appendChild(el("div", { class: "item", style: { fontFamily: `"${f}"` }, onclick: () => { close(); applyStyle({ font: { name: f } }, "Font"); } }, f)); }));
  // font size
  const sizeInput = el("input", { type: "text", spellcheck: "false", autocomplete: "off" });
  const sizeBtn = el("button", { type: "button", tabindex: -1 }, "▾");
  const sizeCombo = el("div", { class: "tb-combo", id: "font-size" }, sizeInput, sizeBtn);
  tooltip(sizeCombo, "Font size");
  tb.appendChild(sizeCombo);
  const applySize = () => { const v = parseFloat(sizeInput.value.replace(",", ".")); if (v > 0 && v < 400) applyStyle({ font: { size: v } }, "Font size"); focusGrid(); };
  sizeInput.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter") { e.preventDefault(); applySize(); } else if (e.key === "Escape") focusGrid(); });
  sizeInput.addEventListener("focus", () => sizeInput.select());
  sizeBtn.addEventListener("mousedown", (e) => e.preventDefault());
  sizeBtn.addEventListener("click", () => showPopup(sizeCombo, (popup, close) => { for (const s of SIZES) popup.appendChild(el("div", { class: "item", onclick: () => { close(); applyStyle({ font: { size: s } }, "Font size"); } }, String(s))); }));
  sep();
  btn("bold", "Bold", icon("bold"), () => toggleFont("bold"), `${MOD}+B`);
  btn("italic", "Italic", icon("italic"), () => toggleFont("italic"), `${MOD}+I`);
  btn("underline", "Underline", icon("underline"), () => toggleFont("underline"), `${MOD}+U`);
  btn("strike", "Strikethrough", icon("strike"), () => toggleFont("strike"), `${MOD}+5`);
  sep();
  const colorBtn = btn("color", "Text colour", icon("color"), (b) => colorPopup(b, (hex) => applyStyle({ font: { color: hex } }, "Text colour"), "Automatic"));
  colorBtn.classList.add("tb-color");
  const colorSw = el("span", { class: "swatch", style: { background: "#000" } }); colorBtn.appendChild(colorSw);
  const fillBtn = btn("fill", "Fill colour", icon("highlight"), (b) => colorPopup(b, (hex) => applyStyle({ fill: hex }, "Fill colour"), "No fill"));
  fillBtn.classList.add("tb-color");
  const fillSw = el("span", { class: "swatch", style: { background: "#ff0" } }); fillBtn.appendChild(fillSw);
  btn("borders", "Borders", "⊞ ▾", (b) => showMenu(b, bordersMenu()));
  sep();
  btn("halign", "Horizontal align", icon("alignLeft"), (b) => showMenu(b, [
    { label: "Left", action: () => applyStyle({ halign: "left" }, "Align left"), key: `${MOD}+L` }, { label: "Centre", action: () => applyStyle({ halign: "center" }, "Align centre"), key: `${MOD}+Shift+E` }, { label: "Right", action: () => applyStyle({ halign: "right" }, "Align right"), key: `${MOD}+Shift+R` }, { label: "General (numbers right, text left)", action: () => applyStyle({ halign: null }, "Align") },
  ]));
  btn("valign", "Vertical align", "⇅ ▾", (b) => showMenu(b, [{ label: "Top", action: () => applyStyle({ valign: "top" }, "Align top") }, { label: "Middle", action: () => applyStyle({ valign: "center" }, "Align middle") }, { label: "Bottom", action: () => applyStyle({ valign: null }, "Align bottom") }]));
  btn("wrap", "Wrap text", "↵", () => applyStyle({ wrap: !activeStyle().wrap }, "Wrap"));
  btn("merge", "Merge / unmerge cells", "⊟", () => toggleMerge());
  sep();
  btn("freeze", "Freeze rows and columns", "❄ ▾", (b) => showMenu(b, freezeMenu()));
  btn("sort", "Sort", "⇅ A-Z ▾", (b) => showMenu(b, sortItems()));
  btn("filter", "Create / remove filter", "▽", () => toggleFilter(), `${MOD}+Shift+L`);
  sep();
  btn("sum", "Functions", "Σ ▾", (b) => showMenu(b, [
    ...["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].map((f) => ({ label: f, action: () => insertFunction(f) })),
    { sep: true },
    ...["IF", "XLOOKUP", "VLOOKUP", "INDEX", "MATCH", "CONCAT", "LEFT", "RIGHT", "MID", "TEXT", "SUMIF", "COUNTIF", "IFERROR", "TODAY", "EOMONTH"].map((f) => ({ label: f, action: () => insertFunction(f) })),
  ]));
  btn("link", "Insert link", icon("link"), () => insertLink(), `${MOD}+K`);
  btn("find", "Find and replace", icon("find"), () => app.findbar!.show(true), `${MOD}+H`);
  return {
    update() {
      if (!app.grid) return;
      const cs = activeStyle();
      buttons.get("bold")!.classList.toggle("active", cs.bold);
      buttons.get("italic")!.classList.toggle("active", cs.italic);
      buttons.get("underline")!.classList.toggle("active", cs.underline);
      buttons.get("strike")!.classList.toggle("active", cs.strike);
      buttons.get("wrap")!.classList.toggle("active", cs.wrap);
      buttons.get("filter")!.classList.toggle("active", !!sheet().autoFilter);
      buttons.get("freeze")!.classList.toggle("active", !!sheet().freeze && !sheet().autoFreeze);
      const rg = rawSel();
      buttons.get("merge")!.classList.toggle("active", sheet().merges.some((m) => m.r1 === rg.r1 && m.c1 === rg.c1 && m.r2 === rg.r2 && m.c2 === rg.c2));
      buttons.get("undo")!.disabled = !app.history.canUndo();
      buttons.get("redo")!.disabled = !app.history.canRedo();
      buttons.get("cur")!.firstChild!.textContent = locale().currency;
      if (document.activeElement !== fontInput) fontInput.value = cs.fontName;
      if (document.activeElement !== sizeInput) sizeInput.value = String(cs.fontSize);
      colorSw.style.background = cs.color || "var(--paper-text)";
      fillSw.style.background = cs.fill || "transparent";
      const ha = buttons.get("halign")!;
      ha.replaceChild(icon(cs.halign === "center" ? "alignCenter" : cs.halign === "right" ? "alignRight" : "alignLeft"), ha.firstChild!);
    },
  };
}
function updateToolbarState() { app.toolbar?.update(); refreshNativeMenu(); }

// ---------------------------------------------------------------------------
// Status bar

function buildStatusbar() {
  const bar = $("statusbar");
  bar.innerHTML = "";
  const stats = el("span", { class: "sb-stats" }, "");
  const msg = el("span", { style: { color: "var(--ui-accent)" } }, "");
  const prev = el("span", { style: { color: "var(--ui-muted)" } }, "");
  const locBox = el("span", { class: "sb-loc" });
  const locBtns = new Map<string, HTMLElement>();
  for (const id of ["tr", "us", "eu", "uk"]) {
    const b = el("span", { class: "sb-btn" }, id.toUpperCase());
    tooltip(b, localeLabel(id));
    b.addEventListener("click", () => setLocaleId(id));
    locBtns.set(id, b);
    locBox.appendChild(b);
  }
  const themeBtn = el("span", { class: "sb-btn" }, "☾");
  tooltip(themeBtn, "Dark mode on/off", `${MOD}+Shift+D`);
  themeBtn.addEventListener("click", () => toggleTheme());
  const zoomOut = el("span", { class: "sb-btn" }, "−");
  const zoomIn = el("span", { class: "sb-btn" }, "+");
  const range = el("input", { type: "range", min: "50", max: "300", step: "5", value: "100" });
  const zoomLabel = el("span", { class: "sb-btn", style: { minWidth: "44px", textAlign: "center" }, title: `Reset zoom (${MOD}+0)` }, "100%");
  range.addEventListener("input", () => setZoom(parseInt(range.value, 10) / 100));
  zoomOut.addEventListener("click", () => setZoom(app.zoom - 0.1));
  zoomIn.addEventListener("click", () => setZoom(app.zoom + 0.1));
  zoomLabel.addEventListener("click", () => setZoom(1));
  tooltip(zoomOut, "Zoom out", `${MOD}+-`);
  tooltip(zoomIn, "Zoom in", `${MOD}++`);
  const info = el("span", { style: { color: "var(--ui-muted)" } }, "");
  bar.append(stats, msg, prev, el("span", { class: "grow" }), info, locBox, themeBtn, el("span", { class: "zoom" }, zoomOut, range, zoomIn, zoomLabel));
  let flashTimer = 0;
  const fmtNum = (n: number) => formatValue(n, Number.isInteger(n) ? "#,##0" : "#,##0.00", false).text;
  return {
    update() {
      if (!app.grid) return;
      // selection statistics
      let sum = 0, n = 0, cnt = 0, min = Infinity, max = -Infinity;
      const s = sheet();
      const ranges = selRanges();
      const seen = ranges.length > 1 ? new Set<number>() : null; // overlapping ranges must not count twice
      // what is summed is what can be seen
      const anyRows = hidesRows(s), colHid = colHiddenTest(s);
      let cells = 0;
      const add = (v: Value) => { if (v !== null && v !== "") cnt++; if (typeof v === "number") { sum += v; n++; if (v < min) min = v; if (v > max) max = v; } };
      for (const rg of ranges) {
        const size = (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1);
        cells += size;
        if (size > s.cells.size) {
          // sparse iteration: walk the cell map instead of the (larger) rectangle
          for (const [k, cell] of s.cells) { const r = (k / MAXC) | 0, c = k - r * MAXC; if (r < rg.r1 || r > rg.r2 || c < rg.c1 || c > rg.c2 || (anyRows && rowHidden(s, r)) || colHid(c)) continue; if (seen) { if (seen.has(k)) continue; seen.add(k); } add(cell.v); }
          continue;
        }
        for (let r = rg.r1; r <= rg.r2; r++) { if (anyRows && rowHidden(s, r)) continue; for (let c = rg.c1; c <= rg.c2; c++) { if (colHid(c)) continue; const k = key(r, c); const cell = s.cells.get(k); if (!cell) continue; if (seen) { if (seen.has(k)) continue; seen.add(k); } add(cell.v); } }
      }
      if (n >= 2) stats.textContent = `Sum: ${fmtNum(sum)}   Avg: ${fmtNum(sum / n)}   Min: ${fmtNum(min)}   Max: ${fmtNum(max)}   Count: ${cnt}`;
      else if (cells > 1) stats.textContent = cnt ? `Count: ${cnt}` : "";
      else stats.textContent = "";
      const nHidden = s.hiddenRowsByFilter.size;
      info.textContent = `${s.maxRow + 1} rows × ${s.maxCol + 1} cols${nHidden ? ` · ${nHidden} filtered` : ""}${app.dirty ? " · modified" : ""}`;
      for (const [id, b] of locBtns) b.classList.toggle("active", locale().id === id);
      themeBtn.textContent = app.theme === "dark" ? "☀" : "☾";
      const z = Math.round(app.zoom * 100);
      range.value = String(z); zoomLabel.textContent = z + "%";
    },
    flash(m: string) { msg.textContent = m; clearTimeout(flashTimer); flashTimer = window.setTimeout(() => { msg.textContent = ""; }, 3000); },
    preview(t: string) { prev.textContent = t ? "= " + t : ""; },
  };
}
function updateStatus() { app.status?.update(); }

// ---------------------------------------------------------------------------
// Print

async function print() {
  if (app.editor?.active) app.editor.finish(null, true);
  const rg = rawSel();
  const hasSel = rg.r1 !== rg.r2 || rg.c1 !== rg.c2;
  const o = await printDialog(hasSel);
  if (!o) return;
  closeDialog();
  await printSheet(sheet(), styles(), o.range === "selection" ? selRange() : null, o, wb().date1904, grid().looks);
  grid().invalidate();
}

// ---------------------------------------------------------------------------
// Help

const SHORTCUTS: { group: string; rows: [string, string][] }[] = [
  { group: "File", rows: [[`${MOD}+N`, "New spreadsheet"], [`${MOD}+O`, "Open"], [`${MOD}+S`, "Save"], [`${MOD}+Shift+S`, "Save as"], [`${MOD}+P`, "Print"], [`${MOD}+W`, "Close window"]] },
  { group: "Editing", rows: [["Enter / F2", "Edit the cell (Enter commits and moves down, Shift+Enter up)"], ["Type", "Start editing with the typed text; arrows commit and move"], ["Tab / Shift+Tab", "Commit and move right / left (Enter afterwards returns to the starting column)"], ["Esc", "Cancel the edit"], ["Alt+Enter", "New line inside a cell"], ["F4", "Cycle $ anchors of the reference at the caret"], ["Arrows while typing a formula", "Insert / extend a reference (Shift to extend)"], ["Delete / Backspace", "Clear contents"], [`${MOD}+Z / ${MOD}+Y`, "Undo / redo"], [`${MOD}+D / ${MOD}+R`, "Fill down / fill right"], [`${MOD}+;  /  ${MOD}+Shift+;`, "Insert today's date / current time"], [`${MOD}+K`, "Insert link"], ["F9", "Recalculate"]] },
  { group: "Clipboard", rows: [[`${MOD}+C / ${MOD}+X / ${MOD}+V`, "Copy / cut / paste (formulas shift like Google Sheets; cut keeps references)"], [`${MOD}+Shift+V`, "Paste values only"], ["Drag the selection border", "Move cells (hold Ctrl to copy)"], ["Drag the fill handle", "Fill series / copy formulas"]] },
  { group: "Selection", rows: [["Shift+Arrows", "Extend selection"], [`${MOD}+Arrows`, "Jump to the edge of the data"], [`${MOD}+Shift+Arrows`, "Extend to the edge of the data"], [`${MOD}+A`, "Select the data block, then the whole sheet"], [`${MOD}+Space / Shift+Space`, "Select column / row"], [`${MOD}+Home / ${MOD}+End`, "First / last cell"], ["Home / End", "First / last column of the row"], ["Page Up / Page Down", "Scroll a screen"], [`${MOD}+Page Up / Page Down`, "Previous / next sheet"], [`${MOD}+click`, "Add to selection"], ["Shift+click", "Extend selection"], ["Click a header", "Select column / row"], ["Double-click a column edge", "Fit column to its contents"]] },
  { group: "Formatting", rows: [[`${MOD}+B / I / U`, "Bold / italic / underline"], [`${MOD}+5`, "Strikethrough"], [`${MOD}+Shift+1`, "Number 1,234.56"], [`${MOD}+Shift+2`, "Time"], [`${MOD}+Shift+3`, "Date"], [`${MOD}+Shift+4`, "Currency"], [`${MOD}+Shift+5`, "Percent"], [`${MOD}+Shift+6`, "Scientific"], [`${MOD}+\\`, "Clear formatting"], [`${MOD}+L / ${MOD}+E / ${MOD}+Shift+R`, "Align left / centre / right"]] },
  { group: "Rows, columns, sheets", rows: [[`${MOD}+Alt+=`, "Insert rows (or columns when columns are selected)"], [`${MOD}+Alt+-`, "Delete selected rows / columns"], [`${MOD}+Shift+L`, "Create / remove filter"], ["Shift+F11", "New sheet"], ["Right-click a header or tab", "Row / column / sheet menu"], ["Double-click a tab", "Rename sheet"], ["Drag a tab", "Reorder sheets"]] },
  { group: "View", rows: [[`${MOD}+F / ${MOD}+H`, "Find / find and replace"], ["F3 / Shift+F3", "Next / previous match"], [`${MOD}++ / ${MOD}+- / ${MOD}+0`, "Zoom"], [`${MOD}+wheel`, "Zoom"], ["Shift+wheel", "Horizontal scroll"], [`${MOD}+Shift+D`, "Dark mode"], ["F11", "Full screen"], ["Alt+F, E, V, I, O, D, H", "Open menus"], [`${MOD}+/`, "This list"]] },
];

function shortcutsDialog() {
  const table = el("table", { class: "keys" });
  for (const g of SHORTCUTS) {
    table.appendChild(el("tr", null, el("th", { colspan: "2" }, g.group)));
    for (const [k, l] of g.rows) table.appendChild(el("tr", null, el("td", null, k), el("td", null, l)));
  }
  showDialog("Keyboard shortcuts and mouse", el("div", { style: { maxHeight: "70vh", overflow: "auto" } }, table), [{ label: "Close", primary: true }], { width: "600px" });
}

function aboutDialog() {
  showDialog("About OfficeMini", el("div", null,
    el("p", null, el("b", null, `OfficeMini Sheets ${__APP_VERSION__}`), " — a small, fast editor for Excel (.xlsx) and CSV files."),
    el("p", null, "Files are saved with a round-trip strategy: sheets you did not touch, charts, drawings and other parts are preserved exactly as they were."),
    el("p", { style: { color: "var(--ui-muted)" } }, `Press ${MOD}+/ for keyboard shortcuts.`),
    el("p", { style: { color: "var(--ui-muted)", fontSize: "12px" } }, `Build ${__BUILD_INFO__}`),
  ), [{ label: "Close", primary: true }]);
}

// ---------------------------------------------------------------------------
// Keyboard

function installGlobalKeys() {
  window.addEventListener("keydown", (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key;
    const kl = k.toLowerCase();
    if ((mod && ["p", "s", "o", "f", "h", "g", "r", "u", "j", "d", "n", "w", "q", "+", "=", "-", "0", "k", "l"].includes(kl)) || k === "F5" || k === "F3" || k === "F7" || (mod && e.shiftKey && kl === "i") || (e.altKey && k === "ArrowLeft")) e.preventDefault();
    if (dialogOpen()) return;
    const t = e.target as HTMLElement;
    const inText = t !== keyProxy && (t instanceof HTMLInputElement || t instanceof HTMLTextAreaElement);
    const editing = !!app.editor?.active;
    if (inText && !editing) {
      // find bar, name box, toolbar combos: only the app-wide file shortcuts
      if (mod && !e.shiftKey && !e.altKey && ["s", "o", "p", "n", "w", "q"].includes(kl)) { e.preventDefault(); ({ s: save, o: openFile, p: print, n: newSpreadsheet, w: closeWindowRequest, q: closeWindowRequest } as Record<string, () => void>)[kl](); }
      return;
    }
    if (editing) {
      // the cell editor's own handler stops propagation; anything arriving here targets another element
      return;
    }
    if (!app.grid) return;
    const g = grid();
    const shift = e.shiftKey, alt = e.altKey;
    const prevent = () => e.preventDefault();
    if (pictures.keydown(e)) return;
    // ---- navigation
    if (k.startsWith("Arrow") && !alt) {
      prevent();
      const dr = k === "ArrowUp" ? -1 : k === "ArrowDown" ? 1 : 0, dc = k === "ArrowLeft" ? -1 : k === "ArrowRight" ? 1 : 0;
      g.moveActive(dr, dc, shift, mod);
      app.tabStartCol = null;
      return;
    }
    if (alt && k === "ArrowDown" && !mod && hasList(sheet(), g.selection.active.r, g.selection.active.c)) { prevent(); openList(g.selection.active.r, g.selection.active.c); return; }
    if (alt && (k === "ArrowUp" || k === "ArrowDown") && !mod) { prevent(); nextSheet(k === "ArrowDown" ? 1 : -1); return; }
    if (k === "Tab") { prevent(); if (app.tabStartCol === null) app.tabStartCol = g.selection.active.c; g.moveActive(0, shift ? -1 : 1, false, false); return; }
    if (k === "Enter") {
      prevent();
      if (shift) { g.moveActive(-1, 0, false, false); return; }
      if (alt || mod) { beginEdit(null, false); return; }
      if (app.tabStartCol !== null && !g.selection.ranges[0] || false) { /* unreachable */ }
      beginEdit(null, false);
      return;
    }
    if (k === "F2" && shift) { prevent(); editNote(); return; }
    if (k === "F2") { prevent(); beginEdit(null, false); return; }
    if (k === "Escape") { prevent(); closeAllPopups(); if (app.findbar?.visible) app.findbar.hide(); g.clipRange = null; cancelCut(); g.setActive(g.selection.active.r, g.selection.active.c); return; }
    if (k === "Delete" || (k === "Backspace" && !mod)) { prevent(); clearSelection("contents"); return; }
    // Home / End go to the first / last cell that can be seen
    if (k === "Home") { prevent(); const p = mod ? g.nearestVisible(0, 0) : g.nearestVisible(g.selection.active.r, 0); g.setActive(p.r, p.c, shift); return; }
    if (k === "End") { prevent(); const s = sheet(); if (mod) { const p = g.nearestVisible(Math.max(0, s.maxRow), Math.max(0, s.maxCol), true); g.setActive(p.r, p.c, shift); } else { let c = Math.max(0, s.maxCol); while (c > 0 && (!s.cells.has(key(g.selection.active.r, c)) || colHidden(s, c))) c--; g.setActive(g.selection.active.r, g.nearestVisible(g.selection.active.r, c).c, shift); } return; }
    if (k === "PageDown" || k === "PageUp") { prevent(); if (mod) nextSheet(k === "PageDown" ? 1 : -1); else if (alt) { g.host.scrollLeft += (k === "PageDown" ? 1 : -1) * (g.host.clientWidth - 60); } else g.pageMove(k === "PageDown" ? 1 : -1, shift); return; }
    if (k === " " && (mod || shift)) { prevent(); const rg = rawSel(); if (mod && shift) g.selectAll(); else if (mod) g.selectCols(rg.c1, rg.c2); else g.selectRows(rg.r1, rg.r2); return; }
    if (k === "F9") { prevent(); const n = app.engine!.recalcAll(); g.invalidate(); flash(`Recalculated (${n} changed)`); return; }
    if (k === "F11" && shift) { prevent(); addSheet(); return; }
    if (k === "F11") { prevent(); F.toggleFullscreen(); return; }
    if (k === "F1") { prevent(); shortcutsDialog(); return; }
    if (k === "F3") { prevent(); if (app.findbar?.visible) app.findbar.step(shift ? -1 : 1); else app.findbar!.show(false); return; }
    if (k === "F4" && !mod) { prevent(); redo(); return; }
    // ---- with modifier
    if (mod && !alt) {
      if (shift) {
        switch (kl) {
          case "v": prevent(); pasteFromSystem("values"); return;
          case "c": case "x": return; // native copy/cut events on the proxy
          case "z": prevent(); redo(); return;
          case "s": prevent(); saveAs(); return;
          case "d": prevent(); toggleTheme(); return;
          case "l": prevent(); toggleFilter(); return;
          case "e": prevent(); applyStyle({ halign: "center" }, "Align centre"); return;
          case "r": prevent(); applyStyle({ halign: "right" }, "Align right"); return;
          case ";": case ":": prevent(); insertDateTime(true); return;
          case "arrowdown": case "arrowup": return;
        }
        // digit shortcuts arrive as symbols on US layouts and as digits with e.code elsewhere
        const digit = /^Digit(\d)$/.exec(e.code)?.[1] || ({ "!": "1", "@": "2", "#": "3", "$": "4", "%": "5", "^": "6" } as Record<string, string>)[k];
        if (digit) {
          prevent();
          const codes: Record<string, [string, string]> = { "1": ["#,##0.00", "Number"], "2": ["hh:mm", "Time"], "3": [dateCode(), "Date"], "4": [currencyCode(), "Currency"], "5": ["0.00%", "Percent"], "6": ["0.00E+00", "Scientific"] };
          const c = codes[digit];
          if (c) applyStyle({ numFmt: c[0] }, c[1]);
          return;
        }
        return;
      }
      switch (kl) {
        case "s": prevent(); save(); return;
        case "o": prevent(); openFile(); return;
        case "p": prevent(); print(); return;
        case "n": prevent(); newSpreadsheet(); return;
        case "w": case "q": prevent(); closeWindowRequest(); return;
        case "f": prevent(); app.findbar!.show(false); return;
        case "h": prevent(); app.findbar!.show(true); return;
        case "z": prevent(); undo(); return;
        case "y": prevent(); redo(); return;
        case "c": case "x": case "v":
          // Let the native copy/cut/paste events fire on the proxy textarea (synchronous, no permissions).
          if (t === keyProxy) return;
          prevent(); if (kl === "v") pasteFromSystem("all"); else copySelection(kl === "x"); return;
        case "a": prevent(); selectAllSmart(); return;
        case "b": prevent(); toggleFont("bold"); return;
        case "i": prevent(); toggleFont("italic"); return;
        case "u": prevent(); toggleFont("underline"); return;
        case "5": prevent(); toggleFont("strike"); return;
        case "d": prevent(); fillDirection("down"); return;
        case "r": prevent(); fillDirection("right"); return;
        case "k": prevent(); insertLink(); return;
        case ";": prevent(); insertDateTime(false); return;
        case "\\": prevent(); clearFormat(); return;
        case "=": case "+": prevent(); setZoom(app.zoom + 0.1); return;
        case "-": prevent(); setZoom(app.zoom - 0.1); return;
        case "0": prevent(); setZoom(1); return;
        case "/": prevent(); shortcutsDialog(); return;
        case "l": prevent(); applyStyle({ halign: "left" }, "Align left"); return;
        case "e": prevent(); applyStyle({ halign: "center" }, "Align centre"); return;
        case "pageup": case "pagedown": return;
      }
      return;
    }
    if (mod && alt) {
      if (k === "=" || k === "+") { prevent(); const rg = rawSel(); if (isWholeCols(rg)) insertCols(rg.c1, colCount(rg.c1, rg.c2)); else { const [r1, r2] = selectedRows(); insertRows(r1, rowCount(r1, r2)); } return; }
      if (k === "-") { prevent(); deletePicked(isWholeCols(rawSel()) ? "col" : "row"); return; }
      // AltGr on Windows / Linux arrives as Ctrl+Alt: characters such as @ ₺ # $ [ ] { } \ | start an edit
      if (e.ctrlKey && e.altKey && !e.metaKey && k.length === 1 && !/[\x00-\x1f]/.test(k)) { prevent(); if (app.welcome) hideWelcome(); beginEdit(k, true); return; }
      return;
    }
    if (alt) return;
    // ---- typing starts an edit
    if (k.length === 1 && !mod) { prevent(); if (app.welcome) hideWelcome(); beginEdit(k, true); return; }
  });
}

function nextSheet(dir: 1 | -1) {
  const w = wb();
  let i = grid().sheetIdx();
  for (let n = 0; n < w.sheets.length; n++) { i = (i + dir + w.sheets.length) % w.sheets.length; if (w.sheets[i].state === "visible") { switchSheet(i); return; } }
}

// ---------------------------------------------------------------------------
// Boot

async function boot() {
  app.settings = await F.loadSettings();
  app.theme = app.settings.theme || "light";
  document.documentElement.setAttribute("data-theme", app.theme);
  setDarkMode(app.theme === "dark");
  setLocaleId(app.settings.locale || detectLocale(), false);
  app.zoom = app.settings.sheetZoom || 1;
  buildWorkspace();
  app.editor = new CellEditor(editorHost, celled, finput);
  installWorkbook(blankWorkbook(), null, "new");
  app.toolbar = buildToolbar();
  app.status = buildStatusbar();
  app.findbar = buildFindbar();
  buildMenubar();
  installNativeMenu(() => menuSpec, closeWindowRequest);   // macOS: mirror menus to the system bar
  installGlobalKeys();
  updateToolbarState();
  updateStatus();
  gridHost.addEventListener("mousedown", () => { if (app.welcome) hideWelcome(); });

  const openPaths = (paths: string[]) => { for (const p of paths) {
    if (PICTURE_TYPES.includes(F.extname(p).toLowerCase())) { if (!app.welcome) void pictures.insertPath(p).catch((e) => flash(String(e))); continue; }
    if (untouched()) openPath(p); else F.openInNewWindow(p); } };
  await F.onBackendEvent("open-files", async () => openPaths(await F.takePendingOpens()));
  // Native macOS menu clicks arrive as "menu-action" and are handled in native-menu.ts.

  const params = new URLSearchParams(location.search);
  let file = params.get("file");
  const isNew = params.has("new") || (file && file.startsWith("new:"));
  const newCsv = params.get("new") === "csv" || file === "new:csv";
  if (isNew) file = null;
  else if (!file) { const args = await F.cliArgs(); if (args.length) { file = args[0]; for (const extra of args.slice(1)) F.openInNewWindow(extra); } }
  if (file) await openPath(file);
  else if (!isNew) { const recovered = await findRecoveries(); await buildWelcome(recovered); showWelcome(); }
  if (newCsv) newWorkbook("csv");
  if (!file) { app.dirty = false; updateTitle(); }
  focusGrid();
  requestAnimationFrame(() => revealWindow());
  setTimeout(revealWindow, 400);
  setInterval(() => { autosaveTick(); }, 60000);
  claimRecovery(() => app.recoveryId);
  onBeforeUpdate(async () => { if (app.editor?.active) app.editor.finish(null, true); if (app.dirty) await writeRecoveryCopy(); });
  if (app.settings.autoUpdate !== false) setTimeout(() => { checkForUpdates(false); }, 8000);
  F.onCloseRequested(leaving);
  if (__WEB_BUILD__) F.warnOnClose(() => app.dirty);
  F.onFileDrop((paths) => openPaths(paths), (over) => $("workspace").classList.toggle("drop-target", over));
  (window as any).om = { app, pictures, openPath, save, writeTo, wb: () => app.wb, grid: () => app.grid, sheet, applyChanges, setZoom, setTheme, setLocaleId, loadXlsx, writeXlsx };
}

function revealWindow() { if (app.shown) return; app.shown = true; F.showWindow(); }

boot().catch((e) => { console.error(e); document.body.innerHTML = `<pre style="padding:20px;color:#b00">Failed to start: ${(e as Error).stack || e}</pre>`; F.showWindow(); });

export {};
void quoteSheet; void mergeAt; void rowHeightPx; void colHidden;
