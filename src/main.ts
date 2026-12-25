// OfficeMini application shell: menus, file handling, editor wiring.
import { EditorView } from "prosemirror-view";
import { EditorState, NodeSelection, TextSelection, Transaction } from "prosemirror-state";
import { Node as PMNode } from "prosemirror-model";
import { selectAll } from "prosemirror-commands";
import { undo, redo } from "prosemirror-history";
import { schema, SectProps, clearCssCaches } from "./schema";
import { loadDocx, LoadedDoc, resolveDeferredMedia } from "./docx/parse";
import { writeDocx } from "./docx/write";
import { blankDocxBytes } from "./docx/template";
import { Package } from "./docx/zip";
import { ctx, setContext } from "./docx/styles";
import { parseMarkdown, docToMarkdown, carrySource, MdSource } from "./md/markdown";
import { createEditor, EditorHandle, requestPlainPaste, plainPasteArmed, selectPos, redrawView, setSmartTyping, setImageBytes, isImageHtml, sliceText } from "./editor/editor";
import { numberingKey } from "./editor/lists";
import { setDarkMode } from "./docx/props";
import { AppActions, Shortcut, keyLabel } from "./editor/keymap";
import * as C from "./editor/commands";
import * as T from "./editor/tables";
import { replacePicture, setAlt } from "./editor/pictures";
import { getFind, setFindQuery, closeFind, findStep, replaceCurrent, replaceAll, FindOptions, DEFAULT_FIND_OPTIONS, textareaFind, textareaReplace, textareaInsert } from "./editor/find";
import { setZoomFactor, setHeaderFooters, setViewMode, paginationKey, pageAt, pageStartPos, relayout, resetHeaderFooterCache, setDefaultTabStop } from "./editor/pagination";
import { showContextMenu, tableMenu, pasteFromClipboard, ContextActions } from "./editor/contextmenu";
import { buildToolbar, ToolbarHandle, colorPopup } from "./ui/toolbar";
import { buildStatusbar, StatusHandle } from "./ui/statusbar";
import { el, showMenu, MenuItem, tooltip, closeAllPopups, icon } from "./ui/widgets";
import { installNativeMenu, refreshNativeMenu, MenuSpec } from "./native-menu";
import { showDialog, linkDialog, tableDialog, pictureDialog, cellSizeDialog, pageSetupDialog, paragraphDialog, goToPageDialog, shortcutsDialog, aboutDialog, closeDialog, mathDialog, readingColorsDialog, promptDialog } from "./ui/dialogs";
import { imageSize } from "./docx/images";
import { twipsToPx } from "./docx/units";
import { setPrintPageSize, printDocument } from "./print";
import { setMarkdown } from "./editor/mdtyping";
import { ensureKatex, docHasMath, onMathReady, setMathDialog, insertMathCmd } from "./editor/math";
import { applyReading, READING_THEMES, READING_FONTS, ReadingSettings } from "./ui/reading";
import { isDarkMode } from "./docx/props";
import { checkForUpdates, onBeforeUpdate } from "./updater";
import { recoveryIdFor, claimRecovery, recoveriesInUse, copyBeforeClose } from "./recovery";
import { onDialogClosed } from "./ui/dialog-core";
import * as F from "./files";

type Kind = "docx" | "md" | "new";

const app = {
  handle: null as EditorHandle | null,
  loaded: null as LoadedDoc | null,
  path: null as string | null,
  kind: "new" as Kind,
  dirty: false,
  zoom: 1,
  mode: "page" as "page" | "continuous",
  showMarks: false,
  theme: "light" as "light" | "dark",
  source: false,
  welcome: false,
  recoveryId: null as string | null,
  format: F.PLAIN_TEXT,      // encoding and line ends of the text file that is open
  md: [] as MdSource[],      // what the Markdown was read from, newest first (undo goes back to older text)
  pages: 1,
  settings: {} as F.Settings,
  shortcuts: [] as Shortcut[],
  toolbar: null as ToolbarHandle | null,
  status: null as StatusHandle | null,
  shown: false,
  loading: false,
  printing: false,
};

const $ = (id: string) => document.getElementById(id)!;
const view = () => app.handle!.view;
const run = (cmd: (s: EditorState, d?: any, v?: EditorView) => boolean, focus = true) => {
  const v = view();
  cmd(v.state, v.dispatch, v);
  if (focus) v.focus();
};

// ---------------------------------------------------------------------------
// Title / dirty state

function docName(): string {
  return app.path ? F.basename(app.path) : "Untitled";
}
/** The menu-bar definitions, captured so the macOS native menu bar can mirror them (native-menu.ts). */
let menuSpec: MenuSpec[] = [];

function updateTitle() {
  F.setWindowTitle(`${docName()}${app.dirty ? " •" : ""} – OfficeMini`);
}
function setDirty(d: boolean) {
  if (app.dirty === d) return;
  app.dirty = d;
  updateTitle();
}

// ---------------------------------------------------------------------------
// Loading documents

async function loadBlank(): Promise<LoadedDoc> {
  return loadDocx(blankDocxBytes());
}

function installDocument(loaded: LoadedDoc, doc: PMNode, path: string | null, kind: Kind) {
  app.loaded = loaded;
  app.path = path;
  app.kind = kind;
  // Markdown and Word documents can have different paper (reading theme): settle it before render.
  const dark = paperIsDark();
  if (dark !== isDarkMode()) { setDarkMode(dark); clearCssCaches(); }
  resetHeaderFooterCache();
  setHeaderFooters({ headers: loaded.headers, footers: loaded.footers });
  setDefaultTabStop(loaded.ctx.defaultTabStop);
  setPrintPageSize(doc.attrs.sect as SectProps);
  app.handle!.setDocument(doc);
  setDirty(false);
  updateTitle();
  view().focus();
  const st = paginationKey.getState(view().state);
  if (st && st.mode !== app.mode) setViewMode(view(), app.mode);
  if (loaded.warnings.length) console.warn("Document warnings:", loaded.warnings);
}

// ---------------------------------------------------------------------------
// Welcome screen (start without a document) and crash recovery

/** `behind`: the original was changed after this copy was made. */
interface RecoveryEntry { id: string; path: string | null; name: string; file: string; savedAt: number; kind: "docx" | "md" | "txt"; behind?: boolean; }

const TEXT_EXT = ["md", "markdown", "txt"];
function fileKind(path: string): "docx" | "md" { return TEXT_EXT.includes(F.extname(path)) ? "md" : "docx"; }
/** Plain text, not Markdown: it is shown and saved without markup. */
function isTxt(path = app.path): boolean { return !!path && F.extname(path) === "txt"; }
function iconFor(path: string): { cls: string; letter: string } {
  const ext = F.extname(path);
  if (ext === "docx") return { cls: "docx", letter: "W" };
  if (ext === "csv" || ext === "tsv") return { cls: "csv", letter: "C" };
  if (SHEET_EXT.includes(ext)) return { cls: "xlsx", letter: "S" };
  return { cls: "md", letter: "M" };
}

async function buildWelcome(recovered: RecoveryEntry[]) {
  const w = $("welcome");
  w.innerHTML = "";
  const card = el("div", { class: "welcome-card" });
  card.append(el("h1", null, "OfficeMini"), el("div", { class: "sub" }, "Open a document or start a new one. Word and Markdown files, fast."));
  const actions = el("div", { class: "welcome-actions" });
  const newBtn = el("button", { class: "primary" }, icon("new"), "New document");
  newBtn.addEventListener("click", () => { hideWelcome(); view().focus(); });
  const newSheetBtn = el("button", null, icon("table"), "New spreadsheet");
  newSheetBtn.addEventListener("click", () => { location.search = "?file=new%3Axlsx"; });
  const openBtn = el("button", null, icon("open"), "Open…");
  openBtn.addEventListener("click", () => openFile());
  actions.append(newBtn, newSheetBtn, openBtn);
  card.append(actions);
  if (recovered.length) {
    const box = el("div", { class: "welcome-recovery" });
    box.append(el("h2", null, "Recovered documents"));
    for (const r of recovered) {
      const item = el("div", { class: "recent-item", title: r.path || "Unsaved document" });
      const ic = el("span", { class: "ri-icon " + r.kind }, r.kind === "docx" ? "W" : "M");
      const name = el("span", { class: "ri-name" }, r.name);
      const when = el("span", { class: "ri-path", style: { direction: "ltr" } }, "autosaved " + new Date(r.savedAt).toLocaleString() + (r.behind ? " (the file is newer)" : ""));
      const x = el("span", { class: "ri-x", title: "Discard recovered copy" }, "✕");
      x.addEventListener("click", async (e) => { e.stopPropagation(); await discardRecovery(r.id); item.remove(); if (!box.querySelector(".recent-item")) box.remove(); });
      item.append(ic, name, when, x);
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
      const icf = iconFor(p);
      const ic = el("span", { class: "ri-icon " + icf.cls }, icf.letter);
      const name = el("span", { class: "ri-name" }, F.basename(p));
      const dir = el("span", { class: "ri-path" }, F.dirname(p));
      const x = el("span", { class: "ri-x", title: "Remove from list" }, "✕");
      x.addEventListener("click", (e) => { e.stopPropagation(); app.settings.recent = (app.settings.recent || []).filter((q) => q !== p); F.saveSettings(app.settings); item.remove(); });
      item.append(ic, name, dir, x);
      item.addEventListener("click", () => { if (exists) openPath(p); else app.status?.flash("File not found: " + p); });
      list.append(item);
    }
    card.append(list);
  }
  card.append(el("div", { class: "welcome-hint" }, "Ctrl+O open · Ctrl+N new · Ctrl+/ all shortcuts · drop a file on the window to open it"));
  w.append(card);
}
function showWelcome() { app.welcome = true; $("welcome").hidden = false; }
function hideWelcome() { if (!app.welcome) return; app.welcome = false; $("welcome").hidden = true; }

/** The document as a DOCX file. Writing adds pictures, links and lists to the package, so it gets a copy: what is deleted later must not stay in the file. */
function docxBytes(ext?: string): Uint8Array {
  const loaded = app.loaded!, { newAbstractNums, newNums } = ctx;
  loaded.pkg.materialize();
  try { return writeDocx({ ...loaded, pkg: new Package(new Map(loaded.pkg.parts)) }, view().state.doc, ext); }
  finally { ctx.newAbstractNums = newAbstractNums; ctx.newNums = newNums; }
}

let recoveryWrite: Promise<void> = Promise.resolve();
/** Write a recovery copy of the current document; rejects when it cannot be written. */
async function writeRecoveryCopy(): Promise<void> {
  const dir = await F.recoveryDir();
  if (!dir) throw new Error("no recovery directory");
  const id = app.recoveryId ||= recoveryIdFor(app.path);
  const kind: "docx" | "md" | "txt" = app.kind !== "md" ? "docx" : isTxt() ? "txt" : "md";
  const meta = JSON.stringify({ path: app.path, name: docName(), savedAt: Date.now(), kind });
  const bytes = kind === "docx" ? docxBytes() : new TextEncoder().encode(recoveryText());
  const file = (ext: string) => F.joinPath(dir, id + "." + ext);
  // One after the other, and not once the document has been saved in the meantime.
  const write = recoveryWrite.then(async () => {
    if (app.recoveryId !== id) return;
    await F.writeFile(file(kind), bytes);
    await F.writeFile(file("json"), new TextEncoder().encode(meta));
  });
  recoveryWrite = write.catch(() => {});
  return write;
}

/** Recovery copy of a dirty document, written every minute. */
async function autosaveTick() {
  if ((!F.isTauri && !F.isWeb) || !app.dirty || app.settings.autosave === false || !app.handle) return;
  try { await writeRecoveryCopy(); app.status?.flash("Recovery copy saved"); }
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
  for (const ext of ["json", "docx", "md", "txt"]) await F.deleteFile(F.joinPath(dir, id + "." + ext));
}

/** Recovery copies no open window is responsible for. */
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
      if (meta.kind === "xlsx" || meta.kind === "csv") continue; // Sheets recoveries are listed by the Sheets editor
      const id = f.name.slice(0, -5);
      const data = files.find((x) => x.name === id + "." + meta.kind);
      if (!data) { await F.deleteFile(f.path); continue; }
      // Saving removes the copy. If the original is newer all the same, something else wrote it: the copy may hold the only version of the work.
      const mt = meta.path ? await F.fileMtime(meta.path) : null;
      out.push({ id, path: meta.path || null, name: meta.name || data.name, file: data.path, savedAt: meta.savedAt || f.mtime * 1000, kind: meta.kind === "md" || meta.kind === "txt" ? meta.kind : "docx", behind: mt !== null && mt * 1000 >= meta.savedAt - 1500 });
    } catch { /* ignore broken sidecar */ }
  }
  if (!out.length) return out;
  const used = await recoveriesInUse();
  return out.filter((r) => !used.has(r.id)).sort((a, b) => b.savedAt - a.savedAt);
}

async function openRecovered(r: RecoveryEntry) {
  // If the copy cannot be read, what is open now must not take the original's name: the next save would replace it.
  if (!(await openPath(r.file, r))) return;
  setDirty(true);
  updateTitle();
  app.status?.flash("Recovered copy opened - save to keep it");
}

/** When a document opens and a newer recovery copy of it exists, offer it. */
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

const SHEET_EXT = ["xlsx", "xlsm", "xltx", "xltm", "csv", "tsv"];

/** Leave the source view without taking its text over: another document is coming. */
function dropSourceView() {
  if (!app.source) return;
  if (findVisible) hideFind();
  app.source = false;
  $("workspace").classList.remove("source");
  $("toolbar").classList.remove("disabled");
}

/** Open a file in this window; `rec`: it is the recovery copy of another one. Returns whether it worked. */
async function openPath(path: string, rec?: RecoveryEntry): Promise<boolean> {
  const ext0 = F.extname(path);
  if (SHEET_EXT.includes(ext0)) {
    // Spreadsheets belong to the Sheets editor: reuse this window when it holds nothing, else open a new one.
    if (!app.dirty && (!app.path || app.kind === "new")) location.search = "?file=" + encodeURIComponent(path);
    else F.openInNewWindow(path);
    return true;
  }
  const t0 = performance.now(), before = ctx;
  app.loading = true;
  try {
    const ext = F.extname(path), as = rec ? rec.path : path;
    const bytes = await F.readFile(path);
    if (ext === "docx" || ext === "docm" || ext === "dotx") {
      const loaded = loadDocx(bytes);
      dropSourceView();
      installDocument(loaded, loaded.doc, as, rec && !as ? "new" : "docx");
      loadDeferredImages(loaded);
    } else if (TEXT_EXT.includes(ext)) {
      let { text, format } = F.decodeText(bytes);
      // The copy is always UTF-8; the file it goes back to may not be.
      if (rec?.path) try { format = F.decodeText(await F.readFile(rec.path)).format; } catch { /* the original is gone */ }
      const blank = await loadBlank();
      const { doc, source } = ext === "txt" ? { doc: textToDoc(text), source: null } : parseMarkdown(text);
      // Formulas are typeset before the first paint, so the page layout does not jump.
      if (docHasMath(doc)) await ensureKatex();
      dropSourceView();
      installDocument(blank, doc, as, rec && !as ? "new" : "md");
      app.format = format;
      // Pictures that were in no file yet travel inside the copy; its text has to be written anew.
      app.md = source && !(rec && text.includes(CARRIED)) ? [source] : [];
      app.loading = false;
      if (source) await loadImages(F.dirname(as || path));
    } else {
      throw new Error("Unsupported file type: ." + ext);
    }
    hideWelcome();
    app.recoveryId = rec ? rec.id : null;
    if (rec) return true;
    addRecent(path);
    app.status?.flash(`Opened in ${Math.round(performance.now() - t0)} ms`);
    offerRecoveryFor(path);
    return true;
  } catch (e) {
    console.error(e);
    if (app.loaded?.ctx === before) setContext(before);   // the document still open goes on with its own styles
    await F.showMessage("Could not open the file.\n\n" + (e as Error).message, "OfficeMini", "error");
    return false;
  } finally {
    app.loading = false;
  }
}

let opening: Promise<void> = Promise.resolve();
/** Open files: the first in this window when it holds nothing, the others in windows of their own. */
function openFiles(paths: string[]): Promise<void> {
  return opening = opening.then(async () => {
    const reuse = !app.dirty && (!app.path || app.kind === "new") && !C.docHasContent(view().state.doc);
    // The first comes last: a spreadsheet replaces this page, and the rest would not be opened.
    for (const p of reuse ? paths.slice(1) : paths) await F.openInNewWindow(p);
    if (reuse && paths.length) await openPath(paths[0]);
  }).catch((e) => console.error(e));
}

/** Large images are inflated after first paint; swap their placeholders for the real bitmaps. */
function loadDeferredImages(loaded: LoadedDoc) {
  if (!Array.from(loaded.media.values()).some((m) => m.deferred)) return;
  resolveDeferredMedia(loaded, (rId, m) => {
    if (app.loaded !== loaded) return;
    const v = view();
    const tr = v.state.tr;
    v.state.doc.descendants((node, pos) => {
      if (node.type === schema.nodes.image && node.attrs.rId === rId && node.attrs.src !== m.url) tr.setNodeMarkup(pos, undefined, { ...node.attrs, src: m.url });
      // Pictures inside a drawing.
      const art = node.type === schema.nodes.opaque_inline ? node.attrs.art : null;
      if (art?.items.some((it: any) => it.rId === rId && it.src !== m.url)) tr.setNodeMarkup(pos, undefined, { ...node.attrs, art: { ...art, items: art.items.map((it: any) => (it.rId === rId ? { ...it, src: m.url } : it)) } });
      return true;
    });
    if (tr.docChanged) { app.loading = true; v.dispatch(tr.setMeta("addToHistory", false)); app.loading = false; }
  });
}

function mediaBytes(a: any): { bytes: Uint8Array; ext: string } | null {
  if (a.media?.bytes) return { bytes: a.media.bytes, ext: a.media.ext };
  if (a.rId && app.loaded) {
    const m = app.loaded.media.get(a.rId);
    if (m) {
      const bytes = m.bytes || app.loaded.pkg.get(m.part) || null;
      if (bytes) return { bytes, ext: m.ext };
    }
  }
  return null;
}

function textToDoc(text: string): PMNode {
  const paras = text.replace(/\r\n?/g, "\n").split("\n").map((line) => {
    const inline: PMNode[] = [];
    line.split("\t").forEach((seg, i) => { if (i > 0) inline.push(schema.nodes.tab.create()); if (seg) inline.push(schema.text(seg)); });
    return schema.nodes.paragraph.create({ props: {} }, inline);
  });
  return schema.nodes.doc.create(null, paras);
}

async function newDocument() {
  if (app.dirty || app.path) { await F.openInNewWindow(); return; }
  const blank = await loadBlank();
  installDocument(blank, blank.doc, null, "new");
  app.recoveryId = null;
  hideWelcome();
}

async function openFile() {
  const paths = await F.openDialog();
  if (!paths || !paths.length) return;
  await openFiles(paths);
}

// ---------------------------------------------------------------------------
// Saving

async function save(): Promise<boolean> {
  // A document the extension opened from a link has no file behind it: Ctrl+S has to ask where.
  // __WEB_BUILD__ is the compile-time flag itself, so the test folds away in the desktop build;
  // F.isWeb would not - it is an import from another chunk, and survives as a call.
  if (!app.path || app.kind === "new" || (__WEB_BUILD__ && F.isRemote(app.path))) return saveAs();
  return writeTo(app.path);
}

async function saveAs(): Promise<boolean> {
  const defaultName = app.path ? F.basename(app.path) : "Document.docx";
  const word = { name: "Word Document", extensions: ["docx"] }, md = { name: "Markdown", extensions: ["md", "markdown"] }, txt = { name: "Plain text", extensions: ["txt"] };
  const target = await F.saveDialog(app.path ? app.path : defaultName, isTxt() ? [txt, word, md] : app.kind === "md" ? [md, word, txt] : [word, md, txt]);
  if (!target) return false;
  const wasKind = app.kind;
  const ok = await writeTo(target);
  if (ok) {
    app.path = target; app.kind = fileKind(target); updateTitle(); addRecent(target);
    if (wasKind !== app.kind) repaintDocument();
    updateStatus();
  }
  return ok;
}

/** What the user sees now: the source text, or the document. Compared by identity to notice typing. */
const content = (): string | PMNode => (app.source ? sourceTextarea().value : view().state.doc);

async function writeTo(path: string): Promise<boolean> {
  const t0 = performance.now();
  try {
    const ext = F.extname(path);
    if (app.source && !TEXT_EXT.includes(ext)) leaveSourceView();
    const saved = content();
    let note = "";
    if (TEXT_EXT.includes(ext)) {
      const base = F.basename(path).replace(/\.[^.]+$/, "");
      const text = app.source ? sourceTextarea().value : ext === "txt" ? plainText() : markdownText(base);
      if (ext !== "txt" && !(await savePictures(F.dirname(path), base, app.source ? text : null))) note = "Saved without its pictures: a web page cannot write next to the file";
      await F.writeFile(path, F.encodeText(text, app.format));
      if (ext === "txt" && !isTxt()) note = "Saved as plain text, without formatting";
    } else {
      if (!app.loaded) app.loaded = await loadBlank();
      await F.writeFile(path, docxBytes(ext));
    }
    // What was typed while the file was being written is not in it.
    if (content() === saved) setDirty(false);
    await clearRecovery();
    app.status?.flash(note || `Saved in ${Math.round(performance.now() - t0)} ms`);
    return true;
  } catch (e) {
    console.error(e);
    await F.showMessage("Could not save the file.\n\n" + (e as Error).message, "OfficeMini", "error");
    return false;
  }
}

// ---- Markdown and plain text ----

const plainText = (): string => sliceText(view().state.doc.slice(0, view().state.doc.content.size));

/** The text the document was read from, or an older one it went back to with undo. */
function mdSource(): MdSource | null {
  const kids = new Set<PMNode>();
  view().state.doc.forEach((n) => { kids.add(n); });
  const score = (s: MdSource) => s.groups.reduce((n, g) => n + (g.nodes.length && kids.has(g.nodes[0]) ? 1 : 0), 0);
  return app.md.reduce<MdSource | null>((best, s) => (!best || score(s) > score(best) ? s : best), null);
}

/** A picture's file name comes from its content: never the name of another picture, and the same at every save. */
const imageNames = new WeakMap<Uint8Array, string>();
function imageName(bytes: Uint8Array): string {
  let name = imageNames.get(bytes);
  if (!name) {
    let h = 0x811c9dc5;
    for (const b of bytes) h = Math.imul(h ^ b, 0x01000193) >>> 0;
    imageNames.set(bytes, name = h.toString(16).padStart(8, "0") + (bytes.length % 0x10000).toString(16).padStart(4, "0"));
  }
  return name;
}
/** How the Markdown refers to a picture: the way the file does, or a new file beside it. */
function imageRef(a: any, base: string): string | null {
  if (a.media?.ref) return a.media.ref;
  const mb = mediaBytes(a);
  return mb && `${base.replace(/[%#?]/g, encodeURIComponent)}-${imageName(mb.bytes)}.${mb.ext}`;
}
const refPath = (ref: string): string => { try { return decodeURIComponent(ref); } catch { return ref; } };

function markdownText(base: string): string {
  return docToMarkdown(view().state.doc, (n) => { const ref = imageRef(n.attrs, base); return ref ? { name: ref } : null; }, mdSource()).markdown;
}

const stored = new WeakSet<Uint8Array>();   // pictures that are known to be in a file
/** Write the pictures a Markdown file in `dir` needs and does not have. False when the platform cannot. */
async function savePictures(dir: string, base: string, source: string | null): Promise<boolean> {
  const need = new Map<string, Uint8Array>();
  if (source !== null) { for (const [ref, m] of sourceImages) if (m.bytes && (source.includes(ref) || source.includes(refPath(ref)))) need.set(ref, m.bytes); }
  else view().state.doc.descendants((n) => {
    const mb = n.type === schema.nodes.image ? mediaBytes(n.attrs) : null, ref = mb && imageRef(n.attrs, base);
    if (ref) need.set(ref, mb!.bytes);
  });
  const moved = !app.path || F.dirname(app.path) !== dir;
  for (const [ref, bytes] of need) {
    if (/^([a-z][a-z0-9+.-]*:|[\\/])/i.test(ref) || refPath(ref).split(/[\\/]/).includes("..") || stored.has(bytes) && !moved) continue;
    if (__WEB_BUILD__) return false;
    const file = F.joinPath(dir, refPath(ref).replace(/\//g, dir.includes("\\") ? "\\" : "/"));
    // A picture from another folder keeps its place; if the folder for it is not there, the reference stays as it was.
    try { if (!(await F.fileExists(file))) await F.writeFile(file, bytes); stored.add(bytes); }
    catch (e) { if (!stored.has(bytes)) throw e; console.warn("picture not copied", file, e); }
  }
  return true;
}

const CARRIED = ";om=1;base64,";   // a picture inside a recovery copy because it is in no file yet
/** Text for a recovery copy: complete by itself, also with pictures that are not saved anywhere. */
function recoveryText(): string {
  if (isTxt()) return app.source ? sourceTextarea().value : plainText();
  const inline = (m: { bytes: Uint8Array; ext: string }) => {
    let bin = "";
    for (let i = 0; i < m.bytes.length; i += 0x8000) bin += String.fromCharCode(...m.bytes.subarray(i, i + 0x8000));
    return `data:image/${m.ext === "svg" ? "svg+xml" : m.ext}${CARRIED}${btoa(bin)}`;
  };
  const fresh = (m: { bytes: Uint8Array | null }, ref: string | undefined) => !!m.bytes && !stored.has(m.bytes) && !/^data:/i.test(ref || "");
  const missing = new Map<string, { bytes: Uint8Array; ext: string }>();   // in the text already, but not on disk
  if (app.source) { for (const [ref, m] of sourceImages) if (fresh(m, ref)) missing.set(ref, m as any); }
  let text = app.source ? sourceTextarea().value : docToMarkdown(view().state.doc, (n) => {
    const mb = mediaBytes(n.attrs), ref = n.attrs.media?.ref;
    return !mb ? null : ref ? { name: ref } : { name: inline(mb) };
  }, mdSource()).markdown;
  if (!app.source) view().state.doc.descendants((n) => { const m = n.attrs.media; if (m?.ref && fresh(m, m.ref)) missing.set(m.ref, m); });
  for (const [ref, m] of missing) text = text.split(ref).join(inline(m));
  return text;
}

/** Returns true when it is OK to discard the current document. */
async function confirmDiscard(): Promise<boolean> {
  if (!app.dirty) return true;
  return new Promise((resolve) => {
    let decided = false;
    showDialog("Save changes?", el("div", null, el("p", null, `Save changes to "${docName()}"?`), el("p", { style: { color: "var(--ui-muted)" } }, "Your changes will be lost if you don't save them.")), [
      { label: "Cancel", action: () => { decided = true; resolve(false); } },
      { label: "Don't Save", action: () => { decided = true; clearRecovery().finally(() => resolve(true)); } },
      { label: "Save", primary: true, action: () => { decided = true; save().then((ok) => resolve(ok && !app.dirty)); } },
    ], { onClose: () => { if (!decided) resolve(false); } });
  });
}

// ---------------------------------------------------------------------------
// Recent files

function addRecent(path: string) {
  if (__WEB_BUILD__ && F.isRemote(path)) return;   // a link, not a file: Recent cannot reopen it
  const list = (app.settings.recent || []).filter((p) => p !== path);
  list.unshift(path);
  app.settings.recent = list.slice(0, 12);
  F.saveSettings(app.settings);
}

// ---------------------------------------------------------------------------
// Zoom / view

let zoomSaveTimer: ReturnType<typeof setTimeout> | null = null;
/** Apply a zoom factor; `fine` keeps two decimals (pinch) instead of snapping to whole percents. */
function setZoom(z: number, fine = false) {
  z = Math.max(0.5, Math.min(3, fine ? Math.round(z * 1000) / 1000 : Math.round(z * 100) / 100));
  if (z === app.zoom) return;
  app.zoom = z;
  document.documentElement.style.setProperty("--zoom", String(z));
  setZoomFactor(z);
  app.settings.zoom = z;
  // A pinch or wheel burst produces dozens of events; write the settings file once it settles.
  if (zoomSaveTimer) clearTimeout(zoomSaveTimer);
  zoomSaveTimer = setTimeout(() => { zoomSaveTimer = null; F.saveSettings(app.settings); }, 400);
  updateStatus();
}

function setMode(mode: "page" | "continuous") {
  app.mode = mode;
  $("workspace").classList.toggle("continuous", mode === "continuous");
  setViewMode(view(), mode);
  app.settings.view = mode;
  F.saveSettings(app.settings);
  updateStatus();
}

function toggleMarks() {
  app.showMarks = !app.showMarks;
  $("editor").classList.toggle("show-marks", app.showMarks);
  app.settings.showMarks = app.showMarks;
  F.saveSettings(app.settings);
}

/** Switch the colour theme. Document colours are computed in toDOM, so the view is redrawn. */
/**
 * Paper look for the current document: the app theme, or for Markdown the reading theme and
 * font. Returns whether the paper is dark (document colours are then remapped for it).
 */
function paperIsDark(): boolean {
  const md = app.kind === "md";
  return applyReading(app.settings.reading, { colors: md && !app.printing, font: md }, app.theme === "dark");
}

function setReading(patch: Partial<ReadingSettings>) {
  app.settings.reading = { ...(app.settings.reading || {}), ...patch };
  F.saveSettings(app.settings);
  repaintDocument();
}

async function customReadingColors() {
  const cur = app.settings.reading?.custom || { paper: "#f4ecd8", text: "#5b4636" };
  const res = await readingColorsDialog(cur.paper, cur.text);
  if (res) setReading({ theme: "custom", custom: res });
}

async function customReadingFont() {
  const cur = app.settings.reading?.font;
  const preset = READING_FONTS.some((f) => f.id === cur);
  const name = await promptDialog("Reading font", "Font name (any installed font)", preset ? "" : cur || "", "e.g. Literata, Merriweather, Inter");
  if (name && name.trim()) setReading({ font: name.trim() });
}

function setTheme(theme: "light" | "dark", persist = true) {
  app.theme = theme;
  document.documentElement.setAttribute("data-theme", theme);
  repaintDocument();
  if (persist) { app.settings.theme = theme; F.saveSettings(app.settings); }
}

/** Re-render the document after a change of paper colours or reading font. */
function repaintDocument() {
  setDarkMode(paperIsDark());
  clearCssCaches(); // run styles are cached per mark and depend on the theme
  if (app.handle) {
    redrawView(view());
    // Headers/footers are rendered from a cache with baked-in colours: rebuild them.
    resetHeaderFooterCache();
    $("pages").removeAttribute("data-key");
    $("pages").removeAttribute("data-hf");
    view().dispatch(view().state.tr.setMeta(numberingKey, "refresh").setMeta("addToHistory", false));
    relayout(view());
  }
}
function toggleTheme() { setTheme(app.theme === "dark" ? "light" : "dark"); }

function updateStatus() {
  if (!app.status || !app.handle) return;
  const state = view().state;
  const { words } = C.countWords(state.doc);
  const sel = state.selection;
  let selWords = 0;
  if (!sel.empty) { const m = state.doc.textBetween(sel.from, sel.to, " ", " ").match(/[^\s ]+/g); selWords = m ? m.length : 0; }
  app.status.update({ page: pageAt(state, state.selection.from), pages: app.pages, words, selWords, zoom: app.zoom, mode: app.mode, dirty: app.dirty, isMd: app.kind === "md", source: app.source, dark: app.theme === "dark" });
}

// ---------------------------------------------------------------------------
// Find bar

let findVisible = false;
let findReplaceMode = false;
function buildFindbar() {
  const bar = $("findbar");
  bar.innerHTML = "";
  const opts: FindOptions = { ...DEFAULT_FIND_OPTIONS, ...(app.settings.findOptions || {}) };
  let inSelection = false;
  const input = el("input", { type: "text", placeholder: "Find", "aria-label": "Find" });
  const count = el("span", { class: "count" }, "");
  const prev = el("button", { class: "tb-btn", type: "button" }, "▲");
  const next = el("button", { class: "tb-btn", type: "button" }, "▼");
  tooltip(prev, "Previous match", "Shift+Enter / Shift+F3");
  tooltip(next, "Next match", "Enter / F3");
  const cb = (label: string, key: string, get: () => boolean, set: (v: boolean) => void) => {
    const c = el("input", { type: "checkbox" });
    c.checked = get();
    c.addEventListener("change", () => { set(c.checked); persist(); apply(); refresh(); });
    const l = el("label", null, c, label);
    tooltip(l, label, key);
    return { el: l, input: c };
  };
  const caseCb = cb("Match case", "Alt+C", () => opts.caseSensitive, (v) => (opts.caseSensitive = v));
  const wordCb = cb("Whole word", "Alt+W", () => opts.wholeWord, (v) => (opts.wholeWord = v));
  const regexCb = cb("Regex", "Alt+R", () => opts.regex, (v) => (opts.regex = v));
  const selCb = cb("In selection", "Alt+S", () => inSelection, (v) => { inSelection = v; });
  const close = el("button", { class: "tb-btn", type: "button" }, "✕");
  tooltip(close, "Close", "Esc");
  const replaceIn = el("input", { type: "text", placeholder: "Replace with", "aria-label": "Replace with" });
  const replBtn = el("button", { class: "tb-btn textbtn", type: "button" }, "Replace");
  const replAllBtn = el("button", { class: "tb-btn textbtn", type: "button" }, "Replace all");
  tooltip(replBtn, "Replace this match and go to the next", "Enter (in the replace box)");
  tooltip(replAllBtn, "Replace every match", "Ctrl+Enter / Alt+A");
  const caseKeepCb = cb("Preserve case", "Alt+P", () => opts.preserveCase, (v) => (opts.preserveCase = v));
  const replaceRow = el("span", { style: { display: "inline-flex", gap: "6px", alignItems: "center" } }, replaceIn, replBtn, replAllBtn, caseKeepCb.el);
  const hint = el("span", { class: "hint" }, "");
  bar.append(input, prev, next, count, caseCb.el, wordCb.el, regexCb.el, selCb.el, replaceRow, hint, el("span", { style: { flex: "1" } }), close);
  const persist = () => { app.settings.findOptions = { ...opts }; F.saveSettings(app.settings); };
  let timer = 0;
  const scope = () => {
    const ta = app.source ? sourceTextarea() : null, sel = view().state.selection;
    const [from, to] = ta ? [ta.selectionStart, ta.selectionEnd] : [sel.from, sel.to];
    return to > from ? { from, to } : null;
  };
  let lockedScope: { from: number; to: number } | null = null;
  let foundAt = "";   // the match last selected in the source view
  const apply = () => {
    clearTimeout(timer); timer = 0;
    // The document keeps its scope in step with edits: replacing makes the selection longer or shorter.
    const now = app.source ? null : getFind(view().state);
    if (!inSelection) lockedScope = null;
    else if (!lockedScope) lockedScope = scope();
    else if (now?.active && now.scope) lockedScope = now.scope;
    if (app.source) { refresh(); return; }
    setFindQuery(view(), { query: input.value, opts: { ...opts }, scope: lockedScope });
  };
  /** Search for what the box says now: Enter can come before the typing delay is over, or another document has opened. */
  const sync = () => { if (timer || !app.source && (!getFind(view().state).active || getFind(view().state).query !== input.value)) apply(); };
  const step = (dir: 1 | -1) => {
    sync();
    if (app.source) {
      const ta = sourceTextarea(), r = textareaFind(ta, input.value, opts, dir, lockedScope);
      foundAt = r.count ? ta.selectionStart + ":" + ta.selectionEnd : "";
      count.textContent = r.error ? "Invalid pattern" : r.count ? `${r.index + 1} of ${r.count}` : (input.value ? "No results" : "");
      hint.textContent = r.wrapped ? (dir > 0 ? "Wrapped to top" : "Wrapped to end") : "";
      input.focus();
      return;
    }
    const r = findStep(view(), dir);
    hint.textContent = r.wrapped ? (dir > 0 ? "Wrapped to top" : "Wrapped to end") : "";
    refresh();
  };
  input.addEventListener("input", () => { clearTimeout(timer); timer = window.setTimeout(() => { apply(); refresh(); }, 80); });
  const keys = (e: KeyboardEvent) => {
    if (e.altKey && !e.ctrlKey) {
      const k = e.key.toLowerCase();
      const map: Record<string, HTMLInputElement> = { c: caseCb.input, w: wordCb.input, r: regexCb.input, s: selCb.input, p: caseKeepCb.input };
      if (map[k]) { e.preventDefault(); map[k].checked = !map[k].checked; map[k].dispatchEvent(new Event("change")); return true; }
      if (k === "a") { e.preventDefault(); doReplaceAll(); return true; }
    }
    if (e.key === "Escape") { e.preventDefault(); hideFind(); return true; }
    return false;   // F3 works everywhere: see installGlobalKeys
  };
  input.addEventListener("keydown", (e) => {
    if (keys(e)) return;
    if (e.key === "Enter") { e.preventDefault(); if (e.ctrlKey) doReplaceAll(); else step(e.shiftKey ? -1 : 1); }
    else if (e.key === "Tab" && !e.shiftKey && findReplaceMode) { e.preventDefault(); replaceIn.focus(); replaceIn.select(); }
  });
  replaceIn.addEventListener("keydown", (e) => {
    if (keys(e)) return;
    if (e.key === "Enter") { e.preventDefault(); if (e.ctrlKey) doReplaceAll(); else doReplace(); }
    else if (e.key === "Tab" && e.shiftKey) { e.preventDefault(); input.focus(); input.select(); }
  });
  const replaceInSource = (all: boolean) => {
    const ta = sourceTextarea(), len = ta.value.length, box = document.activeElement as HTMLElement | null;
    const n = textareaReplace(ta, input.value, replaceIn.value, opts, all, lockedScope);
    if (lockedScope) lockedScope = { from: lockedScope.from, to: lockedScope.to + ta.value.length - len };
    box?.focus();
    return n;
  };
  const doReplace = () => {
    sync();
    if (app.source) { const box = document.activeElement as HTMLElement | null; replaceInSource(false); step(1); box?.focus(); return; }
    replaceCurrent(view(), replaceIn.value);
    refresh();
  };
  const doReplaceAll = () => {
    sync();
    const n = app.source ? replaceInSource(true) : replaceAll(view(), replaceIn.value);
    app.status?.flash(`Replaced ${n} occurrence${n === 1 ? "" : "s"}`);
    hint.textContent = `Replaced ${n}`;
    refresh();
  };
  prev.addEventListener("click", () => step(-1));
  next.addEventListener("click", () => step(1));
  replBtn.addEventListener("click", doReplace);
  replAllBtn.addEventListener("click", doReplaceAll);
  close.addEventListener("click", hideFind);
  const refresh = () => {
    if (app.source) { if (!input.value) count.textContent = ""; return; }
    const st = getFind(view().state);
    input.classList.toggle("invalid", !!st.error);
    if (!st.query) { count.textContent = ""; hint.textContent = ""; return; }
    count.textContent = st.error ? "Invalid pattern" : st.matches.length ? `${st.current + 1} of ${st.matches.length}` : "No results";
    if (st.error) hint.textContent = st.error;
  };
  /** Selected text as something to search for; in regex mode its brackets and dots are meant literally. */
  const asQuery = (t: string) => (opts.regex ? t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : t);
  return {
    show(replace: boolean) {
      // Ctrl+H on a match that was just found: go on with the same search, also when it is limited to a selection.
      const hit = findVisible && !app.source ? getFind(view().state).matches[getFind(view().state).current] : null, at = view().state.selection;
      const going = !!hit && hit.from === at.from && hit.to === at.to, wasVisible = findVisible;
      findVisible = true; findReplaceMode = replace;
      bar.hidden = false;
      replaceRow.style.display = replace ? "inline-flex" : "none";
      hint.textContent = "";
      if (going) { /* keep the query and the scope */ }
      else if (!app.source) {
        const sel = view().state.selection;
        const selected = !sel.empty && sel.to - sel.from < 200 ? view().state.doc.textBetween(sel.from, sel.to, "\n", (n) => (n.type === schema.nodes.tab ? "\t" : n.type === schema.nodes.hard_break ? "\n" : "")) : "";
        // A multi-line selection becomes the search scope; a short one becomes the query.
        if (!sel.empty && (sel.to - sel.from >= 200 || selected.includes("\n"))) { inSelection = true; selCb.input.checked = true; lockedScope = { from: sel.from, to: sel.to }; }
        else if (selected.trim()) { input.value = asQuery(selected); inSelection = false; selCb.input.checked = false; lockedScope = null; }
      } else {
        const ta = sourceTextarea();
        const s = wasVisible && foundAt === ta.selectionStart + ":" + ta.selectionEnd ? "" : ta.value.slice(ta.selectionStart, ta.selectionEnd);
        if (s.includes("\n") || s.length >= 200) { inSelection = true; selCb.input.checked = true; lockedScope = { from: ta.selectionStart, to: ta.selectionEnd }; }
        else if (s) { input.value = asQuery(s); inSelection = false; selCb.input.checked = false; lockedScope = null; }
      }
      apply();
      refresh();
      (replace && input.value ? replaceIn : input).focus();
      (replace && input.value ? replaceIn : input).select();
    },
    hide() {
      findVisible = false; bar.hidden = true; inSelection = false; lockedScope = null; selCb.input.checked = false;
      if (app.source) sourceTextarea().focus(); else { closeFind(view()); view().focus(); }
    },
    refresh,
    step,
  };
}
let findbar: ReturnType<typeof buildFindbar>;
function showFind(replace: boolean) { findbar.show(replace); }
function hideFind() { findbar.hide(); }

// ---------------------------------------------------------------------------
// Insert helpers

async function insertImageFile() {
  const paths = await F.openDialog([{ name: "Images", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"] }]);
  if (!paths || !paths[0]) return;
  const bytes = await F.readFile(paths[0]);
  await insertImageBytes(bytes, F.extname(paths[0]) || "png", F.basename(paths[0]));
}

async function insertImageBytes(bytes: Uint8Array, ext: string, name = "Picture") {
  ext = ext.toLowerCase().replace("jpg", "jpeg");
  const mime = ext === "svg" ? "image/svg+xml" : "image/" + ext;
  const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }));
  let w = 300, h = 200;
  try { const s = await imageSize(url); w = s.w; h = s.h; } catch { /* keep defaults */ }
  ({ w, h } = pictureSize(w, h));
  const node = schema.nodes.image.create({ src: url, w: Math.round(w), h: Math.round(h), rId: null, raw: null, kind: "inline", name, alt: name, media: { ext, bytes }, ext, origW: Math.round(w), origH: Math.round(h) });
  view().dispatch(view().state.tr.replaceSelectionWith(node).scrollIntoView());
  view().focus();
}

/** The picture at `pos`, unless the document changed while a dialog was open. */
const pictureAt = (pos: number) => { const n = view().state.doc.nodeAt(pos); return n?.type === schema.nodes.image ? n : null; };
async function sizePicture(pos: number) {
  const n = pictureAt(pos); if (!n) return;
  const r = await pictureDialog({ w: n.attrs.w, h: n.attrs.h, alt: n.attrs.alt || "" });
  if (r && pictureAt(pos) === n) setAlt(view(), pos, r.alt, { w: Math.round(r.w * 100) / 100, h: Math.round(r.h * 100) / 100 });
  view().focus();
}
async function replaceImage(pos: number) {
  const n = pictureAt(pos), paths = await F.openDialog([{ name: "Images", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"] }]);
  if (!n || !paths || !paths[0]) return;
  const bytes = await F.readFile(paths[0]), ext = (F.extname(paths[0]) || "png").toLowerCase().replace("jpg", "jpeg"), src = URL.createObjectURL(new Blob([bytes as BlobPart], { type: ext === "svg" ? "image/svg+xml" : "image/" + ext }));
  const size = await imageSize(src).catch(() => null);
  if (!size || !size.w || !size.h) { app.status?.flash("This picture cannot be shown"); return; }
  if (pictureAt(pos) === n) replacePicture(view(), pos, { src, bytes, ext, ...size, name: F.basename(paths[0]) });
  view().focus();
}
async function saveImage(pos: number) {
  const n = pictureAt(pos), m = n && mediaBytes(n.attrs);
  if (!n || !m) { app.status?.flash("The file of this picture is not here"); return; }
  const ext = m.ext === "jpeg" ? "jpg" : m.ext, name = String(n.attrs.name || "picture").replace(/\.[a-z]{3,4}$/i, "").replace(/[\\/:*?"<>|]/g, " ").trim() || "picture";
  const to = await F.saveDialog(name + "." + ext, [{ name: "Picture", extensions: [ext] }], "Save image");
  if (to) { await F.writeFile(to, m.bytes); app.status?.flash("Saved " + F.basename(to)); }
}
async function cellSize() {
  const now = T.cellSize(view().state); if (!now) return;
  const r = await cellSizeDialog(now);
  if (r) run(T.setCellSize(r.w ?? null, r.h)); else view().focus();
}

async function insertTableDialog() {
  const r = await tableDialog();
  if (!r) return;
  run(T.insertTable(r.rows, r.cols));
}

async function insertLink() {
  const { state } = view(), sel = state.selection, link = C.linkAtSelection(state)?.attrs;
  const { from, to } = C.linkRange(state) || sel, text = state.doc.textBetween(from, to, " ");
  const r = await linkDialog(link ? link.href || (link.anchor ? "#" + link.anchor : "") : "", text, !sel.empty);
  if (r) {
    const tr = view().state.tr;
    let end = to;
    if (sel.empty && (from === to || r.text && r.text !== text)) {
      // New text, or the text of the link the caret is in.
      const t = r.text || r.href, marks = from === to ? view().state.storedMarks || sel.$from.marks() : state.doc.nodeAt(from)!.marks;
      tr.replaceWith(from, to, schema.text(t, marks));
      end = from + t.length;
    }
    view().dispatch(tr.addMark(from, end, C.linkMark(r.href, link?.tooltip ?? null)));
  }
  view().focus();
}

async function showParagraphDialog() {
  const eff = C.selectionParaProps(view().state).eff;
  const r = await paragraphDialog({
    before: Math.round((eff.spBefore || 0) / 20), after: Math.round((eff.spAfter || 0) / 20),
    line: eff.spLine ?? 240, rule: eff.spLineRule || "auto",
    left: Math.round((eff.indLeft || 0) / 20), right: Math.round((eff.indRight || 0) / 20),
    firstLine: Math.round((eff.indFirstLine || 0) / 20), hanging: Math.round((eff.indHanging || 0) / 20),
  });
  if (!r) return;
  run(C.setParaProps(r));
}

async function showPageSetup() {
  const sect = view().state.doc.attrs.sect as SectProps;
  const r = await pageSetupDialog(sect);
  if (!r) return;
  view().dispatch(view().state.tr.setDocAttribute("sect", r));
  setPrintPageSize(r);
  view().focus();
}

async function goToPage() {
  const r = await goToPageDialog(app.pages);
  if (!r) return;
  selectPos(view(), pageStartPos(view().state, r));
}

function cellShadingPopup() {
  const anchor = document.activeElement instanceof HTMLElement ? document.activeElement : $("toolbar");
  colorPopup(anchor, null, (hex) => run(T.setCellShading(hex)), { auto: "No color" });
}

// ---------------------------------------------------------------------------
// Printing

/** Switch to the print layout (page view, 100%, light paper); returns the function that undoes it. */
async function enterPrintLayout(): Promise<() => void> {
  const prevMode = app.mode, prevZoom = app.zoom, prevTheme = app.theme;
  if (app.source) leaveSourceView();
  closeAllPopups();
  // Formulas must be typeset (and their fonts loaded) before the pages are laid out.
  if (docHasMath(view().state.doc)) await ensureKatex();
  app.printing = true;   // reading colours off: print on white paper
  if (app.theme !== "light") setTheme("light", false);
  else if (app.kind === "md" && app.settings.reading?.theme && app.settings.reading.theme !== "auto") repaintDocument();
  if (app.mode !== "page") setMode("page");
  if (app.zoom !== 1) setZoom(1);
  document.documentElement.classList.add("printing");
  setPrintPageSize(view().state.doc.attrs.sect as SectProps);
  relayout(view());
  await document.fonts.ready;
  await new Promise((r) => setTimeout(r, 160));
  return () => {
    document.documentElement.classList.remove("printing");
    app.printing = false;
    if (prevTheme !== app.theme) setTheme(prevTheme, false);
    else if (app.kind === "md" && app.settings.reading?.theme && app.settings.reading.theme !== "auto") repaintDocument();
    if (prevMode !== app.mode) setMode(prevMode);
    if (prevZoom !== app.zoom) setZoom(prevZoom);
  };
}

async function openLink(href: string) {
  const problem = await F.followLink(href, app.path);
  if (problem) app.status?.flash(problem);
}

async function print() {
  let restore = () => {};
  await printDocument(async () => { restore = await enterPrintLayout(); }, () => restore());
}

/** File > Export as PDF: the same pages as printing, written straight to a file. */
async function exportPdf(to?: string) {
  if (!F.canExportPdfDirectly()) { await print(); return; }   // macOS: the print dialog has "Save as PDF"
  const base = app.path ? F.basename(app.path).replace(/\.[^.]+$/, "") : docName().replace(/\.[^.]+$/, "") || "Document";
  const dir = app.path ? F.dirname(app.path) : null;
  const suggested = dir ? F.joinPath(dir, base + ".pdf") : base + ".pdf";
  let target = to || await F.saveDialog(suggested, [{ name: "PDF", extensions: ["pdf"] }], "Export as PDF");
  if (!target) return;
  if (!/\.pdf$/i.test(target)) target += ".pdf";
  const t0 = performance.now();
  const restore = await enterPrintLayout();
  try {
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const sect = view().state.doc.attrs.sect as SectProps;
    const mm = (tw: number) => (tw / 1440) * 25.4;
    await F.exportPdf(target, mm(sect.pgW), mm(sect.pgH));
    app.status?.flash(`Exported ${F.basename(target)} in ${Math.round(performance.now() - t0)} ms`);
  } catch (e) {
    console.error(e);
    await F.showMessage("Could not export the PDF.\n\n" + String((e as Error)?.message || e), "OfficeMini", "error");
  } finally {
    restore();
  }
}

// ---------------------------------------------------------------------------
// Markdown source view (raw text editing of .md files)

let sourceEl: HTMLTextAreaElement | null = null;
interface SourceImage { bytes: Uint8Array | null; ext: string; src: string; w: number; h: number; }
/** The pictures of the document by the reference its source text uses. */
let sourceImages = new Map<string, SourceImage>();

function sourceTextarea(): HTMLTextAreaElement {
  if (!sourceEl) {
    sourceEl = document.getElementById("source") as HTMLTextAreaElement;
    sourceEl.addEventListener("input", () => setDirty(true));
    sourceEl.addEventListener("keydown", (e) => {
      const ta = sourceEl!, s = ta.selectionStart, en = ta.selectionEnd;
      const lineStart = s ? ta.value.lastIndexOf("\n", s - 1) + 1 : 0;
      if (e.key === "Tab" && !e.ctrlKey && !e.altKey) {
        e.preventDefault();
        const lines = ta.value.slice(lineStart, en), several = ta.value.slice(s, en).includes("\n");
        if (!e.shiftKey && !several) { textareaInsert(ta, s, en, "  "); return; }
        // Every selected line moves; a line the selection only touches the start of does not.
        const moved = lines.split("\n").map((l, i, all) => (i && i === all.length - 1 && !l ? l : e.shiftKey ? l.replace(/^( {1,2}|\t)/, "") : l && "  " + l)).join("\n");
        if (moved === lines) return;
        const first = moved.split("\n", 1)[0].length - lines.split("\n", 1)[0].length;
        textareaInsert(ta, lineStart, en, moved);
        ta.setSelectionRange(several ? lineStart : Math.max(lineStart, s + first), Math.max(lineStart, en + moved.length - lines.length));
      } else if (e.key === "Enter" && !e.shiftKey && !e.ctrlKey) {
        // continue list markers
        const m = /^(\s*)([-*+]|\d+\.)\s+(.*)$/.exec(ta.value.slice(lineStart, s));
        if (!m) return;
        e.preventDefault();
        if (!m[3].trim()) { textareaInsert(ta, lineStart, en, ""); return; }
        const marker = /^\d+\.$/.test(m[2]) ? `${parseInt(m[2], 10) + 1}.` : m[2];
        textareaInsert(ta, s, en, `\n${m[1]}${marker} `);
      }
    });
  }
  return sourceEl;
}

/** The document as text for the source editor. */
function docToSource(): string {
  sourceImages = new Map();
  const doc = view().state.doc;
  if (isTxt()) {
    let line = 0;
    sourceBlockLines = [];
    doc.forEach((n) => { sourceBlockLines.push(line); line += sliceText(doc.type.create(null, n).slice(0, n.nodeSize)).split("\n").length; });
    return lastSourceText = plainText();
  }
  const base = F.basename(app.path || "Document").replace(/\.[^.]+$/, "");
  doc.descendants((n) => {
    if (n.type !== schema.nodes.image) return;
    const a = n.attrs, mb = mediaBytes(a), ref = imageRef(a, base) ?? a.src;
    if (!/^blob:/.test(ref) && a.origW > 0) sourceImages.set(ref, { bytes: mb?.bytes || null, ext: mb?.ext || a.ext, src: a.src, w: a.origW, h: a.origH });
  });
  const res = docToMarkdown(doc, (n) => { const ref = imageRef(n.attrs, base); return ref ? { name: ref } : null; }, mdSource());
  sourceBlockLines = res.blockLines;
  return lastSourceText = res.markdown;
}

let sourceBlockLines: number[] = [];

function enterSourceView() {
  if (app.source) return;
  if (findVisible) hideFind();
  const ta = sourceTextarea();
  const v = view();
  // Which top-level block holds the caret? Put the text cursor on the matching line.
  const $from = v.state.selection.$from;
  const blockIndex = $from.depth ? $from.index(0) : 0;
  ta.value = docToSource();
  const line = sourceBlockLines[Math.min(blockIndex, sourceBlockLines.length - 1)] ?? 0;
  app.source = true;
  $("workspace").classList.add("source");
  $("toolbar").classList.add("disabled");
  ta.focus();
  let offset = 0;
  const parts = ta.value.split("\n");
  for (let i = 0; i < line && i < parts.length; i++) offset += parts[i].length + 1;
  ta.setSelectionRange(offset, offset);
  const lh = parseFloat(getComputedStyle(ta).lineHeight) || 20;
  ta.scrollTop = Math.max(0, line * lh - ta.clientHeight / 3);
  updateStatus();
}

function leaveSourceView() {
  if (!app.source) return;
  if (findVisible) hideFind();
  const ta = sourceTextarea();
  // Caret line -> block index so the rendered view opens at the same place.
  const caretLine = ta.value.slice(0, ta.selectionStart).split("\n").length - 1;
  let blockIndex = 0;
  for (let i = 0; i < sourceBlockLines.length; i++) if (sourceBlockLines[i] <= caretLine) blockIndex = i;
  app.loading = true;
  // Text that was only looked at leaves the document, its undo steps and its pictures as they are.
  const changed = ta.value !== lastSourceText;
  // The page has to be on screen before anything in it can be scrolled to.
  app.source = false;
  $("workspace").classList.remove("source");
  $("toolbar").classList.remove("disabled");
  try {
    const v = view();
    const tr = v.state.tr;
    if (changed) {
      const { doc, source } = isTxt() ? { doc: textToDoc(ta.value), source: null } : parseMarkdown(ta.value);
      if (source) app.md = [source, ...app.md].slice(0, 5);
      // Replace what is different in one undoable step (keeps history and plugin state).
      replaceBlocks(tr, doc);
    }
    let pos = 1;
    if (blockIndex < tr.doc.childCount) { pos = 0; for (let i = 0; i < blockIndex; i++) pos += tr.doc.child(i).nodeSize; pos += 1; }
    tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(pos, tr.doc.content.size))));
    v.dispatch(tr);
  } finally { app.loading = false; }
  showCaret();
  if (changed && !isTxt()) {
    fillImages(new Map(sourceImages));
    loadImages(F.dirname(app.path || ""));   // pictures added in the text
  }
  view().focus();
  updateStatus();
}
let lastSourceText = "";

/** Make `tr` hold the blocks of `doc`, leaving those at the beginning and the end that are the same. */
function replaceBlocks(tr: Transaction, doc: PMNode) {
  const old = tr.doc, max = Math.min(old.childCount, doc.childCount);
  let a = 0, b = 0, from = 0, to = old.content.size;
  while (a < max && old.child(a).eq(doc.child(a))) from += old.child(a++).nodeSize;
  while (b < max - a && old.child(old.childCount - 1 - b).eq(doc.child(doc.childCount - 1 - b))) to -= old.child(old.childCount - 1 - b++).nodeSize;
  const blocks: PMNode[] = [];
  for (let i = a; i < doc.childCount - b; i++) blocks.push(doc.child(i));
  if (from < to || blocks.length) tr.replaceWith(from, to, blocks);
}

/** Scroll the caret into the upper third of the window, once the pages stand. */
function showCaret() {
  const go = () => {
    if (app.source) return;
    const box = $("workspace"), at = view().coordsAtPos(view().state.selection.from), r = box.getBoundingClientRect();
    if (at.top < r.top + 40 || at.bottom > r.bottom - 40) box.scrollTop += at.top - r.top - r.height / 3;
  };
  go();
  // The page breaks are put in after this frame and move the text down.
  requestAnimationFrame(() => requestAnimationFrame(go));
}

function toggleSourceView() {
  if (app.source) { leaveSourceView(); return; }
  if (app.kind !== "md") {
    F.showMessage("Markdown source view is available for Markdown files. Use File > Save as… to save this document as Markdown first.", "OfficeMini", "info");
    return;
  }
  enterSourceView();
}

/** Size of a picture on the page: one that is higher than the text area would be cut up when printed. */
function pictureSize(w: number, h: number): { w: number; h: number } {
  const s = view().state.doc.attrs.sect as SectProps, line = 40;
  const f = Math.min(1, twipsToPx(s.pgW - s.marL - s.marR) / w, Math.max(100, twipsToPx(s.pgH - s.marT - s.marB) - line) / h);
  return { w: w * f, h: h * f };
}
/** A picture of a Markdown file that still has to be loaded (origW holds the real width once it is). */
const isUnloaded = (n: PMNode): boolean => n.type === schema.nodes.image && !n.attrs.rId && !n.attrs.raw && !!n.attrs.src && !/^blob:/i.test(n.attrs.src) && !(n.attrs.origW > 0);

/** Put loaded pictures in the document, by the reference they have there. */
function fillImages(got: Map<string, SourceImage>) {
  const v = view(), before = v.state.doc, tr = v.state.tr;
  before.descendants((n, pos) => {
    const a = n.attrs, g = isUnloaded(n) ? got.get(a.src) : null;
    if (!g) return;
    // The file can give the width, the height, both or none (0: given).
    const w = a.origW === 0 ? a.w : a.origH === 0 ? (g.w * a.h) / g.h : g.w, h = a.origH === 0 ? a.h : a.origW === 0 ? (g.h * a.w) / g.w : g.h;
    const media = g.bytes ? { bytes: g.bytes, ext: g.ext, ...(a.src.includes(CARRIED) ? {} : { ref: a.media?.ref ?? a.src }) } : null;
    tr.setNodeMarkup(pos, undefined, { ...a, src: g.src, media, ext: g.ext, w: Math.round(w), h: Math.round(h), origW: Math.round(g.w), origH: Math.round(g.h) });
  });
  if (!tr.docChanged) return;
  const was = app.loading;
  app.loading = true;   // not an edit
  v.dispatch(tr.setMeta("addToHistory", false));
  app.loading = was;
  for (const s of app.md) carrySource(s, before, v.state.doc);
}

/** Load the pictures a Markdown document refers to. What cannot be read keeps its reference. */
async function loadImages(baseDir: string) {
  const loaded = app.loaded, local: string[] = [], remote: string[] = [];
  view().state.doc.descendants((n) => { if (isUnloaded(n)) (/^https?:/i.test(n.attrs.src) ? remote : local).push(n.attrs.src); });
  const load = async (src: string): Promise<[string, SourceImage] | null> => {
    try {
      let bytes: Uint8Array | null = null, ext = "", url = src;
      const data = /^data:image\/([a-z0-9+.-]+)[^,]*;base64,(.*)$/is.exec(src);
      if (data) { ext = data[1].toLowerCase().replace("svg+xml", "svg"); bytes = Uint8Array.from(atob(data[2]), (c) => c.charCodeAt(0)); }
      else if (!/^https?:/i.test(src)) {
        const at = (rel: string) => { rel = rel.replace(/^file:\/\/\/?/i, "").replace(/\//g, baseDir.includes("\\") ? "\\" : "/"); return /^([a-z]:)?[\\/]/i.test(rel) ? rel : F.joinPath(baseDir, rel); };
        // "100%.png" is written as it is by some, as "100%25.png" by others; "a.png?raw=true" is a.png.
        for (const rel of [refPath(src), src, refPath(src.replace(/[?#].*$/, ""))]) {
          try { bytes = await F.readFile(at(rel)); ext = F.extname(rel) || "png"; break; } catch { /* the next spelling */ }
        }
        if (!bytes) return null;
      }
      if (bytes) {
        url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: ext === "svg" ? "image/svg+xml" : "image/" + ext.replace("jpg", "jpeg") }));
        if (!src.includes(CARRIED)) stored.add(bytes);
      }
      let { w, h } = await imageSize(url).catch((e) => { if (!bytes) throw e; return { w: 200, h: 150 }; });
      if (!w || !h) { w = 200; h = 150; }
      ({ w, h } = pictureSize(w, h));
      return [src, { bytes, ext, src: url, w, h }];
    } catch { return null; }
  };
  const some = async (srcs: string[]) => {
    const got = (await Promise.all(Array.from(new Set(srcs), load))).filter((x) => x !== null);
    if (got.length && app.loaded === loaded) fillImages(new Map(got));   // unless another document was opened meanwhile
  };
  if (remote.length) some(remote);   // the network may take its time
  if (local.length) await some(local);
}

// ---------------------------------------------------------------------------
// Actions exposed to keymap / toolbar / menus

const actions: ContextActions = {
  newDocument: () => { newDocument(); },
  openFile: () => { openFile(); },
  save: () => { save(); },
  saveAs: () => { saveAs(); },
  print: () => { print(); },
  exportPdf: () => { exportPdf(); },
  closeWindow: () => { closeWindowRequest(); },
  find: () => showFind(false),
  replace: () => showFind(true),
  findNext: () => { if (!findVisible) showFind(false); else findbar.step(1); },
  findPrev: () => { if (!findVisible) showFind(false); else findbar.step(-1); },
  closeFind: () => {
    if (findVisible) { hideFind(); return true; }
    closeAllPopups(); closeDialog();
    const sel = view().state.selection;
    if (sel instanceof NodeSelection || !sel.empty) { view().dispatch(view().state.tr.setSelection(TextSelection.create(view().state.doc, sel.to))); return true; }
    return false;
  },
  zoomIn: () => setZoom(app.zoom + 0.1),
  zoomOut: () => setZoom(app.zoom - 0.1),
  zoomReset: () => setZoom(1),
  toggleMarks,
  toggleFullscreen: () => F.toggleFullscreen(),
  showShortcuts: () => shortcutsDialog(app.shortcuts),
  focusFontFamily: () => app.toolbar?.focusFont(),
  focusFontSize: () => app.toolbar?.focusSize(),
  insertLink: () => { insertLink(); },
  insertImage: () => { insertImageFile(); },
  insertTable: () => { insertTableDialog(); },
  goToPage: () => { goToPage(); },
  pastePlain: () => {
    requestPlainPaste();
    // The keymap lets the chord through so the webview pastes natively. If it did not (the
    // flag is still armed because no paste event fired), read the clipboard ourselves.
    setTimeout(() => { if (plainPasteArmed()) pasteFromClipboard(view(), true); }, 150);
  },
  selectAllCmd: () => run(selectAll),
  paragraphDialog: () => { showParagraphDialog(); },
  editLink: () => { insertLink(); },
  openLink: (href) => { openLink(href); },
  say: (message) => { app.status?.flash(message); },
  cellShading: () => cellShadingPopup(),
  isMarkdown: () => app.kind === "md",
  cellSize: () => { void cellSize(); },
  pictureDialog: (pos) => { void sizePicture(pos); },
  replacePicture: (pos) => { void replaceImage(pos); },
  savePicture: (pos) => { void saveImage(pos); },
  insertImageFromBytes: (bytes, ext) => { insertImageBytes(bytes, ext); },
  toggleTheme: () => toggleTheme(),
  toggleSource: () => { toggleSourceView(); },
};

/** Closing never asks: unsaved work is kept as a recovery copy, which is offered when the file is opened again. */
async function leaving() { if (app.dirty) await copyBeforeClose(writeRecoveryCopy); }

/** Close from the menu or the keyboard. In a browser, where there may be no copy, it asks first. */
async function closeWindowRequest() { if (F.isTauri || await confirmDiscard()) F.closeWindow(); }

// ---------------------------------------------------------------------------
// Menu bar

function buildMenubar() {
  const bar = $("menubar");
  bar.innerHTML = "";
  const key = (id: string) => { const s = app.shortcuts.find((x) => x.id === id); return s ? keyLabel(s.keys[0]) : undefined; };
  const menus: { title: string; alt: string; items: () => MenuItem[] }[] = [
    { title: "File", alt: "f", items: () => [
      { label: "New", key: key("new"), action: () => newDocument() },
      { label: "New spreadsheet (Sheets)", action: () => F.openInNewWindow("new:xlsx") },
      { label: "New window", action: () => F.openInNewWindow() },
      { label: "Open…", key: key("open"), action: () => openFile() },
      { label: "Open recent", submenu: (app.settings.recent || []).length ? (app.settings.recent || []).map((p) => ({ label: F.basename(p), action: () => (!app.dirty && (!app.path || app.kind !== "new") ? openPath(p) : F.openInNewWindow(p)) })) : [{ label: "(empty)", disabled: true }] },
      { sep: true },
      { label: "Save", key: key("save"), action: () => save() },
      { label: "Save as…", key: key("saveas"), action: () => saveAs() },
      { sep: true },
      { label: "Page setup…", action: () => showPageSetup() },
      { label: "Export as PDF…", key: key("exportpdf"), action: () => exportPdf() },
      { label: "Print…", key: key("print"), action: () => print() },
      { sep: true },
      { label: "Close window", key: key("close"), action: () => closeWindowRequest() },
    ] },
    { title: "Edit", alt: "e", items: () => [
      { label: "Undo", key: key("undo"), action: () => run(undo) },
      { label: "Redo", key: key("redo"), action: () => run(redo) },
      { sep: true },
      { label: "Cut", key: "Ctrl+X", action: () => { view().focus(); document.execCommand("cut"); }, nativeRole: "cut" },
      { label: "Copy", key: "Ctrl+C", action: () => { view().focus(); document.execCommand("copy"); }, nativeRole: "copy" },
      { label: "Paste", key: "Ctrl+V", action: () => pasteFromClipboard(view(), false, actions.insertImageFromBytes), nativeRole: "paste" },
      { label: "Paste without formatting", key: key("pasteplain"), action: () => pasteFromClipboard(view(), true) },
      { sep: true },
      { label: "Select all", key: key("selectall"), action: () => run(selectAll) },
      { sep: true },
      { label: "Find…", key: key("find"), action: () => showFind(false) },
      { label: "Find and replace…", key: key("replace"), action: () => showFind(true) },
      { label: "Go to page…", key: key("goto"), action: () => goToPage() },
    ] },
    { title: "View", alt: "v", items: () => [
      { label: "Page view", checked: app.mode === "page", action: () => setMode("page") },
      { label: "Continuous", checked: app.mode === "continuous", action: () => setMode("continuous") },
      { sep: true },
      { label: "Zoom in", key: key("zoominx"), action: () => setZoom(app.zoom + 0.1) },
      { label: "Zoom out", key: key("zoomout"), action: () => setZoom(app.zoom - 0.1) },
      { label: "Zoom 100%", key: key("zoom0"), action: () => setZoom(1) },
      { label: "Actual size", disabled: actualSizeCache === null, action: () => { actualSizeZoom().then((z) => { if (z) setZoom(z); }); } },
      { label: "Fit page width", action: () => fitWidth() },
      { label: "Whole page", action: () => fitPage() },
      { label: "Scroll speed", submenu: SCROLL_SPEEDS.map(([name, f]) => ({ label: `${name} (${f}×)`, checked: scrollSpeed() === f, action: () => { app.settings.scrollSpeed = f; F.saveSettings(app.settings); } })) },
      { sep: true },
      { label: "Dark mode", key: key("theme"), checked: app.theme === "dark", action: () => toggleTheme() },
      { label: "Reading theme (Markdown)", submenu: [
        { label: "Follow app theme", checked: !app.settings.reading?.theme || app.settings.reading.theme === "auto", action: () => setReading({ theme: "auto" }) },
        { sep: true },
        ...READING_THEMES.map((t) => ({ label: t.name, checked: app.settings.reading?.theme === t.id, action: () => setReading({ theme: t.id }) })),
        { sep: true },
        { label: "Custom colours…", checked: app.settings.reading?.theme === "custom", action: () => { customReadingColors(); } },
      ] },
      { label: "Reading font (Markdown)", submenu: [
        ...READING_FONTS.map((f) => ({ label: f.name, checked: (app.settings.reading?.font || "document") === f.id, action: () => setReading({ font: f.id }) })),
        { sep: true },
        { label: (() => { const c = app.settings.reading?.font; return c && !READING_FONTS.some((f) => f.id === c) ? `Other font: ${c}…` : "Other font…"; })(), checked: !!app.settings.reading?.font && !READING_FONTS.some((f) => f.id === app.settings.reading?.font), action: () => { customReadingFont(); } },
      ] },
      { label: "Markdown source", key: key("source"), checked: app.source, disabled: app.kind !== "md" && !app.source, action: () => toggleSourceView() },
      { sep: true },
      { label: "Formatting marks", key: key("marks"), checked: app.showMarks, action: () => toggleMarks() },
      { label: "Spell check", checked: view().dom.getAttribute("spellcheck") === "true", action: () => { const on = view().dom.getAttribute("spellcheck") === "true"; view().dom.setAttribute("spellcheck", on ? "false" : "true"); } },
      { label: "Full screen", key: key("fullscreen"), action: () => F.toggleFullscreen() },
    ] },
    { title: "Insert", alt: "i", items: () => [
      { label: "Image…", key: key("image"), action: () => insertImageFile() },
      { label: "Table…", key: key("table"), action: () => insertTableDialog() },
      { label: "Link…", key: key("link"), action: () => insertLink() },
      { label: "Equation (LaTeX)…", key: key("equation"), action: () => run(insertMathCmd()) },
      { sep: true },
      { label: "Page break", key: key("pagebreak"), action: () => run(C.insertPageBreak) },
      { label: "Line break", key: key("linebreak"), action: () => run(C.insertLineBreak) },
      { label: "Tab character", action: () => run(C.insertTab) },
      { sep: true },
      { label: "Non-breaking space", key: key("nbsp"), action: () => run(C.insertTextCmd(String.fromCharCode(0xa0))) },
      { label: "Non-breaking hyphen", key: key("nbhyphen"), action: () => run(C.insertTextCmd(String.fromCharCode(0x2011))) },
      { label: "Symbol", submenu: ["—", "–", "…", "•", "©", "®", "™", "€", "£", "₺", "°", "±", "×", "÷", "≤", "≥", "≠", "→", "←", "↑", "↓", "✓", "✗", "§", "¶"].map((s) => ({ label: s, action: () => run(C.insertTextCmd(s)) })) },
    ] },
    { title: "Format", alt: "o", items: () => {
      const rp = C.selectionRunProps(view().state);
      const pp = C.selectionParaProps(view().state).eff;
      return [
        { label: "Bold", key: key("bold"), checked: !!rp.b, action: () => run(C.toggleBold) },
        { label: "Italic", key: key("italic"), checked: !!rp.i, action: () => run(C.toggleItalic) },
        { label: "Underline", key: key("underline"), checked: !!rp.u && rp.u !== "none", action: () => run(C.toggleUnderline) },
        { label: "Strikethrough", key: key("strike"), checked: !!rp.strike, action: () => run(C.toggleStrike) },
        { label: "Superscript", key: key("sup"), checked: rp.vertAlign === "superscript", action: () => run(C.toggleSuperscript) },
        { label: "Subscript", key: key("sub"), checked: rp.vertAlign === "subscript", action: () => run(C.toggleSubscript) },
        { label: "All caps", checked: !!rp.caps, action: () => run(C.toggleCaps) },
        { label: "Small caps", checked: !!rp.smallCaps, action: () => run(C.toggleSmallCaps) },
        { sep: true },
        { label: "Font…", key: key("fontbox"), action: () => app.toolbar?.focusFont() },
        { label: "Paragraph…", action: () => showParagraphDialog() },
        { sep: true },
        { label: "Align", submenu: [
          { label: "Left", key: key("left"), checked: C.currentAlign(view().state) === "left", action: () => run(C.setAlign("left")) },
          { label: "Center", key: key("center"), checked: C.currentAlign(view().state) === "center", action: () => run(C.setAlign("center")) },
          { label: "Right", key: key("right"), checked: C.currentAlign(view().state) === "right", action: () => run(C.setAlign("right")) },
          { label: "Justify", key: key("justify"), checked: C.currentAlign(view().state) === "both", action: () => run(C.setAlign("both")) },
        ] },
        { label: "Line spacing", submenu: [
          { label: "Single", key: key("single"), action: () => run(C.setLineSpacing(1)) },
          { label: "1.15", action: () => run(C.setLineSpacing(1.15)) },
          { label: "1.5", key: key("onehalf"), action: () => run(C.setLineSpacing(1.5)) },
          { label: "Double", key: key("double"), action: () => run(C.setLineSpacing(2)) },
        ] },
        { label: "Lists", submenu: [
          { label: "Bullets", key: key("bullets"), action: () => run(C.toggleList("bullet")) },
          { label: "Numbering", key: key("numbers"), action: () => run(C.toggleList("decimal")) },
          { label: "Increase indent", key: key("indent"), action: () => run(C.indentParagraphs(1)) },
          { label: "Decrease indent", key: key("outdent"), action: () => run(C.indentParagraphs(-1)) },
        ] },
        { label: "Style", submenu: [
          { label: "Normal", key: key("normal"), action: () => run(C.setParaStyle(null)) },
          { label: "Heading 1", key: key("h1"), action: () => run(C.setParaStyle(styleId("Heading1", "heading 1"))) },
          { label: "Heading 2", key: key("h2"), action: () => run(C.setParaStyle(styleId("Heading2", "heading 2"))) },
          { label: "Heading 3", key: key("h3"), action: () => run(C.setParaStyle(styleId("Heading3", "heading 3"))) },
          { label: "Title", action: () => run(C.setParaStyle(styleId("Title", "Title"))) },
          { label: "Quote", action: () => run(C.setParaStyle(styleId("Quote", "Quote"))) },
        ] },
        { sep: true },
        { label: "Clear formatting", key: key("clear"), action: () => run(C.clearFormatting) },
        { sep: true },
        { label: "Smart quotes and dashes while typing", checked: app.settings.smartQuotes !== false, action: () => { app.settings.smartQuotes = app.settings.smartQuotes === false; setSmartTyping(app.settings.smartQuotes); F.saveSettings(app.settings); } },
        { label: "Autosave recovery copy every minute", checked: app.settings.autosave !== false, action: () => { app.settings.autosave = app.settings.autosave === false; F.saveSettings(app.settings); } },
      ];
    } },
    { title: "Table", alt: "t", items: () => {
      const inTable = C.isInTable(view().state);
      return [
        { label: "Insert table…", key: key("table"), action: () => insertTableDialog() },
        { sep: true },
        ...(inTable ? tableMenu(view(), actions) : [{ label: "(place the cursor in a table for more options)", disabled: true }]),
      ];
    } },
    { title: "Help", alt: "h", items: () => [
      { label: "Keyboard shortcuts", key: key("help"), action: () => shortcutsDialog(app.shortcuts) },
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
    t.addEventListener("mousedown", (e) => { e.preventDefault(); if (openIdx === i) { closeAllPopups(); } else openMenu(i); });
    t.addEventListener("mouseenter", () => { if (openIdx >= 0 && openIdx !== i) openMenu(i); });
    titles.push(t);
    bar.appendChild(t);
  });
  // Alt+letter opens menus
  window.addEventListener("keydown", (e) => {
    if (e.altKey && !e.ctrlKey && !e.metaKey) {
      const i = menus.findIndex((m) => m.alt === e.key.toLowerCase());
      if (i >= 0) { e.preventDefault(); openMenu(i); }
    }
    if (openIdx >= 0 && (e.key === "ArrowLeft" || e.key === "ArrowRight")) {
      e.preventDefault();
      openMenu((openIdx + (e.key === "ArrowRight" ? 1 : menus.length - 1)) % menus.length);
    }
  });
}

function styleId(id: string, name: string): string {
  return ctx.styles.has(id) ? id : ctx.styleIdByName(name) || id;
}

function fitWidth() {
  const sect = view().state.doc.attrs.sect as SectProps;
  const pageW = twipsToPx(sect.pgW) + 48;
  const avail = $("workspace").clientWidth - 20;
  setZoom(avail / pageW);
}

/** Zoom so one whole page fits the window. */
function fitPage() {
  const sect = view().state.doc.attrs.sect as SectProps;
  const ws = $("workspace");
  const byW = (ws.clientWidth - 20) / (twipsToPx(sect.pgW) + 48);
  const byH = (ws.clientHeight - 20) / (twipsToPx(sect.pgH) + 48);
  setZoom(Math.min(byW, byH));
}

/** Zoom at which paper appears at its physical size on this monitor (100% is 96 px per inch), or null. */
let actualSizeCache: number | null | undefined;
async function actualSizeZoom(): Promise<number | null> {
  if (actualSizeCache === undefined) { const ppi = await F.cssPxPerInch(); actualSizeCache = ppi ? ppi / 96 : null; }
  return actualSizeCache;
}

const SCROLL_SPEEDS: [string, number][] = [["Normal", 1], ["Fast", 1.5], ["Faster", 2], ["Fastest", 3]];
function scrollSpeed(): number {
  const v = app.settings.scrollSpeed;
  if (typeof v === "number" && v > 0) return v;
  return /linux/i.test(navigator.platform) ? 2 : 1;   // libinput maps finger travel 1:1, which feels slow next to Windows
}

// ---------------------------------------------------------------------------
// Global key handling outside the editor & browser-default suppression

function installGlobalKeys() {
  window.addEventListener("keydown", (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key.toLowerCase();
    // Block webview defaults that would break the app.
    if ((mod && ["p", "s", "o", "f", "h", "g", "r", "u", "j", "d", "n", "w", "q", "+", "=", "-", "0"].includes(k)) || k === "f5" || (mod && e.shiftKey && k === "i") || k === "f3" || k === "f7" || (e.altKey && k === "arrowleft")) {
      e.preventDefault();
    }
    const inEditor = view().dom.contains(e.target as Node);
    if (inEditor) return; // ProseMirror keymap handles it
    // Toolbar inputs / dialogs: route app shortcuts.
    if (mod && !e.shiftKey && !e.altKey) {
      switch (k) {
        case "s": save(); break;
        case "o": openFile(); break;
        case "p": print(); break;
        case "n": newDocument(); break;
        case "f": showFind(false); break;
        case "h": showFind(true); break;
        case "w": case "q": closeWindowRequest(); break;
        case "=": case "+": setZoom(app.zoom + 0.1); break;
        case "-": setZoom(app.zoom - 0.1); break;
        case "0": setZoom(1); break;
        case "g": actions.findNext(); break;
        case "/": shortcutsDialog(app.shortcuts); break;
        default: return;
      }
      e.preventDefault();
    } else if (mod && e.shiftKey && k === "s") { e.preventDefault(); saveAs(); }
    else if (mod && e.shiftKey && !e.altKey && k === "g") { if (findVisible) findbar.step(-1); else goToPage(); }
    else if (mod && e.shiftKey && !e.altKey && k === "e") { e.preventDefault(); exportPdf(); }
    else if (mod && e.shiftKey && !e.altKey && k === "d") toggleTheme();
    else if (mod && e.altKey && !e.shiftKey && e.code === "KeyM") { e.preventDefault(); toggleSourceView(); }
    else if (k === "f3") { e.preventDefault(); if (findVisible) findbar.step(e.shiftKey ? -1 : 1); else showFind(false); }
    else if (k === "f1") { e.preventDefault(); shortcutsDialog(app.shortcuts); }
    else if (k === "f11") { e.preventDefault(); F.toggleFullscreen(); }
    else if (k === "escape" && !findVisible && !e.defaultPrevented) { closeAllPopups(); view().focus(); }
  });
  // Ctrl+wheel and touchpad pinch zoom. The listener is passive so plain scrolling never waits for
  // JavaScript (a non-passive wheel listener makes WebKit scroll only after the handler has run,
  // which shows as laggy touchpad scrolling). The webview's own zoom hotkeys are disabled in
  // tauri.conf.json, so there is no default action to prevent.
  $("workspace").addEventListener("wheel", (e) => {
    if (!e.ctrlKey) {
      // Scroll speed: the browser scrolls the native distance; add the remainder here so the
      // listener stays passive and native kinetic scrolling keeps working.
      const f = scrollSpeed();
      if (f !== 1 && e.deltaMode === 0 && !e.shiftKey) { const ws = e.currentTarget as HTMLElement; ws.scrollTop += e.deltaY * (f - 1); ws.scrollLeft += e.deltaX * (f - 1); }
      return;
    }
    // Pinch gestures arrive as ctrl+wheel with small pixel deltas: zoom proportionally and
    // continuously. A real mouse wheel (line deltas or large pixel steps) zooms in 10% steps.
    const pinch = e.deltaMode === 0 && Math.abs(e.deltaY) < 40;
    if (pinch) setZoom(app.zoom * Math.exp(-e.deltaY * 0.01), true);
    else setZoom(app.zoom + (e.deltaY < 0 ? 0.1 : -0.1));
  }, { passive: true });
  // macOS trackpad pinch: WebKit there reports it as (non-standard) gesture events with a
  // cumulative scale instead of ctrl+wheel. Zoom relative to the zoom at gesture start.
  let gestureZoom = 1;
  $("workspace").addEventListener("gesturestart", (e) => { e.preventDefault(); gestureZoom = app.zoom; });
  $("workspace").addEventListener("gesturechange", (e) => {
    e.preventDefault();
    const scale = (e as unknown as { scale?: number }).scale;
    if (scale && isFinite(scale)) setZoom(gestureZoom * scale, true);
  });
  // Middle-click / plain click on the gray area focuses the editor.
  $("workspace").addEventListener("mousedown", (e) => {
    if (e.target === $("workspace") || e.target === $("pagearea") || (e.target as HTMLElement).classList?.contains("page-bg")) {
      if (e.button !== 0) return;
      e.preventDefault();
      // Put the caret at the end of the document when clicking below content.
      const v = view();
      v.focus();
    }
  });
  // Keep the "paste plain" flag in sync with Ctrl+Shift+V pressed inside the editor.
  view().dom.addEventListener("keydown", (e) => { if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === "v") requestPlainPaste(); }, true);
  // Paste images from the clipboard (files / bitmaps)
  view().dom.addEventListener("paste", (e) => {
    const items = e.clipboardData?.items;
    if (!items) return;
    // Excel, Word and browsers put a picture of the copied text beside the text: that is what was meant only when there is nothing else.
    const html = e.clipboardData!.getData("text/html");
    if (html && !isImageHtml(html)) return;
    for (const it of Array.from(items)) {
      if (it.kind === "file" && it.type.startsWith("image/")) {
        const f = it.getAsFile();
        if (f) { e.preventDefault(); f.arrayBuffer().then((b) => insertImageBytes(new Uint8Array(b), it.type.split("/")[1], f.name || "Pasted image")); return; }
      }
    }
  }, true);
}

// ---------------------------------------------------------------------------
// Boot

async function boot() {
  app.settings = await F.loadSettings();
  // First run: show paper at its physical size when the monitor reports its dimensions.
  app.zoom = app.settings.zoom || Math.max(0.5, Math.min(3, (await actualSizeZoom()) || 1));
  app.mode = app.settings.view || "page";
  app.showMarks = !!app.settings.showMarks;
  app.theme = app.settings.theme || "light";
  document.documentElement.setAttribute("data-theme", app.theme);
  setDarkMode(app.theme === "dark");
  document.documentElement.style.setProperty("--zoom", String(app.zoom));
  setZoomFactor(app.zoom);
  $("workspace").classList.toggle("continuous", app.mode === "continuous");
  $("editor").classList.toggle("show-marks", app.showMarks);

  const blank = await loadBlank();
  app.loaded = blank;
  const handle = createEditor(blank.doc, {
    crops: () => app.kind !== "md",
    mount: $("editor"),
    pagesEl: $("pages"),
    actions,
    onUpdate: (v) => {
      if (v.state.doc !== lastDoc) { lastDoc = v.state.doc; if (!app.loading) { setDirty(true); hideWelcome(); } }
      app.toolbar?.update(v.state);
      updateStatus();
      refreshNativeMenu();
      if (findVisible) findbar.refresh();
    },
    onPages: (n) => { app.pages = n; updateStatus(); if (!app.shown) revealWindow(); },
    onContextMenu: (v, e) => showContextMenu(v, e, actions, app.shortcuts),
    openLink,
  });
  app.handle = handle;
  setMathDialog(mathDialog);
  setMarkdown((text) => (app.kind === "md" && !isTxt() ? parseMarkdown(text).doc : null), () => { loadImages(F.dirname(app.path || "")); });
  setImageBytes(mediaBytes);
  onDialogClosed(() => { if (app.source) sourceTextarea().focus(); else view().focus(); });
  claimRecovery(() => app.recoveryId);
  onBeforeUpdate(async () => { if (app.dirty) await writeRecoveryCopy(); });
  // KaTeX loads on first use; formulas painted before that get their real size afterwards.
  onMathReady(() => { if (app.handle) relayout(view()); });
  app.shortcuts = handle.shortcuts;
  let lastDoc = handle.view.state.doc;
  if (app.mode !== "page") setViewMode(handle.view, app.mode);

  app.toolbar = buildToolbar($("toolbar"), { view: () => app.handle?.view || null, run: (cmd, focus) => run(cmd, focus), actions, shortcuts: app.shortcuts });
  app.status = buildStatusbar($("statusbar"), { onZoom: setZoom, onViewMode: setMode, onGoToPage: () => goToPage(), onSource: () => toggleSourceView(), onTheme: () => toggleTheme() });
  findbar = buildFindbar();
  buildMenubar();
  installNativeMenu(() => menuSpec, closeWindowRequest);   // macOS: mirror menus to the system bar
  installGlobalKeys();
  app.toolbar.update(handle.view.state);
  updateStatus();

  // Files the OS opens while we run (macOS Finder / Open with) and the native macOS menu.
  await F.onBackendEvent("open-files", async () => openFiles(await F.takePendingOpens()));
  // Native macOS menu clicks arrive as "menu-action" and are handled in native-menu.ts.

  // Which file to open: ?file= (new windows) or CLI args (first window).
  const params = new URLSearchParams(location.search);
  let file = params.get("file");
  const isNew = params.has("new") || (file && file.startsWith("new:"));
  if (isNew) file = null;
  else if (!file) { const args = await F.cliArgs(); if (args.length) { file = args[0]; for (const extra of args.slice(1)) F.openInNewWindow(extra); } }
  setSmartTyping(app.settings.smartQuotes !== false);
  if (file) await openPath(file);
  else if (!isNew) {
    // No document requested: show the welcome screen with recent files and any recovered copies.
    const recovered = await findRecoveries();
    await buildWelcome(recovered);
    showWelcome();
  }
  handle.view.focus();
  setTimeout(revealWindow, 400);
  setInterval(() => { autosaveTick(); }, 60000);
  // Quiet update check a few seconds after start (never blocks opening a document).
  if (app.settings.autoUpdate !== false) setTimeout(() => { checkForUpdates(false); }, 8000);

  F.onCloseRequested(leaving);
  if (__WEB_BUILD__) F.warnOnClose(() => app.dirty);
  F.onFileDrop((paths) => {
    const isImage = (p: string) => ["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"].includes(F.extname(p));
    for (const p of paths.filter(isImage)) F.readFile(p).then((b) => insertImageBytes(b, F.extname(p), F.basename(p)));
    openFiles(paths.filter((p) => !isImage(p)));
  }, (over) => $("workspace").classList.toggle("drop-target", over));

  // Dev helpers (browser mode): expose the app for inspection.
  (window as any).om = { app, view: () => view(), openPath, ctx, writeDocx, loadDocx, schema, writeTo, save, setMode, setZoom, print };
  if (import.meta.env.DEV && F.isTauri) devBenchChannel();
}

/**
 * Dev-only file-based command channel for measuring rendering inside the real webview:
 * drop JSON into <config>/bench.json ({"scroll": px, "frames": n, "css": "..."}) and
 * results (per-frame timings) are written next to it as bench.result.json.
 */
function devBenchChannel() {
  const poll = async () => {
    try {
      const dir = await F.recoveryDir();
      if (!dir) return;
      const trig = F.joinPath(dir, "bench.json");
      if (!(await F.fileExists(trig))) return;
      const req = JSON.parse(await F.readTextFile(trig));
      await F.deleteFile(trig);
      if (req.open) { await openPath(req.open); await new Promise((r) => setTimeout(r, 800)); }
      if (req.exportPdf) {
        const t0 = performance.now();
        await exportPdf(req.exportPdf);
        let math = 0; view().state.doc.descendants((n) => { if (n.type === schema.nodes.math) math++; });
        const res = { label: req.label || "", exportMs: Math.round(performance.now() - t0), math, rendered: document.querySelectorAll(".om-math .katex").length, ua: navigator.userAgent };
        await F.writeFile(F.joinPath(dir, "bench.result.json"), new TextEncoder().encode(JSON.stringify(res)));
        return;
      }
      const ws = $("workspace");
      let styleEl: HTMLStyleElement | null = null;
      if (req.css) { styleEl = document.createElement("style"); styleEl.textContent = req.css; document.head.appendChild(styleEl); }
      if (req.mode) setMode(req.mode);
      if (req.zoom) setZoom(req.zoom);
      await new Promise((r) => setTimeout(r, 300));
      ws.scrollTop = 0;
      const frames: number[] = [];
      const step = req.scroll || 40, n = req.frames || 90;
      await new Promise<void>((done) => {
        let last = performance.now(), i = 0, dir = 1;
        const tick = () => {
          const now = performance.now(); frames.push(now - last); last = now;
          if (i++ >= n) return done();
          if (ws.scrollTop + ws.clientHeight >= ws.scrollHeight - 1) dir = -1; else if (ws.scrollTop <= 0) dir = 1;
          ws.scrollTop += dir * step;
          requestAnimationFrame(tick);
        };
        requestAnimationFrame(tick);
      });
      if (styleEl) styleEl.remove();
      frames.shift();
      const sorted = [...frames].sort((a, b) => a - b);
      const res = { label: req.label || "", frames: frames.length, avgMs: +(frames.reduce((a, b) => a + b, 0) / frames.length).toFixed(1), p50: +sorted[Math.floor(sorted.length / 2)].toFixed(1), p90: +sorted[Math.floor(sorted.length * 0.9)].toFixed(1), maxMs: +sorted[sorted.length - 1].toFixed(1), scrollHeight: ws.scrollHeight, clientHeight: ws.clientHeight, dpr: devicePixelRatio, ppi: await F.cssPxPerInch(), actualZoom: await actualSizeZoom(), zoom: app.zoom, ua: navigator.userAgent };
      await F.writeFile(F.joinPath(dir, "bench.result.json"), new TextEncoder().encode(JSON.stringify(res)));
    } catch (e) { console.warn("bench", e); }
  };
  setInterval(poll, 1500);
}

function revealWindow() {
  if (app.shown) return;
  app.shown = true;
  F.showWindow();
}

boot().catch((e) => { console.error(e); document.body.innerHTML = `<pre style="padding:20px;color:#b00">Failed to start: ${(e as Error).stack || e}</pre>`; F.showWindow(); });

void icon; void tooltip;
