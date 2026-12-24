// Bridge to the Tauri backend, with a browser fallback used during development
// (so the editor can be exercised in a plain browser tab).

import * as web from "./files-web";

export const isTauri = typeof window !== "undefined" && "__TAURI_INTERNALS__" in window;
/** Browser build: file access goes through the File System Access API, not the Rust backend. */
export const isWeb = __WEB_BUILD__;

type Invoke = (cmd: string, args?: any, options?: any) => Promise<any>;
let _invoke: Invoke | null = null;
async function invoke(): Promise<Invoke> {
  if (!_invoke) {
    const m = await import("@tauri-apps/api/core");
    _invoke = m.invoke as Invoke;
  }
  return _invoke;
}

export interface FileFilter { name: string; extensions: string[]; }
export const DOC_FILTERS: FileFilter[] = [
  { name: "Documents and spreadsheets", extensions: ["docx", "md", "markdown", "txt", "xlsx", "xlsm", "csv", "tsv"] },
  { name: "Word Document", extensions: ["docx"] },
  { name: "Markdown", extensions: ["md", "markdown"] },
  { name: "Spreadsheets", extensions: ["xlsx", "xlsm", "csv", "tsv"] },
  { name: "All files", extensions: ["*"] },
];

// Browser fallback state
const browserFiles = new Map<string, File>();

export function basename(path: string): string {
  const i = Math.max(path.lastIndexOf("/"), path.lastIndexOf("\\"));
  return i >= 0 ? path.slice(i + 1) : path;
}
export function dirname(path: string): string {
  const i = Math.max(path.lastIndexOf("/"), path.lastIndexOf("\\"));
  return i >= 0 ? path.slice(0, i) : "";
}
export function extname(path: string): string {
  const b = basename(path);
  const i = b.lastIndexOf(".");
  return i >= 0 ? b.slice(i + 1).toLowerCase() : "";
}
export function joinPath(dir: string, name: string): string {
  if (!dir) return name;
  const sep = dir.includes("\\") ? "\\" : "/";
  return dir.endsWith(sep) ? dir + name : dir + sep + name;
}

export async function readFile(path: string): Promise<Uint8Array> {
  if (isWeb) return web.readFile(path);
  if (isTauri) {
    const inv = await invoke();
    const buf: ArrayBuffer = await inv("read_file", { path });
    return new Uint8Array(buf);
  }
  const f = browserFiles.get(path);
  if (f) return new Uint8Array(await f.arrayBuffer());
  const res = await fetch(path);
  if (!res.ok) throw new Error("Cannot load " + path + " (" + res.status + ")");
  return new Uint8Array(await res.arrayBuffer());
}

export async function readTextFile(path: string): Promise<string> {
  const bytes = await readFile(path);
  return new TextDecoder("utf-8").decode(bytes);
}

/** How a text file was written; it is saved the same way. */
export interface TextFormat { encoding: "utf-8" | "utf-16le" | "utf-16be" | "windows-1254"; bom: boolean; eol: "\n" | "\r\n" | "\r"; }
export const PLAIN_TEXT: TextFormat = { encoding: "utf-8", bom: false, eol: "\n" };

/** Read a text file; line ends come out as "\n". What is not UTF-8 is taken for Turkish Windows text. */
export function decodeText(bytes: Uint8Array): { text: string; format: TextFormat } {
  let encoding: TextFormat["encoding"] = "utf-8", skip = 0, text: string;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) skip = 3;
  else if (bytes[0] === 0xff && bytes[1] === 0xfe) { encoding = "utf-16le"; skip = 2; }
  else if (bytes[0] === 0xfe && bytes[1] === 0xff) { encoding = "utf-16be"; skip = 2; }
  const body = bytes.subarray(skip);
  if (encoding !== "utf-8") text = new TextDecoder(encoding).decode(body);
  else try { text = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(body); }
  catch { encoding = "windows-1254"; text = new TextDecoder(encoding).decode(body); }
  const crlf = (text.match(/\r\n/g) || []).length, lf = (text.match(/\n/g) || []).length - crlf;
  const eol = crlf && crlf >= lf ? "\r\n" : !crlf && !lf && text.includes("\r") ? "\r" : "\n";
  return { text: text.replace(/\r\n?/g, "\n"), format: { encoding, bom: skip > 0, eol } };
}

export function encodeText(text: string, format: TextFormat): Uint8Array {
  let { encoding, bom } = format;
  if (format.eol !== "\n") text = text.replace(/\n/g, format.eol);
  if (encoding === "windows-1254") {
    const codes = new Map<string, number>(), all = new TextDecoder(encoding).decode(Uint8Array.from({ length: 256 }, (_x, i) => i));
    for (let i = 0; i < 256; i++) codes.set(all[i], i);
    const out = Uint8Array.from(text, (c) => codes.get(c) ?? 0);
    if (Array.from(text).every((c) => codes.has(c))) return out;
    encoding = "utf-8"; bom = false;   // something was typed that the old encoding cannot hold
  }
  if (encoding === "utf-8") return new TextEncoder().encode((bom ? "\ufeff" : "") + text);
  if (bom) text = "\ufeff" + text;
  const out = new Uint8Array(text.length * 2), view = new DataView(out.buffer);
  for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), encoding === "utf-16le");
  return out;
}

export async function writeFile(path: string, data: Uint8Array): Promise<void> {
  if (isWeb) return web.writeFile(path, data);
  if (isTauri) {
    const inv = await invoke();
    await inv("write_file", data, { headers: { "x-path": encodeURIComponent(path) } });
    return;
  }
  // Browser (dev): post to the Vite dev-save endpoint, which writes samples/out/<name>.
  (window as any).__lastSaved = { path, data };
  const res = await fetch("/__save?name=" + encodeURIComponent(basename(path)), { method: "POST", body: data as BlobPart });
  if (!res.ok) throw new Error("dev save failed: " + res.status);
}

/**
 * A document the browser extension opened from a link: the bytes came over the network, so
 * there is no file behind the path and Ctrl+S has to become Save as... . Always false in the
 * desktop build, where the whole expression folds away.
 */
export function isRemote(path: string | null): boolean {
  return isWeb && !!path && web.isRemote(path);
}

/** The URL a remote document came from, or null. */
export function remoteUrl(path: string | null): string | null {
  return isWeb && path ? web.remoteUrl(path) : null;
}

/**
 * Browser builds only: warn before a tab closes on unsaved work. The browser allows nothing
 * but its own generic wording, which is why the desktop app handles this itself.
 */
export function warnOnClose(dirty: () => boolean): void {
  window.addEventListener("beforeunload", (e) => {
    if (!dirty()) return;
    e.preventDefault();
    e.returnValue = "";
  });
}

export async function fileExists(path: string): Promise<boolean> {
  if (isWeb) return web.fileExists(path);
  if (isTauri) { const inv = await invoke(); return inv("file_exists", { path }); }
  return browserFiles.has(path);
}

export async function openDialog(filters: FileFilter[] = DOC_FILTERS, multiple = false): Promise<string[] | null> {
  // Falls through to the <input type="file"> path when the browser has no picker (Firefox,
  // Safari): the document opens, but saving back to it needs a File System Access handle.
  if (isWeb && web.supported()) return web.openDialog(filters, multiple);
  if (isTauri) {
    const { open } = await import("@tauri-apps/plugin-dialog");
    const r = await open({ multiple, filters, title: "Open document" });
    if (!r) return null;
    return Array.isArray(r) ? r : [r];
  }
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.multiple = multiple;
    input.accept = filters.flatMap((f) => f.extensions.filter((e) => e !== "*").map((e) => "." + e)).join(",");
    input.onchange = () => {
      const files = Array.from(input.files || []);
      if (!files.length) return resolve(null);
      const paths = files.map((f) => { const p = "browser:" + f.name; browserFiles.set(p, f); return p; });
      resolve(paths);
    };
    input.click();
  });
}

export async function saveDialog(defaultPath: string | null, filters: FileFilter[], title = "Save document"): Promise<string | null> {
  if (isWeb && web.supported()) return web.saveDialog(defaultPath, filters);
  if (isTauri) {
    const { save } = await import("@tauri-apps/plugin-dialog");
    const r = await save({ defaultPath: defaultPath || undefined, filters, title });
    return r || null;
  }
  const name = prompt("Save as (file name)", defaultPath ? basename(defaultPath) : "document.docx");
  return name ? "browser:" + name : null;
}

export async function askYesNo(message: string, title = "OfficeMini"): Promise<boolean> {
  if (isTauri) {
    const { ask } = await import("@tauri-apps/plugin-dialog");
    return ask(message, { title, kind: "warning" });
  }
  return confirm(message);
}

/** Yes / No / Cancel. Returns "yes" | "no" | "cancel". */
export async function askSaveChanges(name: string): Promise<"yes" | "no" | "cancel"> {
  if (isTauri) {
    const { ask } = await import("@tauri-apps/plugin-dialog");
    const save = await ask(`Save changes to "${name}"?\n\nYour changes will be lost if you don't save them.`, {
      title: "OfficeMini", kind: "warning", okLabel: "Save", cancelLabel: "Don't Save",
    });
    return save ? "yes" : "no";
  }
  const r = confirm(`Save changes to "${name}"? OK = save, Cancel = discard`);
  return r ? "yes" : "no";
}

export async function showMessage(message: string, title = "OfficeMini", kind: "info" | "warning" | "error" = "info"): Promise<void> {
  if (isTauri) {
    const { message: msg } = await import("@tauri-apps/plugin-dialog");
    await msg(message, { title, kind });
    return;
  }
  alert(message);
}

// ---- Recovery copies --------------------------------------------------------

export interface FileInfo { name: string; path: string; size: number; mtime: number; }

export async function recoveryDir(): Promise<string | null> {
  if (isWeb) { try { return await web.recoveryDir(); } catch { return null; } }
  if (!isTauri) return null;
  try { const inv = await invoke(); return await inv("recovery_dir"); } catch { return null; }
}

export async function listFiles(dir: string): Promise<FileInfo[]> {
  if (isWeb) return web.listFiles(dir);
  if (!isTauri) return [];
  try { const inv = await invoke(); return await inv("list_files", { dir }); } catch { return []; }
}

export async function deleteFile(path: string): Promise<void> {
  if (isWeb) return web.deleteFile(path);
  if (!isTauri) return;
  try { const inv = await invoke(); await inv("delete_file", { path }); } catch { /* ignore */ }
}

/** Modification time (seconds) or null if the file does not exist. */
export async function fileMtime(path: string): Promise<number | null> {
  if (isWeb) return web.fileMtime(path);
  if (!isTauri) return null;
  try { const inv = await invoke(); return await inv("file_mtime", { path }); } catch { return null; }
}

let startFiles: Promise<string[]> | null = null;
/**
 * Files this window was started with. Only the first window has any: the others belong to the same
 * process and would open its files again. boot.ts asks as well as the editor, but the backend hands
 * out a file it got from the OS only once, so the answer is kept.
 */
export function cliArgs(): Promise<string[]> {
  if (!isTauri) return Promise.resolve([]);
  return startFiles ??= (async () => ((await appWindow())!.label === "main" ? (await invoke())("cli_args") : []))();
}

/** Files the OS handed to the running app (macOS Finder); paired with the `open-files` event. */
export async function takePendingOpens(): Promise<string[]> {
  if (!isTauri) return [];
  try { const inv = await invoke(); return await inv("take_pending_opens"); } catch { return []; }
}

/** Listen to an event the backend sends to this window (or to every window). */
export async function onBackendEvent<T = unknown>(name: string, cb: (payload: T) => void): Promise<void> {
  const w = await appWindow();
  if (!w) return;
  await w.listen<T>(name, (e) => cb(e.payload));
}

/**
 * Silent PDF export (Linux: WebKit print-to-file, Windows: WebView2 PrintToPdf). False when the
 * platform has no silent path (macOS, browser builds): the caller falls back to the print dialog.
 */
export function canExportPdfDirectly(): boolean {
  return isTauri && !/Mac/.test(navigator.platform);
}
export async function exportPdf(path: string, widthMm: number, heightMm: number): Promise<void> {
  const inv = await invoke();
  await inv("export_pdf", { path, widthMm, heightMm });
}

export async function openInNewWindow(path?: string): Promise<void> {
  // A file handle belongs to the tab that was granted it, so a new tab cannot be handed the
  // path: it opens empty and the document is picked there instead.
  if (isWeb) { const blank = /^new:(\w+)$/.exec(path || ""); window.open(location.pathname + (blank ? "?new=" + blank[1] : ""), "_blank"); return; }
  if (isTauri) { const inv = await invoke(); await inv("open_window", { path: path || null }); return; }
  window.open(location.pathname + (path ? "?file=" + encodeURIComponent(path) : ""), "_blank");
}

export async function openExternal(url: string): Promise<void> {
  if (isTauri) { const inv = await invoke(); await inv("open_external", { url }); return; }
  window.open(url, "_blank", "noopener");
}

/**
 * Follow a link found in the document at `base`: web and mail addresses, and documents named by their
 * place beside it. Other files (programs) are not opened. Returns what to tell the user when nothing opens.
 */
export async function followLink(target: string, base: string | null): Promise<string | null> {
  try {
    if (/^www\./i.test(target)) target = "https://" + target;
    if (/^(?!file:)[a-z][a-z\d+.-]+:/i.test(target)) { await openExternal(target); return null; }
    const file = decodeURIComponent(target.replace(/^file:\/*(?=[a-z]:)/i, "").replace(/^file:\/\//i, "").replace(/#.*$/, ""));
    const full = /^([a-z]:|[\\/])/i.test(file) ? file : base ? joinPath(dirname(base), file) : "";
    if (isTauri && full && LINKED.includes(extname(full)) && (await fileExists(full))) { await openInNewWindow(full); return null; }
    return "Cannot open " + target;
  } catch (e) { return String((e as Error)?.message || e); }
}
const LINKED = ["xlsx", "xlsm", "xltx", "xltm", "csv", "tsv", "txt", "docx", "md", "markdown"];

export interface Settings {
  recent?: string[];
  zoom?: number;
  view?: "page" | "continuous";
  showMarks?: boolean;
  theme?: "light" | "dark";
  findOptions?: { caseSensitive?: boolean; wholeWord?: boolean; regex?: boolean; preserveCase?: boolean };
  smartQuotes?: boolean;
  reading?: import("./ui/reading").ReadingSettings;   // Markdown reading theme and font
  autosave?: boolean;
  autoUpdate?: boolean;   // quiet update check at startup (default on)
  scrollSpeed?: number;   // wheel/touchpad scroll multiplier (default 2 on Linux, 1 elsewhere)
  sheetZoom?: number;     // Sheets editor zoom
  locale?: string;        // Sheets number/date locale: tr | us | eu | uk
  sheetFind?: { caseSensitive?: boolean; wholeCell?: boolean; regex?: boolean; formulas?: boolean; allSheets?: boolean; inSelection?: boolean };
}

/** CSS pixels per physical inch of the current monitor, or null when unknown. */
export async function cssPxPerInch(): Promise<number | null> {
  if (!isTauri) return null;
  try { const inv = await invoke(); const v = await inv("css_px_per_inch"); return typeof v === "number" ? v : null; } catch { return null; }
}

async function readSettings(): Promise<Settings> {
  const json = isTauri ? await (await invoke())("load_settings") : localStorage.getItem("officemini.settings") || "{}";
  return JSON.parse(json) || {};
}
let known: Record<string, unknown> = {};   // the settings as this window last read or wrote them
let savingSettings: Promise<void> = Promise.resolve();

export async function loadSettings(): Promise<Settings> {
  try { const s = await readSettings(); known = JSON.parse(JSON.stringify(s)); return s; } catch { return {}; }
}

/** Save what this window changed. The other windows have settings of their own (recent files above all), which must survive. */
export function saveSettings(s: Settings): Promise<void> {
  const mine: Record<string, any> = JSON.parse(JSON.stringify(s));
  return savingSettings = savingSettings.then(async () => {
    try {
      let next: Record<string, any>;
      try { next = await readSettings() as Record<string, any>; } catch { next = { ...known }; }
      const was = known as Record<string, any>;
      for (const k of new Set([...Object.keys(was), ...Object.keys(mine)])) {
        if (JSON.stringify(mine[k]) === JSON.stringify(was[k])) continue;
        if (k === "recent" && Array.isArray(next.recent)) {
          const old: string[] = was.recent || [], now: string[] = mine.recent || [];
          const added = now.filter((p, i) => !old.includes(p) || i === 0 && old[0] !== p), gone = old.filter((p) => !now.includes(p));
          next.recent = [...added, ...next.recent.filter((p: string) => !added.includes(p) && !gone.includes(p))].slice(0, 12);
        } else next[k] = mine[k];
      }
      known = mine;
      const json = JSON.stringify(next);
      if (isTauri) await (await invoke())("save_settings", { json });
      else localStorage.setItem("officemini.settings", json);
    } catch { /* ignore */ }
  });
}

// ---- Window control ---------------------------------------------------------

export async function appWindow() {
  if (!isTauri) return null;
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  return getCurrentWindow();
}

export async function setWindowTitle(title: string) {
  document.title = title;
  // Mirror the name into the custom titlebar (no OS titlebar with our own decorations).
  const dt = document.getElementById("doctitle");
  if (dt) dt.textContent = title.replace(/\s[–-]\s*OfficeMini\s*$/, "");
  const w = await appWindow();
  if (w) await w.setTitle(title);
}

/** macOS native menu bar: hand the serialized menu model to Rust to render (see native-menu.ts). */
export async function setAppMenu(menus: unknown): Promise<void> {
  if (!isTauri) return;
  try { const inv = await invoke(); await inv("set_app_menu", { menus }); } catch { /* menu is a convenience; ignore */ }
}

export async function showWindow() {
  const w = await appWindow();
  if (w) { await w.show(); await w.setFocus(); }
}

export async function closeWindow() {
  const w = await appWindow();
  if (w) await w.destroy();
  else window.close();
}

// Alt+F4 reaches the page before the window manager closes the window, and it is the only
// way to tell that gesture from the title bar's X (both arrive as the same close request).
let altF4At = 0;
if (typeof window !== "undefined") {
  window.addEventListener("keydown", (e) => { if (e.key === "F4" && e.altKey) altF4At = Date.now(); }, true);
}

/** True when the close request now being handled came from Alt+F4. */
export function closeWasAltF4(): boolean { return Date.now() - altF4At < 2000; }

/** Register a close-request handler; return false from the callback to keep the window open. */
export async function onCloseRequested(handler: () => Promise<boolean>) {
  const w = await appWindow();
  if (!w) {
    window.addEventListener("beforeunload", (e) => { /* browser: nothing reliable */ void e; });
    return;
  }
  await w.onCloseRequested(async (event) => {
    event.preventDefault();
    if (await handler()) await w.destroy();
  });
}

/** Files dropped on the window (Tauri) -> callback with paths. */
export async function onFileDrop(cb: (paths: string[]) => void, hover?: (over: boolean) => void) {
  if (isWeb) { web.onFileDrop(cb, hover); return; }
  const w = await appWindow();
  if (!w) return;
  await w.onDragDropEvent((event) => {
    const p = event.payload as any;
    if (p.type === "enter" || p.type === "over") hover?.(true);
    else if (p.type === "leave") hover?.(false);
    else if (p.type === "drop") { hover?.(false); if (p.paths?.length) cb(p.paths); }
  });
}

export function toggleFullscreen() {
  appWindow().then(async (w) => {
    if (!w) { if (document.fullscreenElement) document.exitFullscreen(); else document.documentElement.requestFullscreen(); return; }
    const fs = await w.isFullscreen();
    await w.setFullscreen(!fs);
  });
}
