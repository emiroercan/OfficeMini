// What can be done with the pictures on a sheet: insert, paste, copy, delete, nudge, menu. The drawing
// part itself is read and written in drawings.ts.
import * as F from "../files";
import { showMenu } from "../ui/widgets";
import { imageSize } from "../docx/images";
import { mimeForExt } from "../docx/zip";
import { Workbook, Sheet } from "./model";
import { Entry } from "./edit";
import { Grid } from "./grid";
import { Shape, Box, shapesOf, addPicture, removeShape, placeShape, orderShape, pictureOf, Placement } from "./drawings";

export interface PictureHost {
  wb(): Workbook; sheet(): Sheet; grid(): Grid;
  /** Run a change as one undo step and redraw. */
  apply(entry: () => Entry): void;
  flash(msg: string): void;
  mod: string;
}
export const PICTURE_TYPES = ["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"];
/** Excel shows these; anything else is turned into a PNG. */
const KEPT = ["png", "jpg", "jpeg", "gif", "bmp"];
const extOf = (mime: string) => ({ "image/jpeg": "jpeg", "image/svg+xml": "svg" } as Record<string, string>)[mime] || mime.replace(/^image\//, "");

export function pictureTools(host: PictureHost) {
  /** The picture last copied here: pasted with its crop and in its size as long as the clipboard still holds it. */
  let copied: { shape: Shape; bytes: Uint8Array; ext: string; w: number; h: number; pw: number; ph: number; n: number } | null = null;
  const picked = (): Shape | null => { const i = host.grid().picked; return i === null ? null : shapesOf(host.wb(), host.sheet())[i] || null; };

  async function insert(bytes: Uint8Array, ext: string, name = "") {
    ext = ext.toLowerCase();
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mimeForExt(ext) }));
    try {
      let { w, h } = await imageSize(url);
      const g = host.grid(), wb = host.wb(), s = host.sheet();
      let like: Shape | null = null, box: Box | null = null, label = "Insert picture";
      if (copied && !name && copied.pw === w && copied.ph === h) {
        const c = copied; copied.n++;
        bytes = c.bytes; ext = c.ext; like = c.shape; w = c.w; h = c.h; label = "Paste picture";
        const b = g.objectBox(c.shape), a = g.selection.active, cell = g.boxOf(a.r, a.c), z = g.zoom, near = cell.x < b.x + b.w && cell.x + cell.w > b.x && cell.y < b.y + b.h && cell.y + cell.h > b.y;
        if (near && shapesOf(wb, s).includes(c.shape)) box = { x: b.x + 16 * c.n * z, y: b.y + 16 * c.n * z, w: w * z, h: h * z };
      } else {
        const f = Math.min(1, 640 / w, 640 / h); w *= f; h *= f;
        if (!KEPT.includes(ext)) { bytes = await toPng(url, w, h); ext = "png"; }
      }
      if (!box) { const a = g.selection.active, c = g.boxOf(a.r, a.c), z = g.zoom; box = { x: c.x + 2 * z, y: c.y + 2 * z, w: w * z, h: h * z }; }
      g.ensureBox(box);
      host.apply(() => addPicture(wb, s, bytes, ext, g.placement(box!), name, label, like));
      g.pick(shapesOf(wb, s).length - 1);
      if (wb.kind === "csv") host.flash("A CSV file cannot hold pictures: save as .xlsx to keep this one");
    } catch (e) { console.warn("picture", e); host.flash("This picture cannot be read"); } finally { URL.revokeObjectURL(url); }
  }
  async function toPng(url: string, w: number, h: number): Promise<Uint8Array> {
    const img = new Image(); await new Promise((ok, no) => { img.onload = ok; img.onerror = no; img.src = url; });
    return pngOf(img, 0, 0, img.naturalWidth || w, img.naturalHeight || h, Math.max(w * 2, Math.min(4096, img.naturalWidth || 0)));
  }
  async function pngOf(img: CanvasImageSource, x: number, y: number, w: number, h: number, width: number): Promise<Uint8Array> {
    const c = document.createElement("canvas"); c.width = Math.max(1, Math.round(width)); c.height = Math.max(1, Math.round((h * width) / w));
    c.getContext("2d")!.drawImage(img, x, y, w, h, 0, 0, c.width, c.height);
    // toBlob() waits for an idle moment, up to a second; this is done at once.
    return Uint8Array.from(atob(c.toDataURL("image/png").split(",")[1]), (ch) => ch.charCodeAt(0));
  }

  async function insertFromFile() {
    const paths = await F.openDialog([{ name: "Pictures", extensions: PICTURE_TYPES }]);
    if (paths?.[0]) await insertPath(paths[0]);
  }
  const insertPath = async (path: string) => insert(await F.readFile(path), F.extname(path) || "png", F.basename(path));
  /** A picture on the clipboard, when that is all there is on it. Returns whether it was taken. */
  function pasteFrom(cd: DataTransfer): boolean {
    const file = Array.from(cd.files).find((f) => f.type.startsWith("image/")), html = cd.getData("text/html");
    if (!file || cd.getData("text/plain").trim() || /<(table|td)\b/i.test(html)) return false;
    void file.arrayBuffer().then((b) => insert(new Uint8Array(b), extOf(file.type)));
    return true;
  }
  async function pasteItems(items: ClipboardItem[]): Promise<boolean> {
    for (const it of items) {
      const type = it.types.find((t) => t.startsWith("image/"));
      if (!type || it.types.includes("text/plain")) continue;
      const b = await (await it.getType(type)).arrayBuffer(); await insert(new Uint8Array(b), extOf(type)); return true;
    }
    return false;
  }

  /** Copy the selected picture, as it is seen, to the clipboard. */
  function copy(cut = false) {
    const s = picked(), wb = host.wb(), i = host.grid().picked;
    if (!s || i === null) return;
    const l = s.kind === "picture" && s.media ? pictureOf(wb, s.media, () => {}) : null, bytes = s.media ? wb.pkg.get(s.media) : undefined;
    if (!l?.ok || !bytes) { host.flash("Only pictures can be copied"); return; }
    const g = host.grid(), b = g.objectBox(s), c = s.crop || { l: 0, t: 0, r: 0, b: 0 }, W = l.img.naturalWidth || 300, H = l.img.naturalHeight || 150, w = W * (1 - c.l - c.r), h = H * (1 - c.t - c.b);
    const png = pngOf(l.img, W * c.l, H * c.t, w, h, w), size = { pw: Math.round(w), ph: Math.max(1, Math.round((h * Math.round(w)) / w)) };
    copied = { shape: s, bytes, ext: s.media!.split(".").pop()!.toLowerCase(), w: b.w / g.zoom, h: b.h / g.zoom, ...size, n: 0 };
    const blob = png.then((p) => new Blob([p as BlobPart], { type: "image/png" })), done = () => host.flash(cut ? "Cut" : "Copied"), failed = (e: unknown) => { console.warn("clipboard", e); host.flash("The picture could not be copied"); };
    // Safari's engine only allows a write that begins with the key press, with the picture to follow;
    // in Chromium one that begins inside the copy event never ends.
    if (/Safari/.test(navigator.userAgent) && !/Chrom/.test(navigator.userAgent)) navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]).then(done, failed);
    else blob.then((b) => navigator.clipboard.write([new ClipboardItem({ "image/png": b })])).then(done, failed);
    if (cut) remove("Cut picture");
  }
  function remove(label = "Delete picture") {
    const i = host.grid().picked, s = picked(); if (i === null || !s) return;
    host.grid().pick(null);
    host.apply(() => removeShape(host.wb(), host.sheet(), i, s.kind === "picture" ? label : s.kind === "chart" ? "Delete chart" : "Delete shape"));
  }
  const place = (i: number, p: Placement, label?: string) => host.apply(() => placeShape(host.wb(), host.sheet(), i, p, label));
  function nudge(dx: number, dy: number) {
    const i = host.grid().picked, s = picked(); if (i === null || !s) return;
    const g = host.grid(), b = g.objectBox(s), z = g.zoom; place(i, g.placement({ ...b, x: Math.max(0, b.x + dx * z), y: Math.max(0, b.y + dy * z) }));
  }
  function originalSize() {
    const i = host.grid().picked, s = picked(), l = s?.media ? pictureOf(host.wb(), s.media, () => {}) : null; if (i === null || !s || !l?.ok) return;
    const g = host.grid(), b = g.objectBox(s), z = g.zoom, c = s.crop || { l: 0, t: 0, r: 0, b: 0 }; place(i, g.placement({ ...b, w: l.img.naturalWidth * (1 - c.l - c.r) * z, h: l.img.naturalHeight * (1 - c.t - c.b) * z }), "Original size");
  }
  function order(front: boolean) {
    const i = host.grid().picked; if (i === null) return;
    host.apply(() => orderShape(host.wb(), host.sheet(), i, front));
    host.grid().pick(front ? shapesOf(host.wb(), host.sheet()).length - 1 : 0);
  }
  async function saveAs() {
    const s = picked(), bytes = s?.media ? host.wb().pkg.get(s.media) : undefined; if (!s?.media || !bytes) return;
    const ext = s.media.split(".").pop()!, to = await F.saveDialog((s.name || "Picture") + "." + ext, [{ name: "Picture", extensions: [ext] }], "Save picture");
    if (to) { await F.writeFile(to, bytes); host.flash("Saved " + F.basename(to)); }
  }

  function menu(at: { x: number; y: number }) {
    const s = picked(); if (!s) return;
    const pic = s.kind === "picture";
    showMenu(at, [
      ...(pic ? [{ label: "Cut", key: `${host.mod}+X`, action: () => copy(true) }, { label: "Copy", key: `${host.mod}+C`, action: () => copy() }] : []),
      { label: "Delete", key: "Delete", action: () => remove() },
      { sep: true },
      ...(pic ? [{ label: "Original size", action: originalSize }] : []),
      { label: "Bring to front", action: () => order(true) },
      { label: "Send to back", action: () => order(false) },
      ...(pic ? [{ sep: true }, { label: "Save picture as…", action: () => { void saveAs(); } }] : []),
    ]);
  }
  /** Keys while a picture is selected. Returns whether the key was one of them. */
  function keydown(e: KeyboardEvent): boolean {
    if (!picked()) return false;
    const mod = e.ctrlKey || e.metaKey, step = mod ? 1 : 10;
    if (e.key === "Delete" || e.key === "Backspace") remove();
    else if (e.key === "Escape") host.grid().pick(null);
    else if (e.key.startsWith("Arrow") && !e.altKey) nudge(e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0, e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0);
    else return false;
    e.preventDefault();
    return true;
  }
  return { insertFromFile, insertPath, insert, pasteFrom, pasteItems, copy, remove, place, menu, keydown, picked };
}
