// Canvas grid: virtualised rendering of a worksheet with frozen panes, native
// scrolling (a spacer element gives the scrollbars), selection, hit-testing,
// column/row resizing and the fill handle. Editing lives in app.ts.
import { Sheet, Workbook, Range, Cell, key, colName, colWidthChars, colHidden, charsToPx, rowHeightPx, mergeAt, inRange, normRange, Hyperlink, MAXC, MAXR, isError } from "./model";
import { StyleResolver, CellStyle } from "./render-style";
import { fontFamilyCss } from "./render-style";
import { subtractRange } from "./sqref";
import { hasList } from "./validation";
import { CondFormats, iconOf } from "./condformat";
import { notesOf } from "./notes";
import { Shape, Box, Corner, Placement, shapesOf, paintShape, paintPicture, pictureOf, cellPicture } from "./drawings";

export type Hit =
  | { type: "cell"; r: number; c: number }
  | { type: "colHeader"; c: number }
  | { type: "rowHeader"; r: number }
  | { type: "corner" }
  | { type: "colResize"; c: number }
  | { type: "rowResize"; r: number }
  | { type: "fillHandle"; r: number; c: number }
  | { type: "filterBtn"; c: number; r: number }
  | { type: "listBtn"; c: number; r: number }
  | { type: "object"; i: number; grip: Grip }
  | { type: "outside" };
/** What of a picture is held: the picture itself, or one of the eight squares round it. */
export type Grip = "move" | "n" | "s" | "e" | "w" | "ne" | "nw" | "se" | "sw";

export interface GridEvents {
  onSelect(): void;
  onEdit(seed: string | null): void;
  onContextMenu(e: MouseEvent, hit: Hit): void;
  onColResize(c: number, widthPx: number, all: number[]): void;
  onRowResize(r: number, heightPx: number, all: number[]): void;
  onAutoFit(kind: "col" | "row", index: number): void;
  onFill(src: Range, dst: Range): void;
  onLink(hl: Hyperlink): void;
  onFilterButton(c: number, r: number, x: number, y: number): void;
  /** The arrow of a cell with a drop-down list. */
  onListButton(r: number, c: number): void;
  /** The mouse came over another cell, or (null) left the cells. */
  onHover(at: { r: number; c: number } | null): void;
  onMoveRange(src: Range, dst: Range, copy: boolean): void;
  /** Drag a column/row header to reorder: move block [from1..from2] to before index `before`. */
  onMoveHeader(axis: "row" | "col", from1: number, from2: number, before: number): void;
  /** A picture was dragged to another place or size. */
  onPlaceObject(i: number, p: Placement): void;
}

export interface Selection { ranges: Range[]; active: { r: number; c: number }; anchor: { r: number; c: number }; }

interface Colors { paper: string; text: string; grid: string; headerBg: string; headerText: string; headerSel: string; accent: string; selFill: string; frozenLine: string; }

const HEADER_W = 46, HEADER_H = 22, FILL_HANDLE = 6, RESIZE_ZONE = 5;
/**
 * A sheet with nothing in it is 1000 rows by 26 columns, the way Sheets starts one: the
 * scrollbars then mean something instead of running to row 1048576. A sheet that holds more
 * than that is as big as its data, and moving the selection past the edge grows it.
 */
const DEFAULT_ROWS = 1000, DEFAULT_COLS = 26;
/** Smallest filter button we still draw, so tiny header cells keep a visible one. */
const FILTER_BTN_MIN = 9;
/**
 * A press on a column or row border has to move this far before it is a resize. Less is a
 * click - typically the first half of a double-click to autofit - and committing it pushed an
 * undo entry and marked the file dirty for a 1px wobble.
 */
const RESIZE_SLOP = 3;
/** Second press on the same border within this long is a double-click (Windows' default). */
const DOUBLE_PRESS_MS = 500;

/** The eight squares round a selected picture. */
function grips(b: Box): [Grip, number, number][] {
  const mx = b.x + b.w / 2, my = b.y + b.h / 2, r = b.x + b.w, d = b.y + b.h;
  return [["nw", b.x, b.y], ["n", mx, b.y], ["ne", r, b.y], ["e", r, my], ["se", r, d], ["s", mx, d], ["sw", b.x, d], ["w", b.x, my]];
}

export class Grid {
  host: HTMLElement;
  private spacer: HTMLElement;
  private canvas: HTMLCanvasElement;
  private ctx: CanvasRenderingContext2D;
  wb: Workbook;
  private sheetIndex = 0;
  styles: StyleResolver;
  ev: GridEvents;
  zoom = 1;
  selection: Selection = { ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }], active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 } };
  highlights: { range: Range; color: string; sheet?: string }[] = [];
  private colX: number[] = [];   // prefix sums (px, zoomed) for columns 0..ncols
  private rowY: number[] = [];   // prefix sums for rows 0..nrows
  private ncols = 30;
  private nrows = 200;
  private raf = 0;
  private colors!: Colors;
  private fontCache = new Map<string, string>();
  private textCache = new WeakMap<Cell, { key: string; text: string; color: string | null; align: string | null }>();
  private drag: null | { kind: "select" | "col" | "row" | "resizeCol" | "resizeRow" | "fill" | "move" | "moveCol" | "moveRow" | "deselect" | "object"; start: { r: number; c: number }; obj?: { i: number; grip: Grip; x: number; y: number; box: Box; now: Box | null }; additive?: boolean; index?: number; startPos?: number; startSize?: number; fillTarget?: Range; moveTarget?: Range; moveCopy?: boolean; moveFrom?: [number, number]; headerBefore?: number; moved?: boolean; base?: Range[] } = null;
  /** While dragging a header to reorder: the axis and the boundary the block would drop before. */
  private moveIndicator: { axis: "row" | "col"; before: number } | null = null;
  private autoScroll = 0;
  private resizeObserver: ResizeObserver;
  private dpr = 1;
  private fitCache = new Map<string, number>();
  hidePageBreaks = true;
  pageBreaks: { rows: number[]; cols: number[] } | null = null;
  /** Range last copied/cut: drawn with a marching dashed outline until Esc / paste. */
  clipRange: Range | null = null;
  /** The picture or shape that is selected, by its place among those of the sheet. */
  picked: number | null = null;
  /** Show formula text instead of values. */
  showFormulas = false;
  /** Columns with an active filter get a filled funnel. */
  filteredCols: (c: number) => boolean = () => false;

  constructor(host: HTMLElement, wb: Workbook, styles: StyleResolver, ev: GridEvents) {
    this.host = host; this.wb = wb; this.styles = styles; this.ev = ev;
    host.classList.add("sheet-host");
    host.innerHTML = "";
    this.spacer = document.createElement("div");
    this.spacer.className = "sheet-spacer";
    this.canvas = document.createElement("canvas");
    this.canvas.className = "sheet-canvas";
    host.append(this.spacer, this.canvas);
    this.ctx = this.canvas.getContext("2d", { alpha: false })!;
    this.readColors();
    host.addEventListener("scroll", () => this.schedule(), { passive: true });
    this.resizeObserver = new ResizeObserver(() => { this.resizeCanvas(); this.schedule(); });
    this.resizeObserver.observe(host);
    this.canvas.addEventListener("mousedown", (e) => this.onMouseDown(e));
    this.canvas.addEventListener("mousemove", (e) => this.onMouseMove(e));
    this.canvas.addEventListener("mouseleave", () => this.hover(null));
    this.canvas.addEventListener("dblclick", (e) => this.onDblClick(e));
    this.canvas.addEventListener("contextmenu", (e) => { e.preventDefault(); const hit = this.hitTest(e); if (hit.type === "cell" && !this.isSelected(hit.r, hit.c)) { this.setActive(hit.r, hit.c); } this.ev.onContextMenu(e, hit); });
    window.addEventListener("mouseup", (e) => this.onMouseUp(e));
    window.addEventListener("mousemove", (e) => { if (this.drag) this.onMouseMove(e); });
    this.setSheet(wb.active);
  }

  destroy() { this.resizeObserver.disconnect(); cancelAnimationFrame(this.raf); }

  readColors() {
    const cs = getComputedStyle(document.documentElement);
    const v = (n: string, d: string) => cs.getPropertyValue(n).trim() || d;
    const dark = document.documentElement.getAttribute("data-theme") === "dark";
    this.colors = {
      paper: v("--paper", "#ffffff"), text: v("--paper-text", "#000000"), grid: dark ? "#34353a" : "#ededf0",
      headerBg: v("--ui-bg", "#f6f6f7"), headerText: v("--ui-muted", "#6b6b73"), headerSel: dark ? "#33405f" : "#d3e3fd", accent: v("--ui-accent", "#2f6fed"),
      selFill: dark ? "rgba(109,156,255,.18)" : "rgba(47,111,237,.12)", frozenLine: dark ? "#6b6f7a" : "#9aa0a6",
    };
    this.fontCache.clear();
    this.textCache = new WeakMap();
  }

  sheet(): Sheet { return this.wb.sheets[this.sheetIndex]; }
  sheetIdx(): number { return this.sheetIndex; }

  setSheet(i: number) {
    this.sheetIndex = Math.max(0, Math.min(i, this.wb.sheets.length - 1));
    this.picked = null;
    const s = this.sheet();
    this.textCache = new WeakMap();
    this.fitCache.clear();
    this.ncols = 0; this.nrows = 0;
    this.cursorExt = null;
    this.layout();
    this.selection = { ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }], active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 } };
    if (s.view.active) { const m = /^([A-Z]+)(\d+)$/.exec(s.view.active); if (m) { const c = colIndexOf(m[1]), r = parseInt(m[2], 10) - 1; this.selection = { ranges: [{ r1: r, c1: c, r2: r, c2: c }], active: { r, c }, anchor: { r, c } }; } }
    this.host.scrollTop = 0; this.host.scrollLeft = 0;
    this.ensureVisible(this.selection.active.r, this.selection.active.c);
    this.schedule();
    this.ev.onSelect();
  }

  // ---- layout ---------------------------------------------------------------

  /** Rows without an explicit height that contain wrapped / multi-line text get an automatic height (like Excel). */
  private autoHeights = new Map<number, number>();
  private autoSheet: Sheet | null = null;
  private autoStyleVersion = -1;
  private autoWrapIdx = new Set<number>();
  /**
   * Full scan when the sheet or the style table changed (cheap per cell, but 800k-cell sheets take
   * ~50 ms), otherwise only the rows edited since the last measurement are re-measured.
   */
  private computeAutoHeights() {
    const s = this.sheet();
    const st = this.wb.styles;
    const full = this.autoSheet !== s || this.autoStyleVersion !== this.styles.version;
    if (full) {
      this.autoHeights.clear();
      this.autoSheet = s; this.autoStyleVersion = this.styles.version;
      const wrapIdx = new Set<number>();
      st.xfs.forEach((xf, i) => { if (xf.alignment?.wrapText) wrapIdx.add(i); });
      this.autoWrapIdx = wrapIdx;
      const rows = new Set<number>();
      for (const [k, cell] of s.cells) {
        const v = cell.v;
        if (v === null) continue;
        if (!wrapIdx.has(cell.s) && !(typeof v === "string" && v.length > 1 && v.indexOf("\n") >= 0)) continue;
        const r = Math.floor(k / MAXC);
        const ri = s.rows.get(r);
        if (ri && (ri.height !== undefined || ri.hidden)) continue;
        rows.add(r);
        if (rows.size > 20000) break; // pathological sheets: leave the rest at default height
      }
      for (const r of rows) { const h = this.measureRow(r); if (h > rowHeightPx(s, r)) this.autoHeights.set(r, h); }
      s.dirtyRows.clear();
      return;
    }
    if (!s.dirtyRows.size) return;
    for (const r of s.dirtyRows) {
      this.autoHeights.delete(r);
      const ri = s.rows.get(r);
      if (ri && (ri.height !== undefined || ri.hidden)) continue;
      let needs = false;
      for (let c = 0; c <= s.maxCol && !needs; c++) { const cell = s.cells.get(key(r, c)); if (cell && cell.v !== null && (this.autoWrapIdx.has(cell.s) || (typeof cell.v === "string" && cell.v.indexOf("\n") >= 0))) needs = true; }
      if (!needs) continue;
      const h = this.measureRow(r);
      if (h > rowHeightPx(s, r)) this.autoHeights.set(r, h);
    }
    s.dirtyRows.clear();
  }
  /** Unzoomed row height honouring hidden rows, filters and automatic heights. */
  rowH(r: number): number {
    const s = this.sheet();
    const base = rowHeightPx(s, r);
    if (base === 0) return 0;
    const auto = this.autoHeights.get(r);
    return auto !== undefined && s.rows.get(r)?.height === undefined ? auto : base;
  }

  /** Recompute prefix sums; call after any size/visibility change. */
  layout() {
    const s = this.sheet();
    // keep any extent already grown (an edit must not snap the view back), reset by setSheet
    this.ncols = Math.min(MAXC, Math.max(this.ncols, s.maxCol + 1, DEFAULT_COLS));
    this.nrows = Math.min(MAXR, Math.max(this.nrows, s.maxRow + 1, DEFAULT_ROWS));
    for (const { anchor: a } of shapesOf(this.wb, s)) {   // pictures below or beside the data can be scrolled to
      const end = a.to || (a.from && a.size ? { c: a.from.c + Math.ceil(a.size.w / 64), r: a.from.r + Math.ceil(a.size.h / 20) } : null);
      if (end) { this.ncols = Math.min(MAXC, Math.max(this.ncols, end.c + 2)); this.nrows = Math.min(MAXR, Math.max(this.nrows, end.r + 2)); }
    }
    const z = this.zoom;
    const cx: number[] = [0];
    for (let c = 0; c < this.ncols; c++) cx.push(cx[c] + (colHidden(s, c) ? 0 : Math.round(charsToPx(colWidthChars(s, c)) * z)));
    this.colX = cx;
    this.computeAutoHeights();
    const ry: number[] = [0];
    for (let r = 0; r < this.nrows; r++) ry.push(ry[r] + Math.round(this.rowH(r) * z));
    this.rowY = ry;
    this.spacer.style.width = (this.colX[this.ncols] + HEADER_W * z) + "px";
    this.spacer.style.height = (this.rowY[this.nrows] + HEADER_H * z) + "px";
  }

  /** Rows and columns the sheet currently reaches; the scroll area is exactly this big. */
  extent(): { rows: number; cols: number } { return { rows: this.nrows, cols: this.ncols }; }

  /**
   * Grow the sheet so (r, c) is inside it. Moving the selection past the last row or column
   * is what adds more - scrolling does not, or the sheet would creep outwards on its own.
   */
  ensureExtent(r: number, c: number) {
    const rows = Math.min(MAXR, Math.max(this.nrows, r + 1));
    const cols = Math.min(MAXC, Math.max(this.ncols, c + 1));
    if (rows === this.nrows && cols === this.ncols) return;
    this.nrows = rows; this.ncols = cols;
    this.layout();
  }

  colWidthPx(c: number): number { return c < this.ncols ? this.colX[c + 1] - this.colX[c] : Math.round(charsToPx(this.sheet().defaultColWidth) * this.zoom); }
  rowHeightPxZ(r: number): number { return r < this.nrows ? this.rowY[r + 1] - this.rowY[r] : Math.round(this.rowH(r) * this.zoom); }
  private colStart(c: number): number { return c < this.colX.length ? this.colX[Math.min(c, this.ncols)] : this.colX[this.ncols] + (c - this.ncols) * this.colWidthPx(c); }
  private rowStart(r: number): number { return r < this.rowY.length ? this.rowY[Math.min(r, this.nrows)] : this.rowY[this.nrows] + (r - this.nrows) * this.rowHeightPxZ(r); }

  private frozenRows(): number { return this.sheet().freeze?.rows || 0; }
  private frozenCols(): number { return this.sheet().freeze?.cols || 0; }
  private frozenW(): number { return this.colStart(this.frozenCols()); }
  private frozenH(): number { return this.rowStart(this.frozenRows()); }

  /** Row index at a y position in the scrollable content (px from top of all rows). */
  private rowIndexAt(y: number): number {
    const ry = this.rowY;
    let lo = 0, hi = this.nrows;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (ry[mid + 1] <= y) lo = mid + 1; else hi = mid; }
    return lo;
  }
  private colIndexAt(x: number): number {
    const cx = this.colX;
    let lo = 0, hi = this.ncols;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (cx[mid + 1] <= x) lo = mid + 1; else hi = mid; }
    return lo;
  }

  private resizeCanvas() {
    this.dpr = window.devicePixelRatio || 1;
    const w = this.host.clientWidth, h = this.host.clientHeight;
    this.canvas.width = Math.max(1, Math.round(w * this.dpr));
    this.canvas.height = Math.max(1, Math.round(h * this.dpr));
    this.canvas.style.width = w + "px";
    this.canvas.style.height = h + "px";
  }

  schedule() { if (!this.raf) this.raf = requestAnimationFrame(() => { this.raf = 0; this.render(); }); }
  /**
   * Content changed: re-measure and repaint. The rendered-text cache is deliberately kept.
   * It is a WeakMap keyed by the Cell object, and every edit path replaces cells rather than
   * mutating them (recalcAll included), so a changed cell simply has no entry; a style, format
   * or locale change bumps styles.version, which every entry's key carries; a theme change
   * clears the map in readColors. Throwing it away here made every keystroke repaint from
   * scratch - 12 ms instead of 1.6 ms on a 350-row sheet, which is what made editing drag.
   */
  invalidate() { this.looks?.clear(); this.fitCache.clear(); this.layout(); this.schedule(); }

  // ---- geometry helpers ------------------------------------------------------

  /** Rectangle of a cell in canvas (host client) coordinates, honouring frozen panes. */
  cellRect(r: number, c: number): { x: number; y: number; w: number; h: number; visible: boolean } {
    const z = this.zoom, hw = HEADER_W * z, hh = HEADER_H * z;
    const fr = this.frozenRows(), fc = this.frozenCols();
    const st = this.host.scrollTop, sl = this.host.scrollLeft;
    const x = c < fc ? hw + this.colStart(c) : hw + this.colStart(c) - sl;
    const y = r < fr ? hh + this.rowStart(r) : hh + this.rowStart(r) - st;
    const w = this.colWidthPx(c), h = this.rowHeightPxZ(r);
    const visible = x + w > hw && y + h > hh && x < this.host.clientWidth && y < this.host.clientHeight && (c >= fc ? x >= hw + this.frozenW() - 1 : true) && (r >= fr ? y >= hh + this.frozenH() - 1 : true);
    return { x, y, w, h, visible };
  }

  rangeRect(rg: Range) {
    const a = this.cellRect(rg.r1, rg.c1), b = this.cellRect(rg.r2, rg.c2);
    return { x: a.x, y: a.y, w: b.x + b.w - a.x, h: b.y + b.h - a.y };
  }

  ensureVisible(r: number, c: number) {
    const z = this.zoom;
    const fr = this.frozenRows(), fc = this.frozenCols();
    const viewW = this.host.clientWidth - HEADER_W * z, viewH = this.host.clientHeight - HEADER_H * z;
    if (c >= fc) {
      const x0 = this.colStart(c) - this.frozenW(), x1 = x0 + this.colWidthPx(c);
      const sl = this.host.scrollLeft;
      const avail = viewW - this.frozenW();
      if (x0 < sl) this.host.scrollLeft = x0;
      else if (x1 > sl + avail) this.host.scrollLeft = Math.max(0, x1 - avail);
    }
    if (r >= fr) {
      const y0 = this.rowStart(r) - this.frozenH(), y1 = y0 + this.rowHeightPxZ(r);
      const st = this.host.scrollTop;
      const avail = viewH - this.frozenH();
      if (y0 < st) this.host.scrollTop = y0;
      else if (y1 > st + avail) this.host.scrollTop = Math.max(0, y1 - avail);
    }
  }

  /** `cells`: look through what lies over the cells. */
  hitTest(e: MouseEvent, cells = false): Hit {
    const rect = this.canvas.getBoundingClientRect();
    const px = e.clientX - rect.left, py = e.clientY - rect.top;
    return (!cells && this.objectAt(px, py)) || this.hitAt(px, py);
  }

  // ---- pictures and shapes -------------------------------------------------------

  /** A point of the canvas in the coordinates of the whole sheet (px at the current zoom). */
  private contentAt(px: number, py: number): { x: number; y: number } {
    const x = px - HEADER_W * this.zoom, y = py - HEADER_H * this.zoom;
    return { x: x < this.frozenW() ? x : x + this.host.scrollLeft, y: y < this.frozenH() ? y : y + this.host.scrollTop };
  }
  /** Where a shape stands, in the same coordinates. */
  objectBox(s: Shape): Box {
    const z = this.zoom, { from, to, pos, size } = s.anchor;
    const at = (k: Corner) => ({ x: this.colStart(k.c) + Math.min(k.dx * z, this.colWidthPx(k.c)), y: this.rowStart(k.r) + Math.min(k.dy * z, this.rowHeightPxZ(k.r)) });
    const a = from ? at(from) : { x: (pos?.x || 0) * z, y: (pos?.y || 0) * z };
    if (to) { const b = at(to); return { ...a, w: Math.max(0, b.x - a.x), h: Math.max(0, b.y - a.y) }; }
    return { ...a, w: (size?.w || 0) * z, h: (size?.h || 0) * z };
  }
  /** The cells under a box, as the file wants them. */
  placement(b: Box): Placement {
    const z = this.zoom, at = (x: number, y: number): Corner => { const c = this.colIndexAt(x), r = this.rowIndexAt(y); return { c, dx: Math.max(0, x - this.colStart(c)) / z, r, dy: Math.max(0, y - this.rowStart(r)) / z }; };
    return { from: at(b.x, b.y), to: at(b.x + b.w, b.y + b.h), w: b.w / z, h: b.h / z, x: b.x / z, y: b.y / z };
  }
  /** Box of a cell in the coordinates of the whole sheet. */
  boxOf(r: number, c: number): Box { return { x: this.colStart(c), y: this.rowStart(r), w: this.colWidthPx(c), h: this.rowHeightPxZ(r) }; }
  /** Room for something that reaches beyond the rows and columns there are. */
  ensureBox(b: Box) {
    const { rows, cols } = this.extent(), x = b.x + b.w - this.colStart(cols), y = b.y + b.h - this.rowStart(rows);
    if (x > 0 || y > 0) this.ensureExtent(rows - 1 + Math.max(0, Math.ceil(y / Math.max(8, this.rowHeightPxZ(rows)))), cols - 1 + Math.max(0, Math.ceil(x / Math.max(8, this.colWidthPx(cols)))));
  }
  private objectAt(px: number, py: number): Hit | null {
    if (px < HEADER_W * this.zoom || py < HEADER_H * this.zoom || px > this.host.clientWidth || py > this.host.clientHeight) return null;
    const shapes = shapesOf(this.wb, this.sheet());
    if (!shapes.length) return null;
    const p = this.contentAt(px, py), d = 5;
    if (this.picked !== null && shapes[this.picked]) {
      for (const [grip, x, y] of grips(this.objectBox(shapes[this.picked]))) if (Math.abs(p.x - x) <= d && Math.abs(p.y - y) <= d) return { type: "object", i: this.picked, grip };
    }
    for (let i = shapes.length - 1; i >= 0; i--) {
      const b = this.objectBox(shapes[i]), t = shapes[i].kind === "shape" ? 3 : 0;   // a line has no height to hit
      if (p.x >= b.x - t && p.x <= b.x + b.w + t && p.y >= b.y - t && p.y <= b.y + b.h + t && (b.w > 0 || b.h > 0)) return { type: "object", i, grip: "move" };
    }
    return null;
  }
  pick(i: number | null) { if (this.picked === i) return; this.picked = i; this.schedule(); this.ev.onSelect(); }
  private dragObject(e: MouseEvent, px: number, py: number) {
    const o = this.drag!.obj!, p = this.contentAt(px, py), g = o.grip, b = o.box;
    let dx = p.x - o.x, dy = p.y - o.y;
    if (!o.now && Math.abs(dx) < 3 && Math.abs(dy) < 3) return;
    if (g === "move") { if (e.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; } o.now = { x: Math.max(0, b.x + dx), y: Math.max(0, b.y + dy), w: b.w, h: b.h }; }
    else {
      const min = 6 * this.zoom, left = g.includes("w"), top = g.includes("n");
      let w = g === "n" || g === "s" ? b.w : Math.max(min, b.w + (left ? -dx : dx)), h = g === "e" || g === "w" ? b.h : Math.max(min, b.h + (top ? -dy : dy));
      const picture = shapesOf(this.wb, this.sheet())[o.i]?.kind === "picture";
      if (g.length === 2 && picture !== e.shiftKey && b.w && b.h) { const f = Math.max(w / b.w, h / b.h); w = b.w * f; h = b.h * f; }   // a picture keeps its proportions, a shape does with Shift
      o.now = { x: left ? Math.max(0, b.x + b.w - w) : b.x, y: top ? Math.max(0, b.y + b.h - h) : b.y, w, h };
    }
    this.schedule();
    this.autoScrollWith(px, py);
  }
  private drawObjects(clip: [number, number, number, number], ox: number, oy: number) {
    const shapes = shapesOf(this.wb, this.sheet());
    if (!shapes.length) return;
    const ctx = this.ctx, ready = () => this.schedule(), held = this.drag?.kind === "object" ? this.drag.obj! : null;
    shapes.forEach((s, i) => {
      const b = held?.i === i && held.now ? held.now : this.objectBox(s), at = { ...b, x: ox + b.x, y: oy + b.y }, m = s.rot ? Math.max(b.w, b.h) : 2;
      if (at.x > clip[0] + clip[2] + m || at.x + b.w < clip[0] - m || at.y > clip[1] + clip[3] + m || at.y + b.h < clip[1] - m) return;
      paintShape(ctx, this.wb, s, at, this.zoom, this.dpr, ready);
      if (i !== this.picked) return;
      ctx.strokeStyle = this.colors.accent; ctx.lineWidth = 1.5; ctx.strokeRect(at.x, at.y, at.w, at.h);
      for (const [, x, y] of grips(at)) { ctx.fillStyle = "#ffffff"; ctx.fillRect(x - 4, y - 4, 8, 8); ctx.strokeStyle = this.colors.accent; ctx.lineWidth = 1.5; ctx.strokeRect(x - 4, y - 4, 8, 8); }
    });
  }

  hitAt(px: number, py: number): Hit {
    const z = this.zoom, hw = HEADER_W * z, hh = HEADER_H * z;
    if (px < 0 || py < 0 || px > this.host.clientWidth || py > this.host.clientHeight) return { type: "outside" };
    const fr = this.frozenRows(), fc = this.frozenCols();
    const st = this.host.scrollTop, sl = this.host.scrollLeft;
    // column index for x
    const colAt = (x: number): number => {
      const rel = x - hw;
      if (rel < this.frozenW()) return this.colIndexAt(Math.max(0, rel));
      return this.colIndexAt(rel + sl);
    };
    const rowAt = (y: number): number => {
      const rel = y - hh;
      if (rel < this.frozenH()) return this.rowIndexAt(Math.max(0, rel));
      return this.rowIndexAt(rel + st);
    };
    if (px < hw && py < hh) return { type: "corner" };
    if (py < hh) {
      const c = colAt(px);
      // resize zone near the right edge of column c (or left edge of next)
      const right = this.cellRect(0, c).x + this.colWidthPx(c);
      if (Math.abs(px - right) <= RESIZE_ZONE) return { type: "colResize", c };
      const left = this.cellRect(0, c).x;
      if (c > 0 && Math.abs(px - left) <= RESIZE_ZONE) return { type: "colResize", c: c - 1 };
      return { type: "colHeader", c };
    }
    if (px < hw) {
      const r = rowAt(py);
      const bottom = this.cellRect(r, 0).y + this.rowHeightPxZ(r);
      if (Math.abs(py - bottom) <= RESIZE_ZONE) return { type: "rowResize", r };
      const top = this.cellRect(r, 0).y;
      if (r > 0 && Math.abs(py - top) <= RESIZE_ZONE) return { type: "rowResize", r: r - 1 };
      return { type: "rowHeader", r };
    }
    const c = colAt(px), r = rowAt(py);
    // filter button: before the fill handle, which covers its corner when the header cell is selected
    const s = this.sheet();
    if (s.autoFilter && r === s.autoFilter.r1 && c >= s.autoFilter.c1 && c <= s.autoFilter.c2) {
      const cr = this.cellRect(r, c);
      const b = this.filterBtnRect(cr.x, cr.y, cr.w, cr.h);
      if (px >= b.x - 2 && py >= b.y - 2 && px <= b.x + b.s && py <= b.y + b.s) return { type: "filterBtn", c, r };
    }
    if (hasList(s, r, c) && !this.showFormulas) {
      const cr = this.mergedRect(r, c), b = this.listBtnRect(cr.x, cr.y, cr.w, cr.h);
      if (px >= b.x && py >= b.y && px <= b.x + b.s && py <= b.y + b.s) return { type: "listBtn", c, r };
    }
    // fill handle?
    const sel = this.selection.ranges[0];
    const rr = this.rangeRect(sel);
    const hx = rr.x + rr.w, hy = rr.y + rr.h;
    if (Math.abs(px - hx) <= FILL_HANDLE && Math.abs(py - hy) <= FILL_HANDLE) return { type: "fillHandle", r, c };
    void fr; void fc;
    return { type: "cell", r, c };
  }

  // ---- selection --------------------------------------------------------------

  isSelected(r: number, c: number): boolean { return this.selection.ranges.some((rg) => inRange(rg, r, c)); }

  setActive(r: number, c: number, extend = false) {
    r = Math.max(0, Math.min(MAXR - 1, r)); c = Math.max(0, Math.min(MAXC - 1, c));
    this.picked = null;
    this.ensureExtent(r, c);
    if (!extend) this.cursorExt = null;
    const merge = mergeAt(this.sheet(), r, c);
    if (!extend) {
      this.selection.anchor = { r, c };
      this.selection.active = merge ? { r: merge.r1, c: merge.c1 } : { r, c };
      this.selection.ranges = [merge ? { ...merge } : { r1: r, c1: c, r2: r, c2: c }];
    } else {
      const a = this.selection.anchor;
      let rg = normRange(a, { r, c });
      rg = this.expandToMerges(rg);
      this.selection.ranges = [rg];
      this.selection.active = merge ? { r: merge.r1, c: merge.c1 } : { r, c };
    }
    this.ensureVisible(r, c);
    this.schedule();
    this.ev.onSelect();
  }

  setRanges(ranges: Range[], active?: { r: number; c: number }) {
    this.cursorExt = null; this.picked = null;
    this.selection.ranges = ranges.map((rg) => this.expandToMerges(rg));
    if (active) this.selection.active = active; else this.selection.active = { r: ranges[0].r1, c: ranges[0].c1 };
    // Only the active cell grows the sheet: whole-column ranges run to the last row by design.
    this.ensureExtent(this.selection.active.r, this.selection.active.c);
    this.selection.anchor = { ...this.selection.active };
    this.schedule();
    this.ev.onSelect();
  }

  addRange(rg: Range) { this.selection.ranges.push(this.expandToMerges(rg)); this.schedule(); this.ev.onSelect(); }

  /** Ctrl+click / Ctrl+drag on already-selected cells removes them: subtract the rectangle from the
      pre-drag selection (splitting ranges as needed). At least one cell always stays selected. */
  private applyDeselect(base: Range[], start: { r: number; c: number }, cur: { r: number; c: number }) {
    const rem = normRange(start, cur);
    let out: Range[] = [];
    for (const rg of base) out = out.concat(subtractRange(rg, rem));
    if (!out.length) out = [{ r1: cur.r, c1: cur.c, r2: cur.r, c2: cur.c }];
    this.selection.ranges = out;
    const a = this.selection.active;
    if (!out.some((rg) => inRange(rg, a.r, a.c))) { this.selection.active = { r: out[0].r1, c: out[0].c1 }; this.selection.anchor = { ...this.selection.active }; }
    this.schedule();
    this.ev.onSelect();
  }

  private expandToMerges(rg: Range): Range {
    const s = this.sheet();
    let out = { ...rg };
    let changed = true;
    while (changed) {
      changed = false;
      for (const m of s.merges) {
        if (m.r2 < out.r1 || m.r1 > out.r2 || m.c2 < out.c1 || m.c1 > out.c2) continue;
        // Only a merge that sticks out counts. (Asked with !== this never ended for a range that is not a number.)
        if (!(m.r1 < out.r1 || m.c1 < out.c1 || m.r2 > out.r2 || m.c2 > out.c2)) continue;
        out = { r1: Math.min(out.r1, m.r1), c1: Math.min(out.c1, m.c1), r2: Math.max(out.r2, m.r2), c2: Math.max(out.c2, m.c2) };
        changed = true;
      }
    }
    return out;
  }

  /**
   * Arrow-key movement; `jump` = Ctrl (to the edge of a data block like Excel/Sheets). `dr` / `dc`
   * may be more than one step (Page Up / Down). Hidden rows and columns are stepped over as if
   * they were not there: a step is one *visible* row, and a jump follows the visible cells.
   */
  moveActive(dr: number, dc: number, extend: boolean, jump: boolean) {
    const s = this.sheet();
    const base = extend ? this.selection.ranges[0] : null;
    let { r, c } = extend ? this.extendCursor() : this.selection.active;
    // The sheet ends at its extent. A jump (Ctrl+arrow) stops on the last row/column;
    // a single step may land one past it, and setActive then grows the sheet by that much.
    const maxR = Math.min(MAXR - 1, jump ? this.nrows - 1 : this.nrows);
    const maxC = Math.min(MAXC - 1, jump ? this.ncols - 1 : this.ncols);
    if (!extend) {
      // step over merged cells
      const m = mergeAt(s, r, c);
      if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; if (dr < 0) r = m.r1; if (dc < 0) c = m.c1; }
    }
    const ur = Math.sign(dr), uc = Math.sign(dc);
    const inside = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr <= maxR && cc <= maxC;
    const hiddenAt = (rr: number, cc: number) => (ur !== 0 && this.rowH(rr) === 0) || (uc !== 0 && colHidden(s, cc));
    /** The next visible cell in the direction of travel, or null at the edge of the sheet. */
    const next = (rr: number, cc: number): { r: number; c: number } | null => {
      do { rr += ur; cc += uc; } while (inside(rr, cc) && hiddenAt(rr, cc));
      return inside(rr, cc) ? { r: rr, c: cc } : null;
    };
    if (jump) {
      const has = (rr: number, cc: number) => { const cell = s.cells.get(key(rr, cc)); return !!cell && cell.v !== null && cell.v !== ""; };
      const lastR = Math.max(s.maxRow, 0), lastC = Math.max(s.maxCol, 0);
      const r0 = r, c0 = c;
      const n1 = next(r, c);
      if (has(r, c) && n1 && has(n1.r, n1.c)) {
        // inside a block: run to its last visible filled cell
        let p = n1;
        for (let q = next(p.r, p.c); q && has(q.r, q.c); q = next(q.r, q.c)) p = q;
        r = p.r; c = p.c;
      } else {
        // at the end of a block, or on a blank: on to the next filled cell that can be seen
        let p = n1, found = false;
        while (p) {
          if (has(p.r, p.c)) { found = true; break; }
          if ((ur > 0 && p.r >= lastR) || (uc > 0 && p.c >= lastC)) break;   // nothing further out
          p = next(p.r, p.c);
        }
        if (found && p) { r = p.r; c = p.c; }
        else {
          // nothing there: the edge of the used area (or of the grid when already past it)
          if (ur > 0) r = r0 >= lastR ? maxR : lastR;
          if (uc > 0) c = c0 >= lastC ? maxC : lastC;
          if (ur < 0) r = 0;
          if (uc < 0) c = 0;
          // the edge itself may be hidden: the nearest visible cell short of it, else beyond it
          if (hiddenAt(r, c)) {
            let rr = r, cc = c;
            while (inside(rr, cc) && hiddenAt(rr, cc) && (rr !== r0 || cc !== c0)) { rr -= ur; cc -= uc; }
            if (inside(rr, cc) && !hiddenAt(rr, cc)) { r = rr; c = cc; }
            else { const q = next(r, c); if (q) { r = q.r; c = q.c; } else { r = r0; c = c0; } }
          }
        }
      }
    } else {
      // one visible row / column per step; stop at the last one there is
      for (let i = Math.max(Math.abs(dr), Math.abs(dc)); i > 0; i--) { const q = next(r, c); if (!q) break; r = q.r; c = q.c; }
    }
    if (extend && base) { this.selection.ranges = [this.expandToMerges(normRange(this.selection.anchor, { r, c }))]; this.cursorExt = { r, c }; this.ensureVisible(r, c); this.schedule(); this.ev.onSelect(); }
    else this.setActive(r, c);
  }

  /**
   * The visible cell nearest to (r, c): the cell itself when it can be seen, otherwise the first
   * visible row / column after it (before it when `back`, or when there is none after).
   */
  nearestVisible(r: number, c: number, back = false): { r: number; c: number } {
    const s = this.sheet();
    const maxR = Math.min(MAXR - 1, Math.max(this.nrows, r)), maxC = Math.min(MAXC - 1, Math.max(this.ncols, c));
    const seek = (v: number, max: number, hidden: (i: number) => boolean): number => {
      if (!hidden(v)) return v;
      const scan = (d: number) => { for (let i = v + d; i >= 0 && i <= max; i += d) if (!hidden(i)) return i; return -1; };
      const a = scan(back ? -1 : 1);
      if (a >= 0) return a;
      const b = scan(back ? 1 : -1);
      return b >= 0 ? b : v;
    };
    return { r: seek(r, maxR, (i) => this.rowH(i) === 0), c: seek(c, maxC, (i) => colHidden(s, i)) };
  }
  private lastResize: { kind: "col" | "row"; index: number; at: number } | null = null;
  private autofitAt = 0;
  private cursorExt: { r: number; c: number } | null = null;
  private extendCursor() { return this.cursorExt && this.selection.ranges.length ? this.cursorExt : { ...this.selection.active }; }

  pageMove(dir: 1 | -1, extend: boolean) {
    const z = this.zoom;
    const visible = Math.max(1, Math.floor((this.host.clientHeight - HEADER_H * z - this.frozenH()) / Math.max(1, this.rowHeightPxZ(this.selection.active.r))) - 1);
    this.moveActive(dir * visible, 0, extend, false);
  }

  selectAll() { const s = this.sheet(); this.setRanges([{ r1: 0, c1: 0, r2: Math.max(0, Math.max(s.maxRow, MAXR - 1)), c2: MAXC - 1 }], { r: 0, c: 0 }); }
  selectRows(r1: number, r2: number) { this.setRanges([{ r1: Math.min(r1, r2), c1: 0, r2: Math.max(r1, r2), c2: MAXC - 1 }], { r: Math.min(r1, r2), c: this.selection.active.c }); }
  selectCols(c1: number, c2: number) { this.setRanges([{ r1: 0, c1: Math.min(c1, c2), r2: MAXR - 1, c2: Math.max(c1, c2) }], { r: this.selection.active.r, c: Math.min(c1, c2) }); }

  /** The whole-column / whole-row selection covering an index, for grabbing a header to move it. */
  private selectedColSpan(c: number): [number, number] | null { for (const rg of this.selection.ranges) if (rg.r1 === 0 && rg.r2 >= MAXR - 1 && c >= rg.c1 && c <= rg.c2) return [rg.c1, rg.c2]; return null; }
  private selectedRowSpan(r: number): [number, number] | null { for (const rg of this.selection.ranges) if (rg.c1 === 0 && rg.c2 >= MAXC - 1 && r >= rg.r1 && r <= rg.r2) return [rg.r1, rg.r2]; return null; }
  private colAtX(px: number): number { const rel = px - HEADER_W * this.zoom; return this.colIndexAt(rel < this.frozenW() ? Math.max(0, rel) : rel + this.host.scrollLeft); }
  private rowAtY(py: number): number { const rel = py - HEADER_H * this.zoom; return this.rowIndexAt(rel < this.frozenH() ? Math.max(0, rel) : rel + this.host.scrollTop); }
  /** Column boundary a header drag would drop before (left half of a column drops before it). */
  private insertColAt(px: number): number { const c = this.colAtX(px); const cr = this.cellRect(0, c); return Math.max(0, Math.min(this.ncols, px > cr.x + cr.w / 2 ? c + 1 : c)); }
  private insertRowAt(py: number): number { const r = this.rowAtY(py); const cr = this.cellRect(r, 0); return Math.max(0, Math.min(this.nrows, py > cr.y + cr.h / 2 ? r + 1 : r)); }

  /** Ctrl+click / Ctrl+drag on the headers: another column or row alongside what is selected. */
  addCols(c1: number, c2: number, replaceLast = false) {
    const rg = { r1: 0, c1: Math.min(c1, c2), r2: MAXR - 1, c2: Math.max(c1, c2) };
    if (replaceLast && this.selection.ranges.length) this.selection.ranges[this.selection.ranges.length - 1] = rg;
    else this.selection.ranges.push(rg);
    this.selection.active = { r: this.selection.active.r, c: rg.c1 };
    this.selection.anchor = { r: 0, c: rg.c1 };
    this.schedule();
    this.ev.onSelect();
  }

  addRows(r1: number, r2: number, replaceLast = false) {
    const rg = { r1: Math.min(r1, r2), c1: 0, r2: Math.max(r1, r2), c2: MAXC - 1 };
    if (replaceLast && this.selection.ranges.length) this.selection.ranges[this.selection.ranges.length - 1] = rg;
    else this.selection.ranges.push(rg);
    this.selection.active = { r: rg.r1, c: this.selection.active.c };
    this.selection.anchor = { r: rg.r1, c: 0 };
    this.schedule();
    this.ev.onSelect();
  }

  // ---- mouse -------------------------------------------------------------------

  private onMouseDown(e: MouseEvent) {
    if (e.button === 1) return;
    const hit = this.hitTest(e);
    this.host.focus();
    if (e.button === 2) return;
    const shift = e.shiftKey, ctrl = e.ctrlKey || e.metaKey;
    if (hit.type === "object") {
      const br = this.canvas.getBoundingClientRect(), p = this.contentAt(e.clientX - br.left, e.clientY - br.top);
      this.pick(hit.i);
      this.drag = { kind: "object", start: { r: 0, c: 0 }, obj: { i: hit.i, grip: hit.grip, ...p, box: this.objectBox(shapesOf(this.wb, this.sheet())[hit.i]), now: null } };
      e.preventDefault();
      return;
    }
    this.picked = null;
    switch (hit.type) {
      case "corner": this.selectAll(); return;
      case "colResize": if (this.pressOnBorder("col", hit.c)) { e.preventDefault(); return; } this.drag = { kind: "resizeCol", start: { r: 0, c: hit.c }, index: hit.c, startPos: e.clientX, startSize: this.colWidthPx(hit.c) }; e.preventDefault(); return;
      case "rowResize": if (this.pressOnBorder("row", hit.r)) { e.preventDefault(); return; } this.drag = { kind: "resizeRow", start: { r: hit.r, c: 0 }, index: hit.r, startPos: e.clientY, startSize: this.rowHeightPxZ(hit.r) }; e.preventDefault(); return;
      case "colHeader": {
        const span = !ctrl && !shift ? this.selectedColSpan(hit.c) : null;
        if (span) { this.drag = { kind: "moveCol", start: { r: 0, c: hit.c }, moveFrom: span }; this.canvas.style.cursor = "grabbing"; e.preventDefault(); return; }
        if (ctrl && !shift) this.addCols(hit.c, hit.c);
        else if (shift) this.selectCols(this.selection.anchor.c, hit.c);
        else { this.selectCols(hit.c, hit.c); this.selection.anchor = { r: 0, c: hit.c }; }
        this.drag = { kind: "col", start: { r: 0, c: hit.c }, additive: ctrl && !shift }; e.preventDefault(); return;
      }
      case "rowHeader": {
        const span = !ctrl && !shift ? this.selectedRowSpan(hit.r) : null;
        if (span) { this.drag = { kind: "moveRow", start: { r: hit.r, c: 0 }, moveFrom: span }; this.canvas.style.cursor = "grabbing"; e.preventDefault(); return; }
        if (ctrl && !shift) this.addRows(hit.r, hit.r);
        else if (shift) this.selectRows(this.selection.anchor.r, hit.r);
        else { this.selectRows(hit.r, hit.r); this.selection.anchor = { r: hit.r, c: 0 }; }
        this.drag = { kind: "row", start: { r: hit.r, c: 0 }, additive: ctrl && !shift }; e.preventDefault(); return;
      }
      case "fillHandle": this.drag = { kind: "fill", start: { ...this.selection.active }, fillTarget: { ...this.selection.ranges[0] } }; e.preventDefault(); return;
      case "filterBtn": { const cr = this.cellRect(hit.r, hit.c); const br = this.canvas.getBoundingClientRect(); this.ev.onFilterButton(hit.c, hit.r, br.left + cr.x, br.top + cr.y + cr.h); return; }
      case "listBtn": { const m = mergeAt(this.sheet(), hit.r, hit.c), r = m ? m.r1 : hit.r, c = m ? m.c1 : hit.c; e.preventDefault(); this.setActive(r, c); this.ev.onListButton(r, c); return; }
      case "cell": {
        if (ctrl && !shift) {
          const hl = this.hyperlinkAt(hit.r, hit.c);
          if (hl) { this.ev.onLink(hl); return; }
          if (this.isSelected(hit.r, hit.c)) {
            // Ctrl on an already-selected cell removes it; drag to remove a rectangle (Google Sheets).
            const base = this.selection.ranges.map((r) => ({ ...r }));
            this.drag = { kind: "deselect", start: { r: hit.r, c: hit.c }, base };
            this.applyDeselect(base, { r: hit.r, c: hit.c }, { r: hit.r, c: hit.c });
            e.preventDefault();
            return;
          }
          this.addRange({ r1: hit.r, c1: hit.c, r2: hit.r, c2: hit.c });
          this.selection.active = { r: hit.r, c: hit.c }; this.selection.anchor = { r: hit.r, c: hit.c };
          this.drag = { kind: "select", start: { r: hit.r, c: hit.c } };
          return;
        }
        // drag-move: mousedown on the selection border (not the interior) moves the range
        if (!shift && this.isSelected(hit.r, hit.c) && this.onSelectionBorder(e)) {
          this.drag = { kind: "move", start: { r: hit.r, c: hit.c }, moveTarget: { ...this.selection.ranges[0] }, moveCopy: ctrl };
          this.canvas.style.cursor = "move";
          e.preventDefault();
          return;
        }
        this.setActive(hit.r, hit.c, shift);
        this.cursorExt = null;
        this.drag = { kind: "select", start: shift ? this.selection.anchor : { r: hit.r, c: hit.c } };
        e.preventDefault();
        return;
      }
    }
  }

  private onSelectionBorder(e: MouseEvent): boolean {
    const rect = this.canvas.getBoundingClientRect();
    const px = e.clientX - rect.left, py = e.clientY - rect.top;
    const rr = this.rangeRect(this.selection.ranges[0]);
    const d = 4;
    const nearX = Math.abs(px - rr.x) <= d || Math.abs(px - (rr.x + rr.w)) <= d;
    const nearY = Math.abs(py - rr.y) <= d || Math.abs(py - (rr.y + rr.h)) <= d;
    const inside = px >= rr.x - d && px <= rr.x + rr.w + d && py >= rr.y - d && py <= rr.y + rr.h + d;
    return inside && (nearX || nearY) && (rr.w > 12 || rr.h > 12);
  }

  private over = "";
  private hover(at: { r: number; c: number } | null) {
    const m = at && mergeAt(this.sheet(), at.r, at.c); if (m) at = { r: m.r1, c: m.c1 };
    const k = at ? at.r + "," + at.c : ""; if (k !== this.over) { this.over = k; this.ev.onHover(at); }
  }
  private onMouseMove(e: MouseEvent) {
    const rect = this.canvas.getBoundingClientRect();
    const px = e.clientX - rect.left, py = e.clientY - rect.top;
    if (this.drag?.kind === "object") { this.dragObject(e, px, py); return; }
    if (!this.drag) {
      const hit = this.objectAt(px, py) || this.hitAt(px, py);
      let cursor = "cell";
      if (hit.type === "object") cursor = hit.grip === "move" ? "move" : hit.grip + "-resize";
      if (hit.type === "colResize") cursor = "col-resize";
      else if (hit.type === "rowResize") cursor = "row-resize";
      else if (hit.type === "fillHandle") cursor = "crosshair";
      else if (hit.type === "colHeader") cursor = this.selectedColSpan(hit.c) ? "grab" : "s-resize";
      else if (hit.type === "rowHeader") cursor = this.selectedRowSpan(hit.r) ? "grab" : "e-resize";
      else if (hit.type === "cell" && (e.ctrlKey || e.metaKey) && this.hyperlinkAt(hit.r, hit.c)) cursor = "pointer";
      else if (hit.type === "cell" && this.isSelected(hit.r, hit.c) && this.onSelectionBorder(e)) cursor = "move";
      else if (hit.type === "filterBtn" || hit.type === "listBtn") cursor = "pointer";
      this.canvas.style.cursor = cursor === "cell" ? "cell" : cursor;
      this.hover("r" in hit && "c" in hit && hit.type !== "filterBtn" ? { r: hit.r!, c: hit.c! } : null);
      return;
    }
    const d = this.drag;
    if (d.kind === "resizeCol") {
      if (!this.previewSize && Math.abs(e.clientX - d.startPos!) < RESIZE_SLOP) return;
      const w = Math.max(4, d.startSize! + (e.clientX - d.startPos!));
      this.previewSize = { kind: "col", index: d.index!, size: w };
      this.schedule();
      return;
    }
    if (d.kind === "resizeRow") {
      if (!this.previewSize && Math.abs(e.clientY - d.startPos!) < RESIZE_SLOP) return;
      const h = Math.max(4, d.startSize! + (e.clientY - d.startPos!));
      this.previewSize = { kind: "row", index: d.index!, size: h };
      this.schedule();
      return;
    }
    if (d.kind === "moveCol") {
      const before = this.insertColAt(Math.max(HEADER_W * this.zoom + 1, Math.min(px, this.host.clientWidth - 1)));
      d.moved = true;
      if (!this.moveIndicator || this.moveIndicator.before !== before) { this.moveIndicator = { axis: "col", before }; this.schedule(); }
      this.autoScrollWith(px, HEADER_H * this.zoom + 40);
      return;
    }
    if (d.kind === "moveRow") {
      const before = this.insertRowAt(Math.max(HEADER_H * this.zoom + 1, Math.min(py, this.host.clientHeight - 1)));
      d.moved = true;
      if (!this.moveIndicator || this.moveIndicator.before !== before) { this.moveIndicator = { axis: "row", before }; this.schedule(); }
      this.autoScrollWith(HEADER_W * this.zoom + 40, py);
      return;
    }
    const hit = this.hitAt(Math.max(HEADER_W * this.zoom + 1, Math.min(px, this.host.clientWidth - 1)), Math.max(HEADER_H * this.zoom + 1, Math.min(py, this.host.clientHeight - 1)));
    if (hit.type !== "cell" && hit.type !== "fillHandle" && hit.type !== "filterBtn" && hit.type !== "listBtn") return;
    const r = (hit as any).r as number, c = (hit as any).c as number;
    if (d.kind === "select") {
      const rg = this.expandToMerges(normRange(d.start, { r, c }));
      const last = this.selection.ranges.length - 1;
      this.selection.ranges[last] = rg;
      this.cursorExt = { r, c };
      this.schedule(); this.ev.onSelect();
    } else if (d.kind === "deselect") { this.applyDeselect(d.base!, d.start, { r, c }); }
    else if (d.kind === "col") { if (d.additive) this.addCols(d.start.c, c, true); else this.selectCols(d.start.c, c); }
    else if (d.kind === "row") { if (d.additive) this.addRows(d.start.r, r, true); else this.selectRows(d.start.r, r); }
    else if (d.kind === "fill") {
      const src = this.selection.ranges[0];
      // extend vertically or horizontally, whichever is dominant
      const dr = r < src.r1 ? r - src.r1 : r > src.r2 ? r - src.r2 : 0;
      const dc = c < src.c1 ? c - src.c1 : c > src.c2 ? c - src.c2 : 0;
      let t: Range = { ...src };
      if (Math.abs(dr) >= Math.abs(dc)) { if (dr > 0) t.r2 = r; else if (dr < 0) t.r1 = r; }
      else { if (dc > 0) t.c2 = c; else if (dc < 0) t.c1 = c; }
      d.fillTarget = t;
      this.schedule();
    } else if (d.kind === "move") {
      const src = this.selection.ranges[0];
      const dr = r - d.start.r, dc = c - d.start.c;
      d.moveTarget = { r1: Math.max(0, src.r1 + dr), c1: Math.max(0, src.c1 + dc), r2: Math.max(0, src.r1 + dr) + (src.r2 - src.r1), c2: Math.max(0, src.c1 + dc) + (src.c2 - src.c1) };
      d.moveCopy = e.ctrlKey || e.metaKey;
      this.schedule();
    }
    // autoscroll when dragging near/outside edges
    this.autoScrollWith(px, py);
  }
  private previewSize: { kind: "col" | "row"; index: number; size: number } | null = null;
  private dashOffset = 0;
  private dashTimer = 0;

  private lastPointer: { px: number; py: number } | null = null;
  private autoScrollWith(px: number, py: number) {
    this.lastPointer = { px, py };
    const m = 24, hw = HEADER_W * this.zoom, hh = HEADER_H * this.zoom;
    let dx = 0, dy = 0;
    if (px > this.host.clientWidth - m) dx = Math.min(40, 8 + (px - (this.host.clientWidth - m))); else if (px < hw + m) dx = -Math.min(40, 8 + (hw + m - px));
    if (py > this.host.clientHeight - m) dy = Math.min(40, 8 + (py - (this.host.clientHeight - m))); else if (py < hh + m) dy = -Math.min(40, 8 + (hh + m - py));
    if (dx || dy) {
      this.host.scrollLeft += dx; this.host.scrollTop += dy;
      // keep scrolling while the button is held and the pointer stays parked at the edge
      if (!this.autoScroll) this.autoScroll = window.setInterval(() => {
        if (!this.drag || !this.lastPointer) { this.stopAutoScroll(); return; }
        const br = this.canvas.getBoundingClientRect();
        this.onMouseMove(new MouseEvent("mousemove", { clientX: br.left + this.lastPointer.px, clientY: br.top + this.lastPointer.py, ctrlKey: this.drag.kind === "move" ? !!this.drag.moveCopy : false }));
      }, 50);
    } else this.stopAutoScroll();
  }
  private stopAutoScroll() { if (this.autoScroll) { clearInterval(this.autoScroll); this.autoScroll = 0; } }

  private onMouseUp(e: MouseEvent) {
    const d = this.drag;
    this.stopAutoScroll();
    if (!d) return;
    this.drag = null;
    if (d.kind === "object") { const o = d.obj!; if (o.now) this.ev.onPlaceObject(o.i, this.placement(o.now)); this.schedule(); return; }
    if (d.kind === "resizeCol" && this.previewSize) {
      const w = this.previewSize.size / this.zoom;
      const sel = this.selection.ranges[0];
      const wholeCols = sel.r1 === 0 && sel.r2 >= MAXR - 1 && d.index! >= sel.c1 && d.index! <= sel.c2;
      const all = wholeCols ? Array.from({ length: sel.c2 - sel.c1 + 1 }, (_, i) => sel.c1 + i) : [d.index!];
      this.previewSize = null;
      this.ev.onColResize(d.index!, w, all);
    } else if (d.kind === "resizeRow" && this.previewSize) {
      const h = this.previewSize.size / this.zoom;
      const sel = this.selection.ranges[0];
      const wholeRows = sel.c1 === 0 && sel.c2 >= MAXC - 1 && d.index! >= sel.r1 && d.index! <= sel.r2;
      const all = wholeRows ? Array.from({ length: sel.r2 - sel.r1 + 1 }, (_, i) => sel.r1 + i) : [d.index!];
      this.previewSize = null;
      this.ev.onRowResize(d.index!, h, all);
    } else if (d.kind === "fill" && d.fillTarget) {
      const src = this.selection.ranges[0];
      const t = d.fillTarget;
      if (t.r1 !== src.r1 || t.r2 !== src.r2 || t.c1 !== src.c1 || t.c2 !== src.c2) this.ev.onFill(src, t);
    } else if (d.kind === "move" && d.moveTarget) {
      const src = this.selection.ranges[0];
      const t = d.moveTarget;
      this.canvas.style.cursor = "cell";
      if (t.r1 !== src.r1 || t.c1 !== src.c1) this.ev.onMoveRange(src, t, !!d.moveCopy);
    } else if (d.kind === "moveCol" || d.kind === "moveRow") {
      const axis = d.kind === "moveCol" ? "col" : "row";
      this.canvas.style.cursor = "cell";
      if (d.moved && this.moveIndicator) {
        const before = this.moveIndicator.before;
        const [f1, f2] = d.moveFrom!;
        if (before < f1 || before > f2 + 1) this.ev.onMoveHeader(axis, f1, f2, before);
      } else {
        // pressed a selected header but didn't drag: collapse the selection to that one line
        if (axis === "col") this.selectCols(d.start.c, d.start.c); else this.selectRows(d.start.r, d.start.r);
      }
    }
    this.moveIndicator = null;
    this.schedule();
    void e;
  }

  /**
   * A press on a column or row border. The second press on the same border within the double-
   * click time autofits it. That is counted here rather than left to the browser's dblclick: the
   * resize band is wider than the few pixels a double-click may wander, so a slightly shaky
   * double-click arrived as two single clicks and did nothing. Returns true when it autofitted.
   */
  private pressOnBorder(kind: "col" | "row", index: number): boolean {
    const now = Date.now(), last = this.lastResize;
    if (last && last.kind === kind && last.index === index && now - last.at < DOUBLE_PRESS_MS) {
      this.lastResize = null;
      this.autofitAt = now;
      this.ev.onAutoFit(kind, index);
      return true;
    }
    this.lastResize = { kind, index, at: now };
    return false;
  }

  /**
   * A double-click on the border between two cells of the header row fits that column, the same
   * as on the letter band above it. The bold, frozen header is where the eye goes when a column
   * is too narrow; the 22px letter band is easy to miss. Only in the header rows and only within
   * the resize band of a vertical border - everywhere else a double-click still edits the cell.
   */
  private autofitHeaderBorder(e: MouseEvent, r: number, c: number): boolean {
    if (r >= Math.max(this.frozenRows(), 1)) return false;
    const cr = this.cellRect(r, c);
    const px = e.clientX - this.canvas.getBoundingClientRect().left;
    if (Math.abs(px - (cr.x + cr.w)) <= RESIZE_ZONE) { this.ev.onAutoFit("col", c); return true; }
    if (c > 0 && Math.abs(px - cr.x) <= RESIZE_ZONE) { this.ev.onAutoFit("col", c - 1); return true; }
    return false;
  }

  private onDblClick(e: MouseEvent) {
    // pressOnBorder already fitted this double-click on its second press; the browser's own
    // dblclick for the same gesture must not fit it again.
    if (Date.now() - this.autofitAt < 600) return;
    const hit = this.hitTest(e);
    if (hit.type === "object") return;
    // Double-clicking the fill handle (bottom-right of the selection) fills down, like Excel.
    if (hit.type === "fillHandle") { this.autoFillDown(); return; }
    if (hit.type === "colResize") { this.ev.onAutoFit("col", hit.c); return; }
    if (hit.type === "rowResize") { this.ev.onAutoFit("row", hit.r); return; }
    // Double-clicking anywhere on a column/row header fits it, not only the thin border - the
    // border is easy to miss, and a header double-click has no other meaning.
    if (hit.type === "colHeader") { this.ev.onAutoFit("col", hit.c); return; }
    if (hit.type === "rowHeader") { this.ev.onAutoFit("row", hit.r); return; }
    // The pointer can drift a pixel or two off the edge between the two clicks; the press
    // that started this double-click knew which edge it was on, so trust that instead.
    if (this.lastResize && Date.now() - this.lastResize.at < 800) {
      this.ev.onAutoFit(this.lastResize.kind, this.lastResize.index);
      this.lastResize = null;
      return;
    }
    if (hit.type === "cell") {
      if (this.autofitHeaderBorder(e, hit.r, hit.c)) return;
      this.setActive(hit.r, hit.c); this.ev.onEdit(null);
    }
  }

  /**
   * Double-click the fill handle: fill the selection down as far as the neighbouring column's data
   * reaches (the column to the left, or the right when the left is empty) - Excel's shortcut for
   * carrying a formula down a table without dragging.
   */
  private autoFillDown() {
    const s = this.sheet();
    const src = this.selection.ranges[0];
    const has = (r: number, c: number) => { const cell = s.cells.get(key(r, c)); return !!cell && cell.v !== null && cell.v !== ""; };
    const probe = (c: number): number => {
      if (c < 0 || c >= MAXC || !has(src.r2 + 1, c)) return -1;
      let r = src.r2 + 1;
      while (r + 1 <= s.maxRow && has(r + 1, c)) r++;
      return r;
    };
    let last = probe(src.c1 - 1);
    if (last < 0) last = probe(src.c2 + 1);
    if (last <= src.r2) return;
    this.ev.onFill(src, { ...src, r2: last });
  }

  hyperlinkAt(r: number, c: number): Hyperlink | null {
    for (const h of this.sheet().hyperlinks) {
      const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(h.ref);
      if (!m) continue;
      const c1 = colIndexOf(m[1]), r1 = parseInt(m[2], 10) - 1;
      const c2 = m[3] ? colIndexOf(m[3]) : c1, r2 = m[4] ? parseInt(m[4], 10) - 1 : r1;
      if (r >= r1 && r <= r2 && c >= c1 && c <= c2) return h;
    }
    const cell = this.sheet().cells.get(key(r, c));
    if (cell && cell.f) {
      const m = /^HYPERLINK\(\s*"((?:[^"]|"")*)"/i.exec(cell.f);
      if (m) { const target = m[1].replace(/""/g, '"'); return /^#/.test(target) ? { ref: colName(c) + (r + 1), location: target.slice(1) } : { ref: colName(c) + (r + 1), target }; }
    }
    return null;
  }

  // ---- rendering ---------------------------------------------------------------

  private font(cs: CellStyle): string {
    const k = `${cs.italic ? 1 : 0}${cs.bold ? 1 : 0}|${cs.fontSize}|${cs.fontName}|${this.zoom}`;
    let f = this.fontCache.get(k);
    if (!f) {
      const px = cs.fontSize * this.zoom * 96 / 72;
      f = `${cs.italic ? "italic " : ""}${cs.bold ? "bold " : ""}${px.toFixed(2)}px ${fontFamilyCss(cs.fontName)}`;
      this.fontCache.set(k, f);
    }
    return f;
  }

  /** Conditional formats, worked out as cells are drawn. */
  looks: CondFormats | null = null;
  private dress(r: number, c: number, cs: CellStyle): CellStyle { const s = this.sheet(); return this.looks && s.rawBlocks.length ? this.styles.dress(cs, this.looks.at(s, r, c)) : cs; }

  private displayText(cell: Cell, cs: CellStyle): { text: string; color: string | null; align: string | null } {
    const k = cs.numFmt + "|" + this.styles.version + (this.showFormulas ? "|f" : "");
    const cached = this.textCache.get(cell);
    if (cached && cached.key === k) return cached;
    const r = this.showFormulas && cell.f !== undefined ? { text: "=" + cell.f, color: null, align: "left" as const } : this.styles.render(cell, cs);
    const out = { key: k, text: r.text, color: r.color, align: r.align };
    this.textCache.set(cell, out);
    return out;
  }

  render() {
    const s = this.sheet();
    const ctx = this.ctx;
    const z = this.zoom, dpr = this.dpr;
    if (!this.canvas.width) this.resizeCanvas();

    const W = this.host.clientWidth, H = this.host.clientHeight;
    const hw = HEADER_W * z, hh = HEADER_H * z;
    const st = this.host.scrollTop, sl = this.host.scrollLeft;
    const fr = this.frozenRows(), fc = this.frozenCols();
    const fw = this.frozenW(), fh = this.frozenH();
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.fillStyle = this.colors.paper;
    ctx.fillRect(0, 0, W, H);

    // Visible row/col ranges for the scrolled region
    const r0 = this.rowIndexAt(st + fh), r1 = Math.min(this.nrows - 1, this.rowIndexAt(st + H - hh) + 1);
    const c0 = this.colIndexAt(sl + fw), c1 = Math.min(this.ncols - 1, this.colIndexAt(sl + W - hw) + 1);
    const regions: { rows: [number, number]; cols: [number, number]; clip: [number, number, number, number]; ox: number; oy: number }[] = [];
    // main
    regions.push({ rows: [Math.max(r0, fr), r1], cols: [Math.max(c0, fc), c1], clip: [hw + fw, hh + fh, W - hw - fw, H - hh - fh], ox: hw - sl, oy: hh - st });
    if (fr) regions.push({ rows: [0, fr - 1], cols: [Math.max(c0, fc), c1], clip: [hw + fw, hh, W - hw - fw, fh], ox: hw - sl, oy: hh });
    if (fc) regions.push({ rows: [Math.max(r0, fr), r1], cols: [0, fc - 1], clip: [hw, hh + fh, fw, H - hh - fh], ox: hw, oy: hh - st });
    if (fr && fc) regions.push({ rows: [0, fr - 1], cols: [0, fc - 1], clip: [hw, hh, fw, fh], ox: hw, oy: hh });

    for (const reg of regions) {
      ctx.save();
      ctx.beginPath(); ctx.rect(reg.clip[0], reg.clip[1], Math.max(0, reg.clip[2]), Math.max(0, reg.clip[3])); ctx.clip();
      this.drawCells(reg.rows, reg.cols, reg.ox, reg.oy);
      this.drawSelection(reg.ox, reg.oy);
      this.drawObjects(reg.clip, reg.ox, reg.oy);
      ctx.restore();
    }
    // frozen split lines
    if (fr || fc) {
      ctx.strokeStyle = this.colors.frozenLine; ctx.lineWidth = 1;
      if (fr) { ctx.beginPath(); ctx.moveTo(0, hh + fh + 0.5); ctx.lineTo(W, hh + fh + 0.5); ctx.stroke(); }
      if (fc) { ctx.beginPath(); ctx.moveTo(hw + fw + 0.5, 0); ctx.lineTo(hw + fw + 0.5, H); ctx.stroke(); }
    }
    this.drawHeaders(r0, r1, c0, c1);
    if (this.previewSize) {
      ctx.strokeStyle = this.colors.accent; ctx.setLineDash([4, 3]); ctx.lineWidth = 1;
      if (this.previewSize.kind === "col") { const x = this.cellRect(0, this.previewSize.index).x + this.previewSize.size; ctx.beginPath(); ctx.moveTo(x + 0.5, 0); ctx.lineTo(x + 0.5, H); ctx.stroke(); }
      else { const y = this.cellRect(this.previewSize.index, 0).y + this.previewSize.size; ctx.beginPath(); ctx.moveTo(0, y + 0.5); ctx.lineTo(W, y + 0.5); ctx.stroke(); }
      ctx.setLineDash([]);
    }
    if (this.moveIndicator) {
      const mi = this.moveIndicator;
      ctx.fillStyle = this.colors.accent;
      if (mi.axis === "col") { const x = mi.before >= this.ncols ? this.cellRect(0, this.ncols - 1).x + this.colWidthPx(this.ncols - 1) : this.cellRect(0, mi.before).x; ctx.fillRect(x - 1, 0, 3, H); }
      else { const y = mi.before >= this.nrows ? this.cellRect(this.nrows - 1, 0).y + this.rowHeightPxZ(this.nrows - 1) : this.cellRect(mi.before, 0).y; ctx.fillRect(0, y - 1, W, 3); }
    }
  }

  private drawHeaders(r0: number, r1: number, c0: number, c1: number) {
    const ctx = this.ctx, s = this.sheet(), z = this.zoom;
    const W = this.host.clientWidth, H = this.host.clientHeight;
    const hw = HEADER_W * z, hh = HEADER_H * z;
    const st = this.host.scrollTop, sl = this.host.scrollLeft;
    const fr = this.frozenRows(), fc = this.frozenCols(), fw = this.frozenW(), fh = this.frozenH();
    ctx.font = `${(11 * z).toFixed(1)}px ${fontFamilyCss("Segoe UI")}`;
    ctx.textBaseline = "middle";
    const sel = this.selection.ranges;
    const colSelected = (c: number) => sel.some((rg) => c >= rg.c1 && c <= rg.c2);
    const rowSelected = (r: number) => sel.some((rg) => r >= rg.r1 && r <= rg.r2);
    const fullColSel = (c: number) => sel.some((rg) => c >= rg.c1 && c <= rg.c2 && rg.r1 === 0 && rg.r2 >= MAXR - 1);
    const fullRowSel = (r: number) => sel.some((rg) => r >= rg.r1 && r <= rg.r2 && rg.c1 === 0 && rg.c2 >= MAXC - 1);
    // column headers
    ctx.fillStyle = this.colors.headerBg; ctx.fillRect(0, 0, W, hh);
    const drawColHeader = (c: number, ox: number) => {
      const x = ox + this.colStart(c), w = this.colWidthPx(c);
      if (w <= 0) return;
      if (colSelected(c)) { ctx.fillStyle = fullColSel(c) ? this.colors.accent : this.colors.headerSel; ctx.fillRect(x, 0, w, hh); }
      ctx.fillStyle = colSelected(c) && fullColSel(c) ? "#fff" : this.colors.headerText;
      ctx.textAlign = "center";
      const name = colName(c);
      if (w > 14) ctx.fillText(name, x + w / 2, hh / 2 + 1, w - 2);
      ctx.strokeStyle = this.colors.grid; ctx.beginPath(); ctx.moveTo(x + w + 0.5, 0); ctx.lineTo(x + w + 0.5, hh); ctx.stroke();
    };
    ctx.save(); ctx.beginPath(); ctx.rect(hw + fw, 0, W - hw - fw, hh); ctx.clip();
    for (let c = Math.max(c0, fc); c <= c1; c++) drawColHeader(c, hw - sl);
    ctx.restore();
    if (fc) { ctx.save(); ctx.beginPath(); ctx.rect(hw, 0, fw, hh); ctx.clip(); for (let c = 0; c < fc; c++) drawColHeader(c, hw); ctx.restore(); }
    // row headers
    ctx.fillStyle = this.colors.headerBg; ctx.fillRect(0, hh, hw, H - hh);
    const drawRowHeader = (r: number, oy: number) => {
      const y = oy + this.rowStart(r), h = this.rowHeightPxZ(r);
      if (h <= 0) return;
      if (rowSelected(r)) { ctx.fillStyle = fullRowSel(r) ? this.colors.accent : this.colors.headerSel; ctx.fillRect(0, y, hw, h); }
      ctx.fillStyle = rowSelected(r) && fullRowSel(r) ? "#fff" : this.colors.headerText;
      ctx.textAlign = "center";
      if (h >= 9) ctx.fillText(String(r + 1), hw / 2, y + h / 2 + 1, hw - 4);
      ctx.strokeStyle = this.colors.grid; ctx.beginPath(); ctx.moveTo(0, y + h + 0.5); ctx.lineTo(hw, y + h + 0.5); ctx.stroke();
    };
    ctx.save(); ctx.beginPath(); ctx.rect(0, hh + fh, hw, H - hh - fh); ctx.clip();
    for (let r = Math.max(r0, fr); r <= r1; r++) drawRowHeader(r, hh - st);
    ctx.restore();
    if (fr) { ctx.save(); ctx.beginPath(); ctx.rect(0, hh, hw, fh); ctx.clip(); for (let r = 0; r < fr; r++) drawRowHeader(r, hh); ctx.restore(); }
    // corner
    ctx.fillStyle = this.colors.headerBg; ctx.fillRect(0, 0, hw, hh);
    ctx.strokeStyle = this.colors.grid; ctx.lineWidth = 1;
    ctx.beginPath(); ctx.moveTo(0, hh + 0.5); ctx.lineTo(W, hh + 0.5); ctx.moveTo(hw + 0.5, 0); ctx.lineTo(hw + 0.5, H); ctx.stroke();
    void s;
  }

  private drawCells(rows: [number, number], cols: [number, number], ox: number, oy: number) {
    const ctx = this.ctx, s = this.sheet(), z = this.zoom;
    const [ra, rb] = rows, [ca, cb] = cols;
    if (ra > rb || ca > cb) return;
    // gridlines
    if (s.view.showGridLines) {
      ctx.strokeStyle = this.colors.grid; ctx.lineWidth = 1; ctx.beginPath();
      const x0 = ox + this.colStart(ca), x1 = ox + this.colStart(cb) + this.colWidthPx(cb);
      const y0 = oy + this.rowStart(ra), y1 = oy + this.rowStart(rb) + this.rowHeightPxZ(rb);
      for (let r = ra; r <= rb; r++) { const y = oy + this.rowStart(r) + this.rowHeightPxZ(r); ctx.moveTo(x0, y + 0.5); ctx.lineTo(x1, y + 0.5); }
      for (let c = ca; c <= cb; c++) { const x = ox + this.colStart(c) + this.colWidthPx(c); ctx.moveTo(x + 0.5, y0); ctx.lineTo(x + 0.5, y1); }
      ctx.stroke();
    }
    // Pass 1: fills (merged cells drawn from their anchor, possibly outside the visible window)
    const merges = s.merges.filter((m) => !(m.r2 < ra || m.r1 > rb || m.c2 < ca || m.c1 > cb));
    const inMergeNotAnchor = (r: number, c: number) => merges.some((m) => inRange(m, r, c) && !(m.r1 === r && m.c1 === c));
    const drawFill = (r: number, c: number, x: number, y: number, w: number, h: number, cell: Cell | undefined, cs: CellStyle) => {
      if (cs.fill) { ctx.fillStyle = cs.fill; ctx.fillRect(x, y, w + 1, h + 1); }
      this.drawBar(cs, x, y, w, h);
      void r; void c; void cell;
    };
    const cellBox = (r: number, c: number) => {
      const m = merges.find((mm) => mm.r1 === r && mm.c1 === c);
      const x = ox + this.colStart(c), y = oy + this.rowStart(r);
      if (m) return { x, y, w: ox + this.colStart(m.c2) + this.colWidthPx(m.c2) - x, h: oy + this.rowStart(m.r2) + this.rowHeightPxZ(m.r2) - y };
      return { x, y, w: this.colWidthPx(c), h: this.rowHeightPxZ(r) };
    };
    const styleOf = (r: number, c: number, cell: Cell | undefined): number => {
      if (cell) return cell.s;
      const ri = s.rows.get(r); if (ri?.style) return ri.style;
      for (const ci of s.cols) if (c >= ci.min && c <= ci.max && ci.style) return ci.style;
      return 0;
    };
    const rules = !!this.looks && this.looks.any(s);
    // merged anchors may start before the visible range
    const extraAnchors = merges.filter((m) => m.r1 < ra || m.c1 < ca).map((m) => ({ r: m.r1, c: m.c1 }));
    for (const { r, c } of extraAnchors) { const cell = s.cells.get(key(r, c)); const cs = this.dress(r, c, this.styles.get(styleOf(r, c, cell))); const b = cellBox(r, c); drawFill(r, c, b.x, b.y, b.w, b.h, cell, cs); }
    for (let r = ra; r <= rb; r++) {
      const h = this.rowHeightPxZ(r); if (h <= 0) continue;
      for (let c = ca; c <= cb; c++) {
        const w = this.colWidthPx(c); if (w <= 0) continue;
        if (inMergeNotAnchor(r, c)) continue;
        const cell = s.cells.get(key(r, c));
        const si = styleOf(r, c, cell);
        if (!si && !cell && !rules) continue;
        const cs = this.dress(r, c, this.styles.get(si));
        const b = cellBox(r, c);
        drawFill(r, c, b.x, b.y, b.w, b.h, cell, cs);
      }
    }
    // Pass 2: text
    ctx.textBaseline = "alphabetic";
    const overflowTargets: { x: number; y: number; w: number; h: number }[] = [];
    for (const { r, c } of extraAnchors) {
      const cell = s.cells.get(key(r, c));
      if (!cell || ((cell.v === null || cell.v === "") && !(this.showFormulas && cell.f !== undefined))) continue;
      const cs = this.dress(r, c, this.styles.get(cell.s));
      const b = cellBox(r, c);
      this.drawText(r, c, cell, cs, b.x, b.y, b.w, b.h, overflowTargets);
    }
    for (let r = ra; r <= rb; r++) {
      const h = this.rowHeightPxZ(r); if (h <= 0) continue;
      for (let c = ca; c <= cb; c++) {
        if (inMergeNotAnchor(r, c)) continue;
        const cell = s.cells.get(key(r, c));
        if (!cell || ((cell.v === null || cell.v === "") && !(this.showFormulas && cell.f !== undefined))) continue;
        const w = this.colWidthPx(c); if (w <= 0) continue;
        const cs = this.dress(r, c, this.styles.get(cell.s));
        const b = cellBox(r, c), arrow = s.rawBlocks.length && hasList(s, r, c) ? this.listBtnRect(b.x, b.y, b.w, b.h).s : 0;
        this.drawText(r, c, cell, cs, b.x, b.y, arrow * 2 < b.w ? b.w - arrow : b.w, b.h, overflowTargets);
      }
    }
    // Pass 3: borders (after text so they are not covered)
    for (const { r, c } of extraAnchors) {
      const cell = s.cells.get(key(r, c));
      const si = styleOf(r, c, cell);
      if (!si && !rules) continue;
      const bd = this.dress(r, c, this.styles.get(si)).borders;
      if (!bd.top && !bd.bottom && !bd.left && !bd.right) continue;
      const b = cellBox(r, c);
      this.drawBorders(bd, b.x, b.y, b.w, b.h);
    }
    for (let r = ra; r <= rb; r++) {
      const h = this.rowHeightPxZ(r); if (h <= 0) continue;
      for (let c = ca; c <= cb; c++) {
        const cell = s.cells.get(key(r, c));
        const si = styleOf(r, c, cell);
        if (!si && !rules) continue;
        const cs = this.dress(r, c, this.styles.get(si));
        const bd = cs.borders;
        if (!bd.top && !bd.bottom && !bd.left && !bd.right) continue;
        const b = inMergeNotAnchor(r, c) ? null : cellBox(r, c);
        const x = b ? b.x : ox + this.colStart(c), y = b ? b.y : oy + this.rowStart(r);
        const w = b ? b.w : this.colWidthPx(c), hh2 = b ? b.h : h;
        this.drawBorders(bd, x, y, w, hh2);
      }
    }
    // filter buttons
    if (s.autoFilter && s.autoFilter.r1 >= ra && s.autoFilter.r1 <= rb) {
      const r = s.autoFilter.r1;
      for (let c = Math.max(ca, s.autoFilter.c1); c <= Math.min(cb, s.autoFilter.c2); c++) {
        const b = this.filterBtnRect(ox + this.colStart(c), oy + this.rowStart(r), this.colWidthPx(c), this.rowHeightPxZ(r));
        this.drawFilterButton(b.x, b.y, b.s, this.filteredCols(c));
      }
    }
    // cells with a note have a coloured corner
    for (const n of notesOf(this.wb, s).values()) {
      if (n.r > rb || n.c > cb) continue;
      const m = mergeAt(s, n.r, n.c); if ((m ? m.r2 : n.r) < ra || (m ? m.c2 : n.c) < ca) continue;
      const b = cellBox(n.r, n.c), q = Math.min(7 * z, b.w, b.h); if (q <= 0) continue;
      ctx.fillStyle = "#e8710a"; ctx.beginPath(); ctx.moveTo(b.x + b.w - q, b.y); ctx.lineTo(b.x + b.w + 0.5, b.y); ctx.lineTo(b.x + b.w + 0.5, b.y + q); ctx.fill();
    }
    // arrows of drop-down lists
    if (!this.showFormulas && s.rawBlocks.length) for (let r = ra; r <= rb; r++) for (let c = ca; c <= cb; c++) {
      if (inMergeNotAnchor(r, c) || !hasList(s, r, c)) continue;
      const b = cellBox(r, c), q = this.listBtnRect(b.x, b.y, b.w, b.h), cell = s.cells.get(key(r, c)), on = this.selection.active.r === r && this.selection.active.c === c;
      if (q.s < 7 * z || (!on && b.w < 2 * q.s)) continue;
      ctx.fillStyle = on ? this.colors.headerBg : this.dress(r, c, this.styles.get(styleOf(r, c, cell))).fill || this.colors.paper; ctx.fillRect(q.x, q.y, q.s, q.s);
      if (on) { ctx.strokeStyle = this.colors.frozenLine; ctx.lineWidth = 1; ctx.strokeRect(q.x + 0.5, q.y + 0.5, q.s - 1, q.s - 1); }
      const w = q.s * 0.24, mx = q.x + q.s / 2, my = q.y + q.s / 2;
      ctx.fillStyle = on ? this.colors.text : this.colors.frozenLine; ctx.beginPath(); ctx.moveTo(mx - w, my - w * 0.5); ctx.lineTo(mx + w, my - w * 0.5); ctx.lineTo(mx, my + w * 0.6); ctx.fill();
    }
    // page break lines
    if (this.pageBreaks && !this.hidePageBreaks) {
      ctx.strokeStyle = this.colors.accent; ctx.setLineDash([6, 4]); ctx.lineWidth = 1;
      for (const r of this.pageBreaks.rows) if (r >= ra && r <= rb + 1) { const y = oy + this.rowStart(r); ctx.beginPath(); ctx.moveTo(ox + this.colStart(ca), y + 0.5); ctx.lineTo(ox + this.colStart(cb) + this.colWidthPx(cb), y + 0.5); ctx.stroke(); }
      for (const c of this.pageBreaks.cols) if (c >= ca && c <= cb + 1) { const x = ox + this.colStart(c); ctx.beginPath(); ctx.moveTo(x + 0.5, oy + this.rowStart(ra)); ctx.lineTo(x + 0.5, oy + this.rowStart(rb) + this.rowHeightPxZ(rb)); ctx.stroke(); }
      ctx.setLineDash([]);
    }
  }

  /** The arrow of a list: at the right end of the cell, on the line of its text. */
  private listBtnRect(x: number, y: number, w: number, h: number): { x: number; y: number; s: number } {
    const s = Math.max(0, Math.min(16 * this.zoom, h - 3, w - 2));
    return { x: x + w - s - 1, y: y + h - s - 1.5, s };
  }
  /** A cell with those it is merged with, on the canvas. */
  mergedRect(r: number, c: number): Box {
    const m = mergeAt(this.sheet(), r, c), a = this.cellRect(m ? m.r1 : r, m ? m.c1 : c);
    if (!m) return a;
    const b = this.cellRect(m.r2, m.c2); return { x: a.x, y: a.y, w: b.x + b.w - a.x, h: b.y + b.h - a.y };
  }
  /** The same in the coordinates of the window. */
  cellOnScreen(r: number, c: number): Box { const b = this.mergedRect(r, c), o = this.canvas.getBoundingClientRect(); return { ...b, x: o.left + b.x, y: o.top + b.y }; }

  /**
   * Where the filter button sits in a header cell (x/y = cell top-left, w/h = its size). The
   * button shrinks with the cell and is clamped inside it, so a narrow column or a short
   * header row still shows one instead of pushing it up into the row above.
   */
  private filterBtnRect(x: number, y: number, w: number, h: number): { x: number; y: number; s: number } {
    const s = Math.max(FILTER_BTN_MIN, Math.min(15 * this.zoom, w - 2, h - 2));
    return { x: Math.max(x + 1, x + w - s - 2), y: Math.max(y + 1, y + h - s - 2), s };
  }

  /** Funnel button over a header cell; filled in the accent colour while the column filters. */
  private drawFilterButton(x: number, y: number, s: number, filtered: boolean) {
    const ctx = this.ctx;
    const rad = Math.min(3, s / 4);
    ctx.beginPath();
    ctx.moveTo(x + rad, y);
    ctx.arcTo(x + s, y, x + s, y + s, rad);
    ctx.arcTo(x + s, y + s, x, y + s, rad);
    ctx.arcTo(x, y + s, x, y, rad);
    ctx.arcTo(x, y, x + s, y, rad);
    ctx.closePath();
    ctx.fillStyle = filtered ? this.colors.accent : this.colors.headerBg;
    ctx.fill();
    ctx.strokeStyle = filtered ? this.colors.accent : this.colors.frozenLine;
    ctx.lineWidth = 1;
    ctx.stroke();
    // Funnel drawn in a unit box so rim, cone and stem keep their proportions at any size.
    const px = (u: number) => x + u * s, py = (v: number) => y + v * s;
    ctx.fillStyle = filtered ? "#ffffff" : this.colors.headerText;
    ctx.beginPath();
    ctx.moveTo(px(0.17), py(0.25));
    ctx.lineTo(px(0.83), py(0.25));
    ctx.lineTo(px(0.58), py(0.53));
    ctx.lineTo(px(0.58), py(0.81));
    ctx.lineTo(px(0.42), py(0.71));
    ctx.lineTo(px(0.42), py(0.53));
    ctx.closePath();
    ctx.fill();
  }

  private drawBorders(bd: CellStyle["borders"], x: number, y: number, w: number, h: number) {
    const ctx = this.ctx;
    const side = (s: { style: string; color: string } | null, x1: number, y1: number, x2: number, y2: number) => {
      if (!s) return;
      const thick = /thick/.test(s.style) ? 3 : /medium|double/.test(s.style) ? 2 : 1;
      ctx.strokeStyle = s.color; ctx.lineWidth = thick;
      if (/dash/.test(s.style)) ctx.setLineDash([4, 2]); else if (/dot/.test(s.style)) ctx.setLineDash([1, 2]); else ctx.setLineDash([]);
      const off = thick % 2 ? 0.5 : 0;
      ctx.beginPath(); ctx.moveTo(x1 + off, y1 + off); ctx.lineTo(x2 + off, y2 + off); ctx.stroke();
      if (s.style === "double") { ctx.lineWidth = 1; ctx.strokeStyle = this.colors.paper; ctx.beginPath(); ctx.moveTo(x1 + off, y1 + off); ctx.lineTo(x2 + off, y2 + off); ctx.stroke(); }
    };
    side(bd.top, x, y, x + w, y);
    side(bd.bottom, x, y + h, x + w, y + h);
    side(bd.left, x, y, x, y + h);
    side(bd.right, x + w, y, x + w, y + h);
    ctx.setLineDash([]); ctx.lineWidth = 1;
  }

  private drawText(r: number, c: number, cell: Cell, cs: CellStyle, x: number, y: number, w: number, h: number, _ov: any[]) {
    const ctx = this.ctx, s = this.sheet(), z = this.zoom;
    const picture = cell.vm ? cellPicture(this.wb, cell) : null;
    if (picture) {
      const size = this.pictureSize(picture), f = size ? Math.min((w - 2) / size.w, (h - 2) / size.h) : 0;
      if (size && f > 0) paintPicture(ctx, this.wb, picture, { x: x + (w - size.w * f) / 2, y: y + (h - size.h * f) / 2, w: size.w * f, h: size.h * f }, null, null, z, this.dpr, () => this.schedule());
      return;
    }
    if (cs.look?.icon) {
      const i = iconOf(cs.look.icon), q = Math.min(cs.fontSize * z * 96 / 72, h - 2, w - 2) / 16;
      if (q > 0) { ctx.save(); ctx.translate(x + 2 * z + 8 * q, cs.valign === "top" ? y + 2 + 8 * q : cs.valign === "center" ? y + h / 2 : y + h - 2 - 8 * q); ctx.rotate((i.turn * Math.PI) / 180); ctx.scale(q, q); ctx.translate(-8, -8); ctx.fillStyle = i.color; ctx.fill(new Path2D(i.d), "evenodd"); ctx.restore(); }
      x += 16 * q; w -= 16 * q;
    }
    if (cs.look?.hideValue && !this.showFormulas) return;
    const d = this.displayText(cell, cs);
    let text = d.text;
    if (!text) return;
    ctx.font = this.font(cs);
    ctx.fillStyle = d.color || cs.color || this.colors.text;
    const pad = 3 * z;
    const isNum = typeof cell.v === "number" || typeof cell.v === "boolean" || isError(cell.v);
    let halign = cs.halign;
    if (halign === "general") halign = d.align === "right" ? "right" : d.align === "center" ? "center" : typeof cell.v === "number" ? "right" : "left";
    if (halign === "fill" || halign === "justify" || halign === "centerContinuous") halign = "left";
    const indent = cs.indent * 9 * z;
    const lines: string[] = [];
    const fontPx = cs.fontSize * z * 96 / 72;
    const lineH = Math.round(fontPx * 1.25);
    if (cs.wrap || text.includes("\n")) {
      for (const para of text.split("\n")) {
        if (!cs.wrap) { lines.push(para); continue; }
        // word wrap
        const words = para.split(/(\s+)/);
        let cur = "";
        for (const wd of words) {
          const trial = cur + wd;
          if (ctx.measureText(trial).width <= w - 2 * pad - indent || !cur) cur = trial; else { lines.push(cur.trimEnd()); cur = wd.trimStart(); }
        }
        lines.push(cur.trimEnd());
      }
    } else lines.push(text);
    // Horizontal overflow into empty neighbours (single line, not wrapped). A number behaves like
    // plain text: it spills into the empty cells to the RIGHT and its tail is clipped by the first
    // non-empty cell — never ####, never shrunk. Left-aligned text spills the same way; explicitly
    // centred cells spill both ways; right-aligned text spills left, the way Excel does.
    let clipX = x, clipW = w;
    let eff = halign;
    let textW = ctx.measureText(lines[0]).width;
    if (!cs.wrap && lines.length === 1 && textW + 2 * pad + indent > w) {
      const spillRight = (): number => {
        let cc = c + 1, ext = 0;
        const merge = mergeAt(s, r, c);
        if (merge) cc = merge.c2 + 1;
        while (ext < textW + 2 * pad - w && cc < c + 60) {
          const nb = s.cells.get(key(r, cc));
          if (nb && nb.v !== null && nb.v !== "") break;
          if (mergeAt(s, r, cc)) break;
          ext += this.colWidthPx(cc); cc++;
        }
        return ext;
      };
      if (halign === "left" || (isNum && halign === "right")) {
        // numbers and left text: bleed right, tail hidden when the neighbour is filled
        clipW = w + spillRight();
        eff = "left";
      } else if (halign === "center") {
        const ext = spillRight();
        let lc = c - 1, lext = 0;
        while (lext < (textW + 2 * pad - w) / 2 && lc >= 0 && c - lc < 60) { const nb = s.cells.get(key(r, lc)); if ((nb && nb.v !== null && nb.v !== "") || mergeAt(s, r, lc)) break; lext += this.colWidthPx(lc); lc--; }
        clipX = x - lext; clipW = w + ext + lext;
      } else {
        // right-aligned text spills left
        let lc = c - 1, lext = 0;
        while (lext < textW + 2 * pad - w && lc >= 0 && c - lc < 60) { const nb = s.cells.get(key(r, lc)); if ((nb && nb.v !== null && nb.v !== "") || mergeAt(s, r, lc)) break; lext += this.colWidthPx(lc); lc--; }
        clipX = x - lext; clipW = w + lext;
      }
    }
    ctx.save();
    ctx.beginPath(); ctx.rect(clipX, y, clipW, h); ctx.clip();
    const totalH = lines.length * lineH;
    let ty: number;
    if (cs.valign === "top") ty = y + pad / 2 + fontPx;
    else if (cs.valign === "center") ty = y + (h - totalH) / 2 + fontPx;
    else ty = y + h - totalH + fontPx - pad / 2 - (lineH - fontPx) / 2;
    ctx.textAlign = eff === "right" ? "right" : eff === "center" ? "center" : "left";
    const tx = eff === "right" ? clipX + clipW - pad - indent : eff === "center" ? clipX + clipW / 2 : clipX + pad + indent;
    for (const line of lines) {
      ctx.fillText(line, tx, ty);
      if (cs.underline || cs.strike) {
        const lw = ctx.measureText(line).width;
        const lx = eff === "right" ? tx - lw : eff === "center" ? tx - lw / 2 : tx;
        ctx.strokeStyle = ctx.fillStyle as string; ctx.lineWidth = Math.max(1, z);
        if (cs.underline) { ctx.beginPath(); ctx.moveTo(lx, ty + 2 * z); ctx.lineTo(lx + lw, ty + 2 * z); ctx.stroke(); }
        if (cs.strike) { ctx.beginPath(); ctx.moveTo(lx, ty - fontPx * 0.3); ctx.lineTo(lx + lw, ty - fontPx * 0.3); ctx.stroke(); }
      }
      ty += lineH;
      if (ty - fontPx > y + h) break;
    }
    ctx.restore();
  }

  /** The bar of a conditional format, inside the cell. */
  private drawBar(cs: CellStyle, x: number, y: number, w: number, h: number) {
    const b = cs.look?.bar; if (!b) return;
    this.ctx.fillStyle = b.color; this.ctx.fillRect(x + 1 + b.from * (w - 2), y + 1, (b.to - b.from) * (w - 2), h - 2);
  }

  private pictureSize(part: string): { w: number; h: number } | null {
    const l = pictureOf(this.wb, part, () => this.schedule());
    return l?.ok ? { w: l.img.naturalWidth || 300, h: l.img.naturalHeight || 150 } : null;
  }

  private drawSelection(ox: number, oy: number) {
    const ctx = this.ctx, z = this.zoom;
    const sel = this.selection;
    // highlights (formula references)
    for (const hl of this.highlights) {
      if (hl.sheet && hl.sheet.toLowerCase() !== this.sheet().name.toLowerCase()) continue;
      const rg = hl.range;
      const x = ox + this.colStart(rg.c1), y = oy + this.rowStart(rg.r1);
      const w = ox + this.colStart(rg.c2) + this.colWidthPx(rg.c2) - x, h = oy + this.rowStart(rg.r2) + this.rowHeightPxZ(rg.r2) - y;
      ctx.fillStyle = hl.color + "22"; ctx.fillRect(x, y, w, h);
      ctx.strokeStyle = hl.color; ctx.lineWidth = 2; ctx.strokeRect(x + 1, y + 1, w - 2, h - 2);
    }
    if (this.clipRange) {
      const rg = this.clipRange;
      const x = ox + this.colStart(rg.c1), y = oy + this.rowStart(rg.r1);
      const w = ox + this.colStart(rg.c2) + this.colWidthPx(rg.c2) - x, h = oy + this.rowStart(rg.r2) + this.rowHeightPxZ(rg.r2) - y;
      ctx.save(); ctx.strokeStyle = this.colors.accent; ctx.lineWidth = 2; ctx.setLineDash([5, 3]); ctx.lineDashOffset = -this.dashOffset; ctx.strokeRect(x + 1, y + 1, w - 2, h - 2); ctx.restore();
      if (!this.dashTimer) this.dashTimer = window.setInterval(() => { if (!this.clipRange) { clearInterval(this.dashTimer); this.dashTimer = 0; return; } this.dashOffset = (this.dashOffset + 1) % 16; this.schedule(); }, 120);
    }
    const drawRange = (rg: Range, primary: boolean) => {
      const x = ox + this.colStart(rg.c1), y = oy + this.rowStart(rg.r1);
      const x2 = ox + this.colStart(Math.min(rg.c2, this.ncols - 1)) + this.colWidthPx(Math.min(rg.c2, this.ncols - 1));
      const y2 = oy + this.rowStart(Math.min(rg.r2, this.nrows - 1)) + this.rowHeightPxZ(Math.min(rg.r2, this.nrows - 1));
      const w = (rg.c2 >= this.ncols - 1 ? this.host.clientWidth * 4 : x2 - x), h = (rg.r2 >= this.nrows - 1 ? this.host.clientHeight * 4 : y2 - y);
      ctx.fillStyle = this.colors.selFill; ctx.fillRect(x, y, w, h);
      if (primary) {
        // active cell stays unfilled
        const a = sel.active;
        const am = mergeAt(this.sheet(), a.r, a.c);
        const ax = ox + this.colStart(a.c), ay = oy + this.rowStart(a.r);
        const aw = am ? ox + this.colStart(am.c2) + this.colWidthPx(am.c2) - ax : this.colWidthPx(a.c);
        const ah = am ? oy + this.rowStart(am.r2) + this.rowHeightPxZ(am.r2) - ay : this.rowHeightPxZ(a.r);
        if (rg.r1 !== rg.r2 || rg.c1 !== rg.c2) {
          ctx.save(); ctx.globalCompositeOperation = "destination-out"; ctx.fillStyle = "#000"; ctx.fillRect(ax, ay, aw, ah); ctx.restore();
          // re-fill any cell fill under the active cell
          const cell = this.sheet().cells.get(key(a.r, a.c));
          const cs = this.dress(a.r, a.c, this.styles.get(cell ? cell.s : 0));
          ctx.fillStyle = cs.fill || this.colors.paper; ctx.fillRect(ax, ay, aw, ah); this.drawBar(cs, ax, ay, aw, ah);
          if (cell) this.drawText(a.r, a.c, cell, cs, ax, ay, aw, ah, []);
        }
        ctx.strokeStyle = this.colors.accent; ctx.lineWidth = 2 * Math.max(1, Math.min(z, 1.5));
        ctx.strokeRect(x + 1, y + 1, w - 2, h - 2);
        // fill handle
        const hs = FILL_HANDLE;
        ctx.fillStyle = this.colors.accent; ctx.fillRect(x + w - hs / 2 - 1, y + h - hs / 2 - 1, hs + 1, hs + 1);
        ctx.strokeStyle = this.colors.paper; ctx.lineWidth = 1; ctx.strokeRect(x + w - hs / 2 - 1.5, y + h - hs / 2 - 1.5, hs + 2, hs + 2);
      } else {
        ctx.strokeStyle = this.colors.accent; ctx.lineWidth = 1; ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
      }
    };
    sel.ranges.forEach((rg, i) => drawRange(rg, i === 0));
    if (this.drag?.kind === "fill" && this.drag.fillTarget) {
      const t = this.drag.fillTarget;
      const x = ox + this.colStart(t.c1), y = oy + this.rowStart(t.r1);
      const w = ox + this.colStart(t.c2) + this.colWidthPx(t.c2) - x, h = oy + this.rowStart(t.r2) + this.rowHeightPxZ(t.r2) - y;
      ctx.strokeStyle = this.colors.frozenLine; ctx.setLineDash([3, 3]); ctx.lineWidth = 1.5; ctx.strokeRect(x + 1, y + 1, w - 2, h - 2); ctx.setLineDash([]);
    }
    if (this.drag?.kind === "move" && this.drag.moveTarget) {
      const t = this.drag.moveTarget;
      const x = ox + this.colStart(t.c1), y = oy + this.rowStart(t.r1);
      const w = ox + this.colStart(t.c2) + this.colWidthPx(t.c2) - x, h = oy + this.rowStart(t.r2) + this.rowHeightPxZ(t.r2) - y;
      ctx.strokeStyle = this.colors.accent; ctx.lineWidth = 2; ctx.strokeRect(x + 1, y + 1, w - 2, h - 2);
    }
  }

  /** Pixel width needed to fit column c (for auto-fit): every non-empty cell to the end of the sheet. */
  measureColumn(c: number): number {
    const s = this.sheet(); const ctx = this.ctx;
    let best = 0;
    for (let r = 0; r <= s.maxRow; r++) {
      const cell = s.cells.get(key(r, c));
      if (!cell || cell.v === null || cell.v === "") continue;
      const cs = this.dress(r, c, this.styles.get(cell.s));
      const t = this.displayText(cell, cs).text;
      ctx.font = this.font(cs);
      const wv = Math.max(...t.split("\n").map((l) => ctx.measureText(l).width));
      best = Math.max(best, wv + (cs.look?.icon ? 18 : 8) * this.zoom + cs.indent * 9 * this.zoom);
    }
    return best / this.zoom;
  }

  /** Pixel height needed to fit row r (wrapped text). */
  measureRow(r: number): number {
    const s = this.sheet(); const ctx = this.ctx;
    let best = 0;
    for (let c = 0; c <= s.maxCol; c++) {
      const cell = s.cells.get(key(r, c));
      if (!cell || cell.v === null || cell.v === "") continue;
      const cs = this.dress(r, c, this.styles.get(cell.s));
      const fontPx = cs.fontSize * 96 / 72;
      const lineH = Math.round(fontPx * 1.25);
      let lines = 1;
      const t = this.displayText(cell, cs).text;
      if (cs.wrap) {
        ctx.font = this.font(cs);
        const w = (this.colX.length > c + 1 ? this.colWidthPx(c) / this.zoom : charsToPx(colWidthChars(s, c))) - 6;
        lines = 0;
        for (const para of t.split("\n")) { let cur = ""; let ln = 1; for (const wd of para.split(/(\s+)/)) { const trial = cur + wd; if (ctx.measureText(trial).width / this.zoom <= w || !cur) cur = trial; else { ln++; cur = wd.trimStart(); } } lines += ln; }
      } else lines = t.split("\n").length;
      best = Math.max(best, lines * lineH + 4);
    }
    return best || rowHeightPx(s, r);
  }
}

function colIndexOf(name: string): number { let n = 0; for (let i = 0; i < name.length; i++) n = n * 26 + (name.charCodeAt(i) - 64); return n - 1; }

