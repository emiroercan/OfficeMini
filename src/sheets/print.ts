// Printing a worksheet: the used range (or a selection) is rendered as an HTML
// table with the cell styles, frozen rows become a repeating <thead>, and the
// page is scaled to fit the paper width when asked. Otherwise columns that do not
// fit go on further pages, as browsers do not continue a page sideways.
import { CondFormats, iconOf } from "./condformat";
import { Workbook, Sheet, Range, key, colWidthChars, colHidden, charsToPx, rowHeightPx, mergeAt, inRange } from "./model";
import { StyleResolver } from "./render-style";
import { fontFamilyCss } from "./render-style";
import { emptyStyle } from "./edit";
import { el } from "../ui/widgets";
import { showDialog } from "../ui/dialog-core";
import { setDarkMode, isDarkMode } from "../docx/props";
import { Shape, Corner, Box, shapesOf, paintShape, cellPicture, pictureOf } from "./drawings";

export interface PrintOptions { range: "sheet" | "selection"; orientation: "portrait" | "landscape"; fit: boolean; gridlines: boolean; headers: boolean; paper: "A4" | "Letter"; repeatHeader: boolean; }

let lastOptions: PrintOptions = { range: "sheet", orientation: "portrait", fit: true, gridlines: false, headers: false, paper: "A4", repeatHeader: true };

export function printDialog(hasSelection: boolean): Promise<PrintOptions | null> {
  return new Promise((resolve) => {
    const o = { ...lastOptions };
    const sel = el("select", null, el("option", { value: "sheet" }, "Whole sheet"), el("option", { value: "selection", disabled: !hasSelection || undefined }, "Selected cells"));
    sel.value = hasSelection ? o.range : "sheet";
    const orient = el("select", null, el("option", { value: "portrait" }, "Portrait"), el("option", { value: "landscape" }, "Landscape"));
    orient.value = o.orientation;
    const paper = el("select", null, el("option", { value: "A4" }, "A4"), el("option", { value: "Letter" }, "Letter"));
    paper.value = o.paper;
    const cb = (label: string, v: boolean) => { const c = el("input", { type: "checkbox" }); c.checked = v; return { el: el("label", { style: { display: "flex", alignItems: "center", gap: "6px", color: "var(--ui-fg)" } }, c, label), c }; };
    const fit = cb("Fit to page width", o.fit), grid = cb("Print gridlines", o.gridlines), heads = cb("Print row and column headers", o.headers), rep = cb("Repeat frozen rows on every page", o.repeatHeader);
    const body = el("div", null,
      el("div", { class: "grid2" }, el("label", null, "Print"), sel, el("label", null, "Orientation"), orient, el("label", null, "Paper"), paper),
      el("div", { style: { marginTop: "10px", display: "flex", flexDirection: "column", gap: "4px" } }, fit.el, grid.el, heads.el, rep.el));
    let done = false;
    showDialog("Print", body, [
      { label: "Cancel" },
      { label: "Print", primary: true, action: () => { done = true; lastOptions = { range: sel.value as any, orientation: orient.value as any, paper: paper.value as any, fit: fit.c.checked, gridlines: grid.c.checked, headers: heads.c.checked, repeatHeader: rep.c.checked }; resolve(lastOptions); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

function esc(s: string) { return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\n/g, "<br>"); }
/** For a style attribute: font names are quoted, and a bare quote would end the attribute there. */
function escAttr(s: string) { return s.replace(/&/g, "&amp;").replace(/"/g, "&quot;"); }

export async function printSheet(sheet: Sheet, styles: StyleResolver, range: Range | null, o: PrintOptions, date1904: boolean, looks: CondFormats | null = null): Promise<void> {
  const wb = styles.wb, shapes = shapesOf(wb, sheet);
  await picturesReady(wb, sheet, shapes);
  const wasDark = isDarkMode();
  if (wasDark) { setDarkMode(false); styles.invalidate(); }
  const rg: Range = range ? { ...range } : { r1: 0, c1: 0, r2: Math.max(sheet.maxRow, 0), c2: Math.max(sheet.maxCol, 0) };
  // Where the pictures are, in px from the corner of the sheet; a whole sheet is printed as far as they reach.
  const xs = edges((c) => wideOf(sheet, c)), ys = edges((r) => rowHeightPx(sheet, r)), over = shapes.map((s) => ({ s, b: boxOn(s, xs, ys) })).filter((x) => x.b.w > 0 || x.b.h > 0);
  if (!range) for (const { b } of over) { rg.r2 = Math.max(rg.r2, ys.at(b.y + b.h - 1)); rg.c2 = Math.max(rg.c2, xs.at(b.x + b.w - 1)); }
  const all: number[] = [];
  for (let c = rg.c1; c <= rg.c2; c++) if (!colHidden(sheet, c)) all.push(c);
  const wide = (c: number) => wideOf(sheet, c);
  const widthOf = (cs: number[]) => cs.reduce((a, c) => a + wide(c), 0) + (o.headers ? 40 : 0);
  const totalW = widthOf(all);
  const paperW = (o.paper === "A4" ? 210 : 215.9) - 20, paperH = (o.paper === "A4" ? 297 : 279.4) - 20; // mm minus margins
  const availW = (o.orientation === "landscape" ? paperH : paperW) * 96 / 25.4;
  const scale = o.fit && totalW > availW ? availW / totalW : 1;
  // The columns side by side on one page.
  const strips: number[][] = [[]];
  for (const c of all) {
    const cur = strips[strips.length - 1];
    if (!o.fit && cur.length && widthOf([...cur, c]) > availW) strips.push([c]); else cur.push(c);
  }
  const frozen = o.repeatHeader && sheet.freeze && !sheet.autoFreeze && rg.r1 === 0 ? Math.min(sheet.freeze.rows, rg.r2 - rg.r1) : 0;
  const ink = document.createElement("canvas").getContext("2d");
  const filled = (r: number, c: number) => { const v = sheet.cells.get(key(r, c))?.v; return (v !== null && v !== undefined && v !== "") || !!mergeAt(sheet, r, c); };
  /** Room for text in the empty cells beside c, up to `need` pixels: the rule the grid draws by. */
  const room = (r: number, c: number, step: 1 | -1, need: number, end: number) => {
    let got = 0;
    for (let cc = c + step; got < need && Math.abs(cc - c) < 60 && (step > 0 ? cc <= end : cc >= end) && !filled(r, cc); cc += step) got += wide(cc);
    return got;
  };

  const tableHtml = (cols: number[]): string => {
    // Each picture hangs in the first printed cell it touches.
    const hung = new Map<number, string>();
    for (const { s, b } of over) {
      let r = rg.r1; while (r <= rg.r2 && (ys.to(r) <= b.y || rowHeightPx(sheet, r) === 0)) r++;
      const c = cols.find((cc) => xs.to(cc) > b.x);
      if (r > rg.r2 || c === undefined || ys.from(r) >= b.y + b.h || xs.from(c) >= b.x + b.w) continue;
      const m = mergeAt(sheet, r, c), ar = m ? Math.max(m.r1, rg.r1) : r, ac = m ? cols.find((cc) => cc >= m.c1) ?? c : c, k = key(ar, ac);
      hung.set(k, (hung.get(k) || "") + shapeHtml(wb, s, { x: b.x - xs.from(ac), y: b.y - ys.from(ar), w: b.w, h: b.h }));
    }
    const skip = new Set<number>(), tableW = widthOf(cols), first = cols[0], last = cols[cols.length - 1];
    const cellHtml = (r: number, c: number): string => {
      const k = key(r, c);
      if (skip.has(k)) return "";
      const m = mergeAt(sheet, r, c);
      let span = "", at = c, width = wide(c), below = c;
      let cell = sheet.cells.get(k);
      if (m) {
        // the first printed cell of the merge acts as its anchor (the real anchor may lie outside the printed range)
        const ar = Math.max(m.r1, rg.r1), ac = cols.find((cc) => cc >= m.c1) ?? c;
        if (ar !== r || ac !== c) return "";
        const rowsIn: number[] = []; for (let rr = r; rr <= Math.min(m.r2, rg.r2); rr++) if (rowHeightPx(sheet, rr) > 0) rowsIn.push(rr);
        const inside = cols.filter((cc) => cc >= c && cc <= m.c2), rs = Math.max(1, rowsIn.length);
        span = `${rs > 1 ? ` rowspan="${rs}"` : ""}${inside.length > 1 ? ` colspan="${inside.length}"` : ""}`;
        for (let rr = r; rr <= Math.min(m.r2, rg.r2); rr++) for (const cc of cols) if (cc >= c && cc <= m.c2 && (rr !== r || cc !== c)) skip.add(key(rr, cc));
        cell = sheet.cells.get(key(m.r1, m.c1));
        width = inside.reduce((w, cc) => w + wide(cc), 0); below = m.c2;
        if (all.find((cc) => cc >= m.c1) !== c && cell) cell = { v: null, s: cell.s };   // goes on from the page before, where its text is
      }
      const dress = (rr: number, cc: number, i: number) => styles.dress(styles.get(i), looks ? looks.at(sheet, rr, cc) : null);
      const own = dress(m ? m.r1 : r, m ? m.c1 : c, cell ? cell.s : emptyStyle(sheet, r, c));
      let cs = own;
      // Nothing here, but the text of a cell on the page before may run on into this one.
      if (c === first && c !== all[0] && !m && !filled(r, c)) for (let cc = c - 1; cc >= rg.c1 && c - cc < 60; cc--) if (filled(r, cc)) { if (!mergeAt(sheet, r, cc)) { at = cc; cell = sheet.cells.get(key(r, cc))!; cs = dress(r, cc, cell.s); } break; }
      const rd = cell && !cs.look?.hideValue ? styles.render(cell, cs) : { text: "", color: null, align: null };
      const number = !!cell && (typeof cell.v === "number" || typeof cell.v === "boolean");
      let align = cs.halign === "general" ? rd.align || (number ? "right" : "left") : cs.halign;
      if (align === "fill" || align === "centerContinuous") align = "left";
      const font = `${cs.italic ? "italic " : ""}${cs.bold ? "bold " : ""}${cs.fontSize}pt ${fontFamilyCss(cs.fontName)}`;
      const indent = cs.indent * 9, st: string[] = [`font:${font}`];
      if (rd.color || cs.color) st.push("color:" + (rd.color || cs.color));
      const bar = own.look?.bar, pct = (n: number) => (n * 100).toFixed(1) + "%";
      if (own.fill || bar) st.push("background:" + (bar ? `linear-gradient(90deg,transparent ${pct(bar.from)},${bar.color} ${pct(bar.from)},${bar.color} ${pct(bar.to)},transparent ${pct(bar.to)}) ` : "") + (own.fill || ""));
      st.push("vertical-align:" + (cs.valign === "center" ? "middle" : cs.valign));
      if (cs.underline || cs.strike) st.push("text-decoration:" + (cs.underline ? "underline " : "") + (cs.strike ? "line-through" : ""));
      let text = esc(rd.text);
      if (cs.wrap && at === c) st.push("white-space:pre-wrap;overflow-wrap:anywhere");
      else {
        st.push("white-space:pre");
        let need = 0;
        if (ink && rd.text && !rd.text.includes("\n") && !cs.wrap) { ink.font = font; need = ink.measureText(rd.text).width + 7 + indent - (at === c ? width : wide(at)); }
        if (at !== c) {
          // The part of the text that did not fit on the page before.
          let before = 0; for (let cc = at; cc < c; cc++) before += wide(cc);
          const over = align === "left" || number ? need + wide(at) - before : 0;
          text = over > 0 ? `<div style="width:${Math.min(over, width - 6 + room(r, c, 1, over, last))}px;overflow:hidden"><div style="margin-left:${indent - before}px">${text}</div></div>` : "";
          align = "left";
        } else if (need > 0) {
          if (number && align === "right") align = "left";   // a long number shows its beginning
          let left = 0, right = 0;
          if (align !== "right") {
            right = room(r, below, 1, align === "center" ? need / 2 : need, last);
            // Past the last column there is only paper.
            if (right < need && last === all[all.length - 1] && !range) { let cc = below + 1; while (cc <= last && !filled(r, cc)) cc++; if (cc > last) right += Math.max(0, Math.min(need - right, availW / scale - tableW)); }
          }
          if (align === "right" || align === "center") left = room(r, c, -1, align === "center" ? need / 2 : need, first);
          text = `<div style="width:${width - 6 - (align === "center" ? 0 : indent) + left + right}px;margin-left:${-left}px;overflow:hidden">${text}</div>`;
        }
      }
      st.push("text-align:" + align);
      if (indent && at === c) st.push(`padding-${align === "right" ? "right" : "left"}:${3 + indent}px`);
      for (const side of ["top", "bottom", "left", "right"] as const) {
        const b = own.borders[side];
        if (b) st.push(`border-${side}:${b.style === "double" ? "3px double" : b.style === "thick" ? "2.5px solid" : /medium/.test(b.style) ? "1.5px " + (/dash/i.test(b.style) ? "dashed" : "solid") : /dash/i.test(b.style) ? "1px dashed" : b.style === "dotted" || b.style === "hair" ? "1px dotted" : "1px solid"} ${b.color}`);
      }
      const inCell = cell?.vm ? cellPicture(wb, cell) : null, l = inCell ? pictureOf(wb, inCell, () => {}) : null;
      if (l) text = `<img src="${l.url}" style="display:block;margin:auto;max-width:${width - 6}px;max-height:${rowHeightPx(sheet, r) - 2}px">`;
      if (own.look?.icon && cell) { const i = iconOf(own.look.icon); st.push("position:relative"); text = `<svg viewBox="0 0 16 16" style="position:absolute;left:2px;bottom:2px;width:${own.fontSize}pt;height:${own.fontSize}pt"><path d="${i.d}" fill="${i.color}" fill-rule="evenodd" transform="rotate(${i.turn} 8 8)"/></svg>` + text; }
      const objects = hung.get(k);
      if (objects) { st.push("position:relative"); text = objects + text; }
      return `<td${span} style="${escAttr(st.join(";"))}">${text}</td>`;
    };
    const rowHtml = (r: number) => {
      if (rowHeightPx(sheet, r) === 0) return "";
      let h = `<tr style="height:${rowHeightPx(sheet, r)}px">`;
      if (o.headers) h += `<th class="rh">${r + 1}</th>`;
      for (const c of cols) h += cellHtml(r, c);
      return h + "</tr>";
    };
    let html = `<table class="ps" style="width:${tableW}px">`;
    html += "<colgroup>" + (o.headers ? '<col style="width:40px">' : "") + cols.map((c) => `<col style="width:${wide(c)}px">`).join("") + "</colgroup>";
    if (o.headers || frozen) {
      html += "<thead>";
      if (o.headers) html += "<tr>" + '<th class="rh"></th>' + cols.map((c) => `<th class="ch">${colLetter(c)}</th>`).join("") + "</tr>";
      for (let r = rg.r1; r < rg.r1 + frozen; r++) html += rowHtml(r);
      html += "</thead>";
    }
    html += "<tbody>";
    for (let r = rg.r1 + frozen; r <= rg.r2; r++) html += rowHtml(r);
    return html + "</tbody></table>";
  };
  const wrap = document.createElement("div");
  wrap.id = "print-sheet";
  wrap.innerHTML = strips.map(tableHtml).join("");
  wrap.style.zoom = String(scale);
  const style = document.createElement("style");
  style.id = "print-sheet-style";
  style.textContent = `
    #print-sheet { display: none; }
    @media print {
      @page { size: ${o.paper} ${o.orientation}; margin: 10mm; }
      body > #app, #overlay, #tooltip { display: none !important; }
      html, body { overflow: visible !important; height: auto !important; background: #fff !important; }
      #print-sheet { display: block; color: #000; }
      #print-sheet table.ps { border-collapse: collapse; table-layout: fixed; }
      #print-sheet td, #print-sheet th { padding: 1px 3px; box-sizing: border-box; ${o.gridlines ? "border: 1px solid #c8c8c8;" : ""} }
      #print-sheet th { font: 9pt ${fontFamilyCss("Calibri")}; color: #555; background: #f0f0f0; border: 1px solid #c8c8c8; text-align: center; }
      #print-sheet table.ps + table.ps { break-before: page; }
      #print-sheet thead { display: table-header-group; }
      #print-sheet tr { page-break-inside: avoid; }
      #print-sheet, #print-sheet * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    }`;
  document.head.appendChild(style);
  document.body.appendChild(wrap);
  return new Promise<void>((resolve) => {
    let finished = false;
    const done = () => {
      if (finished) return; finished = true;
      window.removeEventListener("afterprint", done);
      wrap.remove(); style.remove();
      if (wasDark) { setDarkMode(true); styles.invalidate(); }
      resolve();
    };
    window.addEventListener("afterprint", done);
    // Some webviews never fire afterprint, and a print dialog can stay open for a long time: tear down only when
    // the print media query goes back to screen, or after a long safety timeout.
    const mq = window.matchMedia("print");
    let wasPrint = false;
    const onMq = (ev: MediaQueryListEvent) => { if (ev.matches) wasPrint = true; else if (wasPrint) { mq.removeEventListener("change", onMq); done(); } };
    mq.addEventListener("change", onMq);
    requestAnimationFrame(() => requestAnimationFrame(() => { try { window.print(); } catch { done(); } setTimeout(done, 10 * 60 * 1000); }));
  });
  void date1904; void inRange;
}

const wideOf = (sheet: Sheet, c: number) => (colHidden(sheet, c) ? 0 : charsToPx(colWidthChars(sheet, c)));
/** Running totals of widths or heights, worked out as far as they are asked for. */
function edges(size: (i: number) => number) {
  const sum = [0], from = (i: number) => { while (sum.length <= i) sum.push(sum[sum.length - 1] + size(sum.length - 1)); return sum[i]; };
  return { from, to: (i: number) => from(i + 1), size, at(v: number) { let i = 0; while (i < 20000 && from(i + 1) <= v) i++; return i; } };
}
type Edges = ReturnType<typeof edges>;
function boxOn(s: Shape, xs: Edges, ys: Edges): Box {
  const { from, to, pos, size } = s.anchor, at = (k: Corner) => ({ x: xs.from(k.c) + Math.min(k.dx, xs.size(k.c)), y: ys.from(k.r) + Math.min(k.dy, ys.size(k.r)) }), a = from ? at(from) : { x: pos?.x || 0, y: pos?.y || 0 };
  if (to) { const b = at(to); return { ...a, w: Math.max(0, b.x - a.x), h: Math.max(0, b.y - a.y) }; }
  return { ...a, w: size?.w || 0, h: size?.h || 0 };
}
/** Pictures have to be loaded before the page goes to the printer; one that takes too long is left out. */
async function picturesReady(wb: Workbook, sheet: Sheet, shapes: Shape[]) {
  const parts = new Set<string>();
  for (const s of shapes) { if (s.media) parts.add(s.media); for (const a of s.art) if (a.src) parts.add(a.src); }
  for (const c of sheet.cells.values()) if (c.vm) { const p = cellPicture(wb, c); if (p) parts.add(p); }
  const all = Array.from(parts, (p) => { const l = pictureOf(wb, p, () => {}); return l && !l.ok ? l.img.decode().catch(() => {}) : null; });
  if (all.length) await Promise.race([Promise.all(all), new Promise((r) => setTimeout(r, 10000))]);
}
/** A picture as it is; a shape as it is drawn on the screen, in twice the resolution of the page. */
function shapeHtml(wb: Workbook, s: Shape, b: Box): string {
  const style = `position:absolute;left:${b.x}px;top:${b.y}px;width:${b.w}px;height:${b.h}px;max-width:none;`;
  const l = s.kind === "picture" && s.media ? pictureOf(wb, s.media, () => {}) : null;
  if (l?.ok && !s.crop && !s.round) return `<img src="${l.url}" style="${style}${s.rot || s.flipH || s.flipV ? `transform:rotate(${s.rot}deg) scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1});` : ""}">`;
  const k = Math.min(3, 4000 / Math.max(b.w, b.h, 1)), m = s.rot ? Math.ceil(Math.hypot(b.w, b.h) / 2) : 4, c = document.createElement("canvas"), W = b.w + 2 * m, H = b.h + 2 * m;
  c.width = Math.ceil(W * k); c.height = Math.ceil(H * k);
  const g = c.getContext("2d"); if (!g) return "";
  g.scale(k, k); paintShape(g, wb, s, { x: m, y: m, w: b.w, h: b.h }, 1, k, () => {});
  return `<img src="${c.toDataURL("image/png")}" style="position:absolute;left:${b.x - m}px;top:${b.y - m}px;width:${W}px;height:${H}px;max-width:none;">`;
}

function colLetter(c: number): string { let s = ""; c += 1; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
