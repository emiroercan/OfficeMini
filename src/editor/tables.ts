// Table insertion and cell property commands on top of prosemirror-tables.
import { Command, EditorState, TextSelection, Transaction } from "prosemirror-state";
import { Node as PMNode } from "prosemirror-model";
import {
  CellSelection, TableMap, addRow, addColumn, isInTable, deleteRow, deleteColumn,
  deleteTable, mergeCells, splitCell, selectedRect, findTable,
} from "prosemirror-tables";
import { schema } from "../schema";
import { ctx } from "../docx/styles";
import { Border, CellProps, ParaProps, RowProps, RunProps, TableProps } from "../docx/props";
import { twipsToPx } from "../docx/units";

export { deleteRow, deleteColumn, deleteTable, mergeCells, splitCell };

// ---- new rows and columns look like the ones beside them ---------------------------------------

/** An empty paragraph to type in, formatted as the one a cell begins with. */
function paraLike(cell: PMNode): PMNode {
  const p = cell.firstChild;
  if (!p || p.type !== schema.nodes.paragraph) return emptyPara(null);
  let run: RunProps | null = null;
  p.forEach((n) => { if (run === null && (n.isText || n.type === schema.nodes.tab)) run = (schema.marks.rpr.isInSet(n.marks)?.attrs.props as RunProps) || {}; });
  const props = { ...(p.attrs.props as ParaProps), ...(run ? { rPr: run } : {}) };
  return p.type.create({ ...p.attrs, props, src: null, sectPr: null, sdt: null });
}
/** The properties of a cell, for a new one. How far it reaches is not among them. */
function lookOf(cell: PMNode): { tcPr: string | null; props: CellProps } {
  const { pad, gridSpan, vMerge, ...props } = cell.attrs.props as CellProps & { pad?: boolean }; void pad; void gridSpan; void vMerge;
  return { tcPr: cell.attrs.tcPr, props };
}
function dress(tr: Transaction, pos: number, like: PMNode, colwidth: number[] | null) {
  const cell = tr.doc.nodeAt(pos)!;
  tr.replaceWith(pos, pos + cell.nodeSize, cell.type.create({ ...cell.attrs, ...lookOf(like), colwidth, vmergeTcPr: [] }, paraLike(like)));
}
function newRow(where: "above" | "below"): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false;
    if (!dispatch) return true;
    const rect = selectedRect(state), { map, table, tableStart } = rect, like = where === "above" ? rect.top : rect.bottom - 1, row = where === "above" ? rect.top : rect.bottom, tr = state.tr;
    addRow(tr, rect, row);
    const now = tr.doc.nodeAt(tableStart - 1)!, m = TableMap.get(now), old = table.child(like), props = { ...(old.attrs.props as RowProps) };
    delete props.header;   // only the first rows are repeated on every page
    // From the right to the left, so that the places of the others stay as they are.
    for (let col = m.width - 1; col >= 0; col--) {
      const at = m.map[row * m.width + col];
      if (col > 0 && m.map[row * m.width + col - 1] === at || row > 0 && m.map[(row - 1) * m.width + col] === at) continue;
      const src = table.nodeAt(map.map[like * map.width + col])!, w = src.attrs.colwidth as number[] | null, off = col - map.colCount(map.map[like * map.width + col]);
      dress(tr, tableStart + at, src, w && w[off] ? [w[off]] : null);
    }
    let pos = tableStart; for (let i = 0; i < row; i++) pos += tr.doc.nodeAt(tableStart - 1)!.child(i).nodeSize;
    tr.setNodeMarkup(pos, undefined, { ...tr.doc.nodeAt(pos)!.attrs, trPr: old.attrs.trPr && String(old.attrs.trPr).replace(/<w:(gridBefore|gridAfter|wBefore|wAfter|tblHeader|cnfStyle|ins|del|trPrChange)\b[^>]*(?:\/>|>[\s\S]*?<\/w:\1>)/g, ""), tblPrEx: old.attrs.tblPrEx, props });
    dispatch(tr);
    return true;
  };
}
function newColumn(where: "left" | "right"): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false;
    if (!dispatch) return true;
    const rect = selectedRect(state), { map, table, tableStart } = rect, like = where === "left" ? rect.left : rect.right - 1, col = where === "left" ? rect.left : rect.right, tr = state.tr;
    const widths = columnWidths(state, table, map);
    addColumn(tr, rect, col);
    const now = tr.doc.nodeAt(tableStart - 1)!, m = TableMap.get(now);
    for (let row = m.height - 1; row >= 0; row--) {
      const at = m.map[row * m.width + col];
      if (row > 0 && m.map[(row - 1) * m.width + col] === at || col > 0 && m.map[row * m.width + col - 1] === at || col + 1 < m.width && m.map[row * m.width + col + 1] === at) continue;
      dress(tr, tableStart + at, table.nodeAt(map.map[row * map.width + like])!, null);
    }
    // As wide as the one it was made from; when the table would not fit on the page any more, all give a little.
    const all = [...widths.slice(0, col), widths[like], ...widths.slice(col)], sum = (w: number[]) => w.reduce((a, b) => a + b, 0), room = Math.max(textWidth(state), sum(widths)), f = Math.min(1, room / sum(all));
    setWidths(tr, tableStart, all.map((w) => Math.max(16, Math.round(w * f))));
    dispatch(tr);
    return true;
  };
}
export const addRowBefore = newRow("above"), addRowAfter = newRow("below"), addColumnBefore = newColumn("left"), addColumnAfter = newColumn("right");

const textWidth = (state: EditorState) => { const s = state.doc.attrs.sect; return s ? twipsToPx(Math.max(1440, s.pgW - s.marL - s.marR)) : 600; };
/** Width of each column in px: as it was dragged to, or as the file has it. */
function columnWidths(state: EditorState, table: PMNode, map: TableMap): number[] {
  const grid = table.attrs.grid as number[] | null;
  return Array.from({ length: map.width }, (_x, col) => {
    for (let row = 0; row < map.height; row++) { const at = map.map[row * map.width + col], w = table.nodeAt(at)!.attrs.colwidth as number[] | null, v = w?.[col - map.colCount(at)]; if (v) return v; }
    return grid && grid.length === map.width ? twipsToPx(grid[col]) : textWidth(state) / map.width;
  });
}
function setWidths(tr: Transaction, tableStart: number, widths: number[]) {
  const table = tr.doc.nodeAt(tableStart - 1)!, map = TableMap.get(table);
  for (const at of new Set(map.map)) {
    const cell = table.nodeAt(at)!, col = map.colCount(at);
    tr.setNodeMarkup(tableStart + at, undefined, { ...cell.attrs, colwidth: widths.slice(col, col + cell.attrs.colspan) });
  }
}

/** All selected columns (all of the table when only one is) get the same width. */
export const distributeColumns: Command = (state, dispatch) => {
  if (!isInTable(state)) return false;
  const { map, table, tableStart, left, right } = selectedRect(state), some = right - left > 1, a = some ? left : 0, b = some ? right : map.width;
  if (dispatch) { const w = columnWidths(state, table, map), each = Math.round(w.slice(a, b).reduce((x, y) => x + y, 0) / (b - a)), tr = state.tr; setWidths(tr, tableStart, w.map((v, i) => (i >= a && i < b ? each : v))); dispatch(tr); }
  return true;
};
/** Width of the column and height of the row with the cursor, in px; null: as high as its text. */
export function cellSize(state: EditorState): { w: number; h: number | null } | null {
  if (!isInTable(state)) return null;
  const { map, table, left, top } = selectedRect(state), h = (table.child(top).attrs.props as RowProps).height;
  return { w: columnWidths(state, table, map)[left], h: h ? twipsToPx(h) : null };
}
/** Size of the selected columns and rows. Rows grow when their text needs more. */
export function setCellSize(w: number | null, h: number | null | undefined): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false;
    if (!dispatch) return true;
    const { map, table, tableStart, left, right, top, bottom } = selectedRect(state), tr = state.tr;
    if (w) setWidths(tr, tableStart, columnWidths(state, table, map).map((v, i) => (i >= left && i < right ? Math.max(16, Math.round(w)) : v)));
    if (h !== undefined) table.forEach((row, off, i) => { if (i >= top && i < bottom) tr.setNodeMarkup(tableStart + off, undefined, { ...row.attrs, props: { ...(row.attrs.props as RowProps), height: h ? Math.round(h * 15) : null, hRule: h ? "atLeast" : null } }); });
    dispatch(tr);
    return true;
  };
}

// ---- the order of the rows -----------------------------------------------------------------

/** Rows can change places only when no cell reaches over several of them. */
const separate = (table: PMNode) => { let ok = true; table.forEach((r) => r.forEach((c) => { if (c.attrs.rowspan > 1) ok = false; })); return ok; };
function reorder(state: EditorState, rows: PMNode[]): Transaction {
  const { table, tableStart } = selectedRect(state);
  return state.tr.replaceWith(tableStart, tableStart + table.content.size, rows);
}
/** Move the selected rows one up (-1) or down (1). */
export function moveRow(dir: -1 | 1): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false;
    const { table, tableStart, top, bottom, map } = selectedRect(state), rows: PMNode[] = []; table.forEach((r) => rows.push(r));
    if (!separate(table) || top + dir < 0 || bottom + dir > map.height) return false;
    if (!dispatch) return true;
    const { from, to } = state.selection, block = rows.splice(top, bottom - top), over = rows[dir < 0 ? top - 1 : top];
    rows.splice(top + dir, 0, ...block);
    const tr = reorder(state, rows), d = dir * over.nodeSize;
    const sel = state.selection;
    tr.setSelection(sel instanceof CellSelection ? CellSelection.create(tr.doc, sel.$anchorCell.pos + d, sel.$headCell.pos + d) : TextSelection.create(tr.doc, from + d, to + d)); void tableStart;
    dispatch(tr.scrollIntoView());
    return true;
  };
}
/** "1.234,5", "%12", "12 kg": the number a text begins with, or null. */
function numberIn(s: string): number | null {
  const m = /^[^\d-]{0,3}(-?\d[\d.,\s]*)/.exec(s.trim()); if (!m) return null;
  let n = m[1].replace(/\s/g, ""); const comma = n.lastIndexOf(","), dot = n.lastIndexOf(".");
  if (comma >= 0 && dot >= 0) n = comma > dot ? n.replace(/\./g, "").replace(",", ".") : n.replace(/,/g, "");
  else if (comma >= 0) n = /^-?\d{1,3}(,\d{3})+$/.test(n) && n.split(",").length > 2 ? n.replace(/,/g, "") : n.replace(",", ".");
  else if (/^-?\d{1,3}(\.\d{3})+$/.test(n)) n = n.replace(/\./g, "");
  const v = parseFloat(n); return isNaN(v) ? null : v;
}
/** Sort the rows by the column with the cursor. A first row that is repeated on every page, or is the only one without a number, stays. */
export function sortRows(down: boolean): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false;
    const { table, left, map } = selectedRect(state);
    if (!separate(table) || table.childCount < 2) return false;
    if (!dispatch) return true;
    const rows = Array.from({ length: map.height }, (_x, i) => { const text = table.nodeAt(map.map[i * map.width + left])!.textContent.trim(); return { row: table.child(i), text, n: numberIn(text) }; });
    const bold = (row: PMNode) => { let all = true, any = false; row.descendants((n) => { if (n.isText) { any = true; if (!(schema.marks.rpr.isInSet(n.marks)?.attrs.props as RunProps | undefined)?.b) all = false; } }); return any && all; };
    const body = rows.slice(1).filter((r) => r.text), nums = body.length > 0 && body.every((r) => r.n !== null);
    const head = (table.child(0).attrs.props as RowProps).header || (nums && rows[0].n === null) || (bold(rows[0].row) && !bold(rows[1].row)) ? rows.splice(0, 1) : [];
    const order = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
    // Empty ones come last either way.
    rows.sort((a, b) => (!a.text || !b.text ? (a.text ? -1 : b.text ? 1 : 0) : (nums ? a.n! - b.n! : order.compare(a.text, b.text)) * (down ? -1 : 1)));
    const tr = reorder(state, [...head, ...rows].map((r) => r.row));
    dispatch(tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(state.selection.from, tr.doc.content.size)))));
    return true;
  };
}

// ---- lines ------------------------------------------------------------------------------

export type Lines = "all" | "outside" | "inside" | "top" | "bottom" | "left" | "right" | "none";
/** Draw or remove lines round the selected cells (or the one with the cursor). Both cells beside a line agree on it. */
export function setCellBorders(which: Lines): Command {
  return (state, dispatch) => {
    if (!isInTable(state)) return false;
    if (!dispatch) return true;
    const { map, table, tableStart, left, right, top, bottom } = selectedRect(state), tr = state.tr, line: Border = { val: "single", sz: 4, color: "auto", space: 0 }, off: Border = { val: "nil", sz: 0, color: "auto", space: 0 };
    const patch = new Map<number, NonNullable<CellProps["borders"]>>(), set = (row: number, col: number, side: "top" | "bottom" | "left" | "right", b: Border) => {
      if (row < 0 || col < 0 || row >= map.height || col >= map.width) return;
      const at = map.map[row * map.width + col]; patch.set(at, { ...(patch.get(at) || {}), [side]: b });
    };
    const b = which === "none" ? off : line, edge = (side: string) => which === "all" || which === "none" || which === "outside" || which === side, within = which === "all" || which === "none" || which === "inside";
    for (let r = top; r < bottom; r++) for (let c = left; c < right; c++) {
      const here = map.map[r * map.width + c], same = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr < map.height && cc < map.width && map.map[rr * map.width + cc] === here;
      for (const [side, back, rr, cc, out] of [["top", "bottom", r - 1, c, r === top], ["bottom", "top", r + 1, c, r === bottom - 1], ["left", "right", r, c - 1, c === left], ["right", "left", r, c + 1, c === right - 1]] as const) {
        if (same(rr, cc) || !(out ? edge(side) : within)) continue;
        set(r, c, side, b); set(rr, cc, back, b);
      }
    }
    for (const [at, borders] of patch) { const cell = table.nodeAt(at)!, props = cell.attrs.props as CellProps; tr.setNodeMarkup(tableStart + at, undefined, { ...cell.attrs, props: { ...props, borders: { ...(props.borders || {}), ...borders } } }); }
    dispatch(tr);
    return true;
  };
}

function emptyPara(tblStyle: string | null): PMNode {
  return schema.nodes.paragraph.create({ pPr: null, props: {}, inTable: true, tblStyle, sdt: null, sectPr: null });
}

export function insertTable(rows: number, cols: number): Command {
  return (state, dispatch) => {
    const sect = state.doc.attrs.sect;
    const contentW = Math.max(1440, sect.pgW - sect.marL - sect.marR);
    const colW = Math.floor(contentW / cols);
    const grid = new Array(cols).fill(colW);
    const tblStyle = ctx.styleIdByName("Table Grid") || ctx.styleIdByName("TableGrid");
    const props: TableProps = { tblStyle, width: { w: 0, type: "auto" }, look: "04A0" };
    if (!tblStyle) {
      const b = { val: "single", sz: 4, color: "auto", space: 0 };
      props.borders = { top: b, bottom: b, left: b, right: b, insideH: b, insideV: b };
    }
    const rowNodes: PMNode[] = [];
    for (let r = 0; r < rows; r++) {
      const cells: PMNode[] = [];
      for (let c = 0; c < cols; c++) {
        const cprops: CellProps = { width: { w: colW, type: "dxa" } };
        cells.push(schema.nodes.table_cell.create({ colspan: 1, rowspan: 1, colwidth: [Math.round(twipsToPx(colW))], tcPr: null, props: cprops, vmergeTcPr: [] }, emptyPara(tblStyle)));
      }
      rowNodes.push(schema.nodes.table_row.create({ trPr: null, props: {} }, cells));
    }
    const table = schema.nodes.table.create({ tblPr: null, props, grid, sdt: null }, rowNodes);
    const tr = state.tr;
    const { $from } = state.selection;
    // Insert after the current paragraph (or split it if the cursor is mid-paragraph).
    const para = $from.parent;
    let insertPos: number;
    if (para.type === schema.nodes.paragraph && para.content.size === 0) {
      insertPos = $from.before();
      const rest = emptyParaLike(para);
      tr.replaceWith(insertPos, insertPos + para.nodeSize, [table, para.attrs.sectPr ? rest.type.create({ ...rest.attrs, sectPr: para.attrs.sectPr }) : rest]);
    } else {
      insertPos = $from.depth ? $from.after() : state.selection.to;   // depth 0: a whole block is selected
      tr.insert(insertPos, [table, emptyParaLike(para)]);
    }
    tr.setSelection(TextSelection.create(tr.doc, insertPos + 4));
    if (dispatch) dispatch(tr.scrollIntoView());
    return true;
  };
}

function emptyParaLike(para: PMNode): PMNode {
  if (para.type === schema.nodes.paragraph) return schema.nodes.paragraph.create({ ...para.attrs, src: null, sectPr: null, pPr: null, props: { pStyle: (para.attrs.props as any).pStyle || null } });
  return schema.nodes.paragraph.create();
}

/** Apply a patch to the props of every selected cell. */
export function setCellProps(patch: Partial<CellProps>): Command {
  return (state, dispatch) => {
    const sel = state.selection;
    const tr = state.tr;
    const apply = (pos: number, node: PMNode) => {
      const props = { ...(node.attrs.props as CellProps), ...patch };
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, props });
    };
    if (sel instanceof CellSelection) {
      sel.forEachCell((node, pos) => apply(pos, node));
    } else {
      const $p = sel.$from;
      let found = false;
      for (let d = $p.depth; d > 0; d--) {
        if ($p.node(d).type === schema.nodes.table_cell) { apply($p.before(d), $p.node(d)); found = true; break; }
      }
      if (!found) return false;
    }
    if (dispatch) dispatch(tr);
    return true;
  };
}

export function setCellShading(hex: string | null): Command { return setCellProps({ shd: hex ? hex.replace("#", "").toUpperCase() : null }); }
export function setCellVAlign(v: "top" | "center" | "bottom"): Command { return setCellProps({ vAlign: v }); }

/** Toggle all table borders on/off for the table containing the selection. */
export function setTableBorders(on: boolean): Command {
  return (state, dispatch) => {
    const t = findTable(state.selection.$from);
    if (!t) return false;
    const props = { ...(t.node.attrs.props as TableProps) };
    const b = on ? { val: "single", sz: 4, color: "auto", space: 0 } : { val: "nil", sz: 0, color: "auto", space: 0 };
    props.borders = { top: b, bottom: b, left: b, right: b, insideH: b, insideV: b };
    const tr = state.tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, props });
    // Lines of single cells would win over those of the table.
    t.node.descendants((n, at) => { if (n.type === schema.nodes.table_cell && n.attrs.props.borders) tr.setNodeMarkup(t.pos + 1 + at, undefined, { ...n.attrs, props: { ...n.attrs.props, borders: { top: b, bottom: b, left: b, right: b } } }); return n.type !== schema.nodes.table_cell; });
    if (dispatch) dispatch(tr);
    return true;
  };
}

export function setTableAlign(jc: "left" | "center" | "right"): Command {
  return (state, dispatch) => {
    const t = findTable(state.selection.$from);
    if (!t) return false;
    const props = { ...(t.node.attrs.props as TableProps), jc };
    if (dispatch) dispatch(state.tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, props }));
    return true;
  };
}

export function tableInfo(state: EditorState): { rows: number; cols: number } | null {
  const t = findTable(state.selection.$from);
  if (!t) return null;
  const map = TableMap.get(t.node);
  return { rows: map.height, cols: map.width };
}

export const selectTable: Command = (state, dispatch) => {
  const t = findTable(state.selection.$from);
  if (!t) return false;
  const map = TableMap.get(t.node);
  const first = t.pos + 1 + map.map[0];
  const last = t.pos + 1 + map.map[map.map.length - 1];
  if (dispatch) dispatch(state.tr.setSelection(new CellSelection(state.doc.resolve(first), state.doc.resolve(last))));
  return true;
};

export const selectRow: Command = (state, dispatch) => {
  try {
    const rect = selectedRect(state);
    const map = rect.map;
    const first = rect.tableStart + map.map[rect.top * map.width];
    const last = rect.tableStart + map.map[rect.top * map.width + map.width - 1];
    if (dispatch) dispatch(state.tr.setSelection(new CellSelection(state.doc.resolve(first), state.doc.resolve(last))));
    return true;
  } catch { return false; }
};

export const selectColumn: Command = (state, dispatch) => {
  try {
    const rect = selectedRect(state);
    const map = rect.map;
    const first = rect.tableStart + map.map[rect.left];
    const last = rect.tableStart + map.map[(map.height - 1) * map.width + rect.left];
    if (dispatch) dispatch(state.tr.setSelection(new CellSelection(state.doc.resolve(first), state.doc.resolve(last))));
    return true;
  } catch { return false; }
};

export { CellSelection, findTable };
