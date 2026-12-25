// Right-click menu: context aware (text, link, image, table cell).
import { EditorView } from "prosemirror-view";
import { NodeSelection } from "prosemirror-state";
import { Node as PMNode } from "prosemirror-model";
import { showMenu, MenuItem } from "../ui/widgets";
import * as C from "./commands";
import { canCrop, cropPicture, turnPicture } from "./pictures";
import * as T from "./tables";
import { AppActions, Shortcut, keyLabel } from "./keymap";
import { schema } from "../schema";
import { canFloat, floatAt, objectAt, setFloat } from "./floats";
import { editMath, mathIsBroken, setMathLines } from "./math";
import { isPlainHtml, pasteMarkdown } from "./mdtyping";
import { undo, redo } from "prosemirror-history";
import { undoDepth, redoDepth } from "prosemirror-history";
import { requestPlainPaste, cancelPlainPaste, insertPlainText, isImageHtml } from "./editor";

export interface ContextActions extends AppActions {
  paragraphDialog(): void;
  editLink(): void;
  openLink(href: string): void;
  say(message: string): void;
  cellShading(): void;
  insertImageFromBytes(bytes: Uint8Array, ext: string): void;
  isMarkdown(): boolean;
  /** Width of the column and height of the row, in a dialog. */
  cellSize(): void;
  /** Size and description of the picture at `pos`. */
  pictureDialog(pos: number): void;
  replacePicture(pos: number): void;
  savePicture(pos: number): void;
}

export async function pasteFromClipboard(view: EditorView, plain: boolean, insertImage?: (bytes: Uint8Array, ext: string) => void) {
  try {
    if (!plain && navigator.clipboard && (navigator.clipboard as any).read) {
      const items: ClipboardItem[] = await (navigator.clipboard as any).read();
      for (const item of items) {
        const html = item.types.includes("text/html") ? await (await item.getType("text/html")).text() : "";
        // A picture copied in a browser: take the picture, not the address it came from.
        if (html && !(insertImage && item.types.some((t) => t.startsWith("image/")) && isImageHtml(html))) {
          view.focus();
          const text = item.types.includes("text/plain") && isPlainHtml(html) ? await (await item.getType("text/plain")).text() : "";
          if (!text || !pasteMarkdown(view, text)) view.pasteHTML(html);
          return;
        }
        const imgType = item.types.find((t) => t.startsWith("image/"));
        if (imgType && insertImage) {
          const blob = await item.getType(imgType);
          insertImage(new Uint8Array(await blob.arrayBuffer()), imgType.split("/")[1].replace("jpeg", "jpeg"));
          return;
        }
      }
    }
    const text = await navigator.clipboard.readText();
    view.focus();
    if (text && (plain || !pasteMarkdown(view, text))) insertPlainText(view, text);
  } catch {
    view.focus();
    if (plain) requestPlainPaste();
    if (!document.execCommand("paste")) cancelPlainPaste();
  }
}

/** How text goes round a picture, box or drawing, and where that stands. */
function floatItems(view: EditorView, node: PMNode, pos: number): MenuItem[] {
  if (!canFloat(node)) return [];
  const wrap = node.attrs.kind === "anchor" || node.type === schema.nodes.opaque_inline ? node.attrs.wrap : null, type = !wrap ? "inline" : wrap.type === "none" ? (wrap.behind ? "behind" : "front") : wrap.type === "topAndBottom" ? "topAndBottom" : "square";
  const to = (label: string, is: string, patch: Record<string, unknown> | null) => ({ label, checked: type === is, action: () => { setFloat(view, pos, patch); view.focus(); } });
  const side = (label: string, alignH: string) => ({ label, checked: wrap?.alignH === alignH, disabled: !wrap, action: () => { setFloat(view, pos, { relH: "margin", alignH, offH: null }); view.focus(); } });
  return [
    { label: "Text wrapping", submenu: [
      to("In line with text", "inline", null),
      to("Text around it", "square", { type: "square", behind: false }),
      to("Text above and below", "topAndBottom", { type: "topAndBottom", behind: false }),
      to("Behind the text", "behind", { type: "none", behind: true }),
      to("In front of the text", "front", { type: "none", behind: false }),
    ] },
    { label: "Position", submenu: [side("Left", "left"), side("Center", "center"), side("Right", "right")] },
  ];
}

export function showContextMenu(view: EditorView, event: MouseEvent, app: ContextActions, shortcuts: Shortcut[]): boolean {
  event.preventDefault();
  // The menu is about what was clicked.
  const hit = (objectAt(view, event) as any)?.pmViewDesc;
  if (hit?.node && NodeSelection.isSelectable(hit.node)) view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, hit.posBefore)));
  const state = view.state;
  const key = (id: string) => { const s = shortcuts.find((x) => x.id === id); return s ? keyLabel(s.keys[0]) : undefined; };
  const run = (cmd: (s: any, d: any, v: any) => boolean) => { view.focus(); cmd(view.state, view.dispatch, view); };
  const sel = state.selection;
  const hasSel = !sel.empty;
  const items: MenuItem[] = [];
  const onImage = sel instanceof NodeSelection && sel.node.type === schema.nodes.image;
  const link = C.linkAtSelection(state);
  const inTable = C.isInTable(state);
  const rp = C.selectionRunProps(state);
  const pp = C.selectionParaProps(state).eff;

  if (onImage) {
    const node = (sel as NodeSelection).node;
    const pos = sel.from;
    items.push(
      { label: "Cut", key: key("cut") || "Ctrl+X", action: () => { view.focus(); document.execCommand("cut"); } },
      { label: "Copy", key: "Ctrl+C", action: () => { view.focus(); document.execCommand("copy"); } },
      { sep: true },
      { label: "Original size", disabled: !node.attrs.origW, action: () => view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, w: node.attrs.origW, h: node.attrs.origH })) },
      { label: "Fit to page width", action: () => {
        const s = view.state.doc.attrs.sect; const cw = (s.pgW - s.marL - s.marR) / 15;
        const ratio = node.attrs.h / node.attrs.w;
        view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, w: Math.round(cw), h: Math.round(cw * ratio) }));
      } },
      { label: "Size and description…", action: () => app.pictureDialog(pos) },
      { sep: true },
      { label: "Crop", key: "Double-click", disabled: app.isMarkdown() || !canCrop(node), action: () => cropPicture(view, pos) },
      { label: "Turn", submenu: ([["Right by 90°", "right"], ["Left by 90°", "left"], ["Mirror left and right", "flipH"], ["Mirror top and bottom", "flipV"]] as const).map(([label, how]) => ({ label, action: () => { void turnPicture(view, pos, how).then((ok) => { if (!ok) app.say("This picture could not be turned"); view.focus(); }); } })) },
      { label: "Replace image…", action: () => app.replacePicture(pos) },
      { label: "Save image as…", action: () => app.savePicture(pos) },
      { sep: true },
      ...floatItems(view, node, pos),
      { sep: true },
      { label: "Delete image", key: "Del", action: () => view.dispatch(view.state.tr.deleteSelection()) },
    );
    showMenu({ x: event.clientX, y: event.clientY }, items);
    return true;
  }

  if (sel instanceof NodeSelection && (sel.node.type === schema.nodes.textbox || sel.node.type === schema.nodes.opaque_inline && canFloat(sel.node))) {
    const box = sel.node.type === schema.nodes.textbox;
    items.push(
      { label: "Cut", key: "Ctrl+X", action: () => { view.focus(); document.execCommand("cut"); } },
      { label: "Copy", key: "Ctrl+C", action: () => { view.focus(); document.execCommand("copy"); } },
      { sep: true },
      ...floatItems(view, sel.node, sel.from),
      { sep: true },
      { label: box ? "Delete text box" : "Delete drawing", key: "Del", action: () => { view.dispatch(view.state.tr.deleteSelection()); view.focus(); } },
    );
    showMenu({ x: event.clientX, y: event.clientY }, items);
    return true;
  }

  if (sel instanceof NodeSelection && sel.node.type === schema.nodes.math) {
    const lines = (fit: boolean) => { if (!setMathLines(view, fit) && fit) app.say("The equation fits the page as it is."); view.focus(); };
    items.push(
      { label: "Edit equation…", key: "Enter", action: () => editMath(view) },
      { label: "Break lines to fit the page", action: () => lines(true) },
      { label: "Put on one line", disabled: !mathIsBroken(sel.node.attrs.tex), action: () => lines(false) },
      { sep: true },
      { label: "Cut", key: "Ctrl+X", action: () => { view.focus(); document.execCommand("cut"); } },
      { label: "Copy", key: "Ctrl+C", action: () => { view.focus(); document.execCommand("copy"); } },
      { label: "Copy LaTeX", action: () => { navigator.clipboard.writeText(sel.node.attrs.tex).catch(() => {}); } },
      { sep: true },
      { label: "Delete equation", key: "Del", action: () => { view.dispatch(view.state.tr.deleteSelection()); view.focus(); } },
    );
    showMenu({ x: event.clientX, y: event.clientY }, items);
    return true;
  }

  items.push(
    { label: "Undo", key: key("undo"), disabled: undoDepth(state) === 0, action: () => run(undo) },
    { label: "Redo", key: key("redo"), disabled: redoDepth(state) === 0, action: () => run(redo) },
    { sep: true },
    { label: "Cut", key: "Ctrl+X", disabled: !hasSel, action: () => { view.focus(); document.execCommand("cut"); } },
    { label: "Copy", key: "Ctrl+C", disabled: !hasSel, action: () => { view.focus(); document.execCommand("copy"); } },
    { label: "Paste", key: "Ctrl+V", action: () => pasteFromClipboard(view, false, app.insertImageFromBytes) },
    { label: "Paste without formatting", key: key("pasteplain"), action: () => pasteFromClipboard(view, true) },
    { sep: true },
  );
  if (link) {
    items.push(
      { label: "Open link", action: () => { const h = link.attrs.href; if (h && !h.startsWith("#")) app.openLink(h); } },
      { label: "Edit link…", key: key("link"), action: () => app.editLink() },
      { label: "Remove link", action: () => run(C.unsetLink) },
      { sep: true },
    );
  } else {
    items.push({ label: hasSel ? "Link…" : "Insert link…", key: key("link"), action: () => app.insertLink() });
  }
  items.push(
    { label: "Bold", key: key("bold"), checked: !!rp.b, action: () => run(C.toggleBold) },
    { label: "Italic", key: key("italic"), checked: !!rp.i, action: () => run(C.toggleItalic) },
    { label: "Underline", key: key("underline"), checked: !!rp.u && rp.u !== "none", action: () => run(C.toggleUnderline) },
    { label: "Font…", key: key("fontbox"), action: () => app.focusFontFamily() },
    { label: "Paragraph…", action: () => app.paragraphDialog() },
    { label: "Align", submenu: [
      { label: "Left", key: key("left"), checked: C.currentAlign(state) === "left", action: () => run(C.setAlign("left")) },
      { label: "Center", key: key("center"), checked: C.currentAlign(state) === "center", action: () => run(C.setAlign("center")) },
      { label: "Right", key: key("right"), checked: C.currentAlign(state) === "right", action: () => run(C.setAlign("right")) },
      { label: "Justify", key: key("justify"), checked: C.currentAlign(state) === "both", action: () => run(C.setAlign("both")) },
    ] },
    { label: "List", submenu: [
      { label: "Bullets", key: key("bullets"), action: () => run(C.toggleList("bullet")) },
      { label: "Numbering", key: key("numbers"), action: () => run(C.toggleList("decimal")) },
      { sep: true },
      { label: "Increase indent", key: key("indent"), action: () => run(C.indentParagraphs(1)) },
      { label: "Decrease indent", key: key("outdent"), action: () => run(C.indentParagraphs(-1)) },
    ] },
    { label: "Clear formatting", key: key("clear"), action: () => run(C.clearFormatting) },
  );
  const box = floatAt(state, true);
  if (box) items.push({ sep: true }, { label: "Text box", submenu: [
    ...floatItems(view, box.node, box.pos),
    { sep: true },
    { label: "Select text box", action: () => { view.focus(); view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, box.pos))); } },
  ] });
  if (inTable) {
    items.push({ sep: true }, { label: "Table", submenu: tableMenu(view, app) });
  } else {
    items.push({ sep: true }, { label: "Insert table…", key: key("table"), action: () => app.insertTable() }, { label: "Insert image…", key: key("image"), action: () => app.insertImage() });
  }
  items.push({ sep: true }, { label: "Select paragraph", action: () => run(C.selectParagraph) }, { label: "Select all", key: key("selectall"), action: () => app.selectAllCmd() });
  showMenu({ x: event.clientX, y: event.clientY }, items);
  return true;
}

export function tableMenu(view: EditorView, app: ContextActions): MenuItem[] {
  const run = (cmd: (s: any, d: any, v?: any) => boolean) => { view.focus(); cmd(view.state, view.dispatch, view); };
  return [
    { label: "Insert row above", action: () => run(T.addRowBefore) },
    { label: "Insert row below", action: () => run(T.addRowAfter) },
    { label: "Insert column left", action: () => run(T.addColumnBefore) },
    { label: "Insert column right", action: () => run(T.addColumnAfter) },
    { sep: true },
    { label: "Delete row", action: () => run(T.deleteRow) },
    { label: "Delete column", action: () => run(T.deleteColumn) },
    { label: "Delete table", action: () => run(T.deleteTable) },
    { sep: true },
    { label: "Move row up", key: "Alt+Shift+↑", disabled: !T.moveRow(-1)(view.state), action: () => run(T.moveRow(-1)) },
    { label: "Move row down", key: "Alt+Shift+↓", disabled: !T.moveRow(1)(view.state), action: () => run(T.moveRow(1)) },
    { label: "Sort by this column", submenu: [
      { label: "A → Z", disabled: !T.sortRows(false)(view.state), action: () => run(T.sortRows(false)) },
      { label: "Z → A", disabled: !T.sortRows(true)(view.state), action: () => run(T.sortRows(true)) },
    ] },
    { sep: true },
    { label: "Merge cells", action: () => run(T.mergeCells) },
    { label: "Split cell", action: () => run(T.splitCell) },
    { sep: true },
    { label: "Column width and row height…", action: () => app.cellSize() },
    { label: "Make columns equally wide", action: () => run(T.distributeColumns) },
    { label: "Cell shading…", action: () => app.cellShading() },
    { label: "Vertical alignment", submenu: [
      { label: "Top", action: () => run(T.setCellVAlign("top")) },
      { label: "Middle", action: () => run(T.setCellVAlign("center")) },
      { label: "Bottom", action: () => run(T.setCellVAlign("bottom")) },
    ] },
    { label: "Borders", submenu: [
      ...([["All lines", "all"], ["Around the outside", "outside"], ["Inside only", "inside"], ["Top", "top"], ["Bottom", "bottom"], ["Left", "left"], ["Right", "right"], ["None", "none"]] as const).map(([label, which]) => ({ label, action: () => run(T.setCellBorders(which)) })),
      { sep: true },
      { label: "Whole table: all lines", action: () => run(T.setTableBorders(true)) },
      { label: "Whole table: none", action: () => run(T.setTableBorders(false)) },
    ] },
    { label: "Table alignment", submenu: [
      { label: "Left", action: () => run(T.setTableAlign("left")) },
      { label: "Center", action: () => run(T.setTableAlign("center")) },
      { label: "Right", action: () => run(T.setTableAlign("right")) },
    ] },
    { sep: true },
    { label: "Select row", action: () => run(T.selectRow) },
    { label: "Select column", action: () => run(T.selectColumn) },
    { label: "Select table", action: () => run(T.selectTable) },
  ];
}
