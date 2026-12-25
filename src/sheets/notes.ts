// Notes on cells. The text stands in the comments part of the sheet, the box Excel draws for each in a
// VML part; both are edited in place. Conversations of newer Excel versions are shown, not answered.
import { Workbook, Sheet, key, cellRef, parseRef } from "./model";
import type { Entry } from "./edit";
import { sheetParts } from "./blocks";
import { addContentType, addRel, ensurePart, free, partsEntry } from "./drawings";
import { parseXml } from "../docx/xml";

const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
export interface Note { r: number; c: number; author: string; text: string; /** Answers and all, of a conversation. */ thread?: { author: string; text: string }[]; }

const commentsPart = (wb: Workbook, sheet: Sheet) => sheetParts(wb, sheet, "comments").find((p) => wb.pkg.has(p.part))?.part || null;
const threadPart = (wb: Workbook, sheet: Sheet) => sheetParts(wb, sheet, "threadedComment").find((p) => wb.pkg.has(p.part))?.part || null;
const els = (root: Document | Element, name: string) => Array.from(root.getElementsByTagName("*")).filter((e) => e.localName === name);

const cache = new WeakMap<Uint8Array, { thread: Uint8Array | undefined; notes: Map<number, Note> }>();
const NONE = new Map<number, Note>();
/** The notes of a sheet by cell. */
export function notesOf(wb: Workbook, sheet: Sheet): Map<number, Note> {
  const part = commentsPart(wb, sheet), bytes = part ? wb.pkg.get(part) : undefined;
  if (!part || !bytes) return NONE;
  const tp = threadPart(wb, sheet), thread = tp ? wb.pkg.get(tp) : undefined, known = cache.get(bytes);
  if (known && known.thread === thread) return known.notes;
  const notes = new Map<number, Note>();
  try {
    const doc = parseXml(wb.pkg.text(part)!), authors = els(doc, "author").map((a) => a.textContent || "");
    for (const e of els(doc, "comment")) {
      const at = parseRef(e.getAttribute("ref") || ""); if (!at) continue;
      const author = authors[parseInt(e.getAttribute("authorId") || "", 10)] || "";
      let text = els(e, "t").filter((t) => (t.parentNode as Element).localName !== "rPh").map((t) => t.textContent || "").join("").replace(/\r\n?/g, "\n");
      if (author && text.startsWith(author + ":")) text = text.slice(author.length + 1).replace(/^\s*\n?/, "");   // Excel begins a note with who wrote it
      notes.set(key(at.r1, at.c1), { r: at.r1, c: at.c1, author: /^tc=\{/.test(author) ? "" : author, text });
    }
    if (tp) {
      const people = new Map<string, string>();
      for (const [name] of wb.pkg.parts) if (/\/persons\/[^/]+\.xml$/.test(name)) for (const p of els(parseXml(wb.pkg.text(name)!), "person")) people.set(p.getAttribute("id") || "", p.getAttribute("displayName") || "");
      for (const e of els(parseXml(wb.pkg.text(tp)!), "threadedComment")) {
        const at = parseRef(e.getAttribute("ref") || ""), n = at && notes.get(key(at.r1, at.c1));
        if (n) (n.thread ||= []).push({ author: people.get(e.getAttribute("personId") || "") || "", text: els(e, "text")[0]?.textContent || "" });
      }
      for (const n of notes.values()) if (n.thread) n.text = n.thread.map((t) => (t.author ? t.author + ": " : "") + t.text).join("\n");
    }
  } catch (e) { console.warn("notes", e); }
  cache.set(bytes, { thread, notes });
  return notes;
}

/** The VML part with the boxes of the notes: the one the sheet names, not the one with the pictures of headers. */
function boxPart(wb: Workbook, sheet: Sheet): { id: string; part: string } | null {
  const idOf = (name: string) => /\bid="([^"]+)"/.exec(sheet.rawBlocks.find((b) => b.name === name)?.xml || "")?.[1], all = sheetParts(wb, sheet, "vmlDrawing").filter((p) => wb.pkg.has(p.part)), id = idOf("legacyDrawing"), other = idOf("legacyDrawingHF");
  return all.find((p) => p.id === id) || all.find((p) => p.id !== other) || null;
}
/** Name the boxes in the sheet itself. An undo may have taken that away; the file needs it. */
export function linkNotes(wb: Workbook, sheet: Sheet) {
  if (sheet.rawBlocks.some((b) => b.name === "legacyDrawing") || !commentsPart(wb, sheet)) return;
  const box = boxPart(wb, sheet); if (!box) return;
  sheet.rawBlocks = [...sheet.rawBlocks, { name: "legacyDrawing", xml: `<legacyDrawing xmlns:r="${REL}" r:id="${box.id}"/>` }];
  sheet.dirty = true;
}
/** The two parts, made when they are not there. Empty ones do no harm, so that is no step to undo. */
function ensureNotes(wb: Workbook, sheet: Sheet): { text: string; box: string } {
  const pkg = wb.pkg, own = ensurePart(wb, sheet); let text = commentsPart(wb, sheet), box = boxPart(wb, sheet)?.part;
  if (!text) {
    text = free((n) => pkg.has(n), (i) => `xl/comments${i}.xml`);
    pkg.setText(text, XML + `<comments xmlns="${NS}"><authors><author></author></authors><commentList></commentList></comments>`);
    addContentType(pkg, "Override", text, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"); addRel(pkg, own, "comments", "../" + text.split("/").pop());
  }
  if (!box) {
    const n = Array.from(pkg.parts.keys()).filter((p) => p.endsWith(".vml")).length + 1;
    box = free((p) => pkg.has(p), (i) => `xl/drawings/vmlDrawing${i}.vml`);
    pkg.setText(box, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${n}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></xml>`);
    addContentType(pkg, "Default", "vml", "application/vnd.openxmlformats-officedocument.vmlDrawing"); addRel(pkg, own, "vmlDrawing", "../drawings/" + box.split("/").pop());
  }
  linkNotes(wb, sheet);
  return { text, box };
}

const SHAPE = /<v:shape\b[^>]*>[\s\S]*?<\/v:shape>\s*/g;
const isBoxOf = (el: string, r: number, c: number) => /ObjectType="Note"/.test(el) && new RegExp(`<x:Row>\\s*${r}\\s*</x:Row>`).test(el) && new RegExp(`<x:Column>\\s*${c}\\s*</x:Column>`).test(el);
function boxXml(xml: string, r: number, c: number, text: string): string {
  const ids = Array.from(xml.matchAll(/id="_x0000_s(\d+)"/g), (m) => +m[1]), id = ids.length ? Math.max(...ids) + 1 : (parseInt(/\bdata="(\d+)/.exec(xml)?.[1] || "1", 10) || 1) * 1024 + 1;
  const lines = text.split("\n").reduce((n, l) => n + Math.max(1, Math.ceil(l.length / 24)), 0), top = Math.max(0, r - 1);
  return `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:2pt;width:108pt;height:60pt;z-index:${ids.length + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>`
    + `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${top}, 2, ${c + 3}, 31, ${top + Math.min(20, Math.max(4, lines + 1))}, 1</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
}

/** Write a note, change its text, or remove it (null). */
export function setNote(wb: Workbook, sheet: Sheet, r: number, c: number, text: string | null): Entry {
  const parts = ensureNotes(wb, sheet), ref = cellRef(r, c), thread = threadPart(wb, sheet), had = notesOf(wb, sheet).has(key(r, c));
  return partsEntry(wb, text === null ? "Delete note" : had ? "Edit note" : "Add note", () => {
    const doc = parseXml(wb.pkg.text(parts.text)!), list = els(doc, "commentList")[0], old = els(doc, "comment").find((e) => e.getAttribute("ref") === ref), ns = doc.documentElement.namespaceURI || NS, p = doc.documentElement.prefix ? doc.documentElement.prefix + ":" : "";
    const save = (part: string, d: Document) => wb.pkg.setText(part, XML + new XMLSerializer().serializeToString(d.documentElement));
    if (text === null) {
      old?.parentNode!.removeChild(old);
      if (thread) { const t = parseXml(wb.pkg.text(thread)!); for (const e of els(t, "threadedComment")) if (e.getAttribute("ref") === ref) e.parentNode!.removeChild(e); save(thread, t); }
    } else {
      const el = old || doc.createElementNS(ns, p + "comment"), t = doc.createElementNS(ns, p + "text"), run = doc.createElementNS(ns, p + "r"), tt = doc.createElementNS(ns, p + "t");
      tt.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve"); tt.textContent = text; run.appendChild(tt); t.appendChild(run);
      const was = els(el, "text")[0]; if (was) el.replaceChild(t, was); else el.appendChild(t);
      if (!old) {
        const authors = els(doc, "authors")[0]; let i = els(authors, "author").findIndex((a) => !a.textContent);
        if (i < 0) { i = els(authors, "author").length; authors.appendChild(doc.createElementNS(ns, p + "author")); }
        el.setAttribute("ref", ref); el.setAttribute("authorId", String(i));
        // In the order of the rows, as Excel writes them.
        const next = els(list, "comment").find((e) => { const at = parseRef(e.getAttribute("ref") || ""); return at && (at.r1 > r || (at.r1 === r && at.c1 > c)); });
        list.insertBefore(el, next || null);
      }
    }
    save(parts.text, doc);
    const xml = wb.pkg.text(parts.box)!, there = (xml.match(SHAPE) || []).some((e) => isBoxOf(e, r, c));
    if (text === null) wb.pkg.setText(parts.box, xml.replace(SHAPE, (e) => (isBoxOf(e, r, c) ? "" : e)));
    else if (!there) wb.pkg.setText(parts.box, xml.replace(/<\/xml>\s*$/, () => boxXml(xml, r, c, text) + "</xml>"));
  });
}

/** The notes of a sheet go with its copy. */
export function copyNotes(wb: Workbook, from: Sheet, to: Sheet) { for (const n of notesOf(wb, from).values()) setNote(wb, to, n.r, n.c, n.text); }
