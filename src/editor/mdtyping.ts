// Markdown typed or pasted on the page of a Markdown file: "# " makes a heading, "$x$" a formula,
// and text copied from a chat or a code window arrives as what it means, not as its signs.
import { Plugin, EditorState, Transaction, TextSelection, Command } from "prosemirror-state";
import { closeHistory } from "prosemirror-history";
import { EditorView } from "prosemirror-view";
import { Node as PMNode, Slice } from "prosemirror-model";
import { schema, paragraphStyle } from "../schema";
import { ctx } from "../docx/styles";
import * as C from "./commands";
import { editMath } from "./math";

let read: (text: string) => PMNode | null = () => null;
let pasted: () => void = () => {};
/** main.ts: reads Markdown when the open file is one (else null), and what to do once some was pasted. */
export function setMarkdown(parse: typeof read, after: () => void) { read = parse; pasted = after; }

const SIGNS = [
  /^ {0,3}#{1,6}[ \t]+\S/m, /^ {0,3}(-{3,}|\*{3,}|_{3,})[ \t]*$/m, /^ {0,3}(```|~~~)/m, /^[ \t]*([-*+]|\d{1,3}[.)])[ \t]+\S/m, /^ {0,3}>[ \t]*\S/m,
  /^[ \t]*\|.*\|[ \t]*\n[ \t]*\|[ \t:|-]+\|[ \t]*$/m, /\*\*[^\s*][^*\n]*\*\*/, /!?\[[^\]\n]*\]\([^)\s]+[^)\n]*\)/, /`[^`\n]+`/,
  /\$\$[^$]+\$\$/, /(^|[^\\$\w])\$[^\s$][^$\n]*[\\^_=][^$\n]*\$(?!\d)/, /\\\[[\s\S]+?\\\]/, /\\\([^\n]+?\\\)/, /^\\(newpage|pagebreak)\b/m, /^<!--/m,
];
/** Does the text have the signs of Markdown in it? */
export function looksLikeMarkdown(text: string): boolean { return SIGNS.some((r) => r.test(text)); }

/** Colours and fonts around the same text, as code windows copy it: nothing that has a meaning of its own. */
export function isPlainHtml(html: string): boolean {
  return !new DOMParser().parseFromString(html, "text/html").body.querySelector("h1,h2,h3,h4,h5,h6,ul,ol,table,strong,b,em,i,a[href],img,blockquote,.katex,math,[data-math],[data-pm-slice],[data-om-copy]");
}

const plainPara = (n: PMNode) => n.type === schema.nodes.paragraph && !n.attrs.props.pStyle && !n.attrs.props.numId && !n.attrs.props.bdrBottom && !n.attrs.props.mdBox;

/** Paste Markdown as what it means. False when this is no Markdown file or the text is just text. */
export function pasteMarkdown(view: EditorView, text: string): boolean {
  const { $from } = view.state.selection;
  if (!looksLikeMarkdown(text) || inCode(view.state)) return false;
  const doc = read(text.replace(/\r\n?/g, "\n").replace(/^\n+|\n+$/g, ""));
  if (!doc) return false;
  const tr = view.state.tr, blocks = doc.content, first = blocks.firstChild!, last = blocks.lastChild!, para = $from.parent;
  if (para.type === schema.nodes.paragraph && !para.content.size && view.state.selection.empty && !para.attrs.sectPr && !(blocks.childCount === 1 && plainPara(first))) {
    const at = $from.before();
    tr.replaceWith(at, $from.after(), blocks);
    tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, at + blocks.size)), -1));
  } else tr.replaceSelection(new Slice(blocks, plainPara(first) ? 1 : 0, plainPara(last) ? 1 : 0));
  view.dispatch(tr.scrollIntoView().setMeta("paste", true).setMeta("uiEvent", "paste"));
  pasted();
  return true;
}

function inCode(state: EditorState): boolean {
  const p = state.selection.$from.parent, style = paragraphStyle(p);
  return p.type === schema.nodes.paragraph && ((style.pPr.pStyle || "").toLowerCase() === "code" || /consolas|courier|mono/i.test(style.rPr.font || ""));
}

/** One change on its own in the history: the first Ctrl+Z brings back what was typed. */
function change(view: EditorView, make: (tr: Transaction) => void, then?: Command) {
  const tr = closeHistory(view.state.tr);
  make(tr);
  if (then) then(view.state.apply(tr), (t) => { for (const s of t.steps) tr.step(s); });
  view.dispatch(tr.scrollIntoView());
}

export function markdownTyping(): Plugin {
  const active = (state: EditorState) => state.selection.empty && state.selection.$from.parent.type === schema.nodes.paragraph && !inCode(state) && !!read("x");
  return new Plugin({
    props: {
      handleTextInput(view, from, to, text) {
        if (text !== " " && text !== "$" || from !== to || !active(view.state)) return false;
        const $at = view.state.doc.resolve(from), start = $at.start(), before = view.state.doc.textBetween(start, from, "\n", "\ufffc");
        if (text === " ") {
          const m = /^(?:(#{1,6})|([-*+])|1[.)])$/.exec(before);
          if (!m || !plainPara($at.parent)) return false;
          view.dispatch(view.state.tr.insertText(" ", from, to));
          const n = m[1]?.length, style = n && (ctx.styleIdByName("heading " + n) || "Heading" + n);
          change(view, (tr) => tr.delete(start, from + 1), style ? C.setParaStyle(style) : C.toggleList(m[2] ? "bullet" : "decimal"));
          return true;
        }
        const all = before + "$", big = /(^|[^\\])\$\$([^$]+)\$\$$/.exec(all), small = big ? null : /(^|[^\\$])\$([^\s$](?:[^$\n]*[^\s\\$])?)\$$/.exec(all);
        const tex = (big || small)?.[2];
        // "$5-$10" is money: a formula begins with a letter or has something of TeX in it.
        if (!tex || tex.includes("\ufffc") || !big && !/^[a-zA-Z]|[\\^_=]/.test(tex)) return false;
        view.dispatch(view.state.tr.insertText("$", from, to));
        const a = from + 1 - tex.length - (big ? 4 : 2), alone = big && a === start && from === $at.end();
        change(view, (tr) => {
          tr.replaceWith(a, from + 1, schema.nodes.math.create({ tex: tex.trim(), display: !!big, fence: big ? "$$" : null }));
          if (alone) tr.setNodeMarkup($at.before(), undefined, { ...$at.parent.attrs, props: { ...$at.parent.attrs.props, jc: "center" } });
        });
        return true;
      },
      handleKeyDown(view, e) {
        if (e.key !== "Enter" || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey || !active(view.state)) return false;
        const { $from } = view.state.selection, p = $from.parent;
        if (!plainPara(p) || $from.parentOffset !== p.content.size) return false;
        const text = p.textContent.trim(), at = $from.before();
        if (text === "$$") { change(view, (tr) => tr.delete($from.start(), $from.end())); editMath(view, true); return true; }
        const fence = /^(```|~~~)[\w+#.-]*$/.test(text);
        if (!fence && !/^(-{3,}|\*{3,}|_{3,}|\\(newpage|pagebreak)|<!--\s*page ?-?break\s*-->)$/i.test(text)) return false;
        const made = read(fence ? `${text}\n\n${text.slice(0, 3)}` : text);
        if (!made) return false;
        change(view, (tr) => {
          tr.replaceWith(at, $from.after(), fence ? made.content : made.content.append(schema.nodes.doc.create(null, schema.nodes.paragraph.create()).content));
          tr.setSelection(TextSelection.near(tr.doc.resolve(fence ? at + 1 : at + made.content.size + 1)));
        });
        return true;
      },
    },
  });
}
