// Modal dialogs (all keyboard friendly: Enter = OK, Esc = cancel).
import { el } from "./widgets";
import { Shortcut, keyLabel, EXTRA_HELP } from "../editor/keymap";
import { SectProps } from "../schema";
import { twipsToPt, ptToTwips } from "../docx/units";

export { showDialog, closeDialog, promptDialog } from "./dialog-core";
export type { DialogButton } from "./dialog-core";
import { showDialog, closeDialog } from "./dialog-core";
import { ensureKatex, renderTex, texWidth } from "../editor/math";
import { breakBefore, fitLines, isBroken, markedOperator, markOperators, oneLine, Op, operators, toggleBreak } from "../editor/texbreak";
import { textareaInsert } from "../editor/find";

/** `fixedText`: the link goes on what is selected, whose text stays. */
export function linkDialog(href: string, text: string, fixedText: boolean): Promise<{ href: string; text: string } | null> {
  return new Promise((resolve) => {
    const hrefIn = el("input", { type: "text", value: href, placeholder: "https://…", style: { width: "100%" } });
    const textIn = el("input", { type: "text", value: text, style: { width: "100%" }, disabled: fixedText ? "disabled" : null });
    let done = false;
    showDialog("Insert link", el("div", null, el("label", null, "Address"), hrefIn, el("label", null, "Text to display"), textIn), [
      { label: "Cancel" },
      { label: "OK", primary: true, action: () => { let h = hrefIn.value.trim(); if (!h) return false; if (!/^(https?:|mailto:|file:|#|ftp:|tel:)/i.test(h) && /\./.test(h)) h = "https://" + h; done = true; resolve({ href: h, text: textIn.value }); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

const cmOf = (px: number) => (px / 96 * 2.54).toFixed(2), pxOf = (s: string) => { const v = parseFloat(s.replace(",", ".")); return isNaN(v) || v <= 0 ? null : (v / 2.54) * 96; };
/** Size of a picture on the page in cm, and the words that stand for it. */
export function pictureDialog(p: { w: number; h: number; alt: string }): Promise<{ w: number; h: number; alt: string } | null> {
  return new Promise((resolve) => {
    const num = (v: number) => el("input", { type: "number", step: "0.1", min: "0.1", value: cmOf(v), style: { width: "90px" } }), w = num(p.w), h = num(p.h), keep = el("input", { type: "checkbox", checked: "checked" }), alt = el("textarea", { rows: "3", style: { width: "100%" }, placeholder: "What the picture shows, for people who cannot see it" });
    alt.value = p.alt; const ratio = p.w / p.h, shown = [w.value, h.value];
    w.addEventListener("input", () => { const v = pxOf(w.value); if (keep.checked && v) h.value = cmOf(v / ratio); }); h.addEventListener("input", () => { const v = pxOf(h.value); if (keep.checked && v) w.value = cmOf(v * ratio); });
    let done = false;
    showDialog("Size and description", el("div", null, el("div", { class: "grid2" }, el("div", null, el("label", null, "Width (cm)"), w), el("div", null, el("label", null, "Height (cm)"), h)),
      el("label", { style: { display: "flex", gap: "6px", alignItems: "center", margin: "8px 0" } }, keep, "Keep the proportions"), el("label", null, "Description"), alt), [
      { label: "Cancel" },
      { label: "OK", primary: true, action: () => { const a = w.value === shown[0] ? p.w : pxOf(w.value), b = h.value === shown[1] ? p.h : pxOf(h.value); if (!a || !b) return false; done = true; resolve({ w: Math.max(8, a), h: Math.max(8, b), alt: alt.value.trim() }); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}
/** Width of a column and height of a row in cm; an empty height leaves it to the text. Undefined: as it was. */
export function cellSizeDialog(p: { w: number; h: number | null }): Promise<{ w?: number; h?: number | null } | null> {
  return new Promise((resolve) => {
    const w = el("input", { type: "number", step: "0.1", min: "0.3", value: cmOf(p.w), style: { width: "90px" } }), h = el("input", { type: "number", step: "0.1", min: "0", value: p.h ? cmOf(p.h) : "", placeholder: "Auto", style: { width: "90px" } }), was = [w.value, h.value];
    let done = false;
    showDialog("Column width and row height", el("div", null, el("div", { class: "grid2" }, el("div", null, el("label", null, "Column width (cm)"), w), el("div", null, el("label", null, "Row height, at least (cm)"), h))), [
      { label: "Cancel" },
      { label: "OK", primary: true, action: () => { const a = pxOf(w.value); if (!a) return false; done = true; resolve({ ...(w.value !== was[0] ? { w: a } : {}), ...(h.value !== was[1] ? { h: pxOf(h.value) } : {}) }); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

export function tableDialog(): Promise<{ rows: number; cols: number } | null> {
  return new Promise((resolve) => {
    const rows = el("input", { type: "number", value: "3", min: "1", max: "200", style: { width: "80px" } });
    const cols = el("input", { type: "number", value: "3", min: "1", max: "40", style: { width: "80px" } });
    let done = false;
    showDialog("Insert table", el("div", { class: "grid2" }, el("div", null, el("label", null, "Columns"), cols), el("div", null, el("label", null, "Rows"), rows)), [
      { label: "Cancel" },
      { label: "Insert", primary: true, action: () => { done = true; resolve({ rows: Math.max(1, parseInt(rows.value, 10) || 1), cols: Math.max(1, Math.min(40, parseInt(cols.value, 10) || 1)) }); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

const PAPERS: [string, number, number][] = [["A4", 11906, 16838], ["Letter", 12240, 15840], ["Legal", 12240, 20160], ["A5", 8391, 11906], ["A3", 16838, 23811], ["B5", 9979, 14175], ["Executive", 10440, 15120]];

export function pageSetupDialog(sect: SectProps): Promise<SectProps | null> {
  return new Promise((resolve) => {
    const portraitW = Math.min(sect.pgW, sect.pgH), portraitH = Math.max(sect.pgW, sect.pgH);
    const paper = el("select", null, ...PAPERS.map(([n, w, h]) => el("option", { value: n, selected: Math.abs(w - portraitW) < 20 && Math.abs(h - portraitH) < 20 ? "selected" : null }, `${n} (${(w / 567).toFixed(1)} × ${(h / 567).toFixed(1)} cm)`)), el("option", { value: "custom" }, "Custom"));
    const landscape = sect.pgW > sect.pgH;
    const orient = el("select", null, el("option", { value: "portrait", selected: !landscape ? "selected" : null }, "Portrait"), el("option", { value: "landscape", selected: landscape ? "selected" : null }, "Landscape"));
    const num = (v: number) => el("input", { type: "number", step: "0.1", min: "0", value: (twipsToPt(v) / 28.35).toFixed(2), style: { width: "90px" } });
    const mT = num(sect.marT), mB = num(sect.marB), mL = num(sect.marL), mR = num(sect.marR);
    const cw = el("input", { type: "number", step: "0.1", value: (sect.pgW / 567).toFixed(2), style: { width: "90px" } });
    const ch = el("input", { type: "number", step: "0.1", value: (sect.pgH / 567).toFixed(2), style: { width: "90px" } });
    if (![...PAPERS].some(([, w, h]) => Math.abs(w - portraitW) < 20 && Math.abs(h - portraitH) < 20)) paper.value = "custom";
    // Fields that are not touched keep their exact value, not what is left of it after rounding to centimetres.
    const shown = [paper, orient, cw, ch, mT, mB, mL, mR].map((f) => f.value);
    const same = (...f: (HTMLInputElement | HTMLSelectElement)[]) => f.every((x) => x.value === shown[[paper, orient, cw, ch, mT, mB, mL, mR].indexOf(x as any)]);
    const custom = el("div", { class: "grid2", style: { display: paper.value === "custom" ? "grid" : "none" } }, el("div", null, el("label", null, "Width (cm)"), cw), el("div", null, el("label", null, "Height (cm)"), ch));
    paper.addEventListener("change", () => { custom.style.display = paper.value === "custom" ? "grid" : "none"; });
    const body = el("div", null,
      el("div", { class: "grid2" }, el("div", null, el("label", null, "Paper size"), paper), el("div", null, el("label", null, "Orientation"), orient)),
      custom,
      el("label", { style: { marginTop: "10px" } }, "Margins (cm)"),
      el("div", { class: "grid2" }, el("div", null, el("label", null, "Top"), mT), el("div", null, el("label", null, "Bottom"), mB), el("div", null, el("label", null, "Left"), mL), el("div", null, el("label", null, "Right"), mR)),
    );
    let done = false;
    const cm = (inp: HTMLInputElement) => Math.round(Math.max(0, parseFloat(inp.value.replace(",", ".")) || 0) * 567);
    showDialog("Page setup", body, [
      { label: "Cancel" },
      { label: "OK", primary: true, action: () => {
        let w: number, h: number;
        if (paper.value === "custom") { w = cm(cw); h = cm(ch); }
        else { const p = PAPERS.find((x) => x[0] === paper.value)!; w = p[1]; h = p[2]; }
        if (orient.value === "landscape" && w < h) [w, h] = [h, w];
        if (orient.value === "portrait" && w > h) [w, h] = [h, w];
        done = true;
        const page = same(paper, orient, cw, ch) ? {} : { pgW: w, pgH: h, orient: orient.value === "landscape" ? "landscape" : null };
        const mar = (f: HTMLInputElement, was: number) => (same(f) ? was : cm(f));
        resolve({ ...sect, ...page, marT: mar(mT, sect.marT), marB: mar(mB, sect.marB), marL: mar(mL, sect.marL), marR: mar(mR, sect.marR) });
      } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

export function paragraphDialog(cur: { before: number; after: number; line: number; rule: string; left: number; right: number; firstLine: number; hanging: number }): Promise<Record<string, any> | null> {
  return new Promise((resolve) => {
    const n = (v: number, step = "1") => el("input", { type: "number", step, value: String(v), style: { width: "90px" } });
    const before = n(cur.before), after = n(cur.after);
    const lineSel = el("select", null, ...[["1", "Single"], ["1.15", "1.15"], ["1.5", "1.5 lines"], ["2", "Double"], ["exact", "Exactly"], ["atLeast", "At least"], ["multiple", "Multiple"]].map(([v, l]) => el("option", { value: v }, l)));
    const lineVal = n(cur.rule === "auto" ? Math.round((cur.line / 240) * 100) / 100 : cur.line / 20, "0.5");
    if (cur.rule === "auto") { const m = (cur.line / 240).toFixed(2); lineSel.value = ["1.00", "1.15", "1.50", "2.00"].includes(m) ? String(parseFloat(m)) : "multiple"; }
    else lineSel.value = cur.rule;
    const left = n(cur.left), right = n(cur.right);
    const special = el("select", null, el("option", { value: "none" }, "(none)"), el("option", { value: "firstLine" }, "First line"), el("option", { value: "hanging" }, "Hanging"));
    special.value = cur.hanging ? "hanging" : cur.firstLine ? "firstLine" : "none";
    const specialBy = n(cur.hanging || cur.firstLine || 0);
    const body = el("div", null,
      el("label", null, "Indentation (pt)"),
      el("div", { class: "grid2" }, el("div", null, el("label", null, "Left"), left), el("div", null, el("label", null, "Right"), right), el("div", null, el("label", null, "Special"), special), el("div", null, el("label", null, "By"), specialBy)),
      el("label", { style: { marginTop: "10px" } }, "Spacing (pt)"),
      el("div", { class: "grid2" }, el("div", null, el("label", null, "Before"), before), el("div", null, el("label", null, "After"), after), el("div", null, el("label", null, "Line spacing"), lineSel), el("div", null, el("label", null, "At"), lineVal)),
    );
    let done = false;
    // Only what is changed here is applied: the values shown are rounded, and with several
    // paragraphs selected they are those of the first one.
    const fields = [before, after, left, right, special, specialBy, lineSel, lineVal], shown = fields.map((f) => f.value);
    const changed = (...f: (HTMLInputElement | HTMLSelectElement)[]) => f.some((x) => x.value !== shown[fields.indexOf(x as any)]);
    showDialog("Paragraph", body, [
      { label: "Cancel" },
      { label: "OK", primary: true, action: () => {
        const patch: Record<string, any> = {};
        if (changed(before)) { patch.spBefore = ptToTwips(parseFloat(before.value) || 0); patch.spBeforeAuto = false; }
        if (changed(after)) { patch.spAfter = ptToTwips(parseFloat(after.value) || 0); patch.spAfterAuto = false; }
        if (changed(left)) patch.indLeft = ptToTwips(parseFloat(left.value) || 0);
        if (changed(right)) patch.indRight = ptToTwips(parseFloat(right.value) || 0);
        const by = ptToTwips(parseFloat(specialBy.value) || 0);
        if (!changed(special, specialBy)) { /* as it is */ }
        else if (special.value === "hanging") { patch.indHanging = by; patch.indFirstLine = null; }
        else if (special.value === "firstLine") { patch.indFirstLine = by; patch.indHanging = null; }
        else { patch.indHanging = null; patch.indFirstLine = null; }
        const lv = lineSel.value;
        if (!changed(lineSel, lineVal)) { /* as it is */ }
        else if (lv === "exact" || lv === "atLeast") { patch.spLine = ptToTwips(parseFloat(lineVal.value) || 12); patch.spLineRule = lv; }
        else if (lv === "multiple" || !changed(lineSel)) { patch.spLine = Math.round((parseFloat(lineVal.value) || 1) * 240); patch.spLineRule = "auto"; }
        else { patch.spLine = Math.round(parseFloat(lv) * 240); patch.spLineRule = "auto"; }
        done = true; resolve(patch);
      } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

export function goToPageDialog(max: number): Promise<number | null> {
  return new Promise((resolve) => {
    const input = el("input", { type: "number", min: "1", max: String(max), value: "1", style: { width: "100px" } });
    let done = false;
    showDialog("Go to page", el("div", null, el("label", null, `Page number (1–${max})`), input), [
      { label: "Cancel" },
      { label: "Go", primary: true, action: () => { done = true; resolve(Math.max(1, Math.min(max, parseInt(input.value, 10) || 1))); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

export function shortcutsDialog(list: Shortcut[]) {
  const groups = new Map<string, [string, string][]>();
  for (const s of list) {
    if (s.hidden) continue;
    const rows = groups.get(s.group) || [];
    rows.push([s.keys.map(keyLabel).filter((v, i, a) => a.indexOf(v) === i).join("  or  "), s.label]);
    groups.set(s.group, rows);
  }
  for (const g of EXTRA_HELP) groups.set(g.group, [...(groups.get(g.group) || []), ...g.rows]);
  const table = el("table", { class: "keys" });
  for (const [g, rows] of groups) {
    table.appendChild(el("tr", null, el("th", { colspan: "2" }, g)));
    for (const [k, l] of rows) table.appendChild(el("tr", null, el("td", null, k), el("td", null, l)));
  }
  const body = el("div", { style: { maxHeight: "70vh", overflow: "auto" } }, table);
  showDialog("Keyboard shortcuts and mouse", body, [{ label: "Close", primary: true }], { width: "560px" });
}

export function aboutDialog() {
  showDialog("About OfficeMini", el("div", null,
    el("p", null, el("b", null, `OfficeMini ${__APP_VERSION__}`), " — a small, fast editor for Word (.docx) and Markdown files."),
    el("p", null, "Files are saved with a round-trip strategy: everything the editor does not understand is preserved exactly as it was."),
    el("p", { style: { color: "var(--ui-muted)" } }, "Press Ctrl+/ for keyboard shortcuts."),
    el("p", { style: { color: "var(--ui-muted)", fontSize: "12px" } }, `Build ${__BUILD_INFO__}`),
  ), [{ label: "Close", primary: true }]);
}

/** Custom reading colours: paper and text, with a live sample. */
export function readingColorsDialog(paper: string, text: string): Promise<{ paper: string; text: string } | null> {
  return new Promise((resolve) => {
    const bg = el("input", { type: "color", value: paper }) as HTMLInputElement;
    const fg = el("input", { type: "color", value: text }) as HTMLInputElement;
    const sample = el("div", { class: "reading-sample" }, "The quick brown fox jumps over the lazy dog. Çabuk kahverengi tilki tembel köpeğin üstünden atlar.");
    const paint = () => { sample.style.background = bg.value; sample.style.color = fg.value; };
    bg.addEventListener("input", paint); fg.addEventListener("input", paint); paint();
    let done = false;
    showDialog("Custom reading colours", el("div", null,
      el("div", { class: "grid2" }, el("div", null, el("label", null, "Paper"), bg), el("div", null, el("label", null, "Text"), fg)),
      sample,
    ), [
      { label: "Cancel" },
      { label: "Apply", primary: true, action: () => { done = true; resolve({ paper: bg.value, text: fg.value }); } },
    ], { onClose: () => { if (!done) resolve(null); } });
  });
}

/** Edit a LaTeX formula with a live preview. Ctrl+Enter inserts; Enter makes a new line. */
/** `width`: room for a formula on the page, in the em of its font. */
export function mathDialog(tex: string, display: boolean, width = 38): Promise<{ tex: string; display: boolean } | null> {
  return new Promise((resolve) => {
    const input = el("textarea", { rows: "5", spellcheck: "false", placeholder: "e.g.  \\frac{a}{b} + \\sqrt{x^2 + y^2}", class: "math-src" }) as HTMLTextAreaElement;
    input.value = tex;
    const disp = el("input", { type: "checkbox" }) as HTMLInputElement;
    disp.checked = display;
    const preview = el("div", { class: "math-preview" });
    const button = (label: string, title: string, f: () => void) => { const b = el("button", { type: "button", class: "btn", title }, label) as HTMLButtonElement; b.addEventListener("click", f); return b; };
    let ops: Op[] = [];
    const paint = () => {
      const v = input.value;
      const some = !!v.trim();
      preview.classList.toggle("empty", !some);
      fit.disabled = here.disabled = !some; one.disabled = !isBroken(v);
      if (!some) { preview.textContent = "Preview"; return; }
      ops = disp.checked ? operators(v) : [];
      if (!renderTex(preview, ops.length ? markOperators(v, ops) : v, disp.checked)) return;
      if (ops.length && preview.querySelector(".katex-error")) { ops = []; renderTex(preview, v, disp.checked); }
      if (!ops.length) return;
      for (const e of Array.from(preview.querySelectorAll<HTMLElement>("[style*=color]"))) {
        const i = markedOperator(e);
        if (i === null || !ops[i]) continue;
        e.style.color = ""; e.classList.add("math-op"); e.dataset.op = String(i);
        e.title = ops[i].first ? "Click to join this line to the one above" : "Click to begin a new line here";
      }
    };
    /** Put changed source in the box the way typing does, so that Ctrl+Z takes it back. */
    const change = (v: string, caret = v.length) => { if (v !== input.value) { textareaInsert(input, 0, input.value.length, v); disp.checked = true; } input.setSelectionRange(caret, caret); paint(); };
    const lineHere = () => {
      // At an operator the line is set behind the "="; anywhere else the break goes in as it is.
      const at = input.selectionStart, v = input.value, o = operators(v).find((k) => !k.first && k.at >= at && !v.slice(at, k.at).trim());
      if (o) change(breakBefore(v, o.at));
      else { textareaInsert(input, at, input.selectionEnd, " \\\\\n"); paint(); }
      input.focus();
    };
    const here = button("Line break", "New line at the cursor (Shift+Enter)", lineHere);
    const fit = button("Fit to page", "Begin new lines so that the equation fits the width of the page", () => change(fitLines(input.value, texWidth, width)));
    const one = button("One line", "Take all line breaks out", () => change(oneLine(input.value)));
    preview.addEventListener("click", (e) => { const op = (e.target as HTMLElement).closest<HTMLElement>(".math-op"); if (op) change(toggleBreak(input.value, ops[+op.dataset.op!].at)); });
    let t = 0;
    input.addEventListener("input", () => { clearTimeout(t); t = window.setTimeout(paint, 60); });
    disp.addEventListener("change", paint);
    let done = false;
    const ok = () => { done = true; resolve({ tex: input.value, display: disp.checked }); };
    input.addEventListener("keydown", (e) => {
      if (e.key !== "Enter") return;
      if (e.ctrlKey || e.metaKey) { e.preventDefault(); e.stopPropagation(); ok(); closeDialog(); }
      else if (e.shiftKey) { e.preventDefault(); e.stopPropagation(); lineHere(); }
    });
    ensureKatex().then(paint);
    paint();
    showDialog(tex ? "Edit equation" : "Insert equation", el("div", null,
      el("label", null, "LaTeX"), input,
      el("label", { class: "check" }, disp, " Display (centered on its own line)"),
      el("div", { class: "math-lines" }, here, fit, one, el("span", null, "or click + − = in the preview")),
      preview,
      el("div", { class: "hint" }, "Ctrl+Enter to insert, Shift+Enter for a line break. In Markdown files this is written as $…$ or $$…$$."),
    ), [
      { label: "Cancel" },
      { label: tex ? "Update" : "Insert", primary: true, action: ok },
    ], { onClose: () => { if (!done) resolve(null); }, width: "640px" });
  });
}
