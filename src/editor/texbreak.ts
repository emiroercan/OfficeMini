// Breaking a LaTeX formula into lines. Works on the source text and knows just enough TeX to find
// the operators between which a formula can be divided: those that are not inside braces, \left…\right
// or an environment such as pmatrix. The result is an `aligned` block, which every renderer knows.

/** An operator a line can begin with. `depth`: plain brackets around it; `first`: it begins a line already. */
export interface Op { at: number; end: number; rel: boolean; depth: number; first: boolean; }
interface Row { from: number; to: number; amps: number[]; }
interface Scan { env: string | null; from: number; to: number; rows: Row[]; ops: Op[]; }

const REL = new Set("= < > \\le \\leq \\leqslant \\ge \\geq \\geqslant \\ne \\neq \\approx \\equiv \\sim \\simeq \\cong \\propto \\to \\rightarrow \\longrightarrow \\Rightarrow \\Longrightarrow \\implies \\iff \\Leftrightarrow \\leftarrow \\Leftarrow \\mapsto \\coloneqq \\ll \\gg \\in \\subset \\subseteq".split(" "));
const BIN = new Set("+ - \\pm \\mp \\cdot \\times \\cup \\cap \\wedge \\vee \\land \\lor \\oplus \\otimes".split(" "));
/** Environments whose rows are the lines of the formula. */
const LINES = /^(aligned|align\*?|split|gathered|gather\*?|multline\*?)$/;

interface Token { t: string; at: number; end: number; }
function tokens(tex: string): Token[] {
  const out: Token[] = [], re = /\\(?:begin|end)\s*\{[^}]*\}|\\[a-zA-Z]+|\\[\s\S]|%[^\n]*|\s+|[\s\S]/g;
  for (let m; (m = re.exec(tex));) if (!/^[\s%]/.test(m[0])) out.push({ t: m[0], at: m.index, end: m.index + m[0].length });
  return out;
}

function scan(tex: string): Scan {
  const all = tokens(tex), name = (t: string) => /\{([^}]*)\}$/.exec(t)?.[1].trim() || "";
  let env: string | null = null, from = 0, to = tex.length, list = all;
  // One environment around everything?
  if (all.length > 1 && all[0].t.startsWith("\\begin") && LINES.test(name(all[0].t))) {
    let d = 0;
    const close = all.findIndex((k) => { if (k.t.startsWith("\\begin")) d++; else if (k.t.startsWith("\\end")) d--; return d === 0; });
    if (close === all.length - 1) { env = name(all[0].t); from = all[0].end; to = all[close].at; list = all.slice(1, -1); }
  }
  const rows: Row[] = [{ from, to, amps: [] }], ops: Op[] = [];
  let braces = 0, fixed = 0, inner = 0, parens = 0, prev: Token | null = null, start = true;
  for (const k of list) {
    const t = k.t, plain = !braces && !fixed && !inner;
    if (t === "{") braces++;
    else if (t === "}") braces--;
    else if (t === "\\left") fixed++;
    else if (t === "\\right") fixed--;
    else if (t.startsWith("\\begin")) inner++;
    else if (t.startsWith("\\end")) inner--;
    else if (plain && env && t === "\\\\") {
      rows[rows.length - 1].to = k.at;
      rows.push({ from: k.end, to, amps: [] });
      parens = 0; prev = null; start = true;
      continue;
    } else if (plain && env && t === "&") { rows[rows.length - 1].amps.push(k.at); prev = null; continue; }
    else if (plain && (t === "(" || t === "[")) parens++;
    else if (plain && (t === ")" || t === "]")) parens = Math.max(0, parens - 1);
    else if (plain && (t === "\\quad" || t === "\\qquad") && start) continue;
    else if (plain) {
      const rel = REL.has(t);
      // "+" between two things; not a sign, an exponent, or what comes after \not.
      const between = prev && !/^[_^([]$|^\\(not|left|big|Big|bigg|Bigg|sum|prod|int|lim|max|min|ln|log|sin|cos|tan|exp)$/.test(prev.t) && !BIN.has(prev.t) && !(REL.has(prev.t));
      if ((rel || BIN.has(t)) && prev?.t !== "\\not" && prev?.t !== "^" && prev?.t !== "_" && (rel ? !(prev && REL.has(prev.t)) : between || start)) ops.push({ at: k.at, end: k.end, rel, depth: parens, first: start });
    }
    // What "^" or "_" stands before is an exponent, whatever it looks like.
    prev = prev && /^[_^]$/.test(prev.t) ? { ...k, t: "x" } : k; start = false;
  }
  return { env, from, to, rows, ops };
}

/** Where a line of `tex` can begin. */
export function operators(tex: string): Op[] { const s = scan(tex); return s.ops.filter((o) => !o.first || o.at >= s.rows[0].to); }
/** Is the formula divided into lines? */
export function isBroken(tex: string): boolean { return scan(tex).rows.length > 1; }

/** Begin a new line with the operator at `at`. */
export function breakBefore(tex: string, at: number): string {
  const s = scan(tex), op = s.ops.find((o) => o.at === at);
  if (!op || op.first && s.rows.findIndex((r) => at >= r.from && at < r.to) > 0) return tex;
  if (!s.env) {
    // Lines after the first are set behind the first "=".
    const rel = s.ops.find((o) => o.rel && !o.depth && o.at < at), body = tex.trim(), shift = tex.indexOf(body);
    const head = body.slice(0, at - shift).trimEnd(), a = rel ? rel.at - shift : 0;
    return `\\begin{aligned}\n${head.slice(0, a)}&${a ? "" : " "}${head.slice(a)} \\\\\n&${op.rel ? "" : "\\quad"} ${body.slice(at - shift)}\n\\end{aligned}`;
  }
  const row = s.rows.find((r) => at >= r.from && at < r.to)!, before = row.amps.filter((a) => a < at), last = before[before.length - 1];
  // "a &= b": the line begins with the mark, not behind it.
  const own = last !== undefined && !tex.slice(last + 1, at).trim(), cut = own ? last : at;
  const lead = "&".repeat(own ? before.length - 1 : before.length) + (own || op.rel || !before.length ? "" : "\\quad ");
  return tex.slice(0, cut).trimEnd() + " \\\\\n" + lead + tex.slice(cut);
}

/** Put the line that begins with the operator at `at` behind the one before it. */
export function joinBefore(tex: string, at: number): string {
  const s = scan(tex), i = s.rows.findIndex((r) => at >= r.from && at < r.to);
  if (i < 1) return tex;
  const out = tex.slice(0, s.rows[i - 1].to).trimEnd() + " " + tex.slice(at);
  return scan(out).rows.length > 1 ? out : oneLine(out);
}

export function toggleBreak(tex: string, at: number): string {
  const s = scan(tex), op = s.ops.find((o) => o.at === at), row = s.rows.findIndex((r) => at >= r.from && at < r.to);
  return op?.first && row > 0 ? joinBefore(tex, at) : breakBefore(tex, at);
}

/** The formula without its line breaks. */
export function oneLine(tex: string): string {
  const s = scan(tex);
  if (!s.env) return tex;
  return s.rows.map((r) => {
    let t = tex.slice(r.from, r.to);
    for (const a of [...r.amps].reverse()) t = t.slice(0, a - r.from) + t.slice(a - r.from + 1);
    return t.trim().replace(/^\[[^\]]*\]/, "").replace(/^(\\q?quad\s*)+/, "").trim();
  }).filter(Boolean).join(" ").replace(/[ \t]+/g, " ");
}

/** Divide lines wider than `max`; `width` tells how wide a piece of TeX is. */
export function fitLines(tex: string, width: (tex: string) => number, max: number): string {
  const clean = (t: string) => t.replace(/^(\s|\\\\(\[[^\]]*\])?)+/, "");
  for (let round = 0; round < 40; round++) {
    const s = scan(tex);
    let cut = -1;
    for (const r of s.rows) {
      const src = (to: number) => { let t = tex.slice(r.from, to); for (const a of [...r.amps].reverse()) if (a < to) t = t.slice(0, a - r.from) + t.slice(a - r.from + 1); return clean(t); };
      if (width(src(r.to)) <= max) continue;
      const ops = s.ops.filter((o) => o.at >= r.from && o.at < r.to && !o.first);
      if (!ops.length) continue;
      const outside = ops.filter((o) => !o.depth), use = outside.length ? outside : ops;
      let best = use[0];
      for (const o of use) if (width(src(o.at)) <= max) best = o; else break;
      // Nothing outside brackets fits: rather divide inside them than run off the page.
      if (width(src(best.at)) > max && use !== ops) for (const o of ops) if (width(src(o.at)) <= max) best = o;
      // "y =" alone on a line helps nobody.
      if (best === use[0] && best.rel && use.length > 1 && width(src(best.at)) < max / 6 && width(src(use[1].at)) <= max * 1.02) best = use[1];
      cut = best.at;
      break;
    }
    if (cut < 0) return tex;
    const next = breakBefore(tex, cut);
    if (next === tex) return tex;
    tex = next;
  }
  return tex;
}

const MARK = 0xe10000;
/** The formula with every operator in a colour of its own, by which a click on the drawing finds it again. */
export function markOperators(tex: string, ops: Op[]): string {
  let out = "", last = 0;
  ops.forEach((o, i) => {
    out += tex.slice(last, o.at) + `\\math${o.rel ? "rel" : "bin"}{\\textcolor{#${(MARK + i).toString(16)}}{${tex.slice(o.at, o.end)}}}`;
    last = o.end;
  });
  return out + tex.slice(last);
}
/** Index of the operator an element of the drawing belongs to. */
export function markedOperator(e: HTMLElement): number | null {
  const m = /rgb\((\d+), ?(\d+), ?(\d+)\)/.exec(e.style.color);
  if (!m) return null;
  const n = (+m[1] << 16 | +m[2] << 8 | +m[3]) - MARK;
  return n >= 0 && n < 5000 ? n : null;
}
