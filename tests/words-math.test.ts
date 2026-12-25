// Breaking formulas into lines.
import { describe, expect, it } from "vitest";
import katex from "katex";
import { breakBefore, fitLines, isBroken, joinBefore, markOperators, oneLine, operators, toggleBreak } from "../src/editor/texbreak";

const at = (tex: string, op: string, n = 0) => operators(tex).filter((o) => tex.slice(o.at, o.end) === op)[n].at;
const flat = (tex: string) => tex.replace(/\s+/g, "");
const draws = (tex: string) => !katex.renderToString(tex, { displayMode: true, throwOnError: false }).includes("katex-error");

describe("line breaks in formulas", () => {
  it("finds the operators a line can begin with", () => {
    const ops = (t: string) => operators(t).map((o) => t.slice(o.at, o.end)).join(" ");
    expect(ops("y = a + b - c")).toBe("= + -");
    expect(ops("y = -a + b^{x+1} \\cdot \\frac{a+b}{c}")).toBe("= + \\cdot");
    expect(ops("x^+ + y_- \\le \\left( a + b \\right) + (c - d)")).toBe("+ \\le + -");
    expect(ops("A = \\begin{pmatrix} 1 + 2 & 3 \\\\ 4 & 5 \\end{pmatrix} + B")).toBe("= +");
    expect(ops("\\text{a = b} \\not= c")).toBe("");
  });
  it("sets the next line behind the first equals sign", () => {
    expect(breakBefore("y = a + b", at("y = a + b", "+"))).toBe("\\begin{aligned}\ny &= a \\\\\n&\\quad + b\n\\end{aligned}");
    expect(breakBefore("y = a = b", at("y = a = b", "=", 1))).toBe("\\begin{aligned}\ny &= a \\\\\n& = b\n\\end{aligned}");
    expect(flat(breakBefore("a + b + c", at("a + b + c", "+", 1)))).toBe("\\begin{aligned}&a+b\\\\&\\quad+c\\end{aligned}");
  });
  it("breaks again, in formulas that have lines already", () => {
    let t = "y = a + b + c";
    t = breakBefore(t, at(t, "+"));
    t = breakBefore(t, at(t, "+", 1));
    expect(flat(t)).toBe("\\begin{aligned}y&=a\\\\&\\quad+b\\\\&\\quad+c\\end{aligned}");
    const g = "\\begin{gathered} a = b + c \\\\ d = e \\end{gathered}";
    expect(flat(breakBefore(g, at(g, "+")))).toBe("\\begin{gathered}a=b\\\\+c\\\\d=e\\end{gathered}");
    const s = "\\begin{aligned} a &= b + c \\end{aligned}";
    expect(flat(breakBefore(s, at(s, "=")))).toBe("\\begin{aligned}a\\\\&=b+c\\end{aligned}");
  });
  it("a second click takes the break back", () => {
    for (const t of ["y = a + b", "f(x) = \\frac{1}{2} x^2 + (a + b) - c", "a + b"]) for (const o of operators(t)) {
      const b = toggleBreak(t, o.at);
      expect(isBroken(b)).toBe(true); expect(draws(b)).toBe(true);
      const first = operators(b).find((k) => k.first && flat(b.slice(k.at)).startsWith(flat(t.slice(o.at))))!;
      expect(flat(toggleBreak(b, first.at))).toBe(flat(t));
    }
    const two = breakBefore("y = a + b + c", 8), three = breakBefore(two, at(two, "+", 1));
    expect(flat(joinBefore(three, at(three, "+", 1)))).toBe(flat(two));
  });
  it("one line again", () => {
    expect(oneLine("\\begin{aligned}\ny &= a \\\\\n&\\quad + b\n\\end{aligned}")).toBe("y = a + b");
    expect(oneLine("x = 1")).toBe("x = 1");
    expect(oneLine("\\begin{pmatrix} 1 \\\\ 2 \\end{pmatrix}")).toBe("\\begin{pmatrix} 1 \\\\ 2 \\end{pmatrix}");
  });
  it("fits a long formula to the page and leaves a short one alone", () => {
    const width = (t: string) => t.replace(/\\[a-z]+|[{}&]/gi, "x").replace(/\s/g, "").length * 10;
    expect(fitLines("y = a + b", width, 200)).toBe("y = a + b");
    const long = "y = " + Array.from({ length: 20 }, (_x, i) => "a_{" + i + "}").join(" + "), fit = fitLines(long, width, 300);
    const rows = fit.replace(/\\(begin|end)\{aligned\}/g, "").split("\\\\");
    expect(rows.length).toBeGreaterThan(2);
    for (const r of rows) expect(width(r)).toBeLessThanOrEqual(330);
    expect(flat(oneLine(fit))).toBe(flat(long));
    expect(draws(fit)).toBe(true);
    expect(fitLines(fit, width, 300)).toBe(fit);
    expect(fitLines("\\frac{aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa}{b}", width, 100)).toContain("\\frac");
  });
  it("marks operators without breaking the formula", () => {
    for (const t of ["y = -a + b \\le c", "\\begin{aligned} y &= a \\\\ &\\quad + b \\end{aligned}"]) { const m = markOperators(t, operators(t)); expect(m).toContain("\\textcolor{#e10000}"); expect(draws(m)).toBe(true); }
  });
});
