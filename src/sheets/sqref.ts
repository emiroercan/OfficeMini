// Lists of areas on a sheet, as rules about cells have them ("A1:B5 D2").
import { Range, rangeRef, colName, MAXR, MAXC } from "./model";

/** What is left of `rg` without `rem`: up to four rectangles. */
export function subtractRange(rg: Range, rem: Range): Range[] {
  if (rem.r2 < rg.r1 || rem.r1 > rg.r2 || rem.c2 < rg.c1 || rem.c1 > rg.c2) return [rg];
  const out: Range[] = [];
  if (rem.r1 > rg.r1) out.push({ r1: rg.r1, c1: rg.c1, r2: rem.r1 - 1, c2: rg.c2 });
  if (rem.r2 < rg.r2) out.push({ r1: rem.r2 + 1, c1: rg.c1, r2: rg.r2, c2: rg.c2 });
  const r1 = Math.max(rg.r1, rem.r1), r2 = Math.min(rg.r2, rem.r2);
  if (rem.c1 > rg.c1) out.push({ r1, c1: rg.c1, r2, c2: rem.c1 - 1 });
  if (rem.c2 < rg.c2) out.push({ r1, c1: rem.c2 + 1, r2, c2: rg.c2 });
  return out;
}
/** The cell the formulas of a rule are written for: the first of all its areas. */
export function baseOf(ranges: Range[]): { r: number; c: number } { return { r: Math.min(...ranges.map((g) => g.r1)), c: Math.min(...ranges.map((g) => g.c1)) }; }
export function takeOut(from: Range[], what: Range[]): Range[] { let out = from; for (const w of what) out = out.flatMap((rg) => subtractRange(rg, w)); return out; }
export function sqrefOf(ranges: Range[]): string {
  return ranges.map((rg) => (rg.r1 === 0 && rg.r2 >= MAXR - 1 && rg.c2 < MAXC - 1 ? `${colName(rg.c1)}1:${colName(rg.c2)}${MAXR}` : rangeRef(rg))).join(" ");
}
