// Round trips of real files. samples/ is not in the repository, so this only runs where it exists.
// Failures name the file and the cell, never what is in it.
import { existsSync, readdirSync, readFileSync, mkdirSync, writeFileSync } from "node:fs";
import { describe, expect, test } from "vitest";
import { Package } from "../src/docx/zip";
import { loadXlsx } from "../src/sheets/xlsx-read";
import { writeXlsx } from "../src/sheets/xlsx-write";
import { csvToWorkbook, sheetToCsv, csvCellText, encodeCsv } from "../src/sheets/csv";
import { StyleResolver } from "../src/sheets/render-style";
import { Engine } from "../src/sheets/formula/engine";
import { setLocale } from "../src/sheets/numfmt";
import { Workbook, Value, key, cellRef, rowOf, colOf, isError } from "../src/sheets/model";

const DIR = "samples/sheets", OUT = process.env.OM_SAMPLE_OUT;
const files = existsSync(DIR) ? readdirSync(DIR).filter((f: string) => /\.(xlsx|csv)$/i.test(f)) : [];
const text = (v: Value) => (isError(v) ? v.e : typeof v === "number" ? v.toPrecision(12) : String(v));
/** Cells that differ between two copies of a workbook. */
function differences(a: Workbook, b: Workbook): string[] {
  const out: string[] = [];
  a.sheets.forEach((s, i) => {
    const t = b.sheets[i];
    for (const k of new Set([...s.cells.keys(), ...t.cells.keys()])) {
      const x = s.cells.get(k), y = t.cells.get(k);
      if (text(x?.v ?? null) !== text(y?.v ?? null) || x?.f !== y?.f || (x?.s ?? 0) !== (y?.s ?? 0) || !x?.rich !== !y?.rich) out.push(`sheet ${i + 1} ${cellRef(rowOf(k), colOf(k))}`);
    }
    // a style or outline level of 0 is the same as none, and a width counts as chosen by hand
    const layout = (q: typeof s) => JSON.stringify([q.merges, q.cols, [...q.rows], q.hyperlinks.map((h) => h.ref), q.freeze, q.autoFilter], (k, v) => (v === 0 && (k === "style" || k === "level") ? undefined : k === "customWidth" ? undefined : v));
    if (layout(s) !== layout(t)) out.push(`sheet ${i + 1} layout`);
  });
  return out;
}

describe.skipIf(!files.length)("sample files", () => {
  for (const f of files.filter((n: string) => /xlsx$/i.test(n))) test(f.slice(0, 2) + " xlsx", { timeout: 120000 }, () => {
    setLocale("tr");
    const bytes = new Uint8Array(readFileSync(`${DIR}/${f}`));
    const original = Package.fromBytes(bytes), wb = loadXlsx(bytes, null);
    // saved without an edit: the sheets are the same bytes
    const same = Package.fromBytes(writeXlsx(loadXlsx(bytes, null)));
    for (const s of wb.sheets) if (s.view.tabSelected === (wb.sheets.indexOf(s) === wb.active)) expect(Buffer.compare(Buffer.from(same.get(s.part)!), Buffer.from(original.get(s.part)!)), "part " + s.part).toBe(0);
    // every sheet written anew: nothing is lost
    const again = loadXlsx(bytes, null);
    again.sheets.forEach((s) => { s.dirty = true; });
    const out = writeXlsx(again, "xlsx");
    if (OUT) { mkdirSync(OUT, { recursive: true }); writeFileSync(`${OUT}/${f.slice(0, 2)}.xlsx`, out); }
    expect(differences(wb, loadXlsx(out, null))).toEqual([]);
    // our results are the ones the file was saved with
    const calc = loadXlsx(bytes, null);
    new Engine(calc).recalcAll();
    const volatile = /\b(TODAY|NOW|RAND)/i;
    expect(differences(wb, calc).filter((d) => { const m = /^sheet (\d+) ([A-Z]+)(\d+)$/.exec(d); if (!m) return true; const s = wb.sheets[+m[1] - 1]; let c = 0; for (const ch of m[2]) c = c * 26 + ch.charCodeAt(0) - 64; const cell = s.cells.get(key(+m[3] - 1, c - 1)); return cell?.v != null && !volatile.test(cell?.f || ""); })).toEqual([]);
  });
  for (const f of files.filter((n: string) => /csv$/i.test(n))) for (const loc of ["tr", "us"]) test(`${f.slice(0, 2)} csv (${loc})`, { timeout: 120000 }, () => {
    setLocale(loc);
    const bytes = new Uint8Array(readFileSync(`${DIR}/${f}`));
    const wb = csvToWorkbook(bytes, f), s = wb.sheets[0], o = wb.csvOptions!, st = new StyleResolver(wb);
    const out = encodeCsv(sheetToCsv(s, o.delimiter, (r, c) => csvCellText(s.cells.get(key(r, c)), st), o), o.encoding, o.bom);
    let at = 0; while (at < out.length && at < bytes.length && out[at] === bytes[at]) at++;
    expect(`${out.length} bytes, same up to ${at}`).toBe(`${bytes.length} bytes, same up to ${bytes.length}`);
  });
});
