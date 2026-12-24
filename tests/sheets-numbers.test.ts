// Typing, displaying and importing numbers, dates and text.
import { beforeEach, describe, expect, test } from "vitest";
import { parseInput, setLocale, formatValue, editText, parseLocaleNumber, dateToSerial, formatCodeFor } from "../src/sheets/numfmt";
import { csvToWorkbook, parseCsv, sheetToCsv, csvCellText, encodeCsv } from "../src/sheets/csv";
import { inputCell, xfWith, cellsEntry } from "../src/sheets/edit";
import { StyleResolver } from "../src/sheets/render-style";
import { book, val, put } from "./util";
import { key } from "../src/sheets/model";

const serial = (y: number, m: number, d: number) => dateToSerial(new Date(Date.UTC(y, m - 1, d)));
beforeEach(() => setLocale("tr"));

describe("typed numbers", () => {
  test("a dot in Turkish is a thousands separator only when it groups digits properly", () => {
    expect(parseInput("1.234").value).toBe(1234);
    expect(parseInput("1.234.567,89").value).toBe(1234567.89);
    expect(parseInput("0.125").value).toBe(0.125);
    expect(parseInput("1234.567").value).toBe(1234.567);
    expect(parseInput("12.5").value).toBe(12.5);
    expect(parseInput("12,5").value).toBe(12.5);
    expect(parseInput("-1.250,5").value).toBe(-1250.5);
  });
  test("things that only look like numbers stay text", () => {
    for (const s of ["192.168.1.1", "1.2.3", "1.10.2", "0555 010 20 30", "+90 555 010 20 30", "12 34", "1,2,3", "1.23.456"]) expect(parseInput(s).value, s).toBe(s);
    setLocale("us");
    for (const s of ["192.168.1.1", "1,2,3", "555 123 4567"]) expect(parseInput(s).value, s).toBe(s);
  });
  test("spaces are accepted as thousands separators when they group", () => {
    expect(parseInput("1 234 567").value).toBe(1234567);
    expect(parseInput("1 234,5").value).toBe(1234.5);
    expect(parseInput("1 250 TL").value).toBe(1250);
  });
  test("a number too long for a double is kept as text instead of being changed", () => {
    expect(parseInput("8690000000000001234").value).toBe("8690000000000001234");
    expect(parseInput("8690000000001").value).toBe(8690000000001);
  });
  test("US style still works", () => {
    setLocale("us");
    expect(parseInput("1,234.5").value).toBe(1234.5);
    expect(parseInput("1,234,567").value).toBe(1234567);
    expect(parseInput("0.125").value).toBe(0.125);
    expect(parseInput("1e5").value).toBe(100000);
  });
});

describe("typed dates and times", () => {
  test("impossible dates stay text", () => {
    for (const s of ["31.02.2024", "2024-13-45", "2024-02-30", "30/02/2024"]) expect(parseInput(s).value, s).toBe(s);
    expect(parseInput("29.02.2024").value).toBe(serial(2024, 2, 29));
  });
  test("impossible times stay text; more than 24 hours is a duration", () => {
    expect(parseInput("10:75").value).toBe("10:75");
    expect(parseInput("14:30").value).toBeCloseTo(14.5 / 24, 12);
    const p = parseInput("30:15");
    expect(formatValue(p.value, p.format!).text).toBe("30:15");
  });
  test("US order applies to dashes too", () => {
    setLocale("us");
    expect(parseInput("9-8-2026").value).toBe(serial(2026, 9, 8));
    expect(parseInput("9/8/2026").value).toBe(serial(2026, 9, 8));
  });
});

describe("displayed numbers", () => {
  test("halves round the way Excel shows them", () => {
    setLocale("us");
    expect(formatValue(1.005, "0.00").text).toBe("1.01");
    expect(formatValue(2.675, "0.00").text).toBe("2.68");
    expect(formatValue(10.075, "#,##0.00").text).toBe("10.08");
    expect(formatValue(0.285, "0%").text).toBe("29%");
    expect(formatValue(-1.005, "0.00").text).toBe("-1.01");
    expect(formatValue(1234567.885, "#,##0.00").text).toBe("1,234,567.89");
    expect(formatValue(999.995, "0.00").text).toBe("1000.00");
    expect(formatValue(0.004, "0.00").text).toBe("0.00");
    expect(formatValue(1e21, "0").text).toBe("1000000000000000000000");
  });
  test("durations and midnight", () => {
    expect(formatValue(7 / 24, "[h]:mm").text).toBe("7:00");
    for (let h = 1; h < 60; h++) expect(formatValue(h / 24, "[h]:mm").text).toBe(h + ":00");
    for (let m = 1; m < 300; m += 7) expect(formatValue(m / 1440, "[m]").text).toBe(String(m));
    expect(formatValue(46274 + 0.9999999, "dd.mm.yyyy hh:mm:ss").text).toBe(formatValue(46275, "dd.mm.yyyy hh:mm:ss").text);
  });
  test("built-in accounting formats are known", () => {
    setLocale("us");
    expect(formatValue(1234.5, formatCodeFor(44, new Map())).text.replace(/\s+/g, "")).toMatch(/1,234\.50$/);
    expect(formatValue(1234.5, formatCodeFor(43, new Map())).text.trim()).toBe("1,234.50");
  });
  test("picking the US date format in a Turkish sheet shows a US date", () => {
    const { wb, s } = book();
    const si = xfWith(wb.styles, 0, { numFmt: "m/d/yyyy" });
    put(s, "A1", serial(2026, 9, 14), si);
    const r = new StyleResolver(wb);
    expect(r.render(s.cells.get(0), r.get(si)).text).toBe("9/14/2026");
  });
  test("a value survives being opened in the editor and committed", () => {
    for (const [v, code] of [[1234.5, "General"], [0.07, "0%"], [0.1234, "0.00%"], [46274, "dd.mm.yyyy"], [46274.25, "dd.mm.yyyy hh:mm"], [0.5, "hh:mm"], [1.75, "[h]:mm"], [1e-7, "General"], [123456789012, "General"]] as [number, string][]) {
      const back = parseInput(editText(v, code)).value;
      expect(typeof back, `${v} ${code}`).toBe("number");
      expect(back as number, `${v} ${code}`).toBeCloseTo(v, 9);
    }
  });
});

describe("text that looks like a number", () => {
  test("editing a phone number stored as text keeps it text", () => {
    const { wb, s } = book([["05550102030"]]);
    expect(inputCell(wb, s, 0, 0, "05550102030")!.v).toBe("05550102030");
    expect(inputCell(wb, s, 5, 0, "42")!.v).toBe(42);
  });
  test("typing a leading zero in a CSV keeps it, as opening the file does", () => {
    const { wb, s } = book(); wb.kind = "csv";
    expect(inputCell(wb, s, 0, 0, "0533")!.v).toBe("0533");
    expect(inputCell(wb, s, 0, 0, "0")!.v).toBe(0);
    expect(inputCell(wb, s, 0, 0, "0,5")!.v).toBe(0.5);
  });
});

const bytes = (t: string) => new TextEncoder().encode(t);
const roundTrip = (t: string, edit?: (wb: ReturnType<typeof csvToWorkbook>) => void) => {
  const wb = csvToWorkbook(bytes(t), "x.csv");
  edit?.(wb);
  const r = new StyleResolver(wb);
  return new TextDecoder().decode(encodeCsv(sheetToCsv(wb.sheets[0], wb.csvOptions!.delimiter, (a, b) => csvCellText(wb.sheets[0].cells.get(key(a, b)), r), wb.csvOptions), "utf-8", false));
};

describe("CSV files", () => {
  test("cells nobody touched are written back exactly as they were", () => {
    const t = "phone;price;ok;when;ip;code;big\n+90 555 010 20 30;0.125;true;2024-1-5;192.168.1.1;12.50;1234567890123456\n0555 010 20 30;1.234,50;FALSE;05.01.2024;10.0.0.1;007;5\n";
    expect(roundTrip(t)).toBe(t);
    setLocale("us");
    const u = "phone,price,ok,when,qty,time\n+905550102030,1.50,true,1/5/2024,\"1,234\",09:30\n5551234567,0.10,false,2024-01-05,12,9:30\n";
    expect(roundTrip(u)).toBe(u);
  });
  test("an edited cell is written with its new value", () => {
    const out = roundTrip("a;b\n1.50;true\n", (wb) => { const s = wb.sheets[0]; cellsEntry(s, [{ r: 1, c: 0, cell: { ...s.cells.get(key(1, 0))!, v: 7 } }], "x"); });
    expect(out).toBe("a;b\n7;true\n");
  });
  test("every row keeps its columns, so importers that count them are happy", () => {
    expect(roundTrip("a;b;c\n1;;\n;2;\n\n3;4;5\n")).toBe("a;b;c\n1;;\n;2;\n\n3;4;5\n");
    expect(roundTrip("a;b;;\n1;2;;\n")).toBe("a;b;;\n1;2;;\n");
  });
  test("the file's way of quoting is kept", () => {
    for (const t of ['"a","b"\r\n"x y",\r\n', '"a","b"\n"","1"\n', 'a,"b c","d,e"\n1,"x y",z\n', 'a,b c,"d"\n1,2,3\n'.replace('"d"', "d")]) { setLocale("us"); expect(roundTrip(t)).toBe(t); }
  });
  test("line endings are kept", () => {
    expect(roundTrip("a;b\r\n1;2\r\n")).toBe("a;b\r\n1;2\r\n");
    expect(roundTrip("a;b\n1;2")).toBe("a;b\n1;2");
  });
  test("a quote inside a value does not swallow the rest of the file", () => {
    expect(parseCsv('name,size\nmonitor,24" wide\ntv,55"\nlast,1\n', ",")).toEqual([["name", "size"], ["monitor", '24" wide'], ["tv", '55"'], ["last", "1"]]);
    expect(parseCsv('"a ""b""",c\n"x\ny",z', ",")).toEqual([['a "b"', "c"], ["x\ny", "z"]]);
  });
  test("quoted fields survive", () => {
    const t = 'a;b\n"x;y";"line 1\nline 2"\n"say ""hi""";z\n';
    expect(roundTrip(t)).toBe(t);
  });
  test("text that no longer fits Windows-1254 is saved as UTF-8 with a mark Excel understands", () => {
    const out = encodeCsv("ş😀", "windows-1254", false);
    expect([...out.slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect([...encodeCsv("ş", "windows-1254", false)]).toEqual([0xfe]);
  });
  test("numbers are still numbers for sums", () => {
    const wb = csvToWorkbook(bytes("a;b\n1.234,50;12,5\n"), "x.csv");
    expect(val(wb.sheets[0], "A2")).toBe(1234.5);
    expect(val(wb.sheets[0], "B2")).toBe(12.5);
  });
});
void parseLocaleNumber;

test("durations, fractions and engineering notation", () => {
  const show = (v: number, code: string) => formatValue(v, code).text.trim();
  expect(show(1.5, "[mm]:ss")).toBe("2160:00");
  expect(show(0.5 / 1440, "[mm]:ss")).toBe("00:30");
  expect(show(1.25, "[hh]:mm")).toBe("30:00");
  expect(show(-1.25, "[h]:mm")).toBe("-30:00");
  expect(show(1234.5678, "mm:ss.0")).toBe("37:37,9");
  expect(show(59.96 / 86400, "mm:ss.0")).toBe("01:00,0");
  expect(show(99.995, "# ?/?")).toBe("100");
  expect(show(2.75, "# ??/16")).toBe("2 12/16");
  expect(show(0.125, "# ?/?")).toBe("1/8");
  expect([45292.75, 0.5, 999.96, 1234567, 0].map((v) => show(v, "##0.0E+0"))).toEqual(["45,3E+3", "500,0E-3", "1,0E+3", "1,2E+6", "0,0E+0"]);
  expect([1234.5678, 99.995, 0.004].map((v) => show(v, "0.00E+00"))).toEqual(["1,23E+03", "1,00E+02", "4,00E-03"]);
});
