// files.ts: text encodings, settings shared by several windows, files from the command line.
import { beforeEach, describe, expect, it, vi } from "vitest";
import { decodeText, encodeText } from "../src/files";

const bytes = (...b: number[]) => Uint8Array.from(b);

describe("text files", () => {
  const same = (b: Uint8Array) => { const { text, format } = decodeText(b); expect(encodeText(text, format)).toEqual(b); return text; };
  it("are written back byte for byte", () => {
    const enc = (s: string) => new TextEncoder().encode(s);
    expect(same(enc("a\r\nş\r\n"))).toBe("a\nş\n");
    expect(same(enc("\ufeffa\n"))).toBe("a\n");
    expect(same(enc("a\rb\r"))).toBe("a\nb\n");
    expect(same(enc("no end"))).toBe("no end");
    expect(same(enc(""))).toBe("");
    expect(same(bytes(0xff, 0xfe, 0x5f, 0x01, 0x0d, 0, 0x0a, 0))).toBe("ş\n");
    expect(same(bytes(0xfe, 0xff, 0x01, 0x5f, 0, 0x0a))).toBe("ş\n");
    expect(same(bytes(0xdd, 0xfe, 0xf0, 0xfd, 0xd0, 0xde))).toBe("İşğıĞŞ");
  });
  it("characters the old encoding does not have make it UTF-8", () => {
    const { format } = decodeText(bytes(0xfe));
    expect(encodeText("ş→😀", format)).toEqual(new TextEncoder().encode("ş→😀"));
  });
});

describe("settings", () => {
  const KEY = "officemini.settings", stored = () => JSON.parse(localStorage.getItem(KEY)!);
  /** Another window: its own copy of the module and of the settings. */
  const open = async (): Promise<{ s: any; save: () => Promise<void> }> => { vi.resetModules(); const F = await import("../src/files"); const s = await F.loadSettings(); return { s, save: () => F.saveSettings(s) }; };
  beforeEach(() => localStorage.setItem(KEY, JSON.stringify({ theme: "light", zoom: 1, recent: ["old"] })));

  it("one window does not undo what another changed", async () => {
    const a = await open(), b = await open();
    a.s.theme = "dark"; a.s.recent = ["a", "old"]; await a.save();
    b.s.zoom = 2; b.s.recent = ["b", "old"]; await b.save();
    expect(stored()).toEqual({ theme: "dark", zoom: 2, recent: ["b", "a", "old"] });
  });
  it("an entry removed from Recent stays removed, one opened again goes to the top", async () => {
    const a = await open(), b = await open();
    a.s.recent = ["x", "y", "old"]; await a.save();
    b.s.recent = []; await b.save();
    expect(stored().recent).toEqual(["x", "y"]);
    a.s.recent = ["y", "x", "old"]; await a.save();
    expect(stored().recent).toEqual(["y", "x"]);
  });
  it("a setting that was removed is removed, and quick changes are all kept", async () => {
    const a = await open();
    delete a.s.theme; a.save(); a.s.zoom = 3; await a.save();
    expect(stored()).toEqual({ zoom: 3, recent: ["old"] });
  });
});

describe("files from the command line", () => {
  const start = async (label: string) => {
    vi.resetModules();
    const invoke = vi.fn(async () => ["C:\\a.md"]);
    vi.doMock("@tauri-apps/api/core", () => ({ invoke, isTauri: () => true }));
    vi.doMock("@tauri-apps/api/window", () => ({ getCurrentWindow: () => ({ label }) }));
    (window as any).__TAURI_INTERNALS__ = {};
    const F = await import("../src/files");
    try { return { first: await F.cliArgs(), second: await F.cliArgs(), calls: invoke.mock.calls.length, isTauri: F.isTauri }; }
    finally { delete (window as any).__TAURI_INTERNALS__; vi.doUnmock("@tauri-apps/api/core"); vi.doUnmock("@tauri-apps/api/window"); }
  };
  it("belong to the first window; asking twice gives the same answer", async () => {
    expect(await start("main")).toEqual({ first: ["C:\\a.md"], second: ["C:\\a.md"], calls: 1, isTauri: true });
  });
  it("are not opened again by a new window", async () => {
    expect(await start("w2")).toEqual({ first: [], second: [], calls: 0, isTauri: true });
  });
});

it("links open web addresses and documents beside this one, and say when they cannot", async () => {
  vi.resetModules();
  const calls: [string, unknown][] = [];
  const invoke = async (cmd: string, args: any) => {
    calls.push([cmd, args.url ?? args.path]);
    if (cmd === "open_external" && args.url.startsWith("javascript:")) throw "This link cannot be opened";
    return cmd === "file_exists" ? !args.path.includes("missing") : null;
  };
  vi.doMock("@tauri-apps/api/core", () => ({ invoke, isTauri: () => true }));
  (window as any).__TAURI_INTERNALS__ = {};
  try {
    const F = await import("../src/files"), base = "C:\\docs\\a.md";
    const follow = async (href: string) => { calls.length = 0; const said = await F.followLink(href, base); return [said, calls.filter((c) => c[0] !== "file_exists")]; };
    expect(await follow("https://x.com/?a=1&b=2")).toEqual([null, [["open_external", "https://x.com/?a=1&b=2"]]]);
    expect(await follow("www.x.com")).toEqual([null, [["open_external", "https://www.x.com"]]]);
    expect(await follow("b%20c.md#part")).toEqual([null, [["open_window", "C:\\docs\\b c.md"]]]);
    expect(await follow("file:///C:/x/t.xlsx")).toEqual([null, [["open_window", "C:/x/t.xlsx"]]]);
    expect(await follow("setup.exe")).toEqual(["Cannot open setup.exe", []]);
    expect(await follow("missing.md")).toEqual(["Cannot open missing.md", []]);
    expect((await follow("javascript:alert(1)"))[0]).toBe("This link cannot be opened");
  } finally { delete (window as any).__TAURI_INTERNALS__; vi.doUnmock("@tauri-apps/api/core"); }
});
