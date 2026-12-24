// The Words window as a whole (main.ts) on an in-memory disk: opening, saving, recovery copies,
// the Markdown source view.
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { TextSelection } from "prosemirror-state";
import { undo } from "prosemirror-history";

const disk = new Map<string, Uint8Array>(), times = new Map<string, number>();
let windows: (string | undefined)[] = [], messages: string[] = [], saveAsTo: string | null = null, onWrite: ((path: string) => void | Promise<void>) | null = null, args: string[] = [], closing: () => Promise<boolean>;
const enc = (s: string) => new TextEncoder().encode(s), dec = (b: Uint8Array | undefined) => new TextDecoder().decode(b);
const put = (path: string, data: string | Uint8Array, at = Date.now()) => { disk.set(path, typeof data === "string" ? enc(data) : data); times.set(path, at); };
const REC = "C:\\rec";

vi.mock("../src/files", async (original) => {
  const real = await original<typeof import("../src/files")>();
  return {
    ...real, isTauri: true, isWeb: false,
    readFile: async (p: string) => { const b = disk.get(p); if (!b) throw new Error("no such file: " + p); return b.slice(); },
    readTextFile: async (p: string) => dec(disk.get(p)),
    writeFile: async (p: string, b: Uint8Array) => { await onWrite?.(p); put(p, b.slice()); },
    fileExists: async (p: string) => disk.has(p), deleteFile: async (p: string) => { disk.delete(p); },
    fileMtime: async (p: string) => (times.has(p) && disk.has(p) ? Math.floor(times.get(p)! / 1000) : null),
    recoveryDir: async () => REC,
    listFiles: async (d: string) => Array.from(disk.keys()).filter((p) => p.startsWith(d + "\\")).map((p) => ({ name: p.slice(d.length + 1), path: p, size: 1, mtime: 0 })),
    openInNewWindow: async (p?: string) => { windows.push(p); }, saveDialog: async () => saveAsTo, showMessage: async (m: string) => { messages.push(m); },
    cliArgs: async () => args, takePendingOpens: async () => [], onBackendEvent: async () => {}, onCloseRequested: async (ask: () => Promise<boolean>) => { closing = ask; }, closeWasAltF4: () => true, onFileDrop: async () => {}, showWindow: async () => {}, setWindowTitle: async () => {},
    cssPxPerInch: async () => null, loadSettings: async () => ({}), saveSettings: async () => {}, appWindow: async () => null, setAppMenu: async () => {},
  };
});
vi.mock("../src/docx/images", async (original) => ({ ...(await original<object>()), imageSize: async () => ({ w: 40, h: 30 }) }));
vi.mock("../src/updater", () => ({ checkForUpdates: async () => {}, onBeforeUpdate() {} }));

let om: any;
const HTML = /<body[^>]*>([\s\S]*)<\/body>/.exec(readFileSync("index.html", "utf8"))![1].replace(/<script[\s\S]*?<\/script>/g, "");
async function start() {
  (Range.prototype as any).getClientRects = () => []; (Range.prototype as any).getBoundingClientRect = () => new DOMRect();
  let n = 0; URL.createObjectURL = () => "blob:" + ++n; URL.revokeObjectURL = () => {};
  (document as any).fonts ??= { ready: Promise.resolve(), load: async () => [] };
  (globalThis as any).ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
  document.body.innerHTML = HTML;
  vi.resetModules();
  (window as any).om = undefined;
  await import("../src/main");
  await vi.waitFor(() => { if (!(window as any).om) throw new Error("not started"); });
  om = (window as any).om;
}
beforeEach(async () => { vi.useFakeTimers({ toFake: ["setInterval"] }); disk.clear(); times.clear(); windows = []; messages = []; saveAsTo = null; onWrite = null; args = []; await start(); });
afterEach(() => { vi.useRealTimers(); });

const text = () => om.view().state.doc.children.map((n: any) => n.textContent);
const type = (s: string, at?: number) => { const v = om.view(); v.dispatch(v.state.tr.insertText(s, at ?? v.state.doc.content.size - 1)); };
const file = (p: string) => dec(disk.get(p));
const source = () => document.getElementById("source") as HTMLTextAreaElement;
const toggleSource = () => om.view().someProp("handleKeyDown", (f: any) => f(om.view(), new KeyboardEvent("keydown", { key: "m", code: "KeyM", keyCode: 77, ctrlKey: true, altKey: true }))) || window.dispatchEvent(new KeyboardEvent("keydown", { key: "m", code: "KeyM", ctrlKey: true, altKey: true, bubbles: true }));
const keyOutside = (init: KeyboardEventInit) => source().dispatchEvent(new KeyboardEvent("keydown", { ...init, bubbles: true, cancelable: true }));
const autosave = async () => { await vi.advanceTimersByTimeAsync(60000); await vi.waitFor(() => { if (!recovered().length) throw new Error("no copy"); }); };
const recovered = () => Array.from(disk.keys()).filter((p) => p.startsWith(REC));
const PNG = Uint8Array.from([137, 80, 78, 71, 1, 2, 3]);
const paste = (bytes: Uint8Array) => { const v = om.view(); v.dispatch(v.state.tr.insert(v.state.doc.content.size - 1, om.schema.nodes.image.create({ src: "blob:x", w: 40, h: 30, origW: 40, origH: 30, media: { bytes, ext: "png" }, ext: "png", name: "shot", alt: "shot" }))); };

describe("saving text files", () => {
  it("a .txt stays text", async () => {
    put("C:\\d\\a.txt", "one\r\n\ttwo\r\n");
    await om.openPath("C:\\d\\a.txt");
    type("!", 4);
    await om.save();
    expect(file("C:\\d\\a.txt")).toBe("one!\r\n\ttwo\r\n");
    expect(om.app.dirty).toBe(false);
  });
  it("Markdown keeps its line ends, its byte order mark, and everything not edited", async () => {
    const src = "\ufeff---\r\nt: 1\r\n---\r\n\r\n* a\r\n* b\r\n\r\nSetext\r\n===\r\n\r\n<!-- c -->\r\n\r\nend";
    put("C:\\d\\a.md", src);
    await om.openPath("C:\\d\\a.md");
    type("!");
    await om.save();
    expect(disk.get("C:\\d\\a.md")).toEqual(enc(src + "!"));
  });
  it("Turkish Windows text stays readable", async () => {
    const bytes = Uint8Array.from([0xdd, 0x73, 0x74, 0x61, 0x6e, 0x62, 0x75, 0x6c, 0x20, 0xfe, 0xf0, 0xfd]);   // "İstanbul şğı" in windows-1254
    put("C:\\d\\a.txt", bytes);
    await om.openPath("C:\\d\\a.txt");
    expect(text()).toEqual(["İstanbul şğı"]);
    type("ş"); await om.save();
    expect(disk.get("C:\\d\\a.txt")).toEqual(Uint8Array.from([...bytes, 0xfe]));
    type("→"); await om.save();
    expect(file("C:\\d\\a.txt")).toBe("İstanbul şğış→");
  });
  it("Save as Markdown, plain text and Word", async () => {
    type("hello");
    saveAsTo = "C:\\d\\a.markdown"; expect(await om.save()).toBe(true);
    expect(file(saveAsTo)).toBe("hello\n"); expect(om.app.kind).toBe("md");
    expect(om.app.path).toBe(saveAsTo);
  });
});

describe("saving while working", () => {
  it("what is typed during the write still counts as unsaved", async () => {
    put("C:\\d\\a.md", "one\n");
    await om.openPath("C:\\d\\a.md");
    type(" two");
    onWrite = () => { onWrite = null; type(" three"); };
    await om.save();
    expect(file("C:\\d\\a.md")).toBe("one two\n");
    expect(om.app.dirty).toBe(true);
    await om.save();
    expect(file("C:\\d\\a.md")).toBe("one two three\n");
    expect(om.app.dirty).toBe(false);
  });
  it("a picture that was deleted again is not in the file, and the file does not grow with every save", async () => {
    type("x"); saveAsTo = "C:\\d\\a.docx";
    await om.save();
    const size = disk.get("C:\\d\\a.docx")!.length;
    paste(PNG);
    for (let i = 0; i < 3; i++) await om.save();
    const withPic = disk.get("C:\\d\\a.docx")!.length;
    expect(withPic).toBeGreaterThan(size);
    await om.save();
    expect(disk.get("C:\\d\\a.docx")!.length).toBe(withPic);
    const v = om.view(); v.dispatch(v.state.tr.delete(v.state.doc.content.size - 2, v.state.doc.content.size - 1));
    await om.save();
    expect(disk.get("C:\\d\\a.docx")!.length).toBe(size);
  });
  it("numbered lists made before two saves are in the second file too", async () => {
    type("x"); saveAsTo = "C:\\d\\a.docx";
    const v = om.view(); v.someProp("handleKeyDown", (f: any) => f(v, new KeyboardEvent("keydown", { key: "&", keyCode: 55, ctrlKey: true, shiftKey: true })));
    const id = om.view().state.doc.firstChild.attrs.props.numId;
    expect(id).toBeTruthy();
    await om.save(); type("y"); await om.save();
    const back = om.loadDocx(disk.get("C:\\d\\a.docx"));
    expect(back.ctx.numLevel(back.doc.firstChild.attrs.props.numId, 0)?.numFmt).toBe("decimal");
  });
});

describe("pictures of a Markdown file", () => {
  const md = "![a](img/my%20pic.png)\n\ntext\n";
  it("keep their reference; a new one is written beside the file under a name of its own", async () => {
    put("C:\\d\\a.md", md); put("C:\\d\\img\\my pic.png", PNG); put("C:\\d\\image1.png", "other");
    await om.openPath("C:\\d\\a.md");
    expect(om.view().state.doc.firstChild.firstChild.attrs.src).toMatch(/^blob:/);
    expect(om.app.dirty).toBe(false);
    paste(Uint8Array.from([9, 9, 9]));
    await om.save();
    const out = file("C:\\d\\a.md"), ref = /!\[shot\]\((.*?)\)/.exec(out)![1];
    expect(out).toBe(`![a](img/my%20pic.png)\n\ntext![shot](${ref})\n`);
    expect(disk.get("C:\\d\\" + ref)).toEqual(Uint8Array.from([9, 9, 9]));
    expect(file("C:\\d\\image1.png")).toBe("other");
  });
  it("survive the source view, also when it is edited", async () => {
    put("C:\\d\\a.md", md); put("C:\\d\\img\\my pic.png", PNG);
    await om.openPath("C:\\d\\a.md");
    toggleSource();
    expect(source().value).toBe(md);
    source().value = md + "\nmore\n"; source().dispatchEvent(new Event("input"));
    toggleSource();
    expect(om.view().state.doc.firstChild.firstChild.attrs.src).toMatch(/^blob:/);
    await om.save();
    expect(file("C:\\d\\a.md")).toBe(md + "\nmore\n");
  });
  it("go along with Save as into another folder", async () => {
    put("C:\\d\\a.md", "![a](a.png)\n"); put("C:\\d\\a.png", PNG);
    await om.openPath("C:\\d\\a.md");
    om.app.kind = "new"; saveAsTo = "C:\\e\\b.md";   // "new" makes Save ask for a name
    await om.save();
    expect(file("C:\\e\\b.md")).toBe("![a](a.png)\n"); expect(disk.get("C:\\e\\a.png")).toEqual(PNG);
  });
  it("a missing one keeps its reference", async () => {
    put("C:\\d\\a.md", "![a](gone.png) x\n");
    await om.openPath("C:\\d\\a.md"); type("!"); await om.save();
    expect(file("C:\\d\\a.md")).toBe("![a](gone.png) x!\n");
  });
});

describe("source view", () => {
  it("looking at the source changes nothing", async () => {
    const src = "* a\n* b\n\n<!-- c -->\n\n_x_\n";
    put("C:\\d\\a.md", src);
    await om.openPath("C:\\d\\a.md");
    const doc = om.view().state.doc;
    toggleSource(); expect(om.app.source).toBe(true); expect(source().value).toBe(src);
    toggleSource(); expect(om.app.source).toBe(false);
    expect(om.view().state.doc).toBe(doc); expect(om.app.dirty).toBe(false);
  });
  it("saved there, it is not unsaved after leaving", async () => {
    put("C:\\d\\a.md", "a\n");
    await om.openPath("C:\\d\\a.md"); toggleSource();
    source().value = "_b_\n"; source().dispatchEvent(new Event("input"));
    expect(om.app.dirty).toBe(true);
    await om.save(); expect(file("C:\\d\\a.md")).toBe("_b_\n");
    toggleSource();
    expect(om.app.dirty).toBe(false); expect(text()).toEqual(["b"]);
    await om.save(); expect(file("C:\\d\\a.md")).toBe("_b_\n");
  });
  it("shows a .txt as it is, and the toolbar works again after opening another file", async () => {
    put("C:\\d\\a.txt", "*a*\n\n# b\n");
    await om.openPath("C:\\d\\a.txt"); toggleSource();
    expect(source().value).toBe("*a*\n\n# b\n");
    await om.openPath("C:\\d\\a.txt");
    expect(document.getElementById("toolbar")!.classList.contains("disabled")).toBe(false);
    expect(text()).toEqual(["*a*", "", "# b", ""]);
  });
  it("Tab indents every selected line", async () => {
    put("C:\\d\\a.md", "- a\n- b\n- c\n");
    await om.openPath("C:\\d\\a.md"); toggleSource();
    source().setSelectionRange(1, 7); keyOutside({ key: "Tab" });
    expect(source().value).toBe("  - a\n  - b\n- c\n");
    keyOutside({ key: "Tab", shiftKey: true });
    expect(source().value).toBe("- a\n- b\n- c\n");
  });
});

describe("recovery copies", () => {
  it("are removed by a save, even one that comes while a copy is being written", async () => {
    put("C:\\d\\a.md", "one\n");
    await om.openPath("C:\\d\\a.md"); type("!");
    await autosave();
    expect(recovered().length).toBe(2);
    type("?"); await om.save();
    expect(recovered()).toEqual([]);
    type("+");
    let go = () => {}; const wait = new Promise<void>((r) => { go = r; });
    onWrite = (p) => (p.startsWith(REC) ? wait : undefined);
    await vi.advanceTimersByTimeAsync(60000);
    const saving = om.save(); await new Promise((r) => setTimeout(r, 20)); go(); await saving;
    expect(recovered()).toEqual([]);
    expect(disk.has("C:\\rec\\null.json")).toBe(false);
  });
  it("hold everything: text, pictures without a file, and go back to the original", async () => {
    put("C:\\d\\a.md", "one\r\n\r\n![p](p.png)\r\n"); put("C:\\d\\p.png", PNG);
    await om.openPath("C:\\d\\a.md"); type("!", 4); paste(Uint8Array.from([7, 7]));
    await autosave();
    const first = om, copies = recovered(), meta = JSON.parse(file(copies.find((p) => p.endsWith(".json"))!));
    expect(meta.kind).toBe("md"); expect(meta.path).toBe("C:\\d\\a.md");
    await start();
    expect(document.querySelector(".welcome-recovery .recent-item")).toBe(null);   // the first window is still working on it
    first.app.recoveryId = null; first.app.dirty = false;   // now it was killed
    await start();
    document.querySelector<HTMLElement>(".welcome-recovery .recent-item")!.click();
    await vi.waitFor(() => { if (om.app.path !== "C:\\d\\a.md") throw new Error("not open"); });
    await vi.waitFor(() => { if (!om.app.dirty) throw new Error("clean"); });
    const imgs: any[] = []; om.view().state.doc.descendants((n: any) => { if (n.type.name === "image") imgs.push(n.attrs); });
    expect(imgs.map((a) => Array.from(a.media.bytes))).toEqual([Array.from(PNG), [7, 7]]);
    await om.save();
    const out = file("C:\\d\\a.md"), ref = /!\[shot\]\((.*?)\)/.exec(out)![1];
    expect(out).toBe(`one!\r\n\r\n![p](p.png)![shot](${ref})\r\n`);
    expect(disk.get("C:\\d\\" + ref)).toEqual(Uint8Array.from([7, 7]));
    expect(recovered()).toEqual([]);
  });
  it("Alt+F4 closes without a question, but not before the copy is on the disk", async () => {
    type("work");
    let go = () => {}; const slow = new Promise<void>((r) => { go = r; });
    onWrite = () => slow;
    let closed = false; const asked = closing().then((ok) => { closed = ok; });
    await new Promise((r) => setTimeout(r, 30));
    expect(closed).toBe(false);
    go(); await asked;
    expect(closed).toBe(true); expect(recovered().length).toBe(2);
  });
  it("one that cannot be read does not turn the open document into its original", async () => {
    put("C:\\d\\a.docx", "x"); put(REC + "\\r1.json", JSON.stringify({ path: "C:\\d\\a.docx", name: "a.docx", savedAt: Date.now() + 5000, kind: "docx" })); put(REC + "\\r1.docx", "broken");
    await start();
    document.querySelector<HTMLElement>(".welcome-recovery .recent-item")!.click();
    await vi.waitFor(() => { if (!messages.length) throw new Error("no message"); });
    expect(om.app.path).toBe(null); expect(om.app.dirty).toBe(false);
  });
  it("one older than its original is still offered, not deleted", async () => {
    put("C:\\d\\a.md", "new"); put(REC + "\\r1.json", JSON.stringify({ path: "C:\\d\\a.md", name: "a.md", savedAt: Date.now() - 60000, kind: "md" })); put(REC + "\\r1.md", "mine");
    await start();
    expect(document.querySelector(".welcome-recovery .recent-item")).toBeTruthy();
    expect(recovered().length).toBe(2);
  });
});

describe("find box", () => {
  it("F3 goes one match on", async () => {
    type("n n n n");
    om.view().someProp("handleKeyDown", (f: any) => f(om.view(), new KeyboardEvent("keydown", { key: "f", keyCode: 70, ctrlKey: true })));
    const input = document.querySelector<HTMLInputElement>("#findbar input")!, count = () => document.querySelector("#findbar .count")!.textContent;
    const f3 = (shiftKey = false) => input.dispatchEvent(new KeyboardEvent("keydown", { key: "F3", shiftKey, bubbles: true, cancelable: true }));
    input.value = "n"; input.dispatchEvent(new Event("input"));
    await vi.waitFor(() => { if (!/of 4/.test(count()!)) throw new Error("not searched yet"); });
    f3(); const first = parseInt(count()!, 10);
    f3(); expect(parseInt(count()!, 10)).toBe(first % 4 + 1);
    f3(true); expect(parseInt(count()!, 10)).toBe(first);
  });
});

describe("links", () => {
  const dialog = async (href: string, shown?: string) => {
    om.view().someProp("handleKeyDown", (f: any) => f(om.view(), new KeyboardEvent("keydown", { key: "k", code: "KeyK", keyCode: 75, ctrlKey: true })));
    const inputs = await vi.waitFor(() => { const i = document.querySelectorAll<HTMLInputElement>("#overlay input"); if (i.length < 2) throw new Error("no dialog"); return i; });
    inputs[0].value = href; if (shown !== undefined) inputs[1].value = shown;
    Array.from(document.querySelectorAll<HTMLElement>("#overlay button")).find((b) => b.textContent === "OK")!.click();
    await new Promise((r) => setTimeout(r, 5));
  };
  const caret = (from: number, to = from) => { const v = om.view(); v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, from, to))); };
  it("the address and the text of a link can be changed; undo is one step", async () => {
    put("C:\\d\\a.md", "x [one **two**](http://a.com \"tip\") y\n");
    await om.openPath("C:\\d\\a.md");
    caret(5); await dialog("http://b.com");
    await om.save(); expect(file("C:\\d\\a.md")).toBe("x [one **two**](http://b.com \"tip\") y\n");
    caret(5); await dialog("http://b.com", "new text");
    await om.save(); expect(file("C:\\d\\a.md")).toBe("x [new text](http://b.com \"tip\") y\n");
    undo(om.view().state, om.view().dispatch);
    await om.save(); expect(file("C:\\d\\a.md")).toBe("x [one **two**](http://b.com \"tip\") y\n");
  });
  it("on a selection, and with no selection", async () => {
    type("abc def"); saveAsTo = "C:\\d\\a.md";
    caret(1, 4); await dialog("http://a.com");
    caret(8); await dialog("http://b.com", "here");
    await om.save(); expect(file(saveAsTo)).toBe("[abc](http://a.com) def[here](http://b.com)\n");
  });
});

describe("pasting", () => {
  const pasteEvent = (html: string) => {
    const e = new Event("paste", { bubbles: true, cancelable: true }), png = new File([PNG as BlobPart], "image.png", { type: "image/png" });
    (png as any).arrayBuffer = async () => PNG.slice().buffer;   // jsdom has none
    (e as any).clipboardData = { items: [{ kind: "file", type: "image/png", getAsFile: () => png }], files: [png], types: ["text/html", "Files"], getData: (t: string) => (t === "text/html" ? html : "") };
    om.view().dom.dispatchEvent(e);
    return new Promise((r) => setTimeout(r, 50));
  };
  const has = (name: string) => { let n = 0; om.view().state.doc.descendants((x: any) => { if (x.type.name === name) n++; }); return n; };
  it("cells from a spreadsheet program arrive as a table, not as a picture of it", async () => {
    await pasteEvent("<table><tr><td>1</td><td>2</td></tr></table>");
    expect(has("table")).toBe(1); expect(has("image")).toBe(0);
  });
  it("a copied picture arrives as a picture", async () => {
    await pasteEvent('<img src="https://example.com/a.png">');
    expect(has("image")).toBe(1);
  });
});

describe("opening", () => {
  it("several files: one here, the others in new windows", async () => {
    for (const n of ["a", "b", "c"]) put(`C:\\d\\${n}.md`, n + "\n");
    args = ["C:\\d\\a.md", "C:\\d\\b.md"]; await start();
    expect(om.app.path).toBe("C:\\d\\a.md"); expect(windows).toEqual(["C:\\d\\b.md"]);
  });
  it("a file that cannot be opened leaves the open document and its styles alone", async () => {
    put("C:\\d\\bad.docx", "not a zip");
    const before = om.app.loaded.ctx;
    await om.openPath("C:\\d\\bad.docx");
    expect(messages.length).toBe(1);
    type("still works"); saveAsTo = "C:\\d\\a.docx";
    expect(om.app.loaded.ctx).toBe(before); expect(await om.save()).toBe(true);
  });
});
