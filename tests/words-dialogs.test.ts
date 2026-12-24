// Dialogs change what was changed in them, nothing else.
import { beforeEach, describe, expect, it } from "vitest";
import { pageSetupDialog, paragraphDialog, linkDialog } from "../src/ui/dialogs";
import { onDialogClosed, showDialog } from "../src/ui/dialog-core";
import { DEFAULT_SECT } from "../src/schema";

beforeEach(() => { document.body.innerHTML = '<div id="app"></div><div id="overlay"></div><button id="b">x</button>'; });
const press = (label: string) => Array.from(document.querySelectorAll<HTMLElement>("#overlay button, .dialog button")).find((b) => b.textContent === label)!.click();
const fields = () => Array.from(document.querySelectorAll<HTMLInputElement | HTMLSelectElement>("#overlay input, #overlay select"));

describe("page setup", () => {
  const sect = { ...(DEFAULT_SECT as any), pgW: 11907, pgH: 16839, marT: 1417, marL: 1701, marR: 1134, marB: 1417 };
  it("OK without a change keeps the exact measures", async () => {
    const r = pageSetupDialog(sect); press("OK");
    expect(await r).toEqual(sect);
  });
  it("one margin changed leaves the others and the paper", async () => {
    const r = pageSetupDialog(sect);
    const top = fields().filter((f) => f instanceof HTMLInputElement)[2] as HTMLInputElement;
    top.value = "2"; press("OK");
    expect(await r).toEqual({ ...sect, marT: 1134 });
  });
  it("an unusual paper size is shown as Custom", async () => {
    const r = pageSetupDialog({ ...sect, pgW: 10000, pgH: 10000 });
    expect((fields()[0] as HTMLSelectElement).value).toBe("custom"); press("Cancel");
    expect(await r).toBe(null);
  });
});

describe("paragraph", () => {
  const cur = { before: 6, after: 8, line: 259, rule: "auto", left: 18, right: 0, firstLine: 0, hanging: 18 };
  it("OK without a change changes nothing, not even an unusual line spacing", async () => {
    const r = paragraphDialog(cur); press("OK");
    expect(await r).toEqual({});
  });
  it("only the field that was changed is applied", async () => {
    const r = paragraphDialog(cur);
    fields().find((f) => f.value === "8")!.value = "12"; press("OK");
    expect(await r).toEqual({ spAfter: 240, spAfterAuto: false });
  });
});

describe("focus", () => {
  it("goes back to the document only when nothing else took it", async () => {
    let n = 0; onDialogClosed(() => { n++; });
    const wait = () => new Promise((r) => setTimeout(r, 5));
    showDialog("t", document.createElement("div"), [{ label: "Cancel" }]); press("Cancel"); await wait();
    expect(n).toBe(1);
    showDialog("t", document.createElement("div"), [{ label: "Cancel" }]); press("Cancel"); document.getElementById("b")!.focus(); await wait();
    expect(n).toBe(1);
  });
  it("the link dialog keeps the text of a selection", async () => {
    const r = linkDialog("example.com", "abc", true); press("OK");
    expect(await r).toEqual({ href: "https://example.com", text: "abc" });
  });
});
