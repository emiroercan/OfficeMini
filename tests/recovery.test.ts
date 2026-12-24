// Recovery copies when several windows are open, and on the way out.
import { expect, test, vi } from "vitest";
import { claimRecovery, copyBeforeClose, recoveriesInUse, recoveryIdFor } from "../src/recovery";

test("copies of documents open in other windows are known, and this window answers for its own", async () => {
  const other = new BroadcastChannel("officemini.recovery"), heard: unknown[] = [];
  other.onmessage = (e) => { heard.push(e.data); if (e.data === "who") other.postMessage({ id: "theirs" }); };
  claimRecovery(() => "mine");
  expect([...(await recoveriesInUse())].sort()).toEqual(["mine", "theirs"]);
  other.postMessage("who");
  await vi.waitFor(() => expect(heard).toContainEqual({ id: "mine" }));
  other.close();
});

test("every opened document gets a copy of its own", () => {
  expect(recoveryIdFor("C:/a/b.xlsx")).toMatch(/^doc-\w+-b\.xlsx$/);
  expect(recoveryIdFor("C:/a/b.xlsx")).not.toBe(recoveryIdFor("C:/a/b.xlsx"));
});

test("closing waits for the copy, but not for ever and not for a failure", async () => {
  let written = false;
  await copyBeforeClose(async () => { await new Promise((r) => setTimeout(r, 20)); written = true; });
  expect(written).toBe(true);
  const t = performance.now();
  await copyBeforeClose(() => new Promise(() => {}), 50);
  expect(performance.now() - t).toBeLessThan(1000);
  vi.spyOn(console, "warn").mockImplementation(() => {});
  await copyBeforeClose(() => Promise.reject(new Error("disk full")));
});
