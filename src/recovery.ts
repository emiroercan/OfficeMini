// Recovery copies, as far as both editors treat them alike: what a copy is called, and which copies
// belong to a document that is open in some window. Those are not left over from a crash, so they
// must not be offered as recovered, and above all not be discarded from another window.
import * as F from "./files";

/** A name of its own for every document that is opened: the same file in two windows has two copies, and one left by a crash is not written over. */
export function recoveryIdFor(path: string | null): string {
  const unique = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  return path ? "doc-" + unique + "-" + F.basename(path).replace(/[^\w.-]+/g, "_").slice(0, 40) : "untitled-" + unique;
}

let own: () => string | null = () => null;
const peers = typeof BroadcastChannel === "undefined" ? null : new BroadcastChannel("officemini.recovery");
peers?.addEventListener("message", (e) => { const id = own(); if (e.data === "who" && id) peers.postMessage({ id }); });

/** Answer for this window's copy when another one asks. */
export function claimRecovery(id: () => string | null) { own = id; }

/** Ask every window of the app which copies are its own. */
export async function recoveriesInUse(): Promise<Set<string>> {
  const mine = own(), ids = new Set<string>(mine ? [mine] : []);
  if (!peers) return ids;
  const hear = (e: MessageEvent) => { if (e.data?.id) ids.add(e.data.id); };
  peers.addEventListener("message", hear);
  peers.postMessage("who");
  await new Promise((r) => setTimeout(r, 150));
  peers.removeEventListener("message", hear);
  return ids;
}

/**
 * A window closes without asking, so unsaved work goes into a recovery copy on the way out; it is offered
 * when the file is opened again. The window has to stay until the copy is on the disk (a few
 * milliseconds), but never longer than `most`.
 */
export async function copyBeforeClose(write: () => Promise<void>, most = 1500): Promise<void> {
  const copy = write().catch((e) => console.warn("close copy failed", e));
  await Promise.race([copy, new Promise<void>((r) => setTimeout(r, most))]);
}
