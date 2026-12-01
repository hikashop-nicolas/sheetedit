import { beforeAll, describe, expect, it, vi } from "vitest";
import { strToU8 } from "fflate";
import { createSheetEditor } from "./editor";

beforeAll(() => {
  if (!(globalThis as unknown as { ResizeObserver?: unknown }).ResizeObserver) {
    (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver = class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
  }
});

// Every listener an editor puts on document or window must go with it.
describe("destroy", () => {
  it("leaves no document or window listener behind", () => {
    const live = new Map<string, number>();
    const key = (target: EventTarget, type: string, fn: unknown, o: unknown) =>
      `${target === document ? "document" : "window"}:${type}:${typeof o === "boolean" ? o : !!(o as { capture?: boolean } | undefined)?.capture}:${String(fns.indexOf(fn) >= 0 ? fns.indexOf(fn) : fns.push(fn) - 1)}`;
    const fns: unknown[] = [];
    const spies = [document, window].flatMap((target) => [
      vi.spyOn(target, "addEventListener").mockImplementation(function (this: EventTarget, type: string, fn: unknown, o?: unknown) {
        if (typeof o === "object" && (o as { once?: boolean } | null)?.once) return;
        const k = key(target, type, fn, o);
        live.set(k, (live.get(k) ?? 0) + 1);
      } as never),
      vi.spyOn(target, "removeEventListener").mockImplementation(function (this: EventTarget, type: string, fn: unknown, o?: unknown) {
        const k = key(target, type, fn, o);
        if (live.has(k)) live.delete(k);
      } as never),
    ]);
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createSheetEditor(host, strToU8("a,b\n1,2\n"), { formatHint: "csv" });
    ed.destroy();
    host.remove();
    for (const s of spies) s.mockRestore();
    expect([...live.keys()].map((k) => k.split(":").slice(0, 2).join(":"))).toEqual([]);
  });
});
