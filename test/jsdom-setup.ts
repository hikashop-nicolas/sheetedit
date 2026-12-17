// jsdom resolves every property of a collection through a named-property proxy that scans the
// document, so Array.from over a live collection is quadratic. Iterate via the prototype's own
// item() and length instead; browsers are unaffected.
for (const C of [globalThis.HTMLCollection, globalThis.NodeList]) {
  if (!C) continue;
  const item = C.prototype.item as (this: unknown, i: number) => unknown;
  const length = Object.getOwnPropertyDescriptor(C.prototype, "length")!.get as (this: unknown) => number;
  Object.defineProperty(C.prototype, Symbol.iterator, {
    configurable: true,
    writable: true,
    value: function* (this: unknown) {
      for (let i = 0, n = length.call(this); i < n; i++) yield item.call(this, i);
    },
  });
}
