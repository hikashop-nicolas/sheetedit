// fast-formula-parser applies an operator to an array's first element only, so (A1:A3="x"),
// {1,3,5}=3 and --(B1:B3>2) were single values and SUMPRODUCT(--(B1:B3>2)) summed one cell.
// Excel works element by element: an array against a value maps the value over it, two arrays
// pair up (a single row or column stretches), and a position outside either array is #N/A.

type Res = { val: unknown; isArray: boolean };
type Utils = {
  _applyInfix(a: Res, infix: string, b: Res): unknown;
  _applyPrefix(prefixes: string[], val: unknown, isArray: boolean): unknown;
  _applyPostfix(val: unknown, isArray: boolean, postfix: string): unknown;
};

const NA = { _error: "#N/A" };

/** Run one scalar operation, turning a thrown formula error into that error value. */
function attempt(fn: () => unknown): unknown {
  try {
    return fn();
  } catch (e) {
    if (e && typeof e === "object" && "_error" in e) return e;
    throw e;
  }
}

const grid = (v: unknown): unknown[][] => (Array.isArray(v) ? (v as unknown[][]) : [[v]]);

/** Make one parser's operators work element by element on arrays. Call on each new parser. */
export function broadcastOperators(parser: unknown): void {
  const u = (parser as { utils?: Utils & { __broadcast?: boolean } }).utils;
  if (!u || u.__broadcast) return;
  u.__broadcast = true;
  const infix = u._applyInfix.bind(u), prefix = u._applyPrefix.bind(u), postfix = u._applyPostfix.bind(u);

  u._applyInfix = (a, op, b) => {
    // A range arrives as a 2-D value without isArray set, so look at the value itself.
    if (!Array.isArray(a.val) && !Array.isArray(b.val)) return infix(a, op, b);
    const ga = grid(a.val), gb = grid(b.val);
    const ra = ga.length, ca = ga[0]?.length ?? 0, rb = gb.length, cb = gb[0]?.length ?? 0;
    const rows = Math.max(ra, rb), cols = Math.max(ca, cb);
    const out: unknown[][] = [];
    for (let i = 0; i < rows; i++) {
      const row: unknown[] = [];
      for (let j = 0; j < cols; j++) {
        const ia = ra === 1 ? 0 : i, ja = ca === 1 ? 0 : j, ib = rb === 1 ? 0 : i, jb = cb === 1 ? 0 : j;
        if (ia >= ra || ja >= ca || ib >= rb || jb >= cb) { row.push(NA); continue; }
        row.push(attempt(() => infix({ val: ga[ia]![ja] ?? null, isArray: false }, op, { val: gb[ib]![jb] ?? null, isArray: false })));
      }
      out.push(row);
    }
    return out;
  };

  u._applyPrefix = (prefixes, val, isArray) => {
    if (!Array.isArray(val)) return prefix(prefixes, val, isArray);
    return grid(val).map((r) => r.map((v) => attempt(() => prefix(prefixes, v ?? null, false))));
  };

  u._applyPostfix = (val, isArray, op) => {
    if (!Array.isArray(val)) return postfix(val, isArray, op);
    return grid(val).map((r) => r.map((v) => attempt(() => postfix(v ?? null, false, op))));
  };
}
