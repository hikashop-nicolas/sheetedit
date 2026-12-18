import FormulaParser from "fast-formula-parser";
import { asMatrix, asScalar, cmp } from "./dynamic-arrays";
import { matchParen, splitArgs, substitute } from "./let-expand";

// LAMBDA and the functions that call one (MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, GROUPBY,
// PIVOTBY). The parser evaluates arguments eagerly and has no scopes, so a LAMBDA is turned into a
// string holding its body before parsing, and each call parses that body with its parameters bound.
// A bound parameter is a reference: the real one when a reference was passed, otherwise a tagged
// pseudo-sheet whose cells recalc's onCell/onRange read from the slot table below.

type FE = { new (code: string): object; VALUE: object; NA: object; NUM: object; REF: object; DIV0: object };
const FE = (FormulaParser as unknown as { FormulaError: FE }).FormulaError;
const CALC = new FE("#CALC!");

interface Parser {
  parse(f: string, pos: unknown, allowArray?: boolean): unknown;
  position?: { row: number; col: number; sheet?: string };
  functions: Record<string, (...a: unknown[]) => unknown>;
  funsNeedContextAndNoDataRetrieve?: string[];
  _callFunction(name: string, args: unknown[]): unknown;
  callFunction(name: string, args: unknown[]): unknown;
  retrieveRef(a: unknown): unknown;
  __lambdaEnv?: LambdaEnv;
}
export interface LambdaEnv { parserAt(depth: number): Parser }

export interface Closure { __lambda: true; params: string[]; body: string; scope: Scope | null; eta?: string }
type Binding = { ref: object; omitted?: boolean };
interface Scope { vars: Map<string, Binding>; parent: Scope | null }

const TAG = "\u0002lambda";
let current: Scope | null = null;
let depth = 0;
const slots: unknown[][][] = [];
const omittedSlots = new Set<string>();

export const isClosure = (v: unknown): v is Closure => !!v && typeof v === "object" && (v as Closure).__lambda === true;
const isErr = (v: unknown): boolean => v instanceof (FE as unknown as new () => object);

// ---------------------------------------------------------------- text rewriting

/** Indices of regex matches that lie outside string literals. */
function matchesOutsideStrings(s: string, re: RegExp): number[] {
  const out: number[] = [];
  let off = 0;
  for (const [i, part] of s.split(/("(?:[^"]|"")*")/).entries()) {
    if (i % 2 === 0) for (const m of part.matchAll(re)) out.push(off + m.index!);
    off += part.length;
  }
  return out;
}

const LAMBDA_RE = /(?<![\w.])(?:_xlfn\.)?LAMBDA\s*\(/gi;
export const hasLambda = (f: string): boolean => /LAMBDA\s*\(|_xleta\.|(?<![\w.])(?:_xlfn\.)?(?:MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|GROUPBY|PIVOTBY)\s*\(/i.test(f);

/** `p(` calls of a parameter become `_xlpm.p(`, outside strings. */
function renameCalls(body: string, p: string): string {
  const re = new RegExp(`(?<![\\w.])${p.replace(/\./g, "\\.")}(?=\\s*\\()`, "gi");
  return body.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : part.replace(re, `_xlpm.${p}`))).join("");
}

/** Prefix every LAMBDA parameter, and its uses in the body, with _xlpm. so the grammar reads it as a name. */
export function renameLambdaParams(f: string): string {
  let s = f;
  for (let from = 0, guard = 0; guard < 200; guard++) {
    const at = matchesOutsideStrings(s, LAMBDA_RE).find((i) => i >= from);
    if (at == null) break;
    const open = s.indexOf("(", at), close = matchParen(s, open);
    if (close < 0) break;
    const args = splitArgs(s.slice(open + 1, close));
    let body = args[args.length - 1] ?? "";
    const params = args.slice(0, -1).map((a) => a.trim().replace(/^_xlpm\./i, ""));
    for (const p of params) if (/^[A-Za-z_][\w.]*$/.test(p)) body = renameCalls(substitute(body, p, `_xlpm.${p}`), p);
    s = s.slice(0, open + 1) + [...params.map((p) => `_xlpm.${p}`), body].join(",") + s.slice(close);
    from = open + 1;
  }
  return s;
}

const LAMBDA_TAKERS = /(?<![\w.])(?:_xlfn\.)?(MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|GROUPBY|PIVOTBY)\s*\(/gi;

/** A bare function name in a LAMBDA argument (BYROW(A1:C3, SUM)) becomes Excel's _xleta.SUM. */
export function etaNames(f: string, isFunction: (name: string) => boolean): string {
  let s = f;
  for (let from = 0, guard = 0; guard < 200; guard++) {
    const at = matchesOutsideStrings(s, LAMBDA_TAKERS).find((i) => i >= from);
    if (at == null) break;
    const open = s.indexOf("(", at), close = matchParen(s, open);
    if (close < 0) break;
    const args = splitArgs(s.slice(open + 1, close)).map((a) => {
      const m = /^(\s*)([A-Za-z][\w.]*)(\s*)$/.exec(a);
      return m && isFunction(m[2]!.toUpperCase()) ? `${m[1]}_xleta.${m[2]!.toUpperCase()}${m[3]}` : a;
    });
    s = s.slice(0, open + 1) + args.join(",") + s.slice(close);
    from = open + 1;
  }
  return s;
}

/** Turn each outermost LAMBDA(...) into _LAMBDA.MAKE("params|body"), and LAMBDA(...)(args) into a call. */
export function stringifyLambdas(f: string): string {
  let s = f;
  for (let guard = 0; guard < 200; guard++) {
    const at = matchesOutsideStrings(s, LAMBDA_RE)[0];
    if (at == null) break;
    const open = s.indexOf("(", at), close = matchParen(s, open);
    if (close < 0) break;
    const args = splitArgs(s.slice(open + 1, close));
    const params = args.slice(0, -1).map((a) => a.trim().replace(/^_xlpm\./i, ""));
    const make = `_LAMBDA.MAKE("${(params.join(";") + "|" + (args[args.length - 1] ?? "").trim()).replace(/"/g, '""')}")`;
    let end = close + 1;
    while (s[end] === " ") end++;
    if (s[end] === "(") {
      const callClose = matchParen(s, end);
      if (callClose > 0) {
        const inner = s.slice(end + 1, callClose);
        s = s.slice(0, at) + `_LAMBDA.CALL(${make}${inner.trim() ? "," + inner : ""})` + s.slice(callClose + 1);
        continue;
      }
    }
    s = s.slice(0, at) + make + s.slice(close + 1);
  }
  return s;
}

/** `Name(args)` for a defined name holding a LAMBDA becomes a call of that LAMBDA. */
export function inlineNamedLambdas(f: string, lambdaOf: (name: string) => string | undefined): string {
  return f.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : part.replace(/(?<![\w.!])([A-Za-z_\\][\w.]*)\s*\(/g, (all, n: string) => {
    const body = lambdaOf(n);
    return body ? `_LAMBDA.CALL(${body},` : all;
  }))).join("").replace(/_LAMBDA\.CALL\(((?:[^()]|\((?:[^()]|\([^()]*\))*\))*),\s*\)/g, "_LAMBDA.CALL($1)");
}

// ---------------------------------------------------------------- scopes and slots

function lookupBinding(name: string): Binding | undefined {
  const n = name.replace(/^_xlpm\./i, "").toUpperCase();
  for (let sc = current; sc; sc = sc.parent) {
    const b = sc.vars.get(n);
    if (b) return b;
  }
  return undefined;
}

function slotRef(value: unknown): object {
  const m = Array.isArray(value) ? asMatrix(value) : [[value]];
  slots.push(m);
  const sheet = TAG + (slots.length - 1);
  const h = m.length, w = m[0]?.length ?? 1;
  return h * w === 1 ? { sheet, row: 1, col: 1 } : { sheet, from: { row: 1, col: 1 }, to: { row: h, col: w } };
}

const bindingRef = (b: Binding): object => b.ref!;

/** onVariable hook: a bound parameter or an eta-reduced function name, else undefined. */
export function lambdaVariable(name: string): object | undefined {
  const b = lookupBinding(name);
  if (b) return bindingRef(b);
  const eta = /^_xleta\.(.+)$/i.exec(name);
  if (eta) return slotRef({ __lambda: true, params: [], body: "", scope: null, eta: eta[1]!.toUpperCase() } satisfies Closure);
  return undefined;
}

export const isLambdaSheet = (sheet: string | undefined): boolean => !!sheet && sheet.startsWith(TAG);

/** onCell / onRange hooks for the pseudo-sheets holding bound values. */
export function lambdaCell(ref: { sheet?: string; row: number; col: number }): unknown {
  const m = slots[Number(ref.sheet!.slice(TAG.length))];
  return m?.[ref.row - 1]?.[ref.col - 1] ?? null;
}
export function lambdaRange(ref: { sheet?: string; from: { row: number; col: number }; to: { row: number; col: number } }): unknown[][] {
  const m = slots[Number(ref.sheet!.slice(TAG.length))] ?? [[null]];
  const out: unknown[][] = [];
  for (let r = ref.from.row; r <= ref.to.row; r++) {
    const row: unknown[] = [];
    for (let c = ref.from.col; c <= ref.to.col; c++) row.push(m[r - 1]?.[c - 1] ?? null);
    out.push(row);
  }
  return out;
}

const stringified = new Map<string, string>();

/** Call a LAMBDA (or an eta-reduced function) with raw arguments: values or {ref} objects. */
export function invoke(ctx: Parser, fn: Closure, args: unknown[]): unknown {
  if (fn.eta) {
    const name = fn.eta;
    if (!ctx.functions[name]) return FE.VALUE;
    return ctx.callFunction(name, args.map((a) => (a === undefined ? null : a)));
  }
  if (args.length > fn.params.length) return FE.VALUE;
  const env = ctx.__lambdaEnv;
  if (!env || depth > 60) return CALC;
  const vars = new Map<string, Binding>();
  fn.params.forEach((p, i) => {
    const a = args[i];
    if (a === undefined) { const ref = slotRef(null) as { sheet: string }; omittedSlots.add(ref.sheet); vars.set(p.toUpperCase(), { ref, omitted: true }); }
    else if (a && typeof a === "object" && "ref" in (a as object) && (a as { ref?: object }).ref) vars.set(p.toUpperCase(), { ref: (a as { ref: object }).ref });
    else vars.set(p.toUpperCase(), { ref: slotRef(a) });
  });
  if (depth === 0 && slots.length > 200000) { slots.length = 0; omittedSlots.clear(); }
  let body = stringified.get(fn.body);
  if (body === undefined) { body = stringifyLambdas(fn.body); if (stringified.size > 5000) stringified.clear(); stringified.set(fn.body, body); }
  const prev = current;
  current = { vars, parent: fn.scope };
  depth++;
  try {
    return env.parserAt(depth).parse(body, ctx.position, true);
  } catch (e) {
    return isErr(e) ? e : FE.VALUE;
  } finally {
    depth--;
    current = prev;
  }
}

/** The closure an argument holds (a LAMBDA value or a parameter bound to one), if any. */
function closureOf(ctx: Parser, a: unknown): Closure | undefined {
  let v = a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a;
  if (v && typeof v === "object" && "ref" in (v as object)) v = ctx.retrieveRef(v);
  if (Array.isArray(v) && v.length === 1 && Array.isArray(v[0]) && v[0].length === 1) v = v[0][0];
  return isClosure(v) ? v : undefined;
}

/** One LAMBDA result as a single value: a 1x1 array is its value, a bigger one #CALC!. */
function single(v: unknown): unknown {
  if (!Array.isArray(v)) return v ?? 0;
  const m = asMatrix(v);
  return m.length === 1 && (m[0]?.length ?? 0) === 1 ? (m[0]![0] ?? 0) : CALC;
}

const val = (a: unknown): unknown => (a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a);
const omittedArg = (a: unknown): boolean => a === undefined || a === null || !!(a as { omitted?: boolean })?.omitted;

// ---------------------------------------------------------------- the functions

function MAP(ctx: Parser, ...args: unknown[]): unknown {
  const fn = closureOf(ctx, args[args.length - 1]);
  if (!fn || args.length < 2) return FE.VALUE;
  const ms = args.slice(0, -1).map((a) => asMatrix(a));
  const h = Math.max(...ms.map((m) => m.length)), w = Math.max(...ms.map((m) => m[0]?.length ?? 1));
  const out: unknown[][] = [];
  for (let r = 0; r < h; r++) {
    const row: unknown[] = [];
    for (let c = 0; c < w; c++) {
      const vals = ms.map((m) => {
        const rr = m.length === 1 ? 0 : r, cc = (m[0]?.length ?? 1) === 1 ? 0 : c;
        return rr < m.length && cc < (m[rr]?.length ?? 0) ? (m[rr]![cc] ?? null) : FE.NA;
      });
      row.push(single(invoke(ctx, fn, vals)));
    }
    out.push(row);
  }
  return out;
}

function reduceScan(ctx: Parser, init: unknown, array: unknown, lambda: unknown, scan: boolean): unknown {
  const fn = closureOf(ctx, lambda);
  if (!fn) return FE.VALUE;
  let acc: unknown = omittedArg(init) ? 0 : val(init);
  const m = asMatrix(array);
  const out: unknown[][] = [];
  for (const row of m) {
    const o: unknown[] = [];
    for (const v of row) {
      acc = invoke(ctx, fn, [acc, v ?? null]);
      if (scan) { acc = single(acc); o.push(acc); }
    }
    out.push(o);
  }
  return scan ? out : acc;
}

function byLine(ctx: Parser, array: unknown, lambda: unknown, rows: boolean): unknown {
  const fn = closureOf(ctx, lambda);
  if (!fn) return FE.VALUE;
  const m = asMatrix(array);
  const w = m[0]?.length ?? 0;
  const res: unknown[] = [];
  if (rows) for (const r of m) res.push(single(invoke(ctx, fn, [[r]])));
  else for (let c = 0; c < w; c++) res.push(single(invoke(ctx, fn, [m.map((r) => [r[c] ?? null])])));
  return rows ? res.map((v) => [v]) : [res];
}

function MAKEARRAY(ctx: Parser, rows: unknown, cols: unknown, lambda: unknown): unknown {
  const fn = closureOf(ctx, lambda);
  const h = Math.trunc(Number(asScalar(rows))), w = Math.trunc(Number(asScalar(cols)));
  if (!fn || !Number.isFinite(h) || !Number.isFinite(w) || h < 1 || w < 1) return FE.VALUE;
  if (h * w > 1048576 * 16) return FE.NUM;
  const out: unknown[][] = [];
  for (let r = 1; r <= h; r++) {
    const row: unknown[] = [];
    for (let c = 1; c <= w; c++) row.push(single(invoke(ctx, fn, [r, c])));
    out.push(row);
  }
  return out;
}

// GROUPBY / PIVOTBY -----------------------------------------------------------

type Agg = (values: unknown[][]) => unknown;

/** The aggregation a GROUPBY/PIVOTBY function argument names, applied to a group's column of values. */
function aggregator(ctx: Parser, a: unknown): Agg | undefined {
  const fn = closureOf(ctx, a);
  if (!fn) return undefined;
  return (values) => single(invoke(ctx, fn, [values.length ? values : [[null]]]));
}

const keyOf = (row: unknown[]): string => row.map((v) => (v == null ? "\u0000" : typeof v === "number" ? "n" + v : typeof v === "boolean" ? "b" + v : "s" + String(v).toLowerCase())).join("\u0001");

function headerMode(rowsM: unknown[][], valsM: unknown[][], given: unknown): number {
  if (!omittedArg(given)) return Math.trunc(Number(val(given)));
  // Auto: a text first row over a numeric second row of values reads as headers.
  const v0 = valsM[0]?.[0], v1 = valsM[1]?.[0];
  return typeof v0 === "string" && typeof v1 === "number" && rowsM.length > 1 ? 1 : 0;
}

function groupRows(keys: unknown[][], filter: boolean[] | null): Map<string, { key: unknown[]; idx: number[] }> {
  const groups = new Map<string, { key: unknown[]; idx: number[] }>();
  keys.forEach((k, i) => {
    if (filter && !filter[i]) return;
    const id = keyOf(k);
    let g = groups.get(id);
    if (!g) groups.set(id, (g = { key: k, idx: [] }));
    g.idx.push(i);
  });
  return groups;
}

function sortKeys(list: { key: unknown[] }[], order: number[], width: number): void {
  const ord = order.length ? order : Array.from({ length: width }, (_, i) => i + 1);
  list.sort((a, b) => {
    for (const o of ord) {
      const i = Math.abs(o) - 1;
      if (i >= a.key.length) continue;
      const d = cmp(a.key[i], b.key[i]) * (o < 0 ? -1 : 1);
      if (d) return d;
    }
    return 0;
  });
}

function GROUPBY(ctx: Parser, rowFields: unknown, values: unknown, fnArg: unknown, headersArg?: unknown, totalArg?: unknown, sortArg?: unknown, filterArg?: unknown): unknown {
  const agg = aggregator(ctx, fnArg);
  if (!agg) return FE.VALUE;
  let keys = asMatrix(rowFields), vals = asMatrix(values);
  if (keys.length !== vals.length) return FE.VALUE;
  const mode = headerMode(keys, vals, headersArg);
  let kHead: unknown[] | null = null, vHead: unknown[] | null = null;
  if (mode === 1 || mode === 3) { kHead = keys[0]!; vHead = vals[0]!; keys = keys.slice(1); vals = vals.slice(1); }
  const filter = omittedArg(filterArg) ? null : asMatrix(val(filterArg)).map((r) => r[0] === true || (typeof r[0] === "number" && r[0] !== 0));
  const total = omittedArg(totalArg) ? 1 : Math.trunc(Number(val(totalArg)));
  const order = omittedArg(sortArg) ? [] : asMatrix(val(sortArg)).flat().map(Number).filter((n) => Number.isFinite(n) && n !== 0);
  const kw = keys[0]?.length ?? 1, vw = vals[0]?.length ?? 1;
  const groups = [...groupRows(keys, filter).values()];
  // A sort index past the key columns sorts by that value column's result.
  const keyOrder = order.filter((o) => Math.abs(o) <= kw);
  sortKeys(groups, keyOrder, kw);
  const colOf = (idx: number[], c: number): unknown[][] => idx.map((i) => [vals[i]?.[c] ?? null]);
  let body = groups.map((g) => [...g.key, ...Array.from({ length: vw }, (_, c) => agg(colOf(g.idx, c)))]);
  const valOrder = order.filter((o) => Math.abs(o) > kw);
  if (valOrder.length) body.sort((a, b) => { for (const o of valOrder) { const d = cmp(a[Math.abs(o) - 1], b[Math.abs(o) - 1]) * (o < 0 ? -1 : 1); if (d) return d; } return 0; });
  // Subtotals (depth 2) for each value of the first key column, when there are several key columns.
  if (Math.abs(total) >= 2 && kw > 1) {
    const out: unknown[][] = [];
    const firsts = [...new Set(body.map((r) => keyOf([r[0]])))];
    for (const f of firsts) {
      const part = body.filter((r) => keyOf([r[0]]) === f);
      const idx = groups.filter((g) => keyOf([g.key[0]]) === f).flatMap((g) => g.idx);
      const sub = [part[0]![0], ...Array<unknown>(kw - 1).fill(""), ...Array.from({ length: vw }, (_, c) => agg(colOf(idx, c)))];
      if (total < 0) out.push(sub, ...part); else out.push(...part, sub);
    }
    body = out;
  }
  if (total !== 0) {
    const all = groups.flatMap((g) => g.idx);
    const grand = ["Total", ...Array<unknown>(kw - 1).fill(""), ...Array.from({ length: vw }, (_, c) => agg(colOf(all, c)))];
    if (total < 0) body.unshift(grand); else body.push(grand);
  }
  if (mode === 3 || mode === 2) {
    const kh = kHead ?? Array.from({ length: kw }, (_, i) => `Row Field ${i + 1}`);
    const vh = vHead ?? Array.from({ length: vw }, (_, i) => `Value ${i + 1}`);
    body.unshift([...kh, ...vh]);
  }
  return body.length ? body : CALC;
}

function PIVOTBY(ctx: Parser, rowFields: unknown, colFields: unknown, values: unknown, fnArg: unknown, headersArg?: unknown,
  rowTotalArg?: unknown, rowSortArg?: unknown, colTotalArg?: unknown, colSortArg?: unknown, filterArg?: unknown): unknown {
  const agg = aggregator(ctx, fnArg);
  if (!agg) return FE.VALUE;
  let rk = asMatrix(rowFields), ck = asMatrix(colFields), vals = asMatrix(values);
  if (rk.length !== vals.length || ck.length !== vals.length) return FE.VALUE;
  const mode = headerMode(rk, vals, headersArg);
  if (mode === 1 || mode === 3) { rk = rk.slice(1); ck = ck.slice(1); vals = vals.slice(1); }
  const filter = omittedArg(filterArg) ? null : asMatrix(val(filterArg)).map((r) => r[0] === true || (typeof r[0] === "number" && r[0] !== 0));
  const num = (a: unknown, d: number): number => (omittedArg(a) ? d : Math.trunc(Number(val(a))));
  const order = (a: unknown): number[] => (omittedArg(a) ? [] : asMatrix(val(a)).flat().map(Number).filter((n) => Number.isFinite(n) && n !== 0));
  const rows = [...groupRows(rk, filter).values()], cols = [...groupRows(ck, filter).values()];
  sortKeys(rows, order(rowSortArg), rk[0]?.length ?? 1);
  sortKeys(cols, order(colSortArg), ck[0]?.length ?? 1);
  const rTot = num(rowTotalArg, 1), cTot = num(colTotalArg, 1);
  const cell = (idx: number[]): unknown => agg(idx.map((i) => [vals[i]?.[0] ?? null]));
  const rw = rk[0]?.length ?? 1;
  const colIdx = cols.map((c) => new Set(c.idx));
  const allCols = new Set(cols.flatMap((c) => c.idx));
  const lineFor = (idx: number[]): unknown[] => {
    const cells = colIdx.map((s) => { const hit = idx.filter((i) => s.has(i)); return hit.length ? cell(hit) : ""; });
    if (cTot !== 0) { const all = idx.filter((i) => allCols.has(i)); const t = cell(all); if (cTot < 0) cells.unshift(t); else cells.push(t); }
    return cells;
  };
  const head: unknown[] = [...Array<unknown>(rw).fill(""), ...cols.map((c) => c.key.join(" "))];
  if (cTot !== 0) { if (cTot < 0) head.splice(rw, 0, "Total"); else head.push("Total"); }
  const body = rows.map((r) => [...r.key, ...lineFor(r.idx)]);
  if (rTot !== 0) {
    const t = ["Total", ...Array<unknown>(rw - 1).fill(""), ...lineFor(rows.flatMap((r) => r.idx))];
    if (rTot < 0) body.unshift(t); else body.push(t);
  }
  return [head, ...body];
}

/** PERCENTOF(subset, all): the subset's sum as a share of the whole's. */
function PERCENTOF(subset: unknown, all: unknown): unknown {
  const sum = (a: unknown): unknown => {
    let s = 0;
    for (const v of asMatrix(a).flat()) {
      if (isErr(v)) return v;
      if (typeof v === "number") s += v;
    }
    return s;
  };
  const a = sum(subset), b = sum(all);
  if (typeof a !== "number") return a;
  if (typeof b !== "number") return b;
  return b === 0 ? FE.DIV0 : a / b;
}

/** Functions to register; `raw` ones take unretrieved arguments, all get the parser context. */
export function lambdaFunctions(): { functions: Record<string, (...a: unknown[]) => unknown>; raw: string[] } {
  const functions: Record<string, (...a: unknown[]) => unknown> = {
    "_LAMBDA.MAKE": (_ctx, text) => {
      const t = String(val(text) ?? "");
      const bar = t.indexOf("|");
      const params = t.slice(0, bar).split(";").filter(Boolean);
      if (params.length > 253 || new Set(params.map((p) => p.toUpperCase())).size !== params.length) return FE.VALUE;
      return { __lambda: true, params, body: t.slice(bar + 1), scope: current } satisfies Closure;
    },
    "_LAMBDA.CALL": (ctx, fn, ...args) => {
      const c = closureOf(ctx as Parser, fn);
      return c ? invoke(ctx as Parser, c, args.map((a) => (a === null ? undefined : a))) : FE.VALUE;
    },
    LAMBDA: () => CALC, // a LAMBDA the rewrite did not see (malformed): Excel's #CALC!
    MAP: (ctx, ...a) => MAP(ctx as Parser, ...a),
    REDUCE: (ctx, i, a, f) => reduceScan(ctx as Parser, i, a, f, false),
    SCAN: (ctx, i, a, f) => reduceScan(ctx as Parser, i, a, f, true),
    BYROW: (ctx, a, f) => byLine(ctx as Parser, a, f, true),
    BYCOL: (ctx, a, f) => byLine(ctx as Parser, a, f, false),
    MAKEARRAY: (ctx, r, c, f) => MAKEARRAY(ctx as Parser, r, c, f),
    ISOMITTED: (_ctx, a) => omittedSlots.has((a as { ref?: { sheet?: string } })?.ref?.sheet ?? ""),
    GROUPBY: (ctx, ...a) => GROUPBY(ctx as Parser, ...(a as [unknown, unknown, unknown])),
    PIVOTBY: (ctx, ...a) => PIVOTBY(ctx as Parser, ...(a as [unknown, unknown, unknown, unknown])),
    PERCENTOF: (_ctx, a, b) => PERCENTOF(a, b),
  };
  return { functions, raw: ["_LAMBDA.CALL", "ISOMITTED"] };
}

/** Wire LAMBDA support into one parser: raw-argument functions, and calls of bound closures. */
export function installLambdas(parser: unknown, env: LambdaEnv): void {
  const p = parser as Parser;
  p.__lambdaEnv = env;
  for (const n of lambdaFunctions().raw) if (!p.funsNeedContextAndNoDataRetrieve?.includes(n)) p.funsNeedContextAndNoDataRetrieve?.push(n);
  const check = (p as unknown as { checkFormulaResult: (r: unknown, a?: boolean) => unknown }).checkFormulaResult;
  (p as unknown as { checkFormulaResult: (r: unknown, a?: boolean) => unknown }).checkFormulaResult = function (r, a) {
    return isClosure(r) ? CALC : check.call(this, r, a); // a LAMBDA left uncalled is Excel's #CALC!
  };
  const inner = p._callFunction;
  p._callFunction = function (this: Parser, name: string, args: unknown[]): unknown {
    const n = name.replace(/^_xlfn\./i, "").toUpperCase();
    if (!this.functions[n]) {
      const b = lookupBinding(n);
      if (b) {
        const v = this.retrieveRef({ ref: bindingRef(b) });
        if (isClosure(v)) return invoke(this, v, args.map((a) => (a === null ? undefined : a)));
      }
    }
    return inner.call(this, name, args);
  };
}
