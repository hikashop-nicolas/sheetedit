import { fCdf, fRight, incBeta, tTail } from "./beta";
import FormulaParser from "fast-formula-parser";
import { asMatrix, asNumber, asScalar, cmp } from "./dynamic-arrays";
import { makeIf } from "./if-fn";
import { dateToSerial, parseDateInput, serialToParts } from "./dates";
import { regional } from "./regional";
import { excelDigits } from "./model";

// Excel functions fast-formula-parser ships as empty stubs (they throw "not implemented"), supplied
// here so real workbooks recalculate instead of showing a stale cached value. Grouped by family:
// lookup (MATCH / CHOOSE / XLOOKUP / XMATCH), multi-criteria aggregates (SUMIFS / COUNTIFS / ...),
// statistics (MEDIAN / STDEV / PERCENTILE / ...), text (UPPER / SUBSTITUTE / TEXTJOIN / VALUE) and
// SWITCH. Semantics follow Excel for the documented cases; see FUNCTIONS.md for known deviations.

const FE = (FormulaParser as unknown as { FormulaError: { NA: unknown; VALUE: unknown; DIV0: unknown; NUM: unknown; REF: unknown; new (n: string): object } }).FormulaError;
const NA = FE.NA, VALUE = FE.VALUE, DIV0 = FE.DIV0, NUM = FE.NUM, REF = FE.REF;

/** Every cell value of an argument, flattened row-major (blanks kept as null). */
export function flat(arg: unknown): unknown[] {
  return asMatrix(arg).flat();
}
/** The numbers in an argument (text / blanks / booleans skipped, as Excel does inside a range). */
export function nums(arg: unknown): number[] {
  const out: number[] = [];
  for (const v of flat(arg)) if (typeof v === "number" && Number.isFinite(v)) out.push(v);
  return out;
}
export const text = (v: unknown): string => (v == null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v));

/** The parser calls functions on its `funsNeedContext` list (CHOOSE, IF, INDEX, OFFSET, ...) with
    its own context as an extra leading argument. Drop it so the real arguments line up. */
function dropContext(args: unknown[]): unknown[] {
  const first = args[0] as { utils?: unknown; retrieveRef?: unknown } | null;
  return first && typeof first === "object" && (first.utils !== undefined || typeof first.retrieveRef === "function") ? args.slice(1) : args;
}

// A lookup tests one pattern against every row: compile it once, not once per row.
const wildcardCache = new Map<string, RegExp>();
/** Excel wildcard text match (* any run, ? any single char, ~ escapes them), case-insensitive. */
export function wildcardMatch(value: string, pattern: string): boolean {
  let re = wildcardCache.get(pattern);
  if (!re) {
    if (wildcardCache.size > 256) wildcardCache.clear();
    wildcardCache.set(pattern, (re = wildcardRegExp(pattern)));
  }
  return re.test(value);
}
function wildcardRegExp(pattern: string): RegExp {
  let src = "";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]!;
    if (ch === "~" && i + 1 < pattern.length && "*?~".includes(pattern[i + 1]!)) src += "\\" + pattern[++i];
    else src += ch === "*" ? ".*" : ch === "?" ? "." : ch.replace(/[.+^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp("^" + src + "$", "is");
}

/** Does a cell value satisfy an Excel criteria string (">1", "<>x", "ab*", 5)? */
export function matchCriteria(value: unknown, criteria: unknown): boolean {
  // An empty criteria cell is 0. A number also matches text spelling it ("1"), as Excel counts.
  if (criteria == null) criteria = 0;
  if (typeof criteria === "number") return value === criteria || (typeof value === "string" && value.trim() !== "" && Number(value) === criteria);
  if (typeof criteria === "boolean") return value === criteria;
  const raw = text(criteria).trim();
  const m = /^(<>|>=|<=|=|>|<)(.*)$/.exec(raw);
  const op = m ? m[1]! : "=";
  const operand = m ? m[2]!.trim() : raw;
  const opNum = operand === "" ? NaN : Number(operand);
  const bothNum = typeof value === "number" && Number.isFinite(opNum);
  if (bothNum) {
    const v = value;
    switch (op) {
      case ">": return v > opNum; case ">=": return v >= opNum;
      case "<": return v < opNum; case "<=": return v <= opNum;
      case "<>": return v !== opNum; default: return v === opNum;
    }
  }
  if (op !== "=" && op !== "<>") {
    // A relational criterion only compares like with like: numbers, booleans or text.
    const date = Number.isFinite(opNum) ? undefined : parseDateInput(operand, regional().dayOrder)?.serial;
    const bool = /^(TRUE|FALSE)$/i.test(operand) ? operand.toUpperCase() === "TRUE" : undefined;
    if (Number.isFinite(opNum) || date != null) {
      if (typeof value !== "number") return false;
      return relate(value < (date ?? opNum) ? -1 : value > (date ?? opNum) ? 1 : 0, op);
    }
    if (bool != null) return typeof value === "boolean" && relate(Number(value) - Number(bool), op);
    if (typeof value !== "string" || value === "") return false;
  }
  const sv = text(value);
  if (op === "=" || op === "<>") {
    // "" matches blank cells and empty text, "=" only blank cells, "<>" anything not blank.
    // TRUE/FALSE match booleans only; wildcards match text only.
    let hit: boolean;
    if (operand === "") hit = value == null || (!m && sv === "");
    else if (/^(TRUE|FALSE)$/i.test(operand)) hit = typeof value === "boolean" && value === (operand.toUpperCase() === "TRUE");
    else if (typeof value === "string") hit = wildcardMatch(sv, operand);
    else hit = value != null && typeof value !== "boolean" && !/[*?]/.test(operand.replace(/~./g, "")) && sv.toLowerCase() === operand.replace(/~(.)/g, "$1").toLowerCase();
    return op === "<>" ? !hit : hit;
  }
  // A relational operator against text compares case-insensitively.
  return relate(sv.toLowerCase() < operand.toLowerCase() ? -1 : sv.toLowerCase() > operand.toLowerCase() ? 1 : 0, op);
}

function relate(c: number, op: string): boolean {
  switch (op) {
    case ">": return c > 0; case ">=": return c >= 0;
    case "<": return c < 0; default: return c <= 0;
  }
}

type RefToken = { ref?: { sheet?: string; row?: number; col?: number; from?: { row: number; col: number }; to?: { row: number; col: number } } };
type FnContext = { utils: { extractRefValue(a: unknown): { val: unknown } } };

/** SUMIF's sum range takes the criteria range's shape from its own top-left cell, as in Excel. */
function resized(sum: RefToken, like: RefToken): RefToken {
  const s = sum.ref, l = like.ref;
  if (!s || !l) return sum;
  const top = s.from ?? { row: s.row!, col: s.col! };
  const h = l.from ? l.to!.row - l.from.row : 0, w = l.from ? l.to!.col - l.from.col : 0;
  return { ref: { sheet: s.sheet, from: top, to: { row: top.row + h, col: top.col + w } } };
}

/** SUMIF/AVERAGEIF: the parser hands them raw reference tokens and its context first. */
function sumIf(average: boolean) {
  return (ctx: FnContext, range: RefToken, crit: unknown, sumRange?: RefToken | null): unknown => {
    const get = (a: unknown): unknown => (a == null ? null : ctx.utils.extractRefValue(a).val);
    const c = asScalar(get(crit));
    if (c instanceof FE) return c;
    const bad = rangeError(get(range), sumRange ? get(sumRange) : null);
    if (bad) return bad;
    const r = flat(get(range));
    const s = sumRange ? flat(get(resized(sumRange, range))) : r;
    let sum = 0, n = 0;
    for (let i = 0; i < r.length; i++) {
      const v = s[i];
      if (typeof v === "number" && matchCriteria(r[i], c)) { sum += v; n++; }
    }
    return average ? (n ? sum / n : DIV0) : sum;
  };
}

/** An error given where a range belongs (COUNTIF(#REF!,"a")): the result is that error. */
function rangeError(...args: unknown[]): unknown {
  for (const a of args) {
    const v = a != null && typeof a === "object" && "value" in a ? (a as { value: unknown }).value : a;
    if (v instanceof FE) return v;
  }
  return null;
}

/** Indices of the criteria-range cells satisfying every (range, criteria) pair. */
function matchingIndices(pairs: unknown[]): number[] | null {
  if (pairs.length < 2) return null;
  const ranges: unknown[][] = [], crits: unknown[] = [];
  for (let i = 0; i + 1 < pairs.length; i += 2) { ranges.push(flat(pairs[i])); crits.push(asScalar(pairs[i + 1])); }
  const n = ranges[0]!.length;
  const out: number[] = [];
  for (let i = 0; i < n; i++) if (ranges.every((r, k) => matchCriteria(r[i], crits[k]))) out.push(i);
  return out;
}

// --- lookup -----------------------------------------------------------------

/** Lookup order within one type: numbers, text without case, booleans FALSE < TRUE. */
function lookupCmp(a: unknown, b: unknown): number {
  if (typeof a === "string" && typeof b === "string") { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  return Number(a) - Number(b);
}

/**
 * 0-based position of `v` in `arr`, or -1. Mode 0: exact (text with wildcards, any case).
 * 1: the last value <= v. -1: the last value >= v. Values of another type are passed over, as in Excel.
 */
function lookupPos(arr: unknown[], v: unknown, mode: number, wildApprox = false): number {
  if (mode === 0) {
    if (v == null) v = 0; // a blank lookup value is 0, never an empty key
    for (let i = 0; i < arr.length; i++) {
      const c = arr[i];
      if (typeof v === "string" ? typeof c === "string" && wildcardMatch(c, v) : c === v) return i;
    }
    return -1;
  }
  // Excel halves the range rather than scanning, which is why unsorted data gives the answers it
  // does. A probe on another type moves on to the next value of the lookup's type.
  if (v == null) v = 0;
  // MATCH matches text with wildcards as a pattern first, even in its approximate modes.
  if (wildApprox && typeof v === "string" && /[*?]/.test(v.replace(/~./g, ""))) {
    const hit = lookupPos(arr, v, 0);
    if (hit >= 0) return hit;
  }
  const same = (c: unknown): boolean => c != null && c !== "" && typeof c === typeof v;
  let lo = 0, hi = arr.length - 1, best = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    let j = mid;
    while (j <= hi && !same(arr[j])) j++;
    if (j > hi) { hi = mid - 1; continue; }
    const d = lookupCmp(arr[j], v);
    if (d === 0) { // an exact hit: Excel takes the last of the equal values that follow it
      while (j + 1 < arr.length && same(arr[j + 1]) && lookupCmp(arr[j + 1], v) === 0) j++;
      return j;
    }
    if (mode === 1 ? d < 0 : d > 0) { best = j; lo = j + 1; } else hi = mid - 1;
  }
  return best;
}

/** MATCH(lookup, array, [type]) -> 1-based position, or #N/A. */
function MATCH(lookup: unknown, array: unknown, type?: unknown): unknown {
  const v = asScalar(lookup);
  if (v instanceof FE) return v;
  const mt = type === undefined ? 1 : Math.sign(asNumber(type, 1));
  const i = lookupPos(flat(array), v, mt, true);
  return i >= 0 ? i + 1 : NA;
}

/** VLOOKUP / HLOOKUP: find in the first column (row), return from column (row) `index`. */
function tableLookup(vertical: boolean) {
  return (lookup: unknown, table: unknown, index: unknown, approx?: unknown): unknown => {
    const v = asScalar(lookup);
    if (v instanceof FE) return v;
    const m = asMatrix(table);
    // range_lookup: left out is TRUE; written empty (",)") or a blank cell is FALSE; text is #VALUE!.
    const a = approx === undefined ? true : omitted(approx) ? false : asScalar(approx);
    if (a instanceof FE) return a;
    if (typeof a === "string") return VALUE;
    // A column index given as text or an error is #REF!, as Excel answers.
    const ix = asScalar(index);
    if (ix instanceof FE) return REF;
    const n = Math.trunc(typeof ix === "string" ? Number(ix) : asNumber(index, NaN));
    if (typeof ix === "string" && !(n >= 1)) return REF;
    if (!Number.isFinite(n) || n < 1) return VALUE;
    const width = vertical ? (m[0]?.length ?? 0) : m.length;
    if (n > width) return REF;
    const keys = vertical ? m.map((r) => r[0]) : (m[0] ?? []);
    const i = lookupPos(keys, v, a === false || a === 0 || a == null ? 0 : 1);
    if (i < 0) return NA;
    const out = vertical ? m[i]![n - 1] : m[n - 1]![i];
    return out ?? null;
  };
}

/** XMATCH(lookup, array, [matchMode], [searchMode]). matchMode 0 exact, -1 next smaller, 1 next larger. */
function XMATCH(lookup: unknown, array: unknown, matchMode?: unknown, searchMode?: unknown): unknown {
  const v = asScalar(lookup);
  const arr = flat(array);
  const mm = asNumber(matchMode, 0);
  const reverse = asNumber(searchMode, 1) < 0;
  const order = arr.map((_, i) => i);
  if (reverse) order.reverse();
  let bestIdx = -1, bestDiff = Infinity;
  for (const i of order) {
    const c = arr[i];
    if (mm === 2 ? (typeof c === "string" && wildcardMatch(c, text(v))) : c === v) return i + 1;
    if (mm === -1 || mm === 1) {
      if (c == null || c === "") continue;
      const d = cmp(c, v);
      const wanted = mm === -1 ? d <= 0 : d >= 0;
      if (wanted) { const dist = Math.abs(typeof c === "number" && typeof v === "number" ? c - v : d); if (dist < bestDiff) { bestDiff = dist; bestIdx = i; } }
    }
  }
  return bestIdx >= 0 ? bestIdx + 1 : NA;
}

/** XLOOKUP(lookup, lookupArray, returnArray, [ifNotFound], [matchMode], [searchMode]). */
function XLOOKUP(lookup: unknown, lookupArr: unknown, returnArr: unknown, ifNotFound?: unknown, matchMode?: unknown, searchMode?: unknown): unknown {
  const pos = XMATCH(lookup, lookupArr, matchMode, searchMode);
  if (typeof pos !== "number") return ifNotFound === undefined ? NA : asScalar(ifNotFound);
  const m = asMatrix(returnArr);
  // A single-column return array yields one value; a multi-column one yields that whole row.
  if (m.length > 1 && m[0]!.length > 1) return [m[pos - 1] ?? []];
  const flatR = m.flat();
  return pos <= flatR.length ? flatR[pos - 1] ?? null : NA; // an empty cell is a blank, not #N/A
}

/** CHOOSE(index, v1, v2, ...). */
function CHOOSE(index: unknown, ...vals: unknown[]): unknown {
  const i = Math.trunc(asNumber(index, 0));
  if (i < 1 || i > vals.length) return VALUE;
  const picked = vals[i - 1];
  const m = asMatrix(picked);
  return m.length === 1 && m[0]!.length === 1 ? m[0]![0] : m;
}

// --- statistics -------------------------------------------------------------

export function percentileOf(sorted: number[], k: number): unknown {
  if (!sorted.length || !(k >= 0 && k <= 1)) return NUM;
  const idx = k * (sorted.length - 1);
  const lo = Math.floor(idx), hi = Math.ceil(idx);
  return sorted[lo]! + (sorted[hi]! - sorted[lo]!) * (idx - lo);
}
export function variance(v: number[], sample: boolean): unknown {
  const n = v.length;
  if (n < (sample ? 2 : 1)) return DIV0;
  const mean = v.reduce((a, b) => a + b, 0) / n;
  return v.reduce((a, b) => a + (b - mean) ** 2, 0) / (sample ? n - 1 : n);
}

// --- text -------------------------------------------------------------------

/** SUBSTITUTE(text, old, new, [instance]) - replaces all occurrences, or only the nth. */
function SUBSTITUTE(t: unknown, oldT: unknown, newT: unknown, instance?: unknown): unknown {
  const s = text(asScalar(t)), o = text(asScalar(oldT)), n = text(asScalar(newT));
  if (o === "") return s;
  if (instance === undefined) return s.split(o).join(n);
  const nth = Math.trunc(asNumber(instance, 1));
  if (nth < 1) return VALUE;
  let idx = -1;
  for (let k = 0; k < nth; k++) { idx = s.indexOf(o, idx + (k === 0 ? 0 : 1)); if (idx < 0) return s; }
  return s.slice(0, idx) + n + s.slice(idx + o.length);
}

/** TEXTJOIN(delimiter, ignoreEmpty, ...items). */
function TEXTJOIN(delim: unknown, ignoreEmpty: unknown, ...items: unknown[]): unknown {
  const d = text(asScalar(delim));
  const skip = asScalar(ignoreEmpty) !== false;
  const parts: string[] = [];
  for (const it of items) for (const v of flat(it)) { const s = v == null ? "" : text(v); if (skip && s === "") continue; parts.push(s); }
  return parts.join(d);
}

/** The aggregate behind SUBTOTAL / AGGREGATE, selected by Excel's function number. */
function subtotalLike(fn: number, ranges: unknown[]): unknown {
  const v = ranges.flatMap(nums);
  const sum = v.reduce((a, b) => a + b, 0);
  switch (Math.trunc(fn)) {
    case 1: return v.length ? sum / v.length : DIV0;            // AVERAGE
    case 2: return v.length;                                     // COUNT
    case 3: return ranges.flatMap(flat).filter((x) => x != null && x !== "").length; // COUNTA
    case 4: return v.length ? Math.max(...v) : 0;                // MAX
    case 5: return v.length ? Math.min(...v) : 0;                // MIN
    case 6: return v.reduce((a, b) => a * b, 1);                 // PRODUCT
    case 7: { const q = variance(v, true); return typeof q === "number" ? Math.sqrt(q) : q; }   // STDEV
    case 8: { const q = variance(v, false); return typeof q === "number" ? Math.sqrt(q) : q; }  // STDEVP
    case 9: return sum;                                          // SUM
    case 10: return variance(v, true);                           // VAR
    case 11: return variance(v, false);                          // VARP
    case 12: { const s = [...v].sort((a, b) => a - b); const m = s.length >> 1; return s.length ? (s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2) : NUM; } // MEDIAN
    case 13: { const c = new Map<number, number>(); for (const x of v) c.set(x, (c.get(x) ?? 0) + 1); let best: number | null = null, bc = 1; for (const x of v) { const k = c.get(x)!; if (k > bc) { bc = k; best = x; } } return best ?? NA; } // MODE
    default: return VALUE;
  }
}

/** SWITCH(expr, val1, res1, [val2, res2, ...], [default]). */
function SWITCH(expr: unknown, ...rest: unknown[]): unknown {
  const v = asScalar(expr);
  let i = 0;
  for (; i + 1 < rest.length; i += 2) if (asScalar(rest[i]) === v) return asScalar(rest[i + 1]);
  return i < rest.length ? asScalar(rest[i]) : NA; // trailing odd arg = default
}

/** The custom-function map to merge into the parser config. */
const builtins = (new FormulaParser({}) as unknown as { functions: Record<string, (...a: unknown[]) => unknown> }).functions;
const builtinDateValue = builtins.DATEVALUE;

// Excel's pre-2010 statistics names, as the modern function each became (extra trailing args fixed).
// TTEST and ZTEST live in fn-stats.ts with T.TEST and Z.TEST.
const LEGACY_STATS: Record<string, [string, ...unknown[]]> = {
  NORMSDIST: ["NORM.S.DIST", true], NORMSINV: ["NORM.S.INV"], NORMDIST: ["NORM.DIST"], NORMINV: ["NORM.INV"],
  CHIDIST: ["CHISQ.DIST.RT"], CHIINV: ["CHISQ.INV.RT"], CHITEST: ["CHISQ.TEST"], TINV: ["T.INV.2T"],
  FDIST: ["F.DIST.RT"], FINV: ["F.INV.RT"], FTEST: ["F.TEST"], BINOMDIST: ["BINOM.DIST"], CRITBINOM: ["BINOM.INV"],
  EXPONDIST: ["EXPON.DIST"], GAMMADIST: ["GAMMA.DIST"], GAMMAINV: ["GAMMA.INV"], LOGINV: ["LOGNORM.INV"],
  POISSON: ["POISSON.DIST"], WEIBULL: ["WEIBULL.DIST"], CONFIDENCE: ["CONFIDENCE.NORM"],
  COVAR: ["COVARIANCE.P"], BETAINV: ["BETA.INV"],
};

const asScalarArg = (a: unknown): unknown => (a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a);
const omitted = (a: unknown): boolean => a === undefined || !!(a as { omitted?: boolean })?.omitted;

/** A logarithm's argument as a number; a blank is 0. */
const logArg = (x: unknown): number => { const v = asScalar(x); return v == null ? 0 : asNumber(x, NaN); };

/** CONCAT spells booleans as TRUE/FALSE wherever they come from, arrays included. */
const concatArg = (a: unknown): unknown => {
  const up = (v: unknown): unknown => (typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : Array.isArray(v) ? v.map(up) : v);
  const w = a as { value?: unknown };
  return w && typeof w === "object" && "value" in w ? { ...w, value: up(w.value) } : up(a);
};

const MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split(" ");
const FULL_MONTHS = "january february march april may june july august september october november december".split(" ");
const monthOf = (w: string): number => { const l = w.toLowerCase(); const i = FULL_MONTHS.indexOf(l); return i >= 0 ? i + 1 : l === "sept" ? 9 : MONTHS.indexOf(l) + 1; };

/** "1 Jan", "Jan 1, 2001", "1-January-01", "Jan 2001" as a date serial; #VALUE! for anything else. */
function monthNameDate(text: string): unknown {
  const s = text.trim().replace(/\s+\d{1,2}:\d{2}(?::\d{2})?\s*(?:[AP]M)?$/i, "");
  let d: number, mo: number, y: number | undefined;
  let m = /^(\d{1,2})[\s\-/]*([A-Za-z]+)\.?(?:[\s\-/,]+(\d{2}|\d{4}))?$/.exec(s);
  if (m) { d = Number(m[1]); mo = monthOf(m[2]!); y = m[3] ? Number(m[3]) : undefined; }
  else if ((m = /^([A-Za-z]+)\.?[\s\-/]+(\d{1,2})(?:,?[\s\-/]+(\d{2}|\d{4}))?$/.exec(s))) { mo = monthOf(m[1]!); d = Number(m[2]); y = m[3] ? Number(m[3]) : undefined; }
  else if ((m = /^([A-Za-z]+)\.?[\s\-/]+(\d{4})$/.exec(s))) { mo = monthOf(m[1]!); d = 1; y = Number(m[2]); }
  else return VALUE;
  if (mo < 1) return VALUE;
  if (y === undefined) y = new Date().getFullYear();
  else if (y < 100) y += y < 30 ? 2000 : 1900;
  const days = [31, y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mo - 1]!;
  if (d < 1 || d > days || y < 1900 || y > 9999) return VALUE;
  return dateToSerial(y, mo, d);
}

/** AND/OR/XOR on Excel's terms: see where they are registered. */
function logical(name: string) {
  return (...args: unknown[]): unknown => {
    const out: unknown[] = [];
    for (const a of args) {
      if (omitted(a)) { out.push({ value: false, isArray: false }); continue; }
      const w = a as { value?: unknown; isCellRef?: boolean };
      const v = w && typeof w === "object" && "value" in w ? w.value : a;
      if (Array.isArray(v)) out.push({ ...w, value: v.map((r) => (Array.isArray(r) ? r.map((x) => (typeof x === "string" ? null : x)) : r)) });
      else if (w?.isCellRef && typeof v === "string") return VALUE;
      else out.push(a);
    }
    return builtins[name]!(...out);
  };
}

/** x^y with Excel's errors. */
function power(x: unknown, y: unknown): unknown {
  for (const v of [x, y]) if (v instanceof FE) return v;
  const num = (v: unknown) => (v == null ? 0 : typeof v === "boolean" ? Number(v) : typeof v === "string" && v.trim() === "" ? NaN : Number(v));
  const a = num(x), b = num(y);
  if (!Number.isFinite(a) || !Number.isFinite(b)) return VALUE;
  if (a === 0 && b === 0) return NUM;
  if (a === 0 && b < 0) return DIV0;
  const r = Math.pow(a, b);
  return Number.isFinite(r) ? r : NUM;
}

/** A built-in with the listed numeric arguments truncated toward zero first. */
function truncArgs(name: string, at: number[]) {
  const fn = builtins[name]!;
  return (...args: unknown[]): unknown => fn(...args.map((a, i) => {
    if (!at.includes(i) || omitted(a)) return a;
    const v = asScalarArg(a);
    const n = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" ? Number(v) : NaN;
    return Number.isFinite(n) ? { value: Math.trunc(n), isArray: false } : a;
  }));
}

/** SUMX2MY2 and its kin: same-sized arrays (#N/A otherwise), pairs of numbers only, #DIV/0! if none. */
function pairSum(f: (x: number, y: number) => number) {
  return (xs: unknown, ys: unknown): unknown => {
    const a = flat(xs), b = flat(ys);
    if (a.length !== b.length) return NA;
    let s = 0, n = 0;
    for (let i = 0; i < a.length; i++) {
      const x = a[i], y = b[i];
      if (x instanceof FE) return x;
      if (y instanceof FE) return y;
      if (typeof x === "number" && typeof y === "number") { s += f(x, y); n++; }
    }
    return n ? s : DIV0;
  };
}

const truthy = (a: unknown): boolean => { const v = asScalarArg(a); return v === true || (typeof v === "number" && v !== 0) || (typeof v === "string" && v.toUpperCase() === "TRUE"); };

/** Cumulative BETA/T/F distributions on a full-precision incomplete beta; densities stay the library's. */
function preciseDists(): Record<string, (...a: unknown[]) => unknown> {
  const num = (a: unknown) => asNumber(a, NaN);
  const out: Record<string, (...a: unknown[]) => unknown> = {
    "BETA.DIST": (x, a, b, cum, lo, hi) => {
      if (!truthy(cum)) return builtins["BETA.DIST"]!(x, a, b, cum, ...[lo, hi].filter((v) => !omitted(v)));
      const X = num(x), A = num(a), B = num(b), L = omitted(lo) ? 0 : num(lo), H = omitted(hi) ? 1 : num(hi);
      if (![X, A, B, L, H].every(Number.isFinite)) return VALUE;
      if (A <= 0 || B <= 0 || X < L || X > H || L === H) return NUM;
      return incBeta((X - L) / (H - L), A, B);
    },
    "T.DIST": (x, df, cum) => {
      if (!truthy(cum)) return builtins["T.DIST"]!(x, df, cum);
      const X = num(x), D = num(df);
      if (!Number.isFinite(X) || !Number.isFinite(D)) return VALUE;
      if (D < 1) return NUM;
      const tail = tTail(X, D);
      return X >= 0 ? 1 - tail : tail;
    },
    "T.DIST.RT": (x, df) => {
      const X = num(x), D = num(df);
      if (!Number.isFinite(X) || !Number.isFinite(D)) return VALUE;
      if (D < 1) return NUM;
      const tail = tTail(X, D);
      return X >= 0 ? tail : 1 - tail;
    },
    "T.DIST.2T": (x, df) => {
      const X = num(x), D = num(df);
      if (!Number.isFinite(X) || !Number.isFinite(D)) return VALUE;
      if (X < 0 || D < 1) return NUM;
      return 2 * tTail(X, D);
    },
    "F.DIST": (x, a, b, cum) => {
      if (!truthy(cum)) return builtins["F.DIST"]!(x, a, b, cum);
      const X = num(x), A = Math.trunc(num(a)), B = Math.trunc(num(b));
      if (![X, A, B].every(Number.isFinite)) return VALUE;
      if (X < 0 || A < 1 || B < 1) return NUM;
      return fCdf(X, A, B);
    },
    "F.DIST.RT": (x, a, b) => {
      const X = num(x), A = Math.trunc(num(a)), B = Math.trunc(num(b));
      if (![X, A, B].every(Number.isFinite)) return VALUE;
      if (X < 0 || A < 1 || B < 1) return NUM;
      return fRight(X, A, B);
    },
  };
  return out;
}
const PRECISE = preciseDists();
/** A distribution function: the precise version when there is one, else the library's. */
const distFn = (name: string): ((...a: unknown[]) => unknown) => PRECISE[name] ?? builtins[name]!;

/** Polish an inverse distribution's estimate x0 so that cdf(x) = p to full precision (secant steps). */
function refineInverse(cdf: (x: number) => unknown, p: number, x0: unknown): unknown {
  if (typeof x0 !== "number" || !Number.isFinite(x0) || !Number.isFinite(p)) return x0;
  const f = (x: number): number => { const v = cdf(x); return typeof v === "number" ? v - p : NaN; };
  let a = x0, fa = f(a);
  if (!Number.isFinite(fa)) return x0;
  let best = a, bestF = Math.abs(fa);
  let b = a === 0 ? 1e-9 : a * (1 + 1e-7), fb = f(b);
  for (let i = 0; i < 50 && Number.isFinite(fb) && fb !== fa; i++) {
    if (Math.abs(fb) < bestF) { best = b; bestF = Math.abs(fb); }
    if (fb === 0) break;
    const c = b - (fb * (b - a)) / (fb - fa);
    if (!Number.isFinite(c) || c === b) break;
    a = b; fa = fb; b = c; fb = f(b);
  }
  if (Number.isFinite(fb) && Math.abs(fb) < bestF) best = b;
  return best;
}

/** The inverse distributions, refined against their own CDFs (the library's estimates stop near 1e-9). */
function preciseInverses(): Record<string, (...a: unknown[]) => unknown> {
  const w = (v: unknown) => ({ value: v, isArray: false });
  const T = true;
  const inv = (name: string, cdf: string, cdfExtra: unknown[] = []) => (pArg: unknown, ...rest: unknown[]): unknown => {
    const x0 = builtins[name]!(pArg, ...rest);
    const p = asNumber(pArg, NaN);
    return refineInverse((x) => distFn(cdf)(w(x), ...rest, ...cdfExtra.map(w)), p, x0);
  };
  return {
    "T.INV": inv("T.INV", "T.DIST", [T]),
    "T.INV.2T": inv("T.INV.2T", "T.DIST.2T"),
    "CHISQ.INV": inv("CHISQ.INV", "CHISQ.DIST", [T]),
    "CHISQ.INV.RT": inv("CHISQ.INV.RT", "CHISQ.DIST.RT"),
    "F.INV": inv("F.INV", "F.DIST", [T]),
    "F.INV.RT": inv("F.INV.RT", "F.DIST.RT"),
    "GAMMA.INV": inv("GAMMA.INV", "GAMMA.DIST", [T]),
    // BETA.INV(p, a, b, [A], [B]): the CDF takes its cumulative flag before the bounds.
    "BETA.INV": (pArg: unknown, a: unknown, b: unknown, lo?: unknown, hi?: unknown): unknown => {
      const bounds = [lo, hi].filter((x) => !omitted(x));
      const x0 = builtins["BETA.INV"]!(pArg, a, b, ...bounds);
      return refineInverse((x) => distFn("BETA.DIST")(w(x), a, b, w(true), ...bounds), asNumber(pArg, NaN), x0);
    },
  };
}

/** F.TEST: two-tailed, so twice the smaller tail of the variance ratio. */
function fTest(a: unknown, b: unknown): unknown {
  const x = nums(a), y = nums(b);
  if (x.length < 2 || y.length < 2) return DIV0;
  const vr = (v: number[]) => { const m = v.reduce((s, z) => s + z, 0) / v.length; return v.reduce((s, z) => s + (z - m) ** 2, 0) / (v.length - 1); };
  const v1 = vr(x), v2 = vr(y);
  if (v1 === 0 || v2 === 0) return DIV0;
  const right = distFn("F.DIST.RT")({ value: v1 / v2, isArray: false }, { value: x.length - 1, isArray: false }, { value: y.length - 1, isArray: false });
  return typeof right === "number" ? 2 * Math.min(right, 1 - right) : right;
}

/** A statistic's numbers: ranges give their numbers; a typed TRUE, 2 or "3" counts; typed other text is #VALUE!. */
export function statNums(args: unknown[]): number[] | unknown {
  const out: number[] = [];
  for (const a of args) {
    const w = a as { value?: unknown; isRangeRef?: boolean; isCellRef?: boolean; omitted?: boolean } | null;
    const direct = w && typeof w === "object" && "value" in w && !w.isRangeRef && !w.isCellRef && !Array.isArray(w.value);
    if (!direct) { out.push(...nums(a)); continue; }
    if (w!.omitted) continue;
    const v = w!.value;
    if (v instanceof FE) return v;
    if (typeof v === "number") out.push(v);
    else if (typeof v === "boolean") out.push(v ? 1 : 0);
    else if (typeof v === "string") { const n = Number(v); if (v.trim() === "" || !Number.isFinite(n)) return VALUE; out.push(n); }
  }
  return out;
}

/** PERCENTRANK.INC/EXC: x's interpolated rank in the data, truncated to `sig` digits (3 by default). */
function percentRank(data: unknown, xArg: unknown, sigArg: unknown, exc: boolean): unknown {
  const v = nums(data).sort((a, b) => a - b), x = asNumber(xArg, 0);
  const sig = sigArg === undefined || (sigArg as { omitted?: boolean })?.omitted ? 3 : Math.trunc(asNumber(sigArg, 0));
  if (!v.length) return NUM;
  if (!Number.isFinite(x) || sig < 1) return sig < 1 ? NUM : VALUE;
  if (x < v[0]! || x > v[v.length - 1]!) return NA;
  let below = 0;
  while (below < v.length && v[below]! < x) below++;
  let pos = below; // 0-based position of x among the sorted values, interpolated when it falls between two
  if (v[below] !== x) { // between two values: interpolate between their own ranks (duplicates share the lowest)
    const lo = v[below - 1]!, loRank = v.indexOf(lo);
    pos = loRank + ((x - lo) / (v[below]! - lo)) * (below - loRank);
  }
  const r = exc ? (pos + 1) / (v.length + 1) : v.length === 1 ? 1 : pos / (v.length - 1);
  const f = 10 ** sig;
  return Math.floor(Number((r * f).toPrecision(15))) / f;
}

/** The legacy statistics functions, built on the parser's modern ones. */
function legacyStats(): Record<string, (...a: unknown[]) => unknown> {
  const fixed = (v: unknown) => ({ value: v, isArray: false });
  const call = (name: string, args: unknown[]): unknown => (PRECISE[name] ?? preciseInverses()[name] ?? builtins[name] ?? (() => NA))(...args);
  const out: Record<string, (...a: unknown[]) => unknown> = {};
  for (const [old, [name, ...extra]] of Object.entries(LEGACY_STATS)) out[old] = (...a) => call(name, [...a, ...extra.map(fixed)]);
  // TDIST(x, df, tails): the right tail, or both; a negative x is #NUM!.
  out.TDIST = (x, df, tails) => {
    if (asNumber(x, 0) < 0) return NUM;
    const k = Math.trunc(asNumber(tails, 0));
    return k === 1 ? call("T.DIST.RT", [x, df]) : k === 2 ? call("T.DIST.2T", [x, df]) : NUM;
  };
  // BETADIST(x, a, b, [A], [B]) is cumulative; the bounds move after the cumulative flag.
  out.BETADIST = (x, a, b, lo, hi) => call("BETA.DIST", [x, a, b, fixed(true), ...(lo ? [lo] : []), ...(hi ? [hi] : [])]);
  out.PERCENTRANK = (d, x, s) => percentRank(d, x, s, false);
  out.FINV = (p, a, b) => (preciseInverses()["F.INV.RT"]!)(p, a, b);
  out.TINV = (p, df) => (preciseInverses()["T.INV.2T"]!)(p, df);
  out.CHIINV = (p, df) => (preciseInverses()["CHISQ.INV.RT"]!)(p, df);
  out.BETAINV = (p, a, b, lo, hi) => (preciseInverses()["BETA.INV"]!)(p, a, b, lo, hi);
  out.GAMMAINV = (p, a, b) => (preciseInverses()["GAMMA.INV"]!)(p, a, b);
  out["PERCENTRANK.INC"] = out.PERCENTRANK;
  out["PERCENTRANK.EXC"] = (d, x, s) => percentRank(d, x, s, true);
  out.HYPGEOMDIST = (s, n, S, N) => call("HYPGEOM.DIST", [s, n, S, N, fixed(false)]);
  out.LOGNORMDIST = (x, m, sd) => call("LOGNORM.DIST", [x, m, sd, fixed(true)]);
  out.NEGBINOMDIST = (f, s, pr) => call("NEGBINOM.DIST", [f, s, pr, fixed(false)]);
  return out;
}

/** Excel FLOOR: a positive number with a negative significance is #NUM!. */
function excelFloor(n: unknown, sig: unknown): unknown {
  const x = asNumber(n, 0), s = sig === undefined ? 1 : asNumber(sig, 0);
  if (!Number.isFinite(x) || !Number.isFinite(s)) return VALUE;
  if (x === 0) return 0;
  if (s === 0) return DIV0;
  if (x > 0 && s < 0) return NUM;
  const q = Number((x / s).toPrecision(15));
  return (x < 0 && s > 0 ? Math.floor(q) : Math.trunc(q)) * s;
}

/** LibreOffice's ODF FLOOR/CEILING: the significance takes the number's sign; mode 0 floors/ceils on the signed value. */
function odfRound(n: unknown, sig: unknown, mode: unknown, up: boolean): unknown {
  const x = asNumber(n, 0);
  let s = sig === undefined || (sig as { omitted?: boolean })?.omitted ? (x < 0 ? -1 : 1) : asNumber(sig, 0);
  const abs = mode !== undefined && asNumber(mode, 0) !== 0;
  if (!Number.isFinite(x) || !Number.isFinite(s)) return VALUE;
  if (x === 0 || s === 0) return 0;
  if (x * s < 0) s = -s;
  const q = Number((x / s).toPrecision(15));
  const towardZeroSide = !abs && x < 0;
  return (up ? (towardZeroSide ? Math.floor(q) : Math.ceil(q)) : (towardZeroSide ? Math.ceil(q) : Math.floor(q))) * s;
}

/** Date parts as Excel's functions see them: serial 0 is 1900-01-00, 60 is 1900-02-29. */
export function excelParts(serial: number): { y: number; mo: number; d: number } | null {
  const n = Math.floor(serial);
  if (n === 0) return { y: 1900, mo: 1, d: 0 };
  if (n === 60) return { y: 1900, mo: 2, d: 29 };
  return serialToParts(n);
}

/** A date argument as a serial (date text is parsed), or the error to return. */
export function toSerial(date: unknown): unknown {
  const v = asScalar(date);
  if (v instanceof FE) return v;
  const serial = typeof v === "string" ? parseDateInput(v, regional().dayOrder)?.serial ?? (v.trim() === "" ? NaN : Number(v)) : v == null ? 0 : Number(v);
  if (!Number.isFinite(serial)) return VALUE;
  return serial < 0 ? NUM : serial;
}

/** Whether every section of a number format carries a condition and none holds for `n`: Excel then
    shows the number in General ("[<10]0 \"Wow\"" on 10 gives "10"). */
function noConditionMatches(fmt: string, n: number): boolean {
  const sections = fmt.match(/(?:"[^"]*"|\\.|\[[^\]]*\]|[^;"\\[])+/g) ?? [];
  if (!sections.length) return false;
  for (const s of sections) {
    const m = /\[(<=|>=|<>|<|>|=)\s*(-?\d*\.?\d+(?:[eE][-+]?\d+)?)\]/.exec(s);
    if (!m) return false;
    const k = Number(m[2]);
    const ok = { "<": n < k, ">": n > k, "=": n === k, "<=": n <= k, ">=": n >= k, "<>": n !== k }[m[1] as "<"];
    if (ok) return false;
  }
  return true;
}

/** The seconds into the day of a date-time, rounded to the nearest second, through `pick`. */
function timePart(date: unknown, pick: (secs: number) => number): unknown {
  const serial = toSerial(date);
  if (typeof serial !== "number") return serial;
  return pick(Math.round((serial - Math.floor(serial)) * 86400) % 86400);
}

function withParts(date: unknown, pick: (p: { y: number; mo: number; d: number }) => number): unknown {
  const serial = toSerial(date);
  if (typeof serial !== "number") return serial;
  const p = excelParts(serial);
  return p ? pick(p) : NUM;
}

/** ISO week: Monday starts the week and the week's Thursday decides its year. */
function isoWeek(serial: number): unknown {
  const n = Math.floor(serial);
  const thursday = n - (((n + 5) % 7) + 1) + 4;
  if (thursday < 1) return 52; // late December 1899 (and serial 0)
  const parts = serialToParts(thursday);
  if (!parts) return NUM;
  return Math.floor((thursday - dateToSerial(parts.y, 1, 1)) / 7) + 1;
}

/** GCD/LCM over every number in every argument; negatives are #NUM!. */
function gcdLcm(args: unknown[], lcm: boolean): unknown {
  for (const a of args) { const s = asScalar(a); if (s instanceof FE) return s; }
  const vs = args.flatMap((a) => { const s = asScalar(a); return typeof s === "string" && s !== "" ? [Number(s)] : nums(a); }).map(Math.trunc);
  if (vs.some((v) => !Number.isFinite(v))) return VALUE;
  if (vs.some((v) => v < 0)) return NUM;
  const g = (a: number, b: number): number => (b ? g(b, a % b) : a);
  if (lcm) return vs.reduce((a, b) => (a === 0 || b === 0 ? 0 : (a / g(a, b)) * b), 1);
  return vs.reduce((a, b) => g(a, b), 0);
}

/** ROUNDUP/ROUNDDOWN on the 15-digit value Excel shows, away from or towards zero. */
function roundAway(number: unknown, digits: unknown, step: (x: number) => number): unknown {
  const v = asScalar(number), d = asScalar(digits);
  if (v instanceof FE) return v;
  if (d instanceof FE) return d;
  const x = v == null || v === "" ? 0 : Number(v), n = d == null || d === "" ? 0 : Math.trunc(Number(d));
  if (!Number.isFinite(x) || !Number.isFinite(n)) return VALUE;
  const scaled = Number((Math.abs(x) * 10 ** n).toPrecision(15));
  const r = step(scaled) / 10 ** n;
  return x < 0 ? -r : r;
}

/** LibreOffice's own spellings and semantics, reached only through odfNamesForCalc on .ods formulas. */
export function odfFunctions(): Record<string, (...args: unknown[]) => unknown> {
  return {
    // ODF FLOOR/CEILING: a negative rounds away from zero (FLOOR) or toward it (CEILING) unless mode is set.
    "FLOOR.ODF": (n: unknown, sig: unknown, mode: unknown) => odfRound(n, sig, mode, false),
    "CEILING.ODF": (n: unknown, sig: unknown, mode: unknown) => odfRound(n, sig, mode, true),
    // ODF FDIST(x; r1; r2; [cumulative=TRUE]) and FINV are F.DIST/F.INV; LO's CHISQDIST/CHISQINV likewise.
    "FDIST.ODF": (x: unknown, a: unknown, b: unknown, c: unknown) => builtins["F.DIST"]!(x, a, b, omitted(c) ? { value: true, isArray: false } : c),
    "FINV.ODF": (p: unknown, a: unknown, b: unknown) => preciseInverses()["F.INV"]!(p, a, b),
    CHISQDIST: (x: unknown, df: unknown, c: unknown) => builtins["CHISQ.DIST"]!(x, df, omitted(c) ? { value: true, isArray: false } : c),
    CHISQINV: (p: unknown, df: unknown) => preciseInverses()["CHISQ.INV"]!(p, df),
    "FLOOR.XCL": (n: unknown, sig: unknown) => excelFloor(n, sig),
    "CEILING.XCL": (n: unknown, sig: unknown) => (builtins.CEILING as (a: unknown, b: unknown) => unknown)(n, sig),
  };
}

export function extraFunctions(): Record<string, (...args: unknown[]) => unknown> {
  // IF: the library never dereferences its condition, so `IF(A1,x,y)` always took the true
  // branch. See if-fn.ts.
  const IF = makeIf();
  const statAgg = (fn: (v: number[]) => unknown) => (...args: unknown[]): unknown => { const v = statNums(args); return Array.isArray(v) ? fn(v) : v; };
  const modeOf = statAgg((v) => { const c = new Map<number, number>(); for (const n of v) c.set(n, (c.get(n) ?? 0) + 1); let best: number | null = null, bc = 1; for (const n of v) { const k = c.get(n)!; if (k > bc) { bc = k; best = n; } } return best ?? NA; });
  const notLiteralText = (a: unknown): boolean => { const w = a as { value?: unknown; isCellRef?: boolean; isRangeRef?: boolean }; return !(w && typeof w === "object" && !w.isCellRef && !w.isRangeRef && typeof w.value === "string"); };
  const sortedAgg = (fn: (v: number[], k: number) => unknown) => (a: unknown, k: unknown): unknown => {
    const kv = asScalarArg(k);
    if (kv instanceof FE) return kv;
    if (typeof kv === "string" && !Number.isFinite(Number(kv))) return VALUE; // PERCENTILE(r,"AA")
    return fn(nums(a).sort((x, y) => x - y), asNumber(k, 0));
  };
  // SUMIFS/AVERAGEIFS/MAXIFS/MINIFS take the value range first, then (range, criteria) pairs.
  // A criterion given as an array ({"a","b"}) runs once per item and answers an array, as in Excel.
  const liftCriteria = (pairs: unknown[], one: (pairs: unknown[]) => unknown): unknown => {
    const k = pairs.findIndex((p, i) => i % 2 === 1 && flat(p).length > 1);
    if (k < 0) return one(pairs);
    return asMatrix(pairs[k]).map((row) => row.map((crit) => liftCriteria(pairs.map((p, i) => (i === k ? crit : p)), one)));
  };
  const overPairs = (fn: (picked: number[]) => unknown) => (valueRange: unknown, ...allPairs: unknown[]): unknown => rangeError(valueRange, ...allPairs.filter((_, i) => i % 2 === 0)) ?? liftCriteria(allPairs, (pairs) => {
    const idx = matchingIndices(pairs);
    if (!idx) return VALUE;
    const vals = flat(valueRange);
    const picked: number[] = [];
    for (const i of idx) { const v = vals[i]; if (typeof v === "number" && Number.isFinite(v)) picked.push(v); }
    return fn(picked);
  });
  return {
    ...legacyStats(),
    ...preciseInverses(),
    ...PRECISE,
    // CONFIDENCE.T: the t-based half-width, on the precise T.INV.2T.
    // TIME wraps past 24 hours; a negative total is #NUM!.
    TIME: (h: unknown, m: unknown, s: unknown) => {
      const [H, M, S] = [h, m, s].map((x) => Math.trunc(asNumber(x, NaN)));
      if (![H, M, S].every(Number.isFinite)) return VALUE;
      if (H! > 32767 || M! > 32767 || S! > 32767) return NUM;
      const total = H! * 3600 + M! * 60 + S!;
      return total < 0 ? NUM : (total % 86400) / 86400;
    },
    // An empty argument is FALSE: AND(,TRUE) is FALSE. Text in a range is passed over; text in a
    // single referenced cell is #VALUE!.
    AND: logical("AND"), OR: logical("OR"), XOR: logical("XOR"),
    CONCAT: (...a: unknown[]) => builtins.CONCAT!(...a.map(concatArg)),
    // A negative number to a fractional power is #NUM!, 0 to a negative one #DIV/0!.
    POWER: (a: unknown, b: unknown) => power(asScalarArg(a), asScalarArg(b)),
    // Digit and length counts are truncated: ROUND(x,1.9) rounds to 1 place, RIGHT(s,2.99) takes 2.
    ROUND: truncArgs("ROUND", [1]),
    LEFT: truncArgs("LEFT", [1]), RIGHT: truncArgs("RIGHT", [1]), MID: truncArgs("MID", [1, 2]),
    SUMX2MY2: pairSum((x, y) => x * x - y * y), SUMX2PY2: pairSum((x, y) => x * x + y * y), SUMXMY2: pairSum((x, y) => (x - y) ** 2),
    // HOUR, MINUTE, SECOND read the time rounded to the nearest second, so 18:37:59.9999 is 18:38.
    HOUR: (d: unknown) => timePart(d, (s) => Math.floor(s / 3600)),
    MINUTE: (d: unknown) => timePart(d, (s) => Math.floor(s / 60) % 60),
    SECOND: (d: unknown) => timePart(d, (s) => s % 60),
    // Logarithms of zero (a blank too) or a negative are #NUM!.
    LN: (x: unknown) => { const v = logArg(x); return !Number.isFinite(v) ? VALUE : v <= 0 ? NUM : Math.log(v); },
    LOG10: (x: unknown) => { const v = logArg(x); return !Number.isFinite(v) ? VALUE : v <= 0 ? NUM : Math.log10(v); },
    LOG: (x: unknown, b: unknown) => {
      const v = logArg(x), base = omitted(b) ? 10 : logArg(b);
      if (!Number.isFinite(v) || !Number.isFinite(base)) return VALUE;
      if (v <= 0 || base <= 0) return NUM;
      return base === 1 ? DIV0 : Math.log(v) / Math.log(base);
    },
    // REPLACE: a start below 1 or a negative length is #VALUE!.
    REPLACE: (old: unknown, start: unknown, len: unknown, neu: unknown) => {
      const s = Math.trunc(asNumber(start, NaN)), n = Math.trunc(asNumber(len, NaN));
      if (!Number.isFinite(s) || !Number.isFinite(n) || s < 1 || n < 0) return VALUE;
      const o = text(asScalar(old));
      return o.slice(0, s - 1) + text(asScalar(neu)) + o.slice(s - 1 + n);
    },
    // ISBLANK: only an empty cell; a formula's "" is text.
    ISBLANK: (a: unknown) => { const v = asScalarArg(a); return v === null || v === undefined; },
    "CONFIDENCE.T": (alpha: unknown, sd: unknown, size: unknown) => {
      const a = asNumber(alpha, NaN), s = asNumber(sd, NaN), n = Math.trunc(asNumber(size, NaN));
      if (![a, s, n].every(Number.isFinite)) return VALUE;
      if (a <= 0 || a >= 1 || s <= 0 || n < 1) return NUM;
      if (n === 1) return DIV0;
      const t = preciseInverses()["T.INV.2T"]!({ value: a, isArray: false }, { value: n - 1, isArray: false });
      return typeof t === "number" ? (t * s) / Math.sqrt(n) : t;
    },
    "F.TEST": fTest,
    FTEST: fTest,
    // PRODUCT of nothing numeric is 0, not the empty product 1.
    PRODUCT: (...a: unknown[]) => {
      const counted = a.some((x) => nums(x).length > 0 || (!omitted(x) && !Array.isArray(asScalarArg(x)) && typeof asScalarArg(x) === "string" && Number.isFinite(Number(asScalarArg(x))) && String(asScalarArg(x)).trim() !== ""));
      return counted ? builtins.PRODUCT!(...a) : 0;
    },
    // ADDRESS: an omitted A1 flag is TRUE, not FALSE. A "[Book]Sheet" name is written unquoted.
    ADDRESS: (r: unknown, c: unknown, abs: unknown, a1: unknown, sheet: unknown) => {
      const sv = sheet === undefined || omitted(sheet) ? undefined : asScalar(sheet);
      const book = typeof sv === "string" && /^\[[^\]]+\]\w+$/.test(sv);
      const out = builtins.ADDRESS!(r, c, ...(omitted(abs) ? [{ value: 1, isArray: false }] : [abs]), omitted(a1) ? { value: true, isArray: false } : a1, ...(sheet === undefined || book ? [] : [sheet]));
      return book && typeof out === "string" ? `${sv}!${out}` : out;
    },
    IF: (...args: unknown[]) => IF(args[0], args[1], args[2], args[3]),
    // FIXED(n, decimals, no_commas): negative decimals round left of the point; 0 shows no point.
    FIXED: (n: unknown, d: unknown, noCommas: unknown) => {
      const v = asScalar(n), dv = omitted(d) ? 2 : asScalar(d), nc = omitted(noCommas) ? false : asScalar(noCommas);
      for (const x of [v, dv, nc]) if (x instanceof (FE as unknown as new () => object)) return x;
      const num = Number(v === "" || v == null ? 0 : v), dec = Math.trunc(Number(dv ?? 2));
      if (!Number.isFinite(num) || !Number.isFinite(dec) || typeof v === "boolean" || dec > 127) return VALUE;
      if (typeof nc === "string" && !/^(TRUE|FALSE)$/i.test(nc) && !Number.isFinite(Number(nc))) return VALUE;
      const f = 10 ** dec;
      const r = Math.round(Math.abs(num) * f) / f;
      let [int, frac] = r.toFixed(Math.max(0, dec)).split(".");
      if (!truthy(nc)) int = int!.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
      return (num < 0 && r !== 0 ? "-" : "") + int + (frac ? "." + frac : "");
    },
    // TEXT keeps booleans and non-numeric text: TEXT(TRUE,"0") is "TRUE", TEXT("hi","-@-") is "-hi-".
    TEXT: (value: unknown, format: unknown) => {
      const v = asScalar(value), f = asScalar(format);
      if (v instanceof (FE as unknown as new () => object)) return v;
      if (f instanceof (FE as unknown as new () => object)) return f;
      let fmt = f == null ? "" : String(f);
      if (!(typeof v === "boolean") && /\[[<>=]/.test(fmt) && Number.isFinite(Number(v ?? 0)) && noConditionMatches(fmt, Number(v ?? 0))) fmt = "General";
      const keep = typeof v === "boolean" || (typeof v === "string" && (v.trim() === "" || !Number.isFinite(Number(v))));
      try {
        return (FormulaParser.SSF.format as (f: string, v: unknown) => string)(fmt, keep ? v : v == null ? 0 : excelDigits(Number(v)));
      } catch {
        return VALUE;
      }
    },
    // Excel trims to 15 significant digits first, so 4158000.0000000005 rounds up to 4158000.
    ROUNDUP: (number: unknown, digits: unknown) => roundAway(number, digits, Math.ceil),
    ROUNDDOWN: (number: unknown, digits: unknown) => roundAway(number, digits, Math.floor),
    // Ten hex digits hold -2^39..2^39-1; beyond that Excel says #NUM!.
    DEC2HEX: (n: unknown, places: unknown) => {
      const x = asNumber(n, 0);
      if (Number.isFinite(x) && (x < -549755813888 || x > 549755813887)) return NUM;
      return (builtins.DEC2HEX as (...a: unknown[]) => unknown)(n, places);
    },
    // The count is truncated: REPT("*",9.99) is nine stars.
    REPT: (s: unknown, times: unknown) => {
      const v = asScalar(s), n = Math.trunc(asNumber(times, 0));
      if (v instanceof FE) return v;
      if (!Number.isFinite(n)) return VALUE;
      const str = v == null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v);
      if (n < 0 || str.length * n > 32767) return VALUE;
      return str.repeat(n);
    },
    TRUNC: (number: unknown, digits: unknown) => roundAway(number, digits ?? 0, Math.floor),
    // Excel trims spaces only, and collapses inner runs to one.
    TRIM: (s: unknown) => {
      const v = asScalar(s);
      if (v instanceof FE) return v;
      return (v == null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v)).replace(/^ +| +$/g, "").replace(/ {2,}/g, " ");
    },
    GCD: (...args: unknown[]) => gcdLcm(args, false),
    LCM: (...args: unknown[]) => gcdLcm(args, true),
    QUOTIENT: (a: unknown, b: unknown) => {
      const x = asNumber(a, 0), y = asNumber(b, 0);
      if (!Number.isFinite(x) || !Number.isFinite(y)) return VALUE;
      return y === 0 ? DIV0 : Math.trunc(x / y);
    },
    FLOOR: excelFloor,
    // Serial 0 is 1900-01-00 and 60 the fake 1900-02-29, as Excel shows them.
    YEAR: (d: unknown) => withParts(d, (p) => p.y),
    MONTH: (d: unknown) => withParts(d, (p) => p.mo),
    DAY: (d: unknown) => withParts(d, (p) => p.d),
    // Day overflow counts in Excel's calendar, so DATE(1900,1,61) is the fake leap day.
    DATE: (y: unknown, m: unknown, d: unknown) => {
      for (const a of [y, m, d]) { const v = asScalar(a); if (v instanceof FE) return v; if (typeof v === "string" && !Number.isFinite(Number(v))) return VALUE; }
      let yy = Math.trunc(asNumber(y, 0)), mm = Math.trunc(asNumber(m, 0));
      const dd = Math.trunc(asNumber(d, 0));
      if (![yy, mm, dd].every(Number.isFinite)) return VALUE;
      if (yy < 1900) yy += 1900;
      yy += Math.floor((mm - 1) / 12); mm = ((((mm - 1) % 12) + 12) % 12) + 1;
      if (yy < 1900 || yy > 9999) return NUM;
      const serial = dateToSerial(yy, mm, 1) + dd - 1;
      return serial < 0 || serial > 2958465 ? NUM : serial;
    },
    // WEEKNUM types: 1/17 Sunday, 2/11 Monday, 12-16 Tuesday..Saturday, 21 ISO.
    WEEKNUM: (date: unknown, type: unknown) => {
      const s = toSerial(date);
      if (typeof s !== "number") return s;
      const serial = Math.floor(s);
      const t = type === undefined || type === null ? 1 : Math.trunc(asNumber(type, 1));
      if (t === 21) return isoWeek(serial);
      const start = t === 1 || t === 17 ? 0 : t === 2 || t === 11 ? 1 : t >= 12 && t <= 16 ? t - 10 : -1;
      if (start < 0) return NUM;
      const y = excelParts(serial)?.y;
      if (y == null) return NUM;
      const jan1 = y === 1900 ? 1 : dateToSerial(y, 1, 1);
      const dowJan1 = (((jan1 - 1) % 7) + 7) % 7; // 0 = Sunday, as serial 1 is in Excel
      return Math.floor((serial - jan1 + ((dowJan1 - start + 7) % 7)) / 7) + 1;
    },
    SUMIF: sumIf(false) as (...a: unknown[]) => unknown,
    AVERAGEIF: sumIf(true) as (...a: unknown[]) => unknown,
    COUNTIF: (range: unknown, crit: unknown) => rangeError(range) ?? liftCriteria([range, crit], (p) => matchingIndices(p)?.length ?? VALUE),
    // ISO week: Monday starts the week, from the serial itself (the library counts Sunday as day 0).
    ISOWEEKNUM: (date: unknown) => {
      const serial = toSerial(date);
      return typeof serial === "number" ? isoWeek(serial) : serial;
    },
    // DATEVALUE("1/1/30") is 1930 in Excel, which reads a two-digit year from 30 as 19xx.
    DATEVALUE: (text: unknown) => {
      const v = asScalar(text);
      if (typeof v !== "string") return VALUE;
      const p = parseDateInput(v, regional().dayOrder);
      if (p && !p.timeOnly) return Math.floor(p.serial);
      // Words: only English month names, as Excel reads them; the library's reader took any word.
      if (/[A-Za-z]/.test(v)) return monthNameDate(v);
      return builtinDateValue ? builtinDateValue(text) : VALUE;
    },
    // lookup
    MATCH: (a, b, c) => MATCH(a, b, c),
    VLOOKUP: tableLookup(true),
    HLOOKUP: tableLookup(false),
    XMATCH: (a, b, c, d) => XMATCH(a, b, c, d),
    XLOOKUP: (a, b, c, d, e, f) => XLOOKUP(a, b, c, d, e, f),
    // CHOOSE is on the parser's needs-context list, so its args arrive shifted by one.
    CHOOSE: (...args: unknown[]) => { const [a, ...rest] = dropContext(args); return CHOOSE(a, ...rest); },
    // multi-criteria aggregates
    SUMIFS: overPairs((v) => v.reduce((a, b) => a + b, 0)),
    AVERAGEIFS: overPairs((v) => (v.length ? v.reduce((a, b) => a + b, 0) / v.length : DIV0)),
    MAXIFS: overPairs((v) => (v.length ? Math.max(...v) : 0)),
    MINIFS: overPairs((v) => (v.length ? Math.min(...v) : 0)),
    COUNTIFS: (...pairs: unknown[]) => rangeError(...pairs.filter((_, i) => i % 2 === 0)) ?? liftCriteria(pairs, (p) => matchingIndices(p)?.length ?? VALUE),
    // statistics
    MEDIAN: statAgg((v) => { if (!v.length) return NUM; const s = [...v].sort((a, b) => a - b); const m = s.length >> 1; return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2; }),
    AVEDEV: statAgg((v) => { if (!v.length) return NUM; const m = v.reduce((s, x) => s + x, 0) / v.length; return v.reduce((s, x) => s + Math.abs(x - m), 0) / v.length; }),
    DEVSQ: statAgg((v) => { if (!v.length) return NUM; const m = v.reduce((s, x) => s + x, 0) / v.length; return v.reduce((s, x) => s + (x - m) ** 2, 0); }),
    // MODE passes over text typed straight into its arguments: MODE(1,"1",2) has no repeat.
    MODE: (...a: unknown[]) => modeOf(...a.filter(notLiteralText)),
    "MODE.SNGL": (...a: unknown[]) => modeOf(...a.filter(notLiteralText)),
    STDEV: statAgg((v) => { const q = variance(v, true); return typeof q === "number" ? Math.sqrt(q) : q; }),
    "STDEV.S": statAgg((v) => { const q = variance(v, true); return typeof q === "number" ? Math.sqrt(q) : q; }),
    STDEVP: statAgg((v) => { const q = variance(v, false); return typeof q === "number" ? Math.sqrt(q) : q; }),
    "STDEV.P": statAgg((v) => { const q = variance(v, false); return typeof q === "number" ? Math.sqrt(q) : q; }),
    VAR: statAgg((v) => variance(v, true)), "VAR.S": statAgg((v) => variance(v, true)),
    VARP: statAgg((v) => variance(v, false)), "VAR.P": statAgg((v) => variance(v, false)),
    LARGE: sortedAgg((v, k) => (k >= 1 && k <= v.length ? v[v.length - Math.trunc(k)]! : NUM)),
    SMALL: sortedAgg((v, k) => (k >= 1 && k <= v.length ? v[Math.trunc(k) - 1]! : NUM)),
    PERCENTILE: sortedAgg((v, k) => percentileOf(v, k)),
    "PERCENTILE.INC": sortedAgg((v, k) => percentileOf(v, k)),
    QUARTILE: sortedAgg((v, q) => (q >= 0 && q <= 4 ? percentileOf(v, q / 4) : NUM)),
    "QUARTILE.INC": sortedAgg((v, q) => (q >= 0 && q <= 4 ? percentileOf(v, q / 4) : NUM)),
    RANK: (n: unknown, ref: unknown, order?: unknown) => {
      const v = asNumber(n, NaN), arr = nums(ref);
      const nv = asScalarArg(n);
      if (!Number.isFinite(v)) return nv instanceof FE ? nv : VALUE;
      if (!arr.includes(v)) return NA;
      const asc = asNumber(order, 0) !== 0;
      return arr.filter((x) => (asc ? x < v : x > v)).length + 1;
    },
    "RANK.EQ": (n: unknown, ref: unknown, order?: unknown) => {
      const v = asNumber(n, NaN), arr = nums(ref);
      const nv = asScalarArg(n);
      if (!Number.isFinite(v)) return nv instanceof FE ? nv : VALUE;
      if (!arr.includes(v)) return NA;
      const asc = asNumber(order, 0) !== 0;
      return arr.filter((x) => (asc ? x < v : x > v)).length + 1;
    },
    COUNTBLANK: (...args: unknown[]) => args.flatMap(flat).filter((v) => v == null || v === "").length,
    // text
    UPPER: (t: unknown) => text(asScalar(t)).toUpperCase(),
    SUBSTITUTE: (a, b, c, d) => SUBSTITUTE(a, b, c, d),
    TEXTJOIN: (a, b, ...rest) => TEXTJOIN(a, b, ...rest),
    // VALUE("") is #VALUE! in Excel; an empty cell (null) is 0.
    VALUE: (t: unknown) => { const raw = asScalar(t); if (raw === "") return VALUE; const s = text(raw).trim().replace(/,/g, ""); if (s === "") return 0; const n = Number(s.endsWith("%") ? s.slice(0, -1) : s); return Number.isFinite(n) ? (s.endsWith("%") ? n / 100 : n) : VALUE; },
    // Excel's SEARCH is case-INsensitive (FIND is the case-sensitive one); the library's is not.
    SEARCH: (needle: unknown, hay: unknown, start?: unknown) => {
      const n = text(asScalar(needle)).toLowerCase(), h = text(asScalar(hay)).toLowerCase();
      const from = Math.max(1, Math.trunc(asNumber(start, 1)));
      if (from > h.length + 1) return VALUE;
      // SEARCH also honours the * and ? wildcards.
      if (/[*?]/.test(n)) {
        const rx = new RegExp(n.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, "."), "i");
        const m = rx.exec(h.slice(from - 1));
        return m ? m.index + from : VALUE;
      }
      const i = h.indexOf(n, from - 1);
      return i < 0 ? VALUE : i + 1;
    },
    // TEXTSPLIT / TEXTBEFORE / TEXTAFTER (Excel 365 text splitting).
    TEXTSPLIT: (t: unknown, colDelim: unknown, rowDelim: unknown, ignoreEmpty?: unknown) => {
      const s = text(asScalar(t));
      const cds = flat(colDelim).map(text).filter((d) => d !== "");
      const rds = rowDelim === undefined ? [] : flat(rowDelim).map(text).filter((d) => d !== "");
      const skip = !!asScalar(ignoreEmpty);
      const split = (str: string, ds: string[]): string[] => {
        if (!ds.length) return [str];
        const rx = new RegExp(ds.map((d) => d.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"));
        return str.split(new RegExp(rx, "g"));
      };
      const rows = rds.length ? split(s, rds) : [s];
      const out = rows.filter((r) => !skip || r !== "").map((r) => split(r, cds).filter((c) => !skip || c !== ""));
      const w = Math.max(1, ...out.map((r) => r.length));
      return out.map((r) => (r.length === w ? r : [...r, ...Array<unknown>(w - r.length).fill(NA)]));
    },
    TEXTBEFORE: (t: unknown, delim: unknown, instance?: unknown) => {
      const s = text(asScalar(t)), d = text(asScalar(delim));
      if (d === "") return "";
      const nth = Math.trunc(asNumber(instance, 1));
      if (nth < 0) { const i = s.lastIndexOf(d); return i < 0 ? NA : s.slice(0, i); }
      let idx = -1;
      for (let k = 0; k < Math.max(1, nth); k++) { idx = s.indexOf(d, k === 0 ? 0 : idx + d.length); if (idx < 0) return NA; }
      return s.slice(0, idx);
    },
    TEXTAFTER: (t: unknown, delim: unknown, instance?: unknown) => {
      const s = text(asScalar(t)), d = text(asScalar(delim));
      if (d === "") return s;
      const nth = Math.trunc(asNumber(instance, 1));
      if (nth < 0) { const i = s.lastIndexOf(d); return i < 0 ? NA : s.slice(i + d.length); }
      let idx = -1;
      for (let k = 0; k < Math.max(1, nth); k++) { idx = s.indexOf(d, k === 0 ? 0 : idx + d.length); if (idx < 0) return NA; }
      return s.slice(idx + d.length);
    },
    /** LOOKUP(value, vector, [result]) - approximate match over an ascending vector. */
    LOOKUP: (lookup: unknown, vector: unknown, result?: unknown) => {
      const v = asScalar(lookup);
      const src = asMatrix(vector);
      // The array form (no result vector) searches the first column/row and returns the last one.
      const wide = src.length === 1 || (src[0]?.length ?? 0) > src.length;
      const keys = result !== undefined ? flat(vector) : (wide ? src[0]! : src.map((r) => r[0]));
      const outs = result !== undefined ? flat(result) : (wide ? src[src.length - 1]! : src.map((r) => r[r.length - 1]));
      let best = -1;
      for (let i = 0; i < keys.length; i++) { const c = keys[i]; if (c == null || c === "") continue; if (cmp(c, v) <= 0) best = i; else break; }
      return best >= 0 ? outs[best] ?? NA : NA;
    },
    /** SUBTOTAL(fnNum, ...ranges) - 1..11 (and 101..111, which ignore hidden rows we do not model). */
    SUBTOTAL: (fnNum: unknown, ...ranges: unknown[]) => subtotalLike(asNumber(fnNum, 9) % 100, ranges),
    /** AGGREGATE(fnNum, options, ...) - options (ignore errors / hidden) are accepted and ignored. */
    AGGREGATE: (fnNum: unknown, _opts: unknown, ...rest: unknown[]) => {
      const f = asNumber(fnNum, 9);
      // 14..19 take an extra k argument (LARGE / SMALL / PERCENTILE / QUARTILE).
      if (f >= 14 && f <= 19) {
        const v = nums(rest[0]).sort((a, b) => a - b), k = asNumber(rest[1], 1);
        switch (f) {
          case 14: return k >= 1 && k <= v.length ? v[v.length - Math.trunc(k)]! : NUM;
          case 15: return k >= 1 && k <= v.length ? v[Math.trunc(k) - 1]! : NUM;
          case 16: return percentileOf(v, k);
          case 17: return k >= 0 && k <= 4 ? percentileOf(v, k / 4) : NUM;
          default: return NUM;
        }
      }
      return subtotalLike(f, rest);
    },
    // logical
    SWITCH: (a, ...rest) => SWITCH(a, ...rest),
  };
}
