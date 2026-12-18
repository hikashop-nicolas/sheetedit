// Statistics and regression functions fast-formula-parser ships as stubs (SLOPE, LINEST, T.TEST, ...).

import FormulaParser from "fast-formula-parser";
import { asMatrix, asScalar } from "./dynamic-arrays";
import { nums, statNums } from "./functions";
import { tTail } from "./beta";

const FE = (FormulaParser as unknown as { FormulaError: { NA: object; VALUE: object; NUM: object; DIV0: object; REF: object; new (n: string): object } }).FormulaError;
const { NA, VALUE, NUM, DIV0, REF } = FE;
const isErr = (v: unknown): boolean => v instanceof (FE as unknown as new () => object);
type Fn = (...a: unknown[]) => unknown;
type W = { value?: unknown; omitted?: boolean; isCellRef?: boolean; isRangeRef?: boolean } | null | undefined;

const cells = (a: unknown): unknown[] => asMatrix(a).flat();
const omitted = (a: unknown): boolean => a === undefined || a === null || !!(a as W)?.omitted;
const firstErr = (vals: unknown[]): unknown => vals.find(isErr);

/** One numeric argument: booleans and numeric text coerce, other text is #VALUE!, errors pass through. */
function num(a: unknown, dflt?: number): number | object {
  if (omitted(a) && dflt !== undefined) return dflt;
  const v = asScalar(a);
  if (isErr(v)) return v as object;
  if (v == null) return dflt ?? 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  const n = Number(String(v).trim());
  return String(v).trim() !== "" && Number.isFinite(n) ? n : VALUE;
}

// --- error function and normal distribution ----------------------------------

const SQRT_PI = Math.sqrt(Math.PI);
function erfcCf(x: number): number {
  // Continued fraction for erfc, x > 0 (modified Lentz).
  const tiny = 1e-300;
  let f = x, c = x, d = 0;
  for (let k = 1; k < 500; k++) {
    const a = k / 2;
    d = x + a * d; d = Math.abs(d) < tiny ? tiny : d; d = 1 / d;
    c = x + a / c; c = Math.abs(c) < tiny ? tiny : c;
    const delta = c * d;
    f *= delta;
    if (Math.abs(delta - 1) < 1e-16) break;
  }
  return Math.exp(-x * x) / (SQRT_PI * f);
}
export function erf(x: number): number {
  if (x < 0) return -erf(-x);
  if (x >= 2.5) return 1 - erfcCf(x);
  // erf(x) = 2/sqrt(pi) e^(-x^2) sum 2^n x^(2n+1) / (1*3*...*(2n+1)): all terms positive.
  let term = x, sum = x;
  for (let n = 1; n < 200; n++) {
    term *= (2 * x * x) / (2 * n + 1);
    sum += term;
    if (term < sum * 1e-17) break;
  }
  return (2 / SQRT_PI) * Math.exp(-x * x) * sum;
}
export function erfc(x: number): number {
  if (x < 0) return 2 - erfc(-x);
  return x >= 2.5 ? erfcCf(x) : 1 - erf(x);
}
const normCdf = (z: number): number => 0.5 * erfc(-z / Math.SQRT2);
function normInv(p: number): number {
  // Acklam's rational approximation, then Newton steps on the precise CDF.
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  let x: number;
  if (p < 0.02425) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) / ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1); }
  else if (p > 1 - 0.02425) { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) / ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1); }
  else { const q = p - 0.5, r = q * q; x = ((((((a[0]! * r + a[1]!) * r + a[2]!) * r + a[3]!) * r + a[4]!) * r + a[5]!) * q) / (((((b[0]! * r + b[1]!) * r + b[2]!) * r + b[3]!) * r + b[4]!) * r + 1); }
  for (let i = 0; i < 3; i++) { const e = normCdf(x) - p; const dens = Math.exp(-x * x / 2) / Math.sqrt(2 * Math.PI); if (!dens) break; x -= e / dens; }
  return x;
}

// --- paired data (PEARSON, SLOPE, ...) -----------------------------------------

/** Numeric (y, x) pairs by position; a size mismatch is #N/A, an error in either is the result. */
function pairs(ys: unknown, xs: unknown): { y: number[]; x: number[] } | object {
  const a = cells(ys), b = cells(xs);
  const e = firstErr(a) ?? firstErr(b);
  if (e) return e as object;
  if (a.length !== b.length) return NA;
  const y: number[] = [], x: number[] = [];
  for (let i = 0; i < a.length; i++) if (typeof a[i] === "number" && typeof b[i] === "number") { y.push(a[i] as number); x.push(b[i] as number); }
  return { y, x };
}
type Moments = { n: number; mx: number; my: number; sxx: number; syy: number; sxy: number };
function moments(ys: unknown, xs: unknown): Moments | object {
  const p = pairs(ys, xs);
  if (!("y" in p)) return p;
  const n = p.y.length;
  if (!n) return DIV0;
  const mx = p.x.reduce((s, v) => s + v, 0) / n, my = p.y.reduce((s, v) => s + v, 0) / n;
  let sxx = 0, syy = 0, sxy = 0;
  for (let i = 0; i < n; i++) { const dx = p.x[i]! - mx, dy = p.y[i]! - my; sxx += dx * dx; syy += dy * dy; sxy += dx * dy; }
  return { n, mx, my, sxx, syy, sxy };
}
const withMoments = (f: (m: Moments) => unknown) => (ys: unknown, xs: unknown): unknown => {
  const m = moments(ys, xs);
  return "n" in m ? f(m) : m;
};
const pearson = (m: Moments): unknown => (m.n < 2 || m.sxx === 0 || m.syy === 0 ? DIV0 : m.sxy / Math.sqrt(m.sxx * m.syy));
const slope = (m: Moments): unknown => (m.n < 2 || m.sxx === 0 ? DIV0 : m.sxy / m.sxx);
function forecast(x: unknown, ys: unknown, xs: unknown): unknown {
  const v = num(x);
  if (typeof v !== "number") return v;
  const m = moments(ys, xs);
  if (!("n" in m)) return m;
  const s = slope(m);
  return typeof s === "number" ? m.my - s * m.mx + s * v : s;
}

// --- regression (LINEST, LOGEST, TREND, GROWTH) --------------------------------

type Fit = { coef: number[]; kept: boolean[]; se: number[]; konst: boolean; n: number; df: number; ssreg: number; ssresid: number };

/** The known values as y and one array per x variable, in the orientation Excel reads them. */
function regressionData(yArg: unknown, xArg: unknown): { y: number[]; xs: number[][]; yRow: boolean; yShape: [number, number] } | object {
  const Y = asMatrix(yArg);
  const yv = Y.flat();
  const ye = firstErr(yv);
  if (ye) return ye as object;
  if (yv.some((v) => typeof v !== "number")) return VALUE;
  const y = yv as number[], n = y.length;
  const rows = Y.length, cols = Y[0]?.length ?? 0;
  const yRow = rows === 1 && cols > 1;
  if (omitted(xArg)) return { y, xs: [y.map((_, i) => i + 1)], yRow, yShape: [rows, cols] };
  const X = asMatrix(xArg);
  const xv = X.flat();
  const xe = firstErr(xv);
  if (xe) return xe as object;
  if (xv.some((v) => typeof v !== "number")) return VALUE;
  const xr = X.length, xc = X[0]?.length ?? 0;
  let xs: number[][];
  if (xr === rows && xc === cols) xs = [xv as number[]];
  else if (cols === 1 && xr === n) xs = Array.from({ length: xc }, (_, j) => X.map((r) => r[j] as number));
  else if (rows === 1 && xc === n) xs = X.map((r) => r as number[]);
  else return REF;
  return { y, xs, yRow, yShape: [rows, cols] };
}

/** Least squares by Gram-Schmidt (twice), dropping columns that are linear combinations of earlier ones. */
function fit(y: number[], xs: number[][], konst: boolean): Fit | object {
  const n = y.length;
  const cols = [...(konst ? [y.map(() => 1)] : []), ...xs];
  const p = cols.length;
  const Q: number[][] = [], R: number[][] = Array.from({ length: p }, () => Array<number>(p).fill(0));
  const kept: boolean[] = [], idx: number[] = [];
  const dot = (a: number[], b: number[]) => { let s = 0; for (let i = 0; i < n; i++) s += a[i]! * b[i]!; return s; };
  for (let j = 0; j < p; j++) {
    const v = [...cols[j]!];
    const norm0 = Math.sqrt(dot(v, v));
    const r = Array<number>(p).fill(0);
    for (let pass = 0; pass < 2; pass++)
      for (let k = 0; k < Q.length; k++) { const c = dot(Q[k]!, v); r[k]! += c; for (let i = 0; i < n; i++) v[i]! -= c * Q[k]![i]!; }
    const norm = Math.sqrt(dot(v, v));
    if (norm0 === 0 || norm <= 1e-12 * norm0 || Q.length >= n) { kept.push(false); continue; }
    kept.push(true);
    for (let k = 0; k < Q.length; k++) R[k]![Q.length] = r[k]!;
    R[Q.length]![Q.length] = norm;
    Q.push(v.map((x) => x / norm));
    idx.push(j);
  }
  const q = Q.length;
  if (!q) return NUM;
  // Back-substitute R b = Q'y, and invert R for the standard errors.
  const qy = Q.map((c) => dot(c, y));
  const b = Array<number>(q).fill(0);
  for (let i = q - 1; i >= 0; i--) { let s = qy[i]!; for (let k = i + 1; k < q; k++) s -= R[i]![k]! * b[k]!; b[i] = s / R[i]![i]!; }
  const Ri: number[][] = Array.from({ length: q }, () => Array<number>(q).fill(0));
  for (let c = 0; c < q; c++) for (let i = c; i >= 0; i--) { let s = i === c ? 1 : 0; for (let k = i + 1; k <= c; k++) s -= R[i]![k]! * Ri[k]![c]!; Ri[i]![c] = s / R[i]![i]!; }
  const yhat = y.map((_, i) => idx.reduce((s, j, k) => s + b[k]! * cols[j]![i]!, 0));
  const my = y.reduce((s, v) => s + v, 0) / n;
  let ssresid = 0, ssreg = 0;
  for (let i = 0; i < n; i++) { ssresid += (y[i]! - yhat[i]!) ** 2; ssreg += konst ? (yhat[i]! - my) ** 2 : yhat[i]! ** 2; }
  const df = n - q;
  const s2 = df > 0 ? ssresid / df : 0; // an exact fit through n points: zero errors
  const coef = Array<number>(p).fill(0), se = Array<number>(p).fill(0);
  idx.forEach((j, k) => { coef[j] = b[k]!; let d = 0; for (let c = k; c < q; c++) d += Ri[k]![c]! ** 2; se[j] = Math.sqrt(s2 * d); });
  return { coef, kept, se, konst, n, df, ssreg, ssresid };
}

const boolArg = (a: unknown, dflt: boolean): boolean | object => {
  if (omitted(a)) return dflt;
  const v = asScalar(a);
  if (isErr(v)) return v as object;
  if (v == null) return dflt;
  if (typeof v === "string") { if (/^(TRUE|FALSE)$/i.test(v)) return v.toUpperCase() === "TRUE"; return VALUE; }
  return !!v;
};
const finite = (v: number): unknown => (Number.isFinite(v) ? v : NUM);

function linest(yArg: unknown, xArg: unknown, cArg: unknown, sArg: unknown, log: boolean): unknown {
  const konst = boolArg(cArg, true), stats = boolArg(sArg, false);
  if (typeof konst !== "boolean") return konst;
  if (typeof stats !== "boolean") return stats;
  const d = regressionData(yArg, xArg);
  if (!("y" in d)) return d;
  if (log && d.y.some((v) => v <= 0)) return NUM;
  const f = fit(log ? d.y.map(Math.log) : d.y, d.xs, konst);
  if (!("coef" in f)) return f;
  const k = d.xs.length, off = konst ? 1 : 0;
  const out = (v: number) => (log ? Math.exp(v) : v);
  const row1: unknown[] = [];
  for (let j = k - 1; j >= 0; j--) row1.push(out(f.coef[j + off]!));
  row1.push(konst ? out(f.coef[0]!) : log ? 1 : 0);
  if (!stats) return [row1];
  const pad = (r: unknown[]) => { while (r.length < k + 1) r.push(NA); return r; };
  const row2: unknown[] = [];
  for (let j = k - 1; j >= 0; j--) row2.push(f.kept[j + off] ? finite(f.se[j + off]!) : 0);
  row2.push(konst ? finite(f.se[0]!) : NA);
  const tot = f.ssreg + f.ssresid;
  const r2 = tot === 0 ? NUM : f.ssreg / tot;
  const sey = f.df > 0 ? Math.sqrt(f.ssresid / f.df) : 0;
  const vars = f.kept.filter(Boolean).length - (konst && f.kept[0] ? 1 : 0);
  const F = f.df > 0 && f.ssresid > 0 && vars > 0 ? (f.ssreg / vars) / (f.ssresid / f.df) : NUM;
  return [row1, row2, pad([r2, sey]), pad([F, f.df]), pad([f.ssreg, f.ssresid])];
}

function trend(yArg: unknown, xArg: unknown, newArg: unknown, cArg: unknown, log: boolean): unknown {
  if (omitted(yArg)) return VALUE;
  const konst = boolArg(cArg, true);
  if (typeof konst !== "boolean") return konst;
  const d = regressionData(yArg, xArg);
  if (!("y" in d)) return d;
  if (log && d.y.some((v) => v <= 0)) return NUM;
  const f = fit(log ? d.y.map(Math.log) : d.y, d.xs, konst);
  if (!("coef" in f)) return f;
  const k = d.xs.length, off = konst ? 1 : 0;
  const at = (xs: number[]) => { let s = konst ? f.coef[0]! : 0; for (let j = 0; j < k; j++) s += f.coef[j + off]! * xs[j]!; return log ? Math.exp(s) : s; };
  let N: unknown[][];
  if (!omitted(newArg)) {
    N = asMatrix(newArg);
    const e = firstErr(N.flat());
    if (e) return e;
    if (N.flat().some((v) => typeof v !== "number")) return VALUE;
  } else if (!omitted(xArg)) N = asMatrix(xArg);
  else N = d.yRow ? [d.xs[0]!] : d.xs[0]!.map((v) => [v]);
  if (k === 1) return N.map((r) => r.map((v) => at([v as number])));
  if (!d.yRow) return N[0]!.length === k ? N.map((r) => [at(r as number[])]) : REF;
  if (N.length !== k) return REF;
  return [N[0]!.map((_, c) => at(N.map((r) => r[c] as number)))];
}

// --- exponential smoothing (FORECAST.ETS family) -------------------------------
// Additive Holt-Winters (AAA) with fitted alpha/beta/gamma. Microsoft does not publish its exact
// fitting, so results may differ from Excel in the last digits.

type Series = { y: number[]; t0: number; step: number };
function etsSeries(vArg: unknown, tArg: unknown, compArg: unknown, aggArg: unknown): Series | object {
  const v = cells(vArg), t = cells(tArg);
  const e = firstErr(t) ?? firstErr(v);
  if (e) return e as object;
  if (v.length !== t.length) return NA;
  const comp = num(compArg, 1), agg = num(aggArg, 1);
  if (typeof comp !== "number") return comp;
  if (typeof agg !== "number") return agg;
  if (comp !== 0 && comp !== 1) return NUM;
  if (agg < 1 || agg > 7) return NUM;
  const groups = new Map<number, unknown[]>();
  for (let i = 0; i < t.length; i++) {
    if (typeof t[i] !== "number") return VALUE;
    const g = groups.get(t[i] as number) ?? [];
    g.push(v[i]);
    groups.set(t[i] as number, g);
  }
  const keys = [...groups.keys()].sort((a, b) => a - b);
  if (keys.length < 3) return NUM;
  const reduce = (g: unknown[]): number | null => {
    const n = g.filter((x): x is number => typeof x === "number");
    const a = Math.trunc(agg);
    if (a === 2) return n.length;
    if (a === 3) return g.filter((x) => x != null && x !== "").length;
    if (!n.length) return null;
    if (a === 4) return Math.max(...n);
    if (a === 6) return Math.min(...n);
    if (a === 7) return n.reduce((s, x) => s + x, 0);
    if (a === 5) { const s = [...n].sort((p, q) => p - q), m = s.length >> 1; return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2; }
    return n.reduce((s, x) => s + x, 0) / n.length;
  };
  let step = Infinity;
  for (let i = 1; i < keys.length; i++) step = Math.min(step, keys[i]! - keys[i - 1]!);
  const t0 = keys[0]!, len = Math.round((keys[keys.length - 1]! - t0) / step) + 1;
  const y: (number | null)[] = Array(len).fill(null);
  for (const k of keys) {
    const pos = (k - t0) / step;
    if (Math.abs(pos - Math.round(pos)) > 1e-6) return NUM; // no consistent step
    y[Math.round(pos)] = reduce(groups.get(k)!);
  }
  if (y.filter((x) => x != null).length > 0 && y.filter((x) => x == null).length > 0.3 * len) return NUM;
  for (let i = 0; i < len; i++) {
    if (y[i] != null) continue;
    if (comp === 0) { y[i] = 0; continue; }
    let a = i - 1, b = i + 1;
    while (b < len && y[b] == null) b++;
    const lo = a >= 0 ? y[a]! : null, hi = b < len ? y[b]! : null;
    y[i] = lo == null ? hi ?? 0 : hi == null ? lo : lo + ((hi - lo) * (i - a)) / (b - a);
  }
  return { y: y as number[], t0, step };
}

/** The repeating period with the strongest autocorrelation of the detrended data, or 1 for none. */
function detectSeason(y: number[]): number {
  const n = y.length;
  const d = y.slice(1).map((v, i) => v - y[i]!);
  const m = d.reduce((s, v) => s + v, 0) / d.length;
  const c0 = d.reduce((s, v) => s + (v - m) ** 2, 0);
  if (!c0) return 1;
  const acf = (lag: number) => { let s = 0; for (let i = lag; i < d.length; i++) s += (d[i]! - m) * (d[i - lag]! - m); return s / c0; };
  let best = 1, bestV = 2 / Math.sqrt(n);
  const max = Math.min(8760, Math.floor(n / 2));
  const vals = Array.from({ length: max + 2 }, (_, l) => (l < 1 ? 1 : acf(l)));
  for (let l = 2; l <= max; l++) if (vals[l]! > bestV && vals[l]! >= vals[l - 1]! && vals[l]! >= (vals[l + 1] ?? -1)) { best = l; bestV = vals[l]!; }
  return best;
}

type Hw = { sse: number; errs: number[]; fitted: number[]; L: number; T: number; S: number[] };
function holtWinters(y: number[], m: number, a: number, b: number, g: number): Hw {
  const n = y.length, seasonal = m > 1 && n >= 2 * m;
  let L: number, T: number;
  const S: number[] = Array(n + m).fill(0);
  let start: number;
  if (seasonal) {
    const m1 = y.slice(0, m).reduce((s, v) => s + v, 0) / m, m2 = y.slice(m, 2 * m).reduce((s, v) => s + v, 0) / m;
    L = m1; T = (m2 - m1) / m;
    for (let i = 0; i < m; i++) S[i] = y[i]! - (m1 + (i - (m - 1) / 2) * T);
    L = m1 + ((m - 1) / 2) * T;
    start = m;
  } else { L = y[0]!; T = y[1]! - y[0]!; start = 1; }
  const errs: number[] = [], fitted: number[] = [];
  let sse = 0;
  for (let t = start; t < n; t++) {
    const s = seasonal ? S[t - m]! : 0;
    const f = L + T + s, e = y[t]! - f;
    errs.push(e); fitted.push(f); sse += e * e;
    const L1 = L + T + a * e;
    T = T + a * b * e;
    if (seasonal) S[t] = s + g * e;
    L = L1;
  }
  return { sse, errs, fitted, L, T, S };
}

type EtsModel = Hw & { a: number; b: number; g: number; m: number; seasonal: boolean; series: Series };
function etsModel(vArg: unknown, tArg: unknown, sArg: unknown, compArg: unknown, aggArg: unknown): EtsModel | object {
  const series = etsSeries(vArg, tArg, compArg, aggArg);
  if (!("y" in series)) return series;
  const sv = num(sArg, 1);
  if (typeof sv !== "number") return sv;
  const sm = Math.trunc(sv);
  if (sm < 0 || sm > 8760) return NUM;
  const m = sm === 1 ? detectSeason(series.y) : sm === 0 ? 1 : sm;
  const seasonal = m > 1 && series.y.length >= 2 * m;
  const cost = (p: number[]) => holtWinters(series.y, m, p[0]!, p[1]!, seasonal ? p[2]! : 0).sse;
  let best = [0.5, 0.1, 0.1], bestC = Infinity;
  for (let a = 0.05; a < 1; a += 0.15) for (let b = 0; b <= 1; b += 0.2) for (let g = 0; g <= (seasonal ? 1 : 0); g += 0.2) {
    const c = cost([a, b, g]);
    if (c < bestC) { bestC = c; best = [a, b, g]; }
  }
  // Pattern search inside [0, 1] from the best grid point.
  for (let h = 0.1; h > 1e-6; h /= 2) {
    let moved = true;
    while (moved) {
      moved = false;
      for (let k = 0; k < (seasonal ? 3 : 2); k++) for (const s of [h, -h]) {
        const p = [...best]; p[k] = Math.min(1, Math.max(0, p[k]! + s));
        const c = cost(p);
        if (c < bestC - 1e-12 * Math.abs(bestC)) { bestC = c; best = p; moved = true; }
      }
    }
  }
  const hw = holtWinters(series.y, m, best[0]!, best[1]!, seasonal ? best[2]! : 0);
  return { ...hw, a: best[0]!, b: best[1]!, g: seasonal ? best[2]! : 0, m, seasonal, series };
}
function etsAt(md: EtsModel, h: number): number {
  const n = md.series.y.length;
  const one = (k: number) => md.L + k * md.T + (md.seasonal ? md.S[n - 1 + k - md.m * Math.max(1, Math.ceil(k / md.m))]! : 0);
  const lo = Math.floor(h);
  return lo === h ? one(h) : one(lo) + (one(lo + 1) - one(lo)) * (h - lo);
}
/** Each target date's forecast (or interval), broadcast over an array of dates. */
function overTargets(target: unknown, f: (h: number) => unknown, md: EtsModel): unknown {
  const T = asMatrix(target);
  const end = md.series.t0 + (md.series.y.length - 1) * md.series.step;
  const one = (v: unknown) => {
    if (isErr(v)) return v;
    const x = num(v);
    if (typeof x !== "number") return x;
    return x < end ? NUM : f((x - end) / md.series.step);
  };
  return T.length === 1 && T[0]!.length === 1 ? one(T[0]![0]) : T.map((r) => r.map(one));
}

// --- the function map -----------------------------------------------------------

export function statFunctions(): Record<string, Fn> {
  const notLiteralText = (a: unknown): boolean => { const w = a as W; return !(w && typeof w === "object" && !w.isCellRef && !w.isRangeRef && typeof w.value === "string"); };
  const kArg = (k: unknown): number | object => { const v = asScalar(k); return isErr(v) ? (v as object) : (num(k) as number | object); };
  const percentileExc = (v: number[], k: number): unknown => {
    const n = v.length;
    if (!n) return NUM;
    const rank = k * (n + 1);
    if (!(k > 0 && k < 1) || rank < 1 - 1e-12 || rank > n + 1e-12) return NUM;
    const lo = Math.min(n, Math.max(1, Math.floor(rank))), frac = rank - lo;
    return lo >= n ? v[n - 1]! : v[lo - 1]! + frac * (v[lo]! - v[lo - 1]!);
  };
  const sorted = (a: unknown) => nums(a).sort((x, y) => x - y);
  const tTest = (a1: unknown, a2: unknown, tails: unknown, type: unknown): unknown => {
    const tl = num(tails), ty = num(type);
    if (typeof tl !== "number") return tl;
    if (typeof ty !== "number") return ty;
    const k = Math.trunc(tl), kind = Math.trunc(ty);
    if ((k !== 1 && k !== 2) || kind < 1 || kind > 3) return NUM;
    const e = firstErr(cells(a1)) ?? firstErr(cells(a2));
    if (e) return e;
    const mean = (v: number[]) => v.reduce((s, x) => s + x, 0) / v.length;
    const vr = (v: number[]) => { const m = mean(v); return v.reduce((s, x) => s + (x - m) ** 2, 0) / (v.length - 1); };
    let t: number, df: number;
    if (kind === 1) {
      const p = pairs(a1, a2);
      if (!("y" in p)) return p;
      const d = p.y.map((v, i) => v - p.x[i]!);
      if (d.length < 2) return DIV0;
      const s = vr(d);
      if (!s) return DIV0;
      t = mean(d) / Math.sqrt(s / d.length); df = d.length - 1;
    } else {
      const x = nums(a1), y = nums(a2);
      if (x.length < 2 || y.length < 2) return DIV0;
      const v1 = vr(x), v2 = vr(y);
      if (kind === 2) {
        df = x.length + y.length - 2;
        const sp = ((x.length - 1) * v1 + (y.length - 1) * v2) / df;
        t = (mean(x) - mean(y)) / Math.sqrt(sp * (1 / x.length + 1 / y.length));
      } else {
        const q1 = v1 / x.length, q2 = v2 / y.length;
        t = (mean(x) - mean(y)) / Math.sqrt(q1 + q2);
        df = (q1 + q2) ** 2 / (q1 * q1 / (x.length - 1) + q2 * q2 / (y.length - 1));
      }
      if (!Number.isFinite(t)) return DIV0;
    }
    return k * tTail(Math.abs(t), df);
  };
  const zTest = (arr: unknown, x: unknown, sigma: unknown): unknown => {
    const e = firstErr(cells(arr));
    if (e) return e;
    const v = nums(arr);
    if (!v.length) return NA;
    const xv = num(x);
    if (typeof xv !== "number") return xv;
    const n = v.length, m = v.reduce((s, z) => s + z, 0) / n;
    let sd: number;
    if (omitted(sigma)) { if (n < 2) return DIV0; sd = Math.sqrt(v.reduce((s, z) => s + (z - m) ** 2, 0) / (n - 1)); }
    else { const s = num(sigma); if (typeof s !== "number") return s; sd = s; }
    if (sd <= 0) return sd === 0 ? DIV0 : NUM;
    return 1 - normCdf((m - xv) / (sd / Math.sqrt(n)));
  };
  const erfArg = (f: (x: number) => number) => (x: unknown): unknown => { const v = num(x); return typeof v === "number" ? f(v) : v; };

  const out: Record<string, Fn> = {
    PEARSON: withMoments(pearson),
    CORREL: withMoments(pearson),
    RSQ: withMoments((m) => { const r = pearson(m); return typeof r === "number" ? r * r : r; }),
    SLOPE: withMoments(slope),
    INTERCEPT: withMoments((m) => { const s = slope(m); return typeof s === "number" ? m.my - s * m.mx : s; }),
    STEYX: withMoments((m) => (m.n < 3 || m.sxx === 0 ? DIV0 : Math.sqrt(Math.max(0, m.syy - (m.sxy * m.sxy) / m.sxx) / (m.n - 2)))),
    FORECAST: forecast,
    "FORECAST.LINEAR": forecast,
    SKEW: (...a) => {
      const v = statNums(a);
      if (!Array.isArray(v)) return v;
      const n = v.length;
      if (n < 3) return DIV0;
      const m = v.reduce((s, x) => s + x, 0) / n, sd = Math.sqrt(v.reduce((s, x) => s + (x - m) ** 2, 0) / (n - 1));
      if (!sd) return DIV0;
      return (n / ((n - 1) * (n - 2))) * v.reduce((s, x) => s + ((x - m) / sd) ** 3, 0);
    },
    "SKEW.P": (...a) => {
      const v = statNums(a);
      if (!Array.isArray(v)) return v;
      const n = v.length;
      if (!n) return DIV0;
      const m = v.reduce((s, x) => s + x, 0) / n, sd = Math.sqrt(v.reduce((s, x) => s + (x - m) ** 2, 0) / n);
      if (!sd) return DIV0;
      return v.reduce((s, x) => s + ((x - m) / sd) ** 3, 0) / n;
    },
    TRIMMEAN: (arr, pct) => {
      const p = kArg(pct);
      if (typeof p !== "number") return p;
      const v = sorted(arr), n = v.length;
      if (!n || p < 0 || p >= 1) return NUM;
      const k = Math.floor((n * p) / 2), kept = v.slice(k, n - k);
      return kept.reduce((s, x) => s + x, 0) / kept.length;
    },
    "PERCENTILE.EXC": (arr, k) => { const kv = kArg(k); return typeof kv === "number" ? percentileExc(sorted(arr), kv) : kv; },
    "QUARTILE.EXC": (arr, q) => {
      const qv = kArg(q);
      if (typeof qv !== "number") return qv;
      const t = Math.trunc(qv);
      return t <= 0 || t >= 4 ? NUM : percentileExc(sorted(arr), t / 4);
    },
    "RANK.AVG": (n, ref, order) => {
      const v = num(n);
      if (typeof v !== "number") return v;
      const o = num(order, 0);
      if (typeof o !== "number") return o;
      const arr = nums(ref);
      const eq = arr.filter((x) => x === v).length;
      if (!eq) return NA;
      const better = arr.filter((x) => (o !== 0 ? x < v : x > v)).length;
      return better + (eq + 1) / 2;
    },
    "MODE.MULT": (...a) => {
      const v = statNums(a.filter(notLiteralText));
      if (!Array.isArray(v)) return v;
      const c = new Map<number, number>();
      for (const x of v) c.set(x, (c.get(x) ?? 0) + 1);
      const top = Math.max(0, ...c.values());
      if (top < 2) return NA;
      return [...c.entries()].filter(([, k]) => k === top).map(([x]) => [x]);
    },
    PERMUT: (n, k) => {
      const a = num(n), b = num(k);
      if (typeof a !== "number") return a;
      if (typeof b !== "number") return b;
      const N = Math.trunc(a), K = Math.trunc(b);
      if (N <= 0 || K < 0 || N < K) return NUM;
      let r = 1;
      for (let i = 0; i < K; i++) r *= N - i;
      return r;
    },
    PERMUTATIONA: (n, k) => {
      const a = num(n), b = num(k);
      if (typeof a !== "number") return a;
      if (typeof b !== "number") return b;
      if (a < 0 || b < 0) return NUM;
      return Math.trunc(a) ** Math.trunc(b);
    },
    PROB: (xr, pr, lower, upper) => {
      const x = cells(xr), p = cells(pr);
      const e = firstErr(x) ?? firstErr(p);
      if (e) return e;
      if (x.length !== p.length) return NA;
      const lo = num(lower);
      if (typeof lo !== "number") return lo;
      const hi = omitted(upper) ? lo : num(upper);
      if (typeof hi !== "number") return hi;
      let total = 0, s = 0;
      for (let i = 0; i < x.length; i++) {
        const pi = p[i];
        if (typeof pi !== "number") continue;
        if (pi < 0 || pi > 1) return NUM;
        total += pi;
        if (typeof x[i] === "number" && (x[i] as number) >= lo && (x[i] as number) <= hi) s += pi;
      }
      return Math.abs(total - 1) > 1e-9 ? NUM : s;
    },
    "T.TEST": tTest,
    TTEST: tTest,
    "Z.TEST": zTest,
    ZTEST: zTest,
    "ERF.PRECISE": erfArg(erf),
    "ERFC.PRECISE": erfArg(erfc),
    LINEST: (y, x, c, s) => linest(y, x, c, s, false),
    LOGEST: (y, x, c, s) => linest(y, x, c, s, true),
    TREND: (y, x, nx, c) => trend(y, x, nx, c, false),
    // Counts per bin in the bins' own order (each bin takes values above the next lower one), then the rest.
    FREQUENCY: (data, bins) => {
      const d = cells(data), b = cells(bins);
      const e = firstErr(d) ?? firstErr(b);
      if (e) return e;
      const bv = b.filter((v): v is number => typeof v === "number");
      const order = bv.map((_, i) => i).sort((i, j) => bv[i]! - bv[j]! || i - j);
      const out = new Array<number>(bv.length + 1).fill(0);
      for (const v of d) {
        if (typeof v !== "number") continue;
        const k = order.find((i) => v <= bv[i]!);
        out[k ?? bv.length]!++;
      }
      return out.map((n) => [n]);
    },
    GROWTH: (y, x, nx, c) => trend(y, x, nx, c, true),
    MINVERSE: (arr) => {
      const M = asMatrix(arr), n = M.length;
      const e = firstErr(M.flat());
      if (e) return e;
      if (M.some((r) => r.length !== n) || M.flat().some((v) => typeof v !== "number")) return VALUE;
      const A = M.map((r, i) => [...(r as number[]), ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))]);
      const scale = Math.max(...M.flat().map((v) => Math.abs(v as number)));
      for (let c = 0; c < n; c++) {
        let p = c;
        for (let r = c + 1; r < n; r++) if (Math.abs(A[r]![c]!) > Math.abs(A[p]![c]!)) p = r;
        if (Math.abs(A[p]![c]!) <= 1e-15 * scale) return NUM;
        [A[c], A[p]] = [A[p]!, A[c]!];
        const pv = A[c]![c]!;
        for (let j = 0; j < 2 * n; j++) A[c]![j]! /= pv;
        for (let r = 0; r < n; r++) {
          if (r === c || !A[r]![c]) continue;
          const f = A[r]![c]!;
          for (let j = 0; j < 2 * n; j++) A[r]![j]! -= f * A[c]![j]!;
        }
      }
      return A.map((r) => r.slice(n));
    },
    "FORECAST.ETS": (target, v, t, s, comp, agg) => {
      const md = etsModel(v, t, s, comp, agg);
      return "series" in md ? overTargets(target, (h) => etsAt(md, h), md) : md;
    },
    "FORECAST.ETS.CONFINT": (target, v, t, level, s, comp, agg) => {
      const c = num(level, 0.95);
      if (typeof c !== "number") return c;
      if (!(c > 0 && c < 1)) return NUM;
      const md = etsModel(v, t, s, comp, agg);
      if (!("series" in md)) return md;
      const sigma2 = md.sse / Math.max(1, md.errs.length), z = normInv((1 + c) / 2);
      return overTargets(target, (h) => {
        let sum = 0;
        for (let j = 1; j < Math.ceil(h); j++) sum += (md.a * (1 + j * md.b) + (md.seasonal && j % md.m === 0 ? md.g : 0)) ** 2;
        return z * Math.sqrt(sigma2 * (1 + sum));
      }, md);
    },
    "FORECAST.ETS.SEASONALITY": (v, t, comp, agg) => {
      const md = etsModel(v, t, { value: 1 }, comp, agg);
      return "series" in md ? (md.seasonal ? md.m : 1) : md;
    },
    "FORECAST.ETS.STAT": (v, t, type, s, comp, agg) => {
      const k = num(type);
      if (typeof k !== "number") return k;
      const kind = Math.trunc(k);
      if (kind < 1 || kind > 8) return NUM;
      const md = etsModel(v, t, s, comp, agg);
      if (!("series" in md)) return md;
      const y = md.series.y, n = md.errs.length, off = y.length - n;
      const mae = md.errs.reduce((a, e) => a + Math.abs(e), 0) / n;
      if (kind === 1) return md.a;
      if (kind === 2) return md.b;
      if (kind === 3) return md.g;
      if (kind === 4) { let d = 0; for (let i = 1; i < y.length; i++) d += Math.abs(y[i]! - y[i - 1]!); d /= y.length - 1; return d ? mae / d : DIV0; }
      if (kind === 5) return md.errs.reduce((a, e, i) => { const den = Math.abs(y[i + off]!) + Math.abs(md.fitted[i]!); return a + (den ? (2 * Math.abs(e)) / den : 0); }, 0) / n;
      if (kind === 6) return mae;
      if (kind === 7) return Math.sqrt(md.sse / n);
      return md.series.step;
    },
  };
  return out;
}
