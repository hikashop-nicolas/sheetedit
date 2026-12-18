// Securities, coupon and depreciation functions fast-formula-parser lacks (PRICE, YIELD, COUP*, ...).
// Day counts follow Excel's bases: 0 US 30/360, 1 actual/actual, 2 actual/360, 3 actual/365, 4 European 30/360.

import FormulaParser from "fast-formula-parser";
import { dateToSerial } from "./dates";
import { excelParts, toSerial } from "./functions";

type FEClass = { NA: object; VALUE: object; NUM: object; DIV0: object; new (n: string): object };
const FE = (FormulaParser as unknown as { FormulaError: FEClass }).FormulaError;
const { VALUE, NUM, DIV0 } = FE;

/** A thrown formula error, turned back into the function's result by `def`. */
class Bail {
  constructor(public e: unknown) {}
}
const fail = (e: unknown): never => {
  throw new Bail(e);
};

const omitted = (a: unknown): boolean => a === undefined || a === null || !!(a as { omitted?: boolean }).omitted;

function scalar(a: unknown): unknown {
  let v = a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a;
  if (Array.isArray(v)) v = Array.isArray(v[0]) ? (v[0] as unknown[])[0] : v[0];
  if (v instanceof FE) fail(v);
  return v;
}

/** A number argument: numeric or date text converts, other text is #VALUE!, a blank is 0. */
function num(a: unknown, dflt?: number): number {
  if (omitted(a)) return dflt ?? fail(VALUE);
  const v = scalar(a);
  if (v == null) return dflt ?? 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return Number(v);
  if (typeof v === "string") {
    if (v.trim() !== "" && Number.isFinite(Number(v))) return Number(v);
    const s = toSerial(v);
    if (typeof s === "number") return s;
  }
  return fail(VALUE);
}

/** A date argument as a whole serial. */
function date(a: unknown): number {
  if (omitted(a)) fail(VALUE);
  scalar(a);
  const s = toSerial(a);
  if (typeof s !== "number") fail(s);
  return Math.floor(s as number);
}

function basisOf(a: unknown, dflt = 0): number {
  return Math.trunc(num(a, dflt));
}
function checkBasis(b: number): void {
  if (b < 0 || b > 4) fail(NUM);
}
function freqOf(a: unknown): number {
  return Math.trunc(num(a));
}
function checkFreq(f: number): void {
  if (f !== 1 && f !== 2 && f !== 4) fail(NUM);
}

/** Wrap an implementation: a Bail becomes its error, a non-finite number #NUM!. */
const def = (f: (...a: unknown[]) => unknown) => (...a: unknown[]): unknown => {
  try {
    const r = f(...a);
    return typeof r === "number" && !Number.isFinite(r) ? NUM : r;
  } catch (e) {
    if (e instanceof Bail) return e.e;
    if (e instanceof FE) return e;
    throw e;
  }
};

// --- calendar ------------------------------------------------------------------------------

type P = { y: number; m: number; d: number };
function parts(serial: number): P {
  const p = excelParts(serial);
  if (!p) return fail(NUM);
  return { y: p.y, m: p.mo, d: p.d };
}
const lastDay = (y: number, m: number): number => new Date(Date.UTC(y, m, 0)).getUTCDate();
const isLeap = (y: number): boolean => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
const isEom = (p: P): boolean => p.d === lastDay(p.y, p.m);
const isLastFeb = (p: P): boolean => p.m === 2 && p.d === lastDay(p.y, 2);
const ser = (y: number, m: number, d: number): number => dateToSerial(y, m, d);

/** `months` months after the date; on a month end the result is a month end too. */
function addMonths(serial: number, months: number, eom: boolean): number {
  const p = parts(serial);
  const t = p.y * 12 + (p.m - 1) + months;
  const y = Math.floor(t / 12), m = (t % 12) + 1;
  return ser(y, m, eom ? lastDay(y, m) : Math.min(p.d, lastDay(y, m)));
}

/** 30/360 day count: US (NASD) or European. */
function days360(a: number, b: number, european: boolean): number {
  const pa = parts(a), pb = parts(b);
  let d1 = pa.d, d2 = pb.d;
  if (european) {
    if (d1 === 31) d1 = 30;
    if (d2 === 31) d2 = 30;
  } else {
    if (isLastFeb(pa) && isLastFeb(pb)) d2 = 30;
    if (isLastFeb(pa)) d1 = 30;
    if (d2 === 31 && d1 >= 30) d2 = 30;
    if (d1 === 31) d1 = 30;
  }
  return (pb.y - pa.y) * 360 + (pb.m - pa.m) * 30 + (d2 - d1);
}

/** Days from a to b under a basis. */
function dayCount(a: number, b: number, basis: number): number {
  if (basis === 0) return days360(a, b, false);
  if (basis === 4) return days360(a, b, true);
  return b - a;
}

/** Excel's YEARFRAC between two serials (start <= end). */
export function yearFrac(s: number, e: number, basis: number): number {
  if (s > e) [s, e] = [e, s];
  const p1 = parts(s), p2 = parts(e);
  switch (basis) {
    case 0: {
      let d1 = p1.d, d2 = p2.d;
      if (d1 === 31 && d2 === 31) { d1 = 30; d2 = 30; }
      else if (d1 === 31) d1 = 30;
      else if (d1 === 30 && d2 === 31) d2 = 30;
      else if (isLastFeb(p1) && isLastFeb(p2)) { d1 = 30; d2 = 30; }
      else if (isLastFeb(p1)) d1 = 30;
      return ((p2.y - p1.y) * 360 + (p2.m - p1.m) * 30 + (d2 - d1)) / 360;
    }
    case 1: {
      const withinYear = p1.y === p2.y || (p2.y === p1.y + 1 && (p1.m > p2.m || (p1.m === p2.m && p1.d >= p2.d)));
      if (withinYear) {
        let len = 365;
        if (p1.y === p2.y) len = isLeap(p1.y) ? 366 : 365;
        else {
          const feb1 = isLeap(p1.y) && s < ser(p1.y, 3, 1);
          const feb2 = isLeap(p2.y) && e >= ser(p2.y, 3, 1);
          if (feb1 || feb2 || (p2.m === 2 && p2.d === 29)) len = 366;
        }
        return (e - s) / len;
      }
      const years = p2.y - p1.y + 1;
      return (e - s) / ((ser(p2.y + 1, 1, 1) - ser(p1.y, 1, 1)) / years);
    }
    case 2: return (e - s) / 360;
    case 3: return (e - s) / 365;
    default: return days360(s, e, true) / 360;
  }
}

// --- coupon schedule -----------------------------------------------------------------------

type Coupons = { pcd: number; ncd: number; n: number };
/** The coupon dates around settlement, counted back from maturity. */
function coupons(settle: number, mat: number, freq: number): Coupons {
  const step = 12 / freq, eom = isEom(parts(mat));
  let k = 1, d = addMonths(mat, -step, eom);
  while (d > settle) d = addMonths(mat, -step * ++k, eom);
  return { pcd: d, ncd: k === 1 ? mat : addMonths(mat, -step * (k - 1), eom), n: k };
}

/** Days in the coupon period holding settlement. */
function coupDays(c: Coupons, freq: number, basis: number): number {
  if (basis === 1) return c.ncd - c.pcd;
  return (basis === 3 ? 365 : 360) / freq;
}
const coupDayBs = (settle: number, c: Coupons, basis: number): number => dayCount(c.pcd, settle, basis);
function coupDaysNc(settle: number, c: Coupons, freq: number, basis: number): number {
  if (basis === 0 || basis === 4) return coupDays(c, freq, basis) - coupDayBs(settle, c, basis);
  return c.ncd - settle;
}

/** settlement, maturity, frequency, basis: the arguments every COUP function shares. */
function coupArgs(args: unknown[]): { settle: number; mat: number; freq: number; basis: number; c: Coupons } {
  const settle = date(args[0]), mat = date(args[1]), freq = freqOf(args[2]), basis = basisOf(args[3]);
  checkFreq(freq);
  checkBasis(basis);
  if (settle >= mat) fail(NUM);
  return { settle, mat, freq, basis, c: coupons(settle, mat, freq) };
}

function price(settle: number, mat: number, rate: number, yld: number, red: number, freq: number, basis: number): number {
  const c = coupons(settle, mat, freq);
  const e = coupDays(c, freq, basis), a = coupDayBs(settle, c, basis), dsc = coupDaysNc(settle, c, freq, basis);
  const cpn = (100 * rate) / freq, y = 1 + yld / freq;
  if (c.n === 1) return (red + cpn) / (1 + (dsc / e) * (yld / freq)) - cpn * (a / e);
  let p = red / Math.pow(y, c.n - 1 + dsc / e);
  for (let k = 1; k <= c.n; k++) p += cpn / Math.pow(y, k - 1 + dsc / e);
  return p - cpn * (a / e);
}

/** Solve f(y) = target for y by Newton steps with a bisection fallback. */
function solve(f: (y: number) => number, target: number, guess = 0.1): number {
  let y = guess;
  for (let i = 0; i < 100; i++) {
    const v = f(y) - target;
    if (Math.abs(v) < 1e-10) return y;
    const h = 1e-7, d = (f(y + h) - f(y - h)) / (2 * h);
    if (!Number.isFinite(d) || d === 0) break;
    const next = y - v / d;
    if (!Number.isFinite(next) || next <= -0.999999) break;
    if (Math.abs(next - y) < 1e-12) return next;
    y = next;
  }
  // Bisection over a wide bracket, price falling as the yield rises.
  let lo = -0.99, hi = 10;
  let flo = f(lo) - target, fhi = f(hi) - target;
  if (!(flo * fhi < 0)) return fail(NUM);
  for (let i = 0; i < 300; i++) {
    const mid = (lo + hi) / 2, fm = f(mid) - target;
    if (Math.abs(fm) < 1e-10 || hi - lo < 1e-14) return mid;
    if (fm * flo < 0) { hi = mid; fhi = fm; } else { lo = mid; flo = fm; }
  }
  return (lo + hi) / 2;
}

function duration(settle: number, mat: number, rate: number, yld: number, freq: number, basis: number): number {
  const c = coupons(settle, mat, freq), n = c.n;
  // Periods to the first coupon: actual/actual counts the coupon period, other bases the year fraction.
  const x = basis === 1 ? coupDaysNc(settle, c, freq, basis) / coupDays(c, freq, basis) : yearFrac(settle, mat, basis) * freq - n + 1;
  const cpn = (100 * rate) / freq, y = 1 + yld / freq;
  let numer = 0, denom = 0;
  for (let k = 0; k < n; k++) {
    const t = x + k, pv = (cpn + (k === n - 1 ? 100 : 0)) / Math.pow(y, t);
    numer += t * pv;
    denom += pv;
  }
  return numer / denom / freq;
}

function durationArgs(a: unknown[]): number {
  const settle = date(a[0]), mat = date(a[1]), rate = num(a[2]), yld = num(a[3]), freq = freqOf(a[4]), basis = basisOf(a[5]);
  checkFreq(freq);
  checkBasis(basis);
  if (settle >= mat || rate < 0 || yld < 0) fail(NUM);
  return duration(settle, mat, rate, yld, freq, basis);
}

// --- odd first / last periods --------------------------------------------------------------

type Odd = { coupon: number; accrued: number; t: number };
/** The odd first period: its coupon and accrued interest (as fractions of a regular coupon) and the
    periods from settlement to the first coupon, from quasi-coupon periods counted back from it. */
function oddFirst(settle: number, issue: number, first: number, freq: number, basis: number): Odd {
  const step = 12 / freq, eom = isEom(parts(first));
  const q: number[] = [first];
  while (q[q.length - 1]! > issue) q.push(addMonths(first, -step * q.length, eom));
  let coupon = 0, accrued = 0, t = 0;
  for (let j = 1; j < q.length; j++) {
    const start = q[j]!, end = q[j - 1]!;
    const nl = basis === 1 ? end - start : (basis === 3 ? 365 : 360) / freq;
    const from = Math.max(issue, start);
    coupon += dayCount(from, end, basis) / nl;
    if (settle > from) accrued += dayCount(from, Math.min(settle, end), basis) / nl;
    if (settle >= start && settle < end) t = dayCount(settle, end, basis) / nl + (j - 1);
  }
  return { coupon, accrued, t };
}

/** Regular coupons after `from` up to maturity. */
function couponsAfter(from: number, mat: number, freq: number): number {
  const step = 12 / freq, eom = isEom(parts(mat));
  let k = 0;
  while (addMonths(mat, -step * k, eom) > from) k++;
  return k;
}

function oddFPrice(settle: number, mat: number, issue: number, first: number, rate: number, yld: number, red: number, freq: number, basis: number): number {
  const o = oddFirst(settle, issue, first, freq, basis);
  const n = couponsAfter(first, mat, freq);
  const cpn = (100 * rate) / freq, y = 1 + yld / freq;
  let p = (cpn * o.coupon) / Math.pow(y, o.t);
  for (let k = 1; k <= n; k++) p += cpn / Math.pow(y, o.t + k);
  return p + red / Math.pow(y, o.t + n) - cpn * o.accrued;
}

function oddFArgs(a: unknown[], fifth: "yld" | "pr"): { settle: number; mat: number; issue: number; first: number; rate: number; v: number; red: number; freq: number; basis: number } {
  const settle = date(a[0]), mat = date(a[1]), issue = date(a[2]), first = date(a[3]);
  const rate = num(a[4]), v = num(a[5]), red = num(a[6]), freq = freqOf(a[7]), basis = basisOf(a[8]);
  checkFreq(freq);
  checkBasis(basis);
  if (!(mat > first && first > settle && settle > issue)) fail(NUM);
  if (rate < 0 || red <= 0 || (fifth === "yld" ? v < 0 : v <= 0)) fail(NUM);
  return { settle, mat, issue, first, rate, v, red, freq, basis };
}

/** Sums over the quasi-coupon periods of an odd last period, counted forward from the last coupon. */
function oddLast(settle: number, mat: number, last: number, freq: number, basis: number): { dc: number; a: number; dsc: number } {
  const step = 12 / freq, eom = isEom(parts(last));
  let dc = 0, a = 0, dsc = 0;
  for (let i = 1, start = last; start < mat; i++) {
    const end = addMonths(last, step * i, eom);
    const nl = basis === 1 ? end - start : (basis === 3 ? 365 : 360) / freq;
    const stop = Math.min(end, mat);
    dc += dayCount(start, stop, basis) / nl;
    if (settle > start) a += dayCount(start, Math.min(settle, stop), basis) / nl;
    if (settle < stop) dsc += dayCount(Math.max(settle, start), stop, basis) / nl;
    start = end;
  }
  return { dc, a, dsc };
}

function oddLArgs(a: unknown[]): { settle: number; mat: number; last: number; rate: number; v: number; red: number; freq: number; basis: number } {
  const settle = date(a[0]), mat = date(a[1]), last = date(a[2]);
  const rate = num(a[3]), v = num(a[4]), red = num(a[5]), freq = freqOf(a[6]), basis = basisOf(a[7]);
  checkFreq(freq);
  checkBasis(basis);
  if (!(mat > settle && settle > last)) fail(NUM);
  if (rate < 0 || v < 0 || red <= 0) fail(NUM);
  return { settle, mat, last, rate, v, red, freq, basis };
}

// --- depreciation --------------------------------------------------------------------------

/** Declining balance (switching to straight line unless `noSwitch` once that is larger), each
    period weighted by its overlap with [start, end]. */
function vdb(cost: number, salvage: number, life: number, start: number, end: number, factor: number, noSwitch: boolean): number {
  const rate = factor / life;
  let value = cost, total = 0, sl = 0, switched = false;
  for (let i = 1; i <= Math.ceil(end); i++) {
    let term: number;
    if (switched) term = Math.min(sl, Math.max(0, value - salvage));
    else {
      const ddb = rate >= 1 ? Math.max(0, value - salvage) : Math.max(0, Math.min(value * rate, value - salvage));
      const rem = life - i + 1;
      const s = rem > 0 ? (value - salvage) / rem : value - salvage;
      if (!noSwitch && s > ddb) { switched = true; sl = s; term = s; }
      else term = ddb;
    }
    const lo = Math.max(start, i - 1), hi = Math.min(end, i);
    if (hi > lo) total += term * (hi - lo);
    value -= term;
  }
  return total;
}

// --- euro ----------------------------------------------------------------------------------

// Units per euro fixed at each currency's entry, and the precision its amounts are rounded to.
const EURO: Record<string, [number, number]> = {
  EUR: [1, 2], BEF: [40.3399, 0], LUF: [40.3399, 0], DEM: [1.95583, 2], ESP: [166.386, 0], FRF: [6.55957, 2],
  IEP: [0.787564, 2], ITL: [1936.27, 0], NLG: [2.20371, 2], ATS: [13.7603, 2], PTE: [200.482, 0], FIM: [5.94573, 2],
  GRD: [340.75, 0], SIT: [239.64, 2], CYP: [0.585274, 2], MTL: [0.4293, 2], SKK: [30.126, 2], EEK: [15.6466, 2],
  LVL: [0.702804, 2], LTL: [3.4528, 2], HRK: [7.5345, 2],
};
const roundTo = (x: number, d: number): number => {
  const f = Math.pow(10, d);
  return (Math.sign(x) * Math.round(Math.abs(x) * f + 1e-9)) / f;
};

function str(a: unknown): string {
  const v = scalar(a);
  return v == null ? "" : String(v);
}

export function bondFunctions(): Record<string, (...args: unknown[]) => unknown> {
  return {
    COUPDAYBS: def((...a) => { const x = coupArgs(a); return coupDayBs(x.settle, x.c, x.basis); }),
    COUPDAYS: def((...a) => { const x = coupArgs(a); return coupDays(x.c, x.freq, x.basis); }),
    COUPDAYSNC: def((...a) => { const x = coupArgs(a); return coupDaysNc(x.settle, x.c, x.freq, x.basis); }),
    COUPNCD: def((...a) => coupArgs(a).c.ncd),
    COUPPCD: def((...a) => coupArgs(a).c.pcd),
    COUPNUM: def((...a) => coupArgs(a).c.n),

    PRICE: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), rate = num(a[2]), yld = num(a[3]), red = num(a[4]), freq = freqOf(a[5]), basis = basisOf(a[6]);
      checkFreq(freq);
      checkBasis(basis);
      if (settle >= mat || rate < 0 || yld < 0 || red <= 0) fail(NUM);
      return price(settle, mat, rate, yld, red, freq, basis);
    }),
    YIELD: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), rate = num(a[2]), pr = num(a[3]), red = num(a[4]), freq = freqOf(a[5]), basis = basisOf(a[6]);
      checkFreq(freq);
      checkBasis(basis);
      if (settle >= mat || rate < 0 || pr <= 0 || red <= 0) fail(NUM);
      const c = coupons(settle, mat, freq);
      if (c.n === 1) {
        const e = coupDays(c, freq, basis), aa = coupDayBs(settle, c, basis), dsr = e - aa;
        const paid = pr / 100 + (aa / e) * (rate / freq);
        return ((red / 100 + rate / freq - paid) / paid) * ((freq * e) / dsr);
      }
      return solve((y) => price(settle, mat, rate, y, red, freq, basis), pr);
    }),
    DURATION: def((...a) => durationArgs(a)),
    MDURATION: def((...a) => {
      const d = durationArgs(a);
      return d / (1 + num(a[3]) / Math.trunc(num(a[4])));
    }),

    ACCRINT: def((...a) => {
      const issue = date(a[0]), first = date(a[1]), settle = date(a[2]);
      const rate = num(a[3]), par = omitted(a[4]) ? 1000 : num(a[4]), freq = freqOf(a[5]), basis = basisOf(a[6]);
      const fromIssue = omitted(a[7]) ? true : !!num(a[7]);
      checkFreq(freq);
      checkBasis(basis);
      if (rate <= 0 || par <= 0 || issue >= settle) fail(NUM);
      // Quasi-coupon periods anchored on the first interest date, summed from issue (or the last coupon) to settlement.
      const step = 12 / freq, eom = isEom(parts(first));
      let k = 0;
      while (addMonths(first, step * k, eom) > issue) k--;
      let lo = issue;
      if (!fromIssue && settle > first) {
        let j = 0;
        while (addMonths(first, step * (j + 1), eom) <= settle) j++;
        lo = addMonths(first, step * j, eom);
      }
      if (basis !== 1) return (par * rate * dayCount(lo, settle, basis)) / ((basis === 3 ? 365 : 360));
      let sum = 0;
      for (;; k++) {
        const start = addMonths(first, step * k, eom), end = addMonths(first, step * (k + 1), eom);
        if (start >= settle) break;
        const nl = basis === 1 ? end - start : (basis === 3 ? 365 : 360) / freq;
        const from = Math.max(lo, start), to = Math.min(settle, end);
        if (to > from) sum += dayCount(from, to, basis) / nl;
      }
      return (par * rate * sum) / freq;
    }),
    ACCRINTM: def((...a) => {
      const issue = date(a[0]), settle = date(a[1]), rate = num(a[2]), par = omitted(a[3]) ? 1000 : num(a[3]), basis = basisOf(a[4]);
      checkBasis(basis);
      if (rate <= 0 || par <= 0 || issue >= settle) fail(NUM);
      return par * rate * yearFrac(issue, settle, basis);
    }),

    DISC: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), pr = num(a[2]), red = num(a[3]), basis = basisOf(a[4]);
      checkBasis(basis);
      if (settle >= mat || pr <= 0 || red <= 0) fail(NUM);
      return (red - pr) / red / yearFrac(settle, mat, basis);
    }),
    PRICEDISC: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), disc = num(a[2]), red = num(a[3]), basis = basisOf(a[4]);
      checkBasis(basis);
      if (settle >= mat || disc <= 0 || red <= 0) fail(NUM);
      return red * (1 - disc * yearFrac(settle, mat, basis));
    }),
    YIELDDISC: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), pr = num(a[2]), red = num(a[3]), basis = basisOf(a[4]);
      checkBasis(basis);
      if (settle >= mat || pr <= 0 || red <= 0) fail(NUM);
      return (red - pr) / pr / yearFrac(settle, mat, basis);
    }),
    INTRATE: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), inv = num(a[2]), red = num(a[3]), basis = basisOf(a[4]);
      checkBasis(basis);
      if (settle >= mat || inv <= 0 || red <= 0) fail(NUM);
      return (red - inv) / inv / yearFrac(settle, mat, basis);
    }),
    RECEIVED: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), inv = num(a[2]), disc = num(a[3]), basis = basisOf(a[4]);
      checkBasis(basis);
      if (settle >= mat || inv <= 0 || disc <= 0) fail(NUM);
      const r = inv / (1 - disc * yearFrac(settle, mat, basis));
      return r <= 0 ? fail(NUM) : r;
    }),
    PRICEMAT: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), issue = date(a[2]), rate = num(a[3]), yld = num(a[4]), basis = basisOf(a[5]);
      checkBasis(basis);
      if (settle >= mat || rate < 0 || yld < 0) fail(NUM);
      const dim = yearFrac(issue, mat, basis), dsm = yearFrac(settle, mat, basis), ai = yearFrac(issue, settle, basis);
      return (100 + dim * rate * 100) / (1 + dsm * yld) - ai * rate * 100;
    }),
    YIELDMAT: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), issue = date(a[2]), rate = num(a[3]), pr = num(a[4]), basis = basisOf(a[5]);
      checkBasis(basis);
      if (settle >= mat || rate < 0 || pr <= 0) fail(NUM);
      const dim = yearFrac(issue, mat, basis), dsm = yearFrac(settle, mat, basis), ai = yearFrac(issue, settle, basis);
      const paid = pr / 100 + ai * rate;
      return (1 + dim * rate - paid) / paid / dsm;
    }),

    TBILLPRICE: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), disc = num(a[2]);
      if (settle >= mat || disc <= 0 || mat > addMonths(settle, 12, false)) fail(NUM);
      const p = 100 * (1 - (disc * (mat - settle)) / 360);
      return p <= 0 ? fail(NUM) : p;
    }),
    TBILLYIELD: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), pr = num(a[2]);
      if (settle >= mat || pr <= 0 || mat > addMonths(settle, 12, false)) fail(NUM);
      return ((100 - pr) / pr) * (360 / (mat - settle));
    }),
    TBILLEQ: def((...a) => {
      const settle = date(a[0]), mat = date(a[1]), disc = num(a[2]);
      if (settle >= mat || disc <= 0 || mat > addMonths(settle, 12, false)) fail(NUM);
      const dsm = mat - settle;
      if (dsm <= 182) return (365 * disc) / (360 - disc * dsm);
      const pr = 100 * (1 - (disc * dsm) / 360);
      if (pr <= 0) fail(NUM);
      const t = dsm / 365, sq = t * t - (2 * t - 1) * (1 - 100 / pr);
      return sq < 0 ? fail(NUM) : (-t + Math.sqrt(sq)) / (t - 0.5);
    }),

    ODDFPRICE: def((...a) => {
      const x = oddFArgs(a, "yld");
      return oddFPrice(x.settle, x.mat, x.issue, x.first, x.rate, x.v, x.red, x.freq, x.basis);
    }),
    ODDFYIELD: def((...a) => {
      const x = oddFArgs(a, "pr");
      return solve((y) => oddFPrice(x.settle, x.mat, x.issue, x.first, x.rate, y, x.red, x.freq, x.basis), x.v, x.rate || 0.1);
    }),
    ODDLPRICE: def((...a) => {
      const x = oddLArgs(a);
      const o = oddLast(x.settle, x.mat, x.last, x.freq, x.basis), cpn = (100 * x.rate) / x.freq;
      return (x.red + o.dc * cpn) / (1 + o.dsc * (x.v / x.freq)) - o.a * cpn;
    }),
    ODDLYIELD: def((...a) => {
      const x = oddLArgs(a);
      if (x.v <= 0) fail(NUM);
      const o = oddLast(x.settle, x.mat, x.last, x.freq, x.basis), cpn = (100 * x.rate) / x.freq;
      const paid = x.v + o.a * cpn;
      return ((x.red + o.dc * cpn - paid) / paid) * (x.freq / o.dsc);
    }),

    AMORLINC: def((...a) => {
      const cost = num(a[0]), bought = date(a[1]), first = date(a[2]), salvage = num(a[3]), period = Math.trunc(num(a[4])), rate = num(a[5]), basis = basisOf(a[6]);
      checkBasis(basis);
      if (basis === 2 || cost < 0 || salvage < 0 || salvage > cost || period < 0 || rate <= 0 || bought > first) fail(NUM);
      const one = cost * rate, first0 = yearFrac(bought, first, basis) * rate * cost;
      const full = Math.trunc((cost - salvage - first0) / one);
      if (period === 0) return Math.min(first0, cost - salvage);
      if (period <= full) return one;
      if (period === full + 1) return Math.max(0, cost - salvage - one * full - first0);
      return 0;
    }),
    AMORDEGRC: def((...a) => {
      let cost = num(a[0]);
      const bought = date(a[1]), first = date(a[2]), salvage = num(a[3]), period = Math.trunc(num(a[4])), rate0 = num(a[5]), basis = basisOf(a[6]);
      checkBasis(basis);
      if (basis === 2 || cost < 0 || salvage < 0 || salvage > cost || period < 0 || rate0 <= 0 || bought > first) fail(NUM);
      const life = 1 / rate0;
      // Excel refuses a life strictly inside (0,1), (1,2), (2,3) or (4,5).
      if ((life > 0 && life < 1) || (life > 1 && life < 2) || (life > 2 && life < 3) || (life > 4 && life < 5)) fail(NUM);
      const coeff = life <= 2 ? 1 : life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5;
      const rate = rate0 * coeff;
      let dep = Math.round(yearFrac(bought, first, basis) * rate * cost);
      cost -= dep;
      let rest = cost - salvage;
      for (let n = 0; n < period; n++) {
        dep = Math.round(rate * cost);
        rest -= dep;
        if (rest < 0) return period - n <= 1 ? Math.round(cost * 0.5) : 0;
        cost -= dep;
      }
      return dep;
    }),
    VDB: def((...a) => {
      const cost = num(a[0]), salvage = num(a[1]), life = num(a[2]), start = num(a[3]), end = num(a[4]);
      const factor = num(a[5], 2), noSwitch = omitted(a[6]) ? false : !!num(a[6]);
      if (cost < 0 || salvage < 0 || life <= 0 || start < 0 || end < start || end > life || factor <= 0) fail(NUM);
      return vdb(cost, salvage, life, start, end, factor, noSwitch);
    }),

    FVSCHEDULE: def((p, s) => {
      let v = num(p);
      const sched = s && typeof s === "object" && "value" in (s as object) ? (s as { value: unknown }).value : s;
      const list = Array.isArray(sched) ? (sched as unknown[]).flat() : [sched];
      for (const r of list) {
        if (r instanceof FE) return r;
        if (r == null || r === "") continue;
        const n = typeof r === "number" ? r : typeof r === "boolean" ? Number(r) : Number(r);
        if (typeof r === "string" && (r.trim() === "" || !Number.isFinite(n))) return VALUE;
        v *= 1 + n;
      }
      return v;
    }),
    ISPMT: def((r, per, nper, pv) => {
      const rate = num(r), p = num(per), n = num(nper), v = num(pv);
      if (n === 0) fail(DIV0);
      return v * rate * (p / n - 1);
    }),
    PDURATION: def((r, pv, fv) => {
      const rate = num(r), p = num(pv), f = num(fv);
      if (rate <= 0 || p <= 0 || f <= 0) fail(NUM);
      return (Math.log(f) - Math.log(p)) / Math.log(1 + rate);
    }),
    RRI: def((n, pv, fv) => {
      const nper = num(n), p = num(pv), f = num(fv);
      if (nper <= 0 || p === 0) fail(NUM);
      const r = Math.pow(f / p, 1 / nper) - 1;
      return Number.isFinite(r) ? r : fail(NUM);
    }),
    DOLLARDE: def((d, f) => {
      const v = num(d), frac = Math.trunc(num(f));
      if (frac < 0) fail(NUM);
      if (frac === 0) fail(DIV0);
      const digits = Math.ceil(Math.log10(frac)), whole = Math.trunc(v);
      const part = Math.round((v - whole) * Math.pow(10, digits) * 1e9) / 1e9;
      return whole + part / frac;
    }),
    DOLLARFR: def((d, f) => {
      const v = num(d), frac = Math.trunc(num(f));
      if (frac < 0) fail(NUM);
      if (frac === 0) fail(DIV0);
      const digits = Math.ceil(Math.log10(frac)), whole = Math.trunc(v);
      return whole + ((v - whole) * frac) / Math.pow(10, digits);
    }),
    // The parser's own YEARFRAC miscounts basis 1; Excel's rules live in yearFrac above.
    YEARFRAC: def((a, b, basis) => {
      const s1 = date(a), s2 = date(b), bs = basisOf(basis);
      checkBasis(bs);
      return yearFrac(Math.min(s1, s2), Math.max(s1, s2), bs);
    }),
    EUROCONVERT: def((n, s, t, full, tri) => {
      const v = num(n), from = EURO[str(s).toUpperCase()], to = EURO[str(t).toUpperCase()];
      const precise = omitted(full) ? false : !!num(full);
      const triP = omitted(tri) ? undefined : Math.trunc(num(tri));
      if (!from || !to) fail(VALUE);
      if (triP !== undefined && triP < 3) fail(VALUE);
      let euros = v / from![0];
      if (triP !== undefined && from![0] !== 1 && to![0] !== 1) euros = roundTo(euros, triP);
      const r = euros * to![0];
      return precise ? r : roundTo(r, to![1]);
    }),
  };
}
