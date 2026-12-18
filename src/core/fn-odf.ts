import FormulaParser from "fast-formula-parser";
import { dateToSerial } from "./dates";
import { excelParts, toSerial } from "./functions";
import { bondFunctions } from "./fn-bonds";
import { statFunctions } from "./fn-stats";

// Functions only ODF / LibreOffice files use (ORG.OPENOFFICE.*, ORG.LIBREOFFICE.* and the plain
// OpenFormula names Excel lacks), plus ISODD, which the parser does not ship. odf-names.ts strips
// the namespace prefixes before recalc, so these are registered under their bare names.

type FEClass = { NA: object; VALUE: object; NUM: object; DIV0: object; NULL: object; REF: object; NAME: object; new (n: string): object };
const FE = (FormulaParser as unknown as { FormulaError: FEClass }).FormulaError;

class Bail { constructor(public e: unknown) {} }
const fail = (e: unknown): never => { throw new Bail(e); };
const def = (fn: (...a: unknown[]) => unknown) => (...a: unknown[]): unknown => {
  try { const r = fn(...a); return typeof r === "number" && !Number.isFinite(r) ? FE.NUM : r; } catch (e) { if (e instanceof Bail) return e.e; throw e; }
};
const omitted = (a: unknown): boolean => a === undefined || a === null || !!(a as { omitted?: boolean }).omitted;
function scalar(a: unknown): unknown {
  let v = a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a;
  if (Array.isArray(v)) v = Array.isArray(v[0]) ? (v[0] as unknown[])[0] : v[0];
  if (v instanceof FE) fail(v);
  return v;
}
function num(a: unknown, dflt?: number): number {
  if (omitted(a)) return dflt ?? fail(FE.VALUE);
  const v = scalar(a);
  if (v == null) return dflt ?? 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return Number(v);
  if (typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v))) return Number(v);
  if (typeof v === "string") { const s = toSerial(v); if (typeof s === "number") return s; }
  return fail(FE.VALUE);
}
function day(a: unknown): { y: number; mo: number; d: number; serial: number } {
  const s = Math.floor(num(a));
  const p = excelParts(s);
  if (!p) fail(FE.NUM);
  return { ...p!, serial: s };
}
const str = (a: unknown): string => { const v = scalar(a); return v == null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v); };
const leap = (y: number): boolean => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
const monthDays = (y: number, m: number): number => [31, leap(y) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]!;
const serialOf = (y: number, m: number, d: number): number => dateToSerial(y, m, d);

/** ISO 8601 weeks in a year: 53 when it starts on a Thursday, or a Wednesday in a leap year. */
function isoWeeksIn(y: number): number {
  const jan1 = (serialOf(y, 1, 1) + 6) % 7; // 0 Sunday .. 6 Saturday
  return jan1 === 4 || (jan1 === 3 && leap(y)) ? 53 : 52;
}
const mondayOf = (serial: number): number => serial - ((serial + 5) % 7);

/** Full months from a to b (negative when b is earlier). */
function fullMonths(a: { y: number; mo: number; d: number }, b: { y: number; mo: number; d: number }): number {
  let m = (b.y - a.y) * 12 + (b.mo - a.mo);
  if (m > 0 && b.d < a.d) m--;
  else if (m < 0 && b.d > a.d) m++;
  return m;
}

// LibreOffice's own error numbers, which its ERRORTYPE returns (ERROR.TYPE gives Excel's 1-7).
const LO_ERROR: Record<string, number> = { "#NULL!": 521, "#DIV/0!": 532, "#VALUE!": 519, "#REF!": 524, "#NAME?": 525, "#NUM!": 502, "#N/A": 32767 };

function regexOf(pattern: string, flags: string): RegExp {
  try { return new RegExp(pattern, flags); } catch { return fail(FE.VALUE); }
}

export function odfOnlyFunctions(): Record<string, (...args: unknown[]) => unknown> {
  const bonds = bondFunctions(), stats = statFunctions();
  const alias = (from: Record<string, (...a: unknown[]) => unknown>, name: string) => (...a: unknown[]): unknown => from[name]!(...a);
  return {
    ISODD: def((a) => {
      const v = scalar(a);
      if (typeof v === "boolean" || (typeof v === "string" && (v.trim() === "" || !Number.isFinite(Number(v))))) fail(FE.VALUE);
      return Math.abs(Math.trunc(Number(v ?? 0))) % 2 === 1;
    }),
    DAYSINMONTH: def((a) => { const p = day(a); return monthDays(p.y, p.mo); }),
    DAYSINYEAR: def((a) => (leap(day(a).y) ? 366 : 365)),
    ISLEAPYEAR: def((a) => (leap(day(a).y) ? 1 : 0)), // LibreOffice answers 1 / 0, not a boolean
    WEEKSINYEAR: def((a) => isoWeeksIn(day(a).y)),
    EASTERSUNDAY: def((a) => {
      let y = Math.trunc(num(a));
      if (y >= 0 && y < 30) y += 2000; else if (y >= 30 && y < 100) y += 1900; // LibreOffice's two-digit window
      if (y < 1583 || y > 9956) fail(FE.VALUE);
      const g = y % 19, c = Math.floor(y / 100), h = (c - Math.floor(c / 4) - Math.floor((8 * c + 13) / 25) + 19 * g + 15) % 30;
      const i = h - Math.floor(h / 28) * (1 - Math.floor(29 / (h + 1)) * Math.floor((21 - g) / 11));
      const j = (y + Math.floor(y / 4) + i + 2 - c + Math.floor(c / 4)) % 7;
      const l = i - j, m = 3 + Math.floor((l + 40) / 44), d = l + 28 - 31 * Math.floor(m / 4);
      return serialOf(y, m, d);
    }),
    // MONTHS/YEARS/WEEKS(start; end; type): type 0 counts whole intervals, 1 calendar boundaries crossed.
    MONTHS: def((a, b, t) => {
      const p = day(a), q = day(b);
      return num(t, 0) ? (q.y - p.y) * 12 + (q.mo - p.mo) : fullMonths(p, q);
    }),
    YEARS: def((a, b, t) => {
      const p = day(a), q = day(b);
      return num(t, 0) ? q.y - p.y : Math.trunc(fullMonths(p, q) / 12);
    }),
    WEEKS: def((a, b, t) => {
      const p = day(a), q = day(b);
      return num(t, 0) ? (mondayOf(q.serial) - mondayOf(p.serial)) / 7 : Math.trunc((q.serial - p.serial) / 7);
    }),
    "WEEKNUM_OOO": def((a, m) => {
      const p = day(a);
      if (num(m, 1) === 1) return Math.floor((p.serial - serialOf(p.y, 1, 1) + ((serialOf(p.y, 1, 1) + 6) % 7)) / 7) + 1;
      const thu = mondayOf(p.serial) + 3, ty = excelParts(thu)!.y;
      return Math.floor((thu - serialOf(ty, 1, 1)) / 7) + 1;
    }),
    ROT13: def((a) => str(a).replace(/[A-Za-z]/g, (c) => {
      const base = c <= "Z" ? 65 : 97;
      return String.fromCharCode(((c.charCodeAt(0) - base + 13) % 26) + base);
    })),
    ERRORTYPE: (a) => {
      const v = a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a;
      const e = Array.isArray(v) ? (v[0] as unknown[])?.[0] : v;
      return e instanceof FE ? LO_ERROR[String(e)] ?? FE.NA : FE.NA;
    },
    STYLE: () => 0, // applies a cell style in LibreOffice; the value it adds is always 0
    CURRENT: () => FE.NA, // the running value of the enclosing formula: not tracked, so the file value is kept
    DDE: () => FE.NA, // needs a live DDE server
    "MULTIPLE.OPERATIONS": () => FE.NA, // LibreOffice's what-if tables re-run other cells' formulas: not implemented
    B: def((n, p, t1, t2) => {
      const trials = Math.trunc(num(n)), pr = num(p), lo = Math.trunc(num(t1)), hi = omitted(t2) ? lo : Math.trunc(num(t2));
      if (trials < 0 || pr < 0 || pr > 1 || lo < 0 || hi > trials || lo > hi) fail(FE.NUM);
      // Exact products for the term ratios keep small cases free of exp/log rounding.
      if (pr === 0 || pr === 1) return (pr === 0 ? lo === 0 : hi === trials) ? 1 : 0;
      let term = Math.pow(1 - pr, trials), sum = 0;
      const ratio = pr / (1 - pr);
      for (let k = 0; k <= hi; k++) {
        if (k > 0) term *= ((trials - k + 1) / k) * ratio;
        if (k >= lo) sum += term;
      }
      if (Number.isFinite(sum) && term !== 0) return sum;
      let lnC = 0;
      sum = 0;
      for (let k = 0; k <= hi; k++) {
        if (k > 0) lnC += Math.log(trials - k + 1) - Math.log(k);
        if (k >= lo) sum += Math.exp(lnC + k * Math.log(pr) + (trials - k) * Math.log(1 - pr));
      }
      return sum;
    }),
    SKEWP: alias(stats, "SKEW.P"),
    ROUNDSIG: def((v, d) => {
      const x = num(v), digits = Math.trunc(num(d));
      if (digits < 1 || digits > 15) fail(FE.VALUE);
      if (x === 0) return 0;
      return Number(x.toPrecision(digits));
    }),
    // REGEX(text; pattern; [replacement]; [flags or occurrence]), LibreOffice's ICU regex mapped onto JS.
    REGEX: def((t, p, r, f) => {
      const text = str(t), pat = str(p);
      const fv = omitted(f) ? undefined : scalar(f);
      const occ = typeof fv === "number" ? Math.trunc(fv) : undefined;
      if (occ !== undefined && occ < 0) fail(FE.VALUE);
      const global = typeof fv === "string" && fv.includes("g");
      if (typeof fv === "string" && /[^gi]/.test(fv)) fail(FE.VALUE);
      const re = regexOf(pat, "g" + (typeof fv === "string" && fv.includes("i") ? "i" : ""));
      const matches = [...text.matchAll(re)];
      if (omitted(r)) {
        const m = matches[(occ ?? 1) - 1];
        return occ === 0 ? text : m ? m[0] : FE.NA;
      }
      const repl = str(r).replace(/\$(\d)/g, "$$$1");
      if (global || occ === 0) return text.replace(re, repl);
      const m = matches[(occ ?? 1) - 1];
      if (!m) return text;
      const one = regexOf(pat, re.flags.replace("g", ""));
      return text.slice(0, m.index) + m[0].replace(one, repl) + text.slice(m.index! + m[0].length);
    }),
    "RAND.NV": () => Math.random(),
    "RANDBETWEEN.NV": def((a, b) => {
      const lo = Math.ceil(num(a)), hi = Math.floor(num(b));
      if (lo > hi) fail(FE.NUM);
      return lo + Math.floor(Math.random() * (hi - lo + 1));
    }),
    RAWSUBTRACT: def((a, ...rest) => rest.reduce<number>((acc, x) => acc - num(x), num(a))),
    COLOR: def((r, g, b, al) => {
      const c = [num(r), num(g), num(b), num(al, 0)].map(Math.trunc);
      if (c.some((x) => x < 0 || x > 255)) fail(FE.VALUE);
      return c[3]! * 16777216 + c[0]! * 65536 + c[1]! * 256 + c[2]!;
    }),
    // FOURIER(data; grouped by columns; [inverse]; [polar]; [minimum magnitude]): one transform, N rows x 2.
    FOURIER: def((data, byCols, inv, polar, minMag) => {
      const m = (data && typeof data === "object" && "value" in (data as object) ? (data as { value: unknown }).value : data) as unknown;
      const grid = Array.isArray(m) ? (m as unknown[][]) : [[m]];
      const cols = num(byCols, 1) !== 0;
      const series = (cols ? grid.map((r) => r[0]) : grid[0] ?? []).map((v) => (typeof v === "number" ? v : 0));
      const n = series.length;
      if (!n) fail(FE.VALUE);
      const inverse = num(inv, 0) !== 0, asPolar = num(polar, 0) !== 0, floor = num(minMag, 0);
      const out: number[][] = [];
      for (let k = 0; k < n; k++) {
        let re = 0, im = 0;
        for (let t = 0; t < n; t++) {
          const ang = ((inverse ? 2 : -2) * Math.PI * k * t) / n;
          re += series[t]! * Math.cos(ang);
          im += series[t]! * Math.sin(ang);
        }
        if (inverse) { re /= n; im /= n; }
        if (asPolar) {
          let mag = Math.hypot(re, im), ph = Math.atan2(im, re);
          if (mag < floor) { mag = 0; ph = 0; }
          out.push([mag, ph]);
        } else out.push([re, im]);
      }
      return out;
    }),
    // LibreOffice's additive ETS variants are Excel's; the multiplicative ones are not implemented.
    "FORECAST.ETS.ADD": alias(stats, "FORECAST.ETS"),
    "FORECAST.ETS.PI.ADD": alias(stats, "FORECAST.ETS.CONFINT"),
    "FORECAST.ETS.STAT.ADD": alias(stats, "FORECAST.ETS.STAT"),
    "FORECAST.ETS.MULT": () => FE.NA,
    "FORECAST.ETS.PI.MULT": () => FE.NA,
    "FORECAST.ETS.STAT.MULT": () => FE.NA,
    // ORG.OPENOFFICE.CONVERT: the old euro-currency conversion, unrounded.
    "CONVERT.OOO": (v, from, to) => bonds.EUROCONVERT!(v, from, to, { value: true }),
  };
}
