// Engineering, text, database and service functions (CONVERT, REGEX*, D*, CUBE*, ...).

import FormulaParser from "fast-formula-parser";
import { asMatrix, asScalar } from "./dynamic-arrays";
import { matchCriteria } from "./functions";
import { numToStr } from "./model";

type Fn = (...args: unknown[]) => unknown;
const FE = (FormulaParser as unknown as { FormulaError: { NA: object; VALUE: object; NUM: object; DIV0: object; NAME: object } }).FormulaError;
const isErr = (v: unknown): boolean => v instanceof (FE as unknown as new () => object);
const omitted = (a: unknown): boolean => a === undefined || !!(a as { omitted?: boolean } | null)?.omitted;

/** A scalar argument as a number (text that reads as a number counts; booleans do not), or an error. */
function numArg(a: unknown, dflt?: number): number | object {
  if (omitted(a)) return dflt ?? 0;
  const v = asScalar(a);
  if (isErr(v)) return v as object;
  if (v == null) return dflt ?? 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return Number(v);
  const n = Number(String(v).trim());
  return String(v).trim() !== "" && Number.isFinite(n) ? n : FE.VALUE;
}
const strOf = (v: unknown): string => (v == null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : typeof v === "number" ? numToStr(v) : String(v));

/** Apply a scalar function element-wise when an argument is an array, pairing arrays as operators do. */
function lift(fn: (...vals: unknown[]) => unknown, liftable: number[] = []): Fn {
  return (...args: unknown[]) => {
    const grids = args.map((a, i) => {
      const v = a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a;
      return (liftable.length === 0 || liftable.includes(i)) && Array.isArray(v) ? asMatrix(v) : null;
    });
    if (!grids.some(Boolean)) return fn(...args);
    const rows = Math.max(...grids.map((g) => g?.length ?? 1)), cols = Math.max(...grids.map((g) => g?.[0]?.length ?? 1));
    const out: unknown[][] = [];
    for (let i = 0; i < rows; i++) {
      const row: unknown[] = [];
      for (let j = 0; j < cols; j++) {
        let miss = false;
        const at = args.map((a, k) => {
          const g = grids[k];
          if (!g) return a;
          const gi = g.length === 1 ? 0 : i, gj = (g[0]?.length ?? 1) === 1 ? 0 : j;
          if (gi >= g.length || gj >= (g[gi]?.length ?? 0)) miss = true;
          return { value: g[gi]?.[gj] ?? null, isArray: false };
        });
        const r = miss ? FE.NA : fn(...at);
        row.push(Array.isArray(r) ? (r as unknown[][])[0]?.[0] ?? null : r);
      }
      out.push(row);
    }
    return out;
  };
}

// ---------------------------------------------------------------- CONVERT

type Unit = { g: string; f: number; pre?: 1 | 2 | 3; bin?: boolean };
const IN = 0.0254, FT = 0.3048, MI = 1609.344, NMI = 1852, LY = 9460730472580800, PICA = IN / 72, LBF = 4.4482216152605;
const UNITS: Record<string, Unit> = {};
const add = (g: string, f: number, names: string, pre?: 1 | 2 | 3, bin?: boolean) => { for (const n of names.split(" ")) UNITS[n] = { g, f, pre, bin }; };
// Mass in grams.
add("mass", 1, "g", 1); add("mass", 14593.902937206364, "sg"); add("mass", 453.59237, "lbm"); add("mass", 1.660538782e-24, "u", 1);
add("mass", 28.349523125, "ozm"); add("mass", 0.06479891, "grain"); add("mass", 45359.237, "cwt shweight");
add("mass", 50802.34544, "uk_cwt lcwt hweight"); add("mass", 6350.29318, "stone"); add("mass", 907184.74, "ton"); add("mass", 1016046.9088, "uk_ton LTON brton");
// Distance in metres.
add("dist", 1, "m", 1); add("dist", MI, "mi"); add("dist", NMI, "Nmi"); add("dist", IN, "in"); add("dist", FT, "ft"); add("dist", 0.9144, "yd");
add("dist", 1e-10, "ang", 1); add("dist", 1.143, "ell"); add("dist", LY, "ly", 1); add("dist", 3.08567758128155e16, "parsec pc", 1);
add("dist", PICA, "Picapt Pica"); add("dist", IN / 6, "pica"); add("dist", 1609.3472186944373, "survey_mi");
// Time in seconds.
add("time", 31557600, "yr"); add("time", 86400, "day d"); add("time", 3600, "hr"); add("time", 60, "mn min"); add("time", 1, "sec s", 1);
// Pressure in pascals.
add("press", 1, "Pa p", 1); add("press", 101325, "atm at", 1); add("press", 101325 / 760, "mmHg", 1); add("press", LBF / (IN * IN), "psi"); add("press", 101325 / 760, "Torr");
// Force in newtons.
add("force", 1, "N", 1); add("force", 1e-5, "dyn dy", 1); add("force", LBF, "lbf"); add("force", 0.00980665, "pond", 1);
// Energy in joules.
add("energy", 1, "J", 1); add("energy", 1e-7, "e", 1); add("energy", 4.184, "c", 1); add("energy", 4.1868, "cal", 1);
add("energy", 1.602176487e-19, "eV ev", 1); add("energy", 745.69987158227 * 3600, "HPh hh"); add("energy", 3600, "Wh wh", 1);
add("energy", LBF * FT, "flb"); add("energy", 1055.05585262, "BTU btu");
// Power in watts.
add("power", 745.69987158227, "HP h"); add("power", 735.49875, "PS"); add("power", 1, "W w", 1);
// Magnetism in teslas.
add("mag", 1, "T", 1); add("mag", 1e-4, "ga", 1);
// Volume in cubic metres; prefixes on cubed units scale cubed.
const GAL = 0.003785411784;
add("vol", GAL / 768, "tsp"); add("vol", 5e-6, "tspm"); add("vol", GAL / 256, "tbs"); add("vol", GAL / 128, "oz"); add("vol", GAL / 16, "cup");
add("vol", GAL / 8, "pt us_pt"); add("vol", 0.00056826125, "uk_pt"); add("vol", GAL / 4, "qt"); add("vol", 0.0011365225, "uk_qt");
add("vol", GAL, "gal"); add("vol", 0.00454609, "uk_gal"); add("vol", 1e-3, "l L lt", 1); add("vol", 1e-30, "ang3 ang^3", 3);
add("vol", GAL * 42, "barrel"); add("vol", 0.03523907016688, "bushel"); add("vol", FT ** 3, "ft3 ft^3"); add("vol", IN ** 3, "in3 in^3");
add("vol", LY ** 3, "ly3 ly^3"); add("vol", 1, "m3 m^3", 3); add("vol", MI ** 3, "mi3 mi^3"); add("vol", 0.9144 ** 3, "yd3 yd^3");
add("vol", NMI ** 3, "Nmi3 Nmi^3"); add("vol", PICA ** 3, "Pica3 Picapt3 Pica^3 Picapt^3"); add("vol", 100 * FT ** 3, "GRT regton"); add("vol", 40 * FT ** 3, "MTON");
// Area in square metres; prefixes on squared units scale squared.
add("area", 4046.8564224, "uk_acre"); add("area", 4046.872609874252, "us_acre"); add("area", 1e-20, "ang2 ang^2", 2); add("area", 100, "ar", 1);
add("area", FT * FT, "ft2 ft^2"); add("area", 10000, "ha"); add("area", IN * IN, "in2 in^2"); add("area", LY * LY, "ly2 ly^2");
add("area", 1, "m2 m^2", 2); add("area", 2500, "Morgen"); add("area", MI * MI, "mi2 mi^2"); add("area", NMI * NMI, "Nmi2 Nmi^2");
add("area", PICA * PICA, "Pica2 Picapt2 Pica^2 Picapt^2"); add("area", 0.83612736, "yd2 yd^2");
// Information in bits, with decimal and binary prefixes.
add("info", 1, "bit", 1, true); add("info", 8, "byte", 1, true);
// Speed in metres per second.
add("speed", 1853.184 / 3600, "admkn"); add("speed", NMI / 3600, "kn"); add("speed", 1 / 3600, "m/h m/hr", 1); add("speed", 1, "m/s m/sec", 1); add("speed", MI / 3600, "mph");
// Temperature: factor unused, handled by TEMP below.
for (const n of "C cel F fah K kel Rank Reau".split(" ")) UNITS[n] = { g: "temp", f: 1, pre: n === "K" || n === "kel" ? 1 : undefined };

const PREFIX: Record<string, number> = {
  Y: 1e24, Z: 1e21, E: 1e18, P: 1e15, T: 1e12, G: 1e9, M: 1e6, k: 1e3, h: 1e2, da: 1e1,
  d: 1e-1, c: 1e-2, m: 1e-3, u: 1e-6, n: 1e-9, p: 1e-12, f: 1e-15, a: 1e-18, z: 1e-21, y: 1e-24,
};
const BIN_PREFIX: Record<string, number> = { Yi: 2 ** 80, Zi: 2 ** 70, Ei: 2 ** 60, Pi: 2 ** 50, Ti: 2 ** 40, Gi: 2 ** 30, Mi: 2 ** 20, ki: 2 ** 10 };

/** A unit name as its group and factor to the group's base unit (and the prefix scale for K). */
function unitOf(name: string): { u: Unit; scale: number; name: string } | null {
  const exact = UNITS[name];
  if (exact) return { u: exact, scale: 1, name };
  for (const [p, mul] of [...Object.entries(BIN_PREFIX), ...Object.entries(PREFIX)]) {
    if (!name.startsWith(p) || name.length === p.length) continue;
    const base = name.slice(p.length), u = UNITS[base];
    if (!u?.pre) continue;
    if (p.endsWith("i") && p.length === 2 && !u.bin) continue;
    return { u, scale: mul ** u.pre, name: base };
  }
  return null;
}
const toKelvin: Record<string, (x: number) => number> = {
  C: (x) => x + 273.15, cel: (x) => x + 273.15, F: (x) => (x - 32) * 5 / 9 + 273.15, fah: (x) => (x - 32) * 5 / 9 + 273.15,
  K: (x) => x, kel: (x) => x, Rank: (x) => x * 5 / 9, Reau: (x) => x * 1.25 + 273.15,
};
const fromKelvin: Record<string, (k: number) => number> = {
  C: (k) => k - 273.15, cel: (k) => k - 273.15, F: (k) => (k - 273.15) * 9 / 5 + 32, fah: (k) => (k - 273.15) * 9 / 5 + 32,
  K: (k) => k, kel: (k) => k, Rank: (k) => k * 9 / 5, Reau: (k) => (k - 273.15) * 0.8,
};

function CONVERT(n: unknown, from: unknown, to: unknown): unknown {
  const fv = asScalar(from), tv = asScalar(to), nv = asScalar(n);
  if (isErr(nv)) return nv;
  if (isErr(fv)) return fv;
  if (isErr(tv)) return tv;
  if (typeof nv === "boolean") return FE.VALUE;
  const x = numArg(n);
  if (typeof x !== "number") return x;
  const a = unitOf(strOf(fv)), b = unitOf(strOf(tv));
  if (!a || !b || a.u.g !== b.u.g) return FE.NA;
  if (a.u.g === "temp") return fromKelvin[b.name]!(toKelvin[a.name]!(x * a.scale)) / b.scale;
  return (x * a.u.f * a.scale) / (b.u.f * b.scale);
}

// ---------------------------------------------------------------- text

/** One value as ARRAYTOTEXT / VALUETOTEXT spell it: strict mode quotes text. */
function valueText(v: unknown, strict: boolean): string {
  if (typeof v === "string") return strict ? `"${v.replace(/"/g, '""')}"` : v;
  return strOf(v);
}
function formatArg(a: unknown): number | object {
  const f = numArg(a, 0);
  if (typeof f !== "number") return f;
  const t = Math.trunc(f);
  return t === 0 || t === 1 ? t : FE.VALUE;
}
function ARRAYTOTEXT(arr: unknown, format: unknown): unknown {
  const f = formatArg(format);
  if (typeof f !== "number") return f;
  const m = asMatrix(arr);
  if (f === 0) return m.flat().map((v) => valueText(v, false)).join(", ");
  return "{" + m.map((r) => r.map((v) => valueText(v, true)).join(",")).join(";") + "}";
}
function VALUETOTEXT(v: unknown, format: unknown): unknown {
  const f = formatArg(format);
  if (typeof f !== "number") return f;
  return valueText(asScalar(v), f === 1);
}

// Full-width and half-width forms for ASC / JIS / DBCS. Katakana voicing marks combine and split.
const HALF_KANA = "｡｢｣､･ｦｧｨｩｪｫｬｭｮｯｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝﾞﾟ";
const FULL_KANA = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";
const EXTRA_HALF = "¢£¬¯¦¥₩ ", EXTRA_FULL = "￠￡￢￣￤￥￦　";
const DAKU = "ガギグゲゴザジズゼゾダヂヅデドバビブベボヴ", DAKU_BASE = "カキクケコサシスセソタチツテトハヒフヘホウ";
const HANDAKU = "パピプペポ", HANDAKU_BASE = "ハヒフヘホ";

function toHalf(s: string): string {
  let out = "";
  for (const ch of s) {
    const c = ch.charCodeAt(0);
    let i: number;
    if (c >= 0xff01 && c <= 0xff5e) out += String.fromCharCode(c - 0xfee0);
    else if ((i = DAKU.indexOf(ch)) >= 0) out += HALF_KANA[FULL_KANA.indexOf(DAKU_BASE[i]!)] + "ﾞ";
    else if ((i = HANDAKU.indexOf(ch)) >= 0) out += HALF_KANA[FULL_KANA.indexOf(HANDAKU_BASE[i]!)] + "ﾟ";
    else if ((i = FULL_KANA.indexOf(ch)) >= 0) out += HALF_KANA[i];
    else if ((i = EXTRA_FULL.indexOf(ch)) >= 0) out += EXTRA_HALF[i];
    else out += ch;
  }
  return out;
}
function toFull(s: string): string {
  let out = "";
  const chars = [...s];
  for (let k = 0; k < chars.length; k++) {
    const ch = chars[k]!, c = ch.charCodeAt(0), next = chars[k + 1];
    let i: number;
    if (c >= 0x21 && c <= 0x7e) out += String.fromCharCode(c + 0xfee0);
    else if ((i = HALF_KANA.indexOf(ch)) >= 0) {
      const full = FULL_KANA[i]!;
      let j: number;
      if (next === "ﾞ" && (j = DAKU_BASE.indexOf(full)) >= 0) { out += DAKU[j]; k++; }
      else if (next === "ﾟ" && (j = HANDAKU_BASE.indexOf(full)) >= 0) { out += HANDAKU[j]; k++; }
      else out += full;
    } else if ((i = EXTRA_HALF.indexOf(ch)) >= 0) out += EXTRA_FULL[i];
    else out += ch;
  }
  return out;
}
const textFn = (f: (s: string) => string): Fn => lift((a) => { const v = asScalar(a); return isErr(v) ? v : f(strOf(v)); });

// ---------------------------------------------------------------- regular expressions

/** A PCRE2 pattern as a JS RegExp (inline (?i), \A, \z, (?P<n>) translated), or null when invalid. */
function regexOf(pattern: string, insensitive: boolean, global: boolean): RegExp | null {
  let p = pattern, flags = (global ? "g" : "") + (insensitive ? "i" : "");
  const lead = /^\(\?([imsx]+)\)/.exec(p);
  if (lead) {
    if (lead[1]!.includes("x")) return null;
    for (const f of lead[1]!) if (!flags.includes(f)) flags += f;
    p = p.slice(lead[0].length);
  }
  p = p.replace(/\(\?P<(\w+)>/g, "(?<$1>").replace(/\\A/g, "^").replace(/\\[zZ]/g, "$");
  try {
    return new RegExp(p, flags);
  } catch {
    try { return new RegExp(p, flags + "u"); } catch { return null; }
  }
}
function caseArg(a: unknown): boolean | object {
  const c = numArg(a, 0);
  if (typeof c !== "number") return c;
  const t = Math.trunc(c);
  return t === 0 || t === 1 ? t === 1 : FE.VALUE;
}
function strArg(a: unknown): string | object {
  const v = asScalar(a);
  return isErr(v) ? (v as object) : strOf(v);
}

function REGEXTEST(t: unknown, pat: unknown, cs: unknown): unknown {
  const s = strArg(t), p = strArg(pat), ci = caseArg(cs);
  if (typeof s !== "string") return s;
  if (typeof p !== "string") return p;
  if (typeof ci !== "boolean") return ci;
  const re = regexOf(p, ci, false);
  return re ? re.test(s) : FE.VALUE;
}
function REGEXEXTRACT(t: unknown, pat: unknown, mode: unknown, cs: unknown): unknown {
  const s = strArg(t), p = strArg(pat), ci = caseArg(cs), m0 = numArg(mode, 0);
  if (typeof s !== "string") return s;
  if (typeof p !== "string") return p;
  if (typeof ci !== "boolean") return ci;
  if (typeof m0 !== "number") return m0;
  const m = Math.trunc(m0);
  if (m < 0 || m > 2) return FE.VALUE;
  const re = regexOf(p, ci, true);
  if (!re) return FE.VALUE;
  const all = [...s.matchAll(re)];
  if (!all.length) return FE.NA;
  if (m === 0) return all[0]![0];
  // Several values spill to the right, as Excel does.
  if (m === 1) return [all.map((x) => x[0])];
  const groups = all[0]!.slice(1);
  return groups.length ? [groups.map((g) => g ?? "")] : FE.NA;
}
/** PCRE2-style replacement text: $n, ${n}, ${name}, $& and $$. */
function expand(rep: string, m: RegExpMatchArray): string {
  return rep.replace(/\$(?:(\d+)|\{(\w+)\}|(&)|(\$))/g, (all, n?: string, br?: string, amp?: string, dollar?: string) => {
    if (dollar) return "$";
    if (amp) return m[0];
    const key = n ?? br!;
    if (/^\d+$/.test(key)) return Number(key) < m.length ? (m[Number(key)] ?? "") : all;
    return m.groups?.[key] ?? all;
  });
}
function REGEXREPLACE(t: unknown, pat: unknown, rep: unknown, occ: unknown, cs: unknown): unknown {
  const s = strArg(t), p = strArg(pat), r = strArg(rep), ci = caseArg(cs), o0 = numArg(occ, 0);
  for (const x of [s, p, r]) if (typeof x !== "string") return x;
  if (typeof ci !== "boolean") return ci;
  if (typeof o0 !== "number") return o0;
  const re = regexOf(p as string, ci, true);
  if (!re) return FE.VALUE;
  const all = [...(s as string).matchAll(re)];
  const o = Math.trunc(o0);
  const pick = o === 0 ? null : o > 0 ? o - 1 : all.length + o;
  let out = "", at = 0;
  all.forEach((m, i) => {
    if (pick != null && i !== pick) return;
    out += (s as string).slice(at, m.index) + expand(r as string, m);
    at = m.index! + m[0].length;
  });
  return out + (s as string).slice(at);
}

// ---------------------------------------------------------------- FILTERXML

function FILTERXML(xml: unknown, xpath: unknown): unknown {
  const x = strArg(xml), q = strArg(xpath);
  if (typeof x !== "string") return x;
  if (typeof q !== "string") return q;
  const P = (globalThis as { DOMParser?: new () => DOMParser }).DOMParser;
  if (!P) return FE.VALUE;
  let doc: Document;
  try { doc = new P().parseFromString(x, "text/xml"); } catch { return FE.VALUE; }
  if (!doc.documentElement || doc.getElementsByTagName("parsererror").length) return FE.VALUE;
  let res: XPathResult;
  try { res = doc.evaluate(q, doc, null, 0 /* ANY_TYPE */, null); } catch { return FE.VALUE; }
  const typed = (s: string): unknown => (s.trim() !== "" && Number.isFinite(Number(s)) ? Number(s) : s);
  switch (res.resultType) {
    case 1: return res.numberValue;
    case 2: return typed(res.stringValue);
    case 3: return res.booleanValue;
  }
  const vals: unknown[] = [];
  for (let n = res.iterateNext(); n; n = res.iterateNext()) vals.push(typed(n.textContent ?? ""));
  if (!vals.length) return FE.VALUE;
  return vals.length === 1 ? vals[0] : vals.map((v) => [v]);
}

// ---------------------------------------------------------------- database functions

/** Database criteria: plain text matches cells that begin with it, as Excel's criteria ranges do. */
function dbMatch(value: unknown, crit: unknown): boolean {
  if (typeof crit === "string") {
    // Not trimmed: " " only selects text that begins with a space.
    const t = /^\s+$/.test(crit) ? crit : crit.trim();
    if (t !== "" && !/^(<>|>=|<=|=|>|<)/.test(t) && !(t.trim() !== "" && Number.isFinite(Number(t))) && !/^(TRUE|FALSE)$/i.test(t)) return matchCriteria(value, t + "*");
  }
  return matchCriteria(value, crit);
}

/** The field column's values for the records the criteria select, or an error. */
function dbSelect(database: unknown, field: unknown, criteria: unknown, fieldOptional = false): unknown[] | object {
  const db = asMatrix(database), cr = asMatrix(criteria);
  if (db.length < 1 || cr.length < 1) return FE.VALUE;
  const heads = db[0]!.map((h) => strOf(h).trim().toLowerCase());
  let col = -1;
  if (!(fieldOptional && (omitted(field) || asScalar(field) == null))) {
    const f = asScalar(field);
    if (isErr(f)) return f as object;
    if (typeof f === "number") col = Math.trunc(f) - 1;
    else col = heads.indexOf(strOf(f).trim().toLowerCase());
    if (col < 0 || col >= heads.length) return FE.VALUE;
  }
  if (cr[0]!.some(isErr)) return FE.VALUE;
  const cHeads = cr[0]!.map((h) => heads.indexOf(strOf(h).trim().toLowerCase()));
  const conds = cr.slice(1);
  const out: unknown[] = [];
  for (const rec of db.slice(1)) {
    const hit = !conds.length || conds.some((row) => row.every((c, j) => {
      // A blank criterion selects all; an empty string or an error selects nothing, as in Excel.
      if (c == null) return true;
      if (c === "" || isErr(c)) return false;
      const k = cHeads[j]!;
      return k >= 0 && dbMatch(rec[k] ?? null, c);
    }));
    if (hit) out.push(col < 0 ? true : rec[col] ?? null);
  }
  return out;
}

function dbAgg(kind: string, fieldOptional = false): Fn {
  return (database, field, criteria) => {
    const vals = dbSelect(database, field, criteria, fieldOptional);
    if (!Array.isArray(vals)) return vals;
    if (kind === "COUNTA") return vals.filter((v) => v != null && v !== "").length;
    if (kind === "GET") {
      // An empty result is #VALUE!, as is a choice between empty results only.
      const full = vals.filter((v) => v != null && v !== "");
      return full.length === 0 ? FE.VALUE : vals.length > 1 ? FE.NUM : full[0];
    }
    const firstErr = vals.find(isErr);
    if (firstErr && kind !== "COUNT") return firstErr;
    if (kind === "COUNT" && fieldOptional && vals.every((v) => v === true)) return vals.length;
    const n = vals.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
    const sum = n.reduce((a, b) => a + b, 0);
    const ss = () => { const mean = sum / n.length; return n.reduce((a, b) => a + (b - mean) ** 2, 0); };
    switch (kind) {
      case "COUNT": return n.length;
      case "SUM": return sum;
      case "AVERAGE": return n.length ? sum / n.length : FE.DIV0;
      case "MAX": return n.length ? Math.max(...n) : 0;
      case "MIN": return n.length ? Math.min(...n) : 0;
      case "PRODUCT": return n.length ? n.reduce((a, b) => a * b, 1) : 0;
      case "VAR": return n.length > 1 ? ss() / (n.length - 1) : FE.DIV0;
      case "VARP": return n.length ? ss() / n.length : FE.DIV0;
      case "STDEV": return n.length > 1 ? Math.sqrt(ss() / (n.length - 1)) : FE.DIV0;
      case "STDEVP": return n.length ? Math.sqrt(ss() / n.length) : FE.DIV0;
    }
    return FE.VALUE;
  };
}

// ---------------------------------------------------------------- the map

export function miscFunctions(): Record<string, Fn> {
  const err = (e: object): Fn => () => e;
  return {
    CONVERT: lift(CONVERT),
    ARRAYTOTEXT: (a, f) => ARRAYTOTEXT(a, f),
    VALUETOTEXT: lift(VALUETOTEXT, [0]),
    REGEXTEST: lift(REGEXTEST, [0]),
    REGEXEXTRACT: (t, p, m, c) => {
      const mode = asScalar(m);
      return mode === 1 || mode === 2 ? REGEXEXTRACT(t, p, m, c) : lift(REGEXEXTRACT, [0])(t, p, m, c);
    },
    REGEXREPLACE: lift(REGEXREPLACE, [0]),
    ASC: textFn(toHalf),
    JIS: textFn(toFull),
    DBCS: textFn(toFull),
    // Without stored furigana (it lives on the cell, not the value) the reading is the text itself.
    PHONETIC: (a) => { const v = asScalar(a); return isErr(v) ? v : typeof v === "string" ? v : ""; },
    HYPERLINK: (link, name) => {
      if (!omitted(name)) { const v = asScalar(name); return v ?? 0; }
      const l = asScalar(link);
      return isErr(l) ? l : strOf(l);
    },
    // Pictures inside cells are not rendered here; Excel's own fallback value for them is #VALUE!.
    IMAGE: err(FE.VALUE),
    FILTERXML: (x, q) => FILTERXML(x, q),
    DAVERAGE: dbAgg("AVERAGE"), DCOUNT: dbAgg("COUNT", true), DCOUNTA: dbAgg("COUNTA", true), DGET: dbAgg("GET"),
    DMAX: dbAgg("MAX"), DMIN: dbAgg("MIN"), DPRODUCT: dbAgg("PRODUCT"), DSTDEV: dbAgg("STDEV"), DSTDEVP: dbAgg("STDEVP"),
    DSUM: dbAgg("SUM"), DVAR: dbAgg("VAR"), DVARP: dbAgg("VARP"),
    // OLAP cube functions need a workbook data connection; Excel shows #NAME? when the connection is unavailable.
    CUBEKPIMEMBER: err(FE.NAME), CUBEMEMBER: err(FE.NAME), CUBEMEMBERPROPERTY: err(FE.NAME), CUBERANKEDMEMBER: err(FE.NAME),
    CUBESET: err(FE.NAME), CUBESETCOUNT: err(FE.NAME), CUBEVALUE: err(FE.NAME),
    // A real-time data COM server cannot run in a browser; Excel shows #N/A when the server is missing.
    RTD: err(FE.NA),
    // DLL calls from cells are disabled in modern Excel and impossible in a browser.
    CALL: err(FE.VALUE), "REGISTER.ID": err(FE.VALUE),
    // Online data services: Excel shows #CONNECT!, which old readers and .xls lack, so #N/A stands in.
    STOCKHISTORY: err(FE.NA), TRANSLATE: err(FE.NA), DETECTLANGUAGE: err(FE.NA), COPILOT: err(FE.NA),
    // No network calls from a formula; Excel documents #VALUE! for a request that fails.
    WEBSERVICE: err(FE.VALUE),
  };
}
