// fast-formula-parser applies an operator to an array's first element only, so (A1:A3="x"),
// {1,3,5}=3 and --(B1:B3>2) were single values and SUMPRODUCT(--(B1:B3>2)) summed one cell.
// Excel works element by element: an array against a value maps the value over it, two arrays
// pair up (a single row or column stretches), and a position outside either array is #N/A.

import FormulaParser from "fast-formula-parser";

type Res = { val: unknown; isArray: boolean };
type Utils = {
  _applyInfix(a: Res, infix: string, b: Res): unknown;
  _applyPrefix(prefixes: string[], val: unknown, isArray: boolean): unknown;
  _applyPostfix(val: unknown, isArray: boolean, postfix: string): unknown;
};

const FE = (FormulaParser as unknown as { FormulaError: { NA: object; VALUE: object; NUM: object; DIV0: object } }).FormulaError;
const NA = FE.NA;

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
  const infix0 = u._applyInfix.bind(u), prefix = u._applyPrefix.bind(u), postfix = u._applyPostfix.bind(u);
  // x^y: a negative base to a fractional power is #NUM!, 0 to a negative power #DIV/0!.
  const infix = (a: Res, op: string, b: Res): unknown => {
    const r = infix0(a, op, b);
    if (op !== "^" || typeof r !== "number" || Number.isFinite(r)) return r;
    return r === Infinity && Number(a.val ?? 0) === 0 ? FE.DIV0 : FE.NUM;
  };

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

  // A minus sign makes a number (--TRUE is 1, --"3" is 3, --"x" #VALUE!); the library let an even
  // count cancel out and kept the value as it was. A plus sign alone changes nothing, as in Excel.
  const signed = (prefixes: string[], v: unknown, isArray: boolean): unknown => {
    const minus = prefixes.filter((p) => p === "-").length;
    if (!minus || v == null || typeof v === "number" || (typeof v === "object" && "_error" in (v as object))) return prefix(prefixes, v, isArray);
    const n = typeof v === "boolean" ? Number(v) : typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v)) ? Number(v) : null;
    if (n == null) return FE.VALUE;
    return minus % 2 ? -n : n;
  };
  u._applyPrefix = (prefixes, val, isArray) => {
    if (!Array.isArray(val)) return signed(prefixes, val, isArray);
    return grid(val).map((r) => r.map((v) => attempt(() => signed(prefixes, v ?? null, false))));
  };

  u._applyPostfix = (val, isArray, op) => {
    if (!Array.isArray(val)) return postfix(val, isArray, op);
    return grid(val).map((r) => r.map((v) => attempt(() => postfix(v ?? null, false, op))));
  };
}

// Functions whose every argument is one value: given an array, Excel applies them per element.
const SCALAR_FNS = (
  "LEN LEFT RIGHT MID UPPER LOWER PROPER TRIM CLEAN VALUE TEXT FIND SEARCH SUBSTITUTE REPLACE REPT EXACT CODE CHAR " +
  "UNICODE UNICHAR FIXED DOLLAR NUMBERVALUE ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MROUND EVEN ODD SQRT EXP LN " +
  "LOG LOG10 POWER MOD QUOTIENT SIN COS TAN ASIN ACOS ATAN ATAN2 DEGREES RADIANS FACT ISERROR ISERR ISNA ISNUMBER " +
  "ISTEXT ISBLANK ISLOGICAL ISNONTEXT ISEVEN ISODD YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY DATE TIME DATEVALUE " +
  "TIMEVALUE EDATE EOMONTH NOT IFERROR IFNA CEILING FLOOR CEILING.MATH FLOOR.MATH CEILING.PRECISE FLOOR.PRECISE " +
  "ISO.CEILING CEILING.ODF FLOOR.ODF CEILING.XCL FLOOR.XCL SINH COSH TANH ASINH ACOSH ATANH N T CHOOSE " +
  "ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD DISC DOLLARDE DOLLARFR DURATION MDURATION INTRATE ISPMT ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PRICE PRICEDISC PRICEMAT RECEIVED RRI TBILLEQ TBILLPRICE TBILLYIELD VDB YIELD YIELDDISC YIELDMAT EUROCONVERT ERF.PRECISE ERFC.PRECISE PERMUT PERMUTATIONA HYPERLINK"
).split(" ");

type Arg = { value: unknown; isArray?: boolean; omitted?: boolean };

/** Make the parser's scalar functions map over array arguments, pairing them as operators do. */
export function broadcastFunctions(parser: unknown): void {
  const p = parser as { functions?: Record<string, (...a: unknown[]) => unknown>; funsNeedContext?: string[]; funsNeedContextAndNoDataRetrieve?: string[] };
  const fns = p.functions;
  if (!fns) return;
  for (const name of SCALAR_FNS) {
    const fn = fns[name];
    if (!fn || p.funsNeedContextAndNoDataRetrieve?.includes(name) || (fn as { __bc?: boolean }).__bc) continue;
    const ctxFirst = p.funsNeedContext?.includes(name) ?? false;
    const wrapped = (...all: unknown[]): unknown => {
      const head = ctxFirst ? all.slice(0, 1) : [];
      const args = (ctxFirst ? all.slice(1) : all) as Arg[];
      if (!args.some((a) => a && Array.isArray(a.value))) return fn(...all);
      const grids = args.map((a) => (a && Array.isArray(a.value) ? (a.value as unknown[][]) : null));
      const rows = Math.max(...grids.map((g) => g?.length ?? 1)), cols = Math.max(...grids.map((g) => g?.[0]?.length ?? 1));
      const out: unknown[][] = [];
      for (let i = 0; i < rows; i++) {
        const row: unknown[] = [];
        for (let j = 0; j < cols; j++) {
          let missing = false;
          const at = args.map((a, k) => {
            const g = grids[k];
            if (!g) return a;
            const gi = g.length === 1 ? 0 : i, gj = (g[0]?.length ?? 0) === 1 ? 0 : j;
            if (gi >= g.length || gj >= (g[gi]?.length ?? 0)) missing = true;
            return { value: g[gi]?.[gj] ?? null, isArray: false };
          });
          if (missing) { row.push(NA); continue; }
          const v = attempt(() => fn(...head, ...at));
          row.push(Array.isArray(v) ? (v as unknown[][])[0]?.[0] ?? null : v);
        }
        out.push(row);
      }
      return out;
    };
    (wrapped as { __bc?: boolean }).__bc = true;
    fns[name] = wrapped;
  }
}

// Statistics over values: an error anywhere in their data is their result, as in Excel.
const ERROR_FNS = (
  "PRODUCT SUMSQ STDEV STDEV.S STDEV.P STDEVP VAR VAR.S VAR.P VARP MEDIAN LARGE SMALL PERCENTILE PERCENTILE.INC " +
  "PERCENTILE.EXC QUARTILE QUARTILE.INC QUARTILE.EXC MODE MODE.SNGL GEOMEAN HARMEAN AVEDEV DEVSQ KURT SKEW SKEW.P " +
  "SUMPRODUCT SUMX2MY2 SUMX2PY2 SUMXMY2 CORREL PEARSON COVAR COVARIANCE.P COVARIANCE.S SLOPE INTERCEPT RSQ STEYX " +
  "TRIMMEAN PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC"
).split(" ");

const isErrValue = (v: unknown): boolean => !!v && typeof v === "object" && !Array.isArray(v) && "_error" in (v as object);

/** The first error in an argument's values, if any. */
function firstError(v: unknown): unknown {
  if (isErrValue(v)) return v;
  if (Array.isArray(v)) {
    for (const x of v) { const e = firstError(x); if (e) return e; }
    return undefined;
  }
  if (v && typeof v === "object" && "value" in (v as object)) return firstError((v as { value: unknown }).value);
  return undefined;
}

/** Make the statistics functions return the first error in their arguments. */
export function propagateErrors(parser: unknown): void {
  const p = parser as { functions?: Record<string, (...a: unknown[]) => unknown>; funsNeedContextAndNoDataRetrieve?: string[] };
  const fns = p.functions;
  if (!fns) return;
  for (const name of ERROR_FNS) {
    const fn = fns[name];
    if (!fn || p.funsNeedContextAndNoDataRetrieve?.includes(name) || (fn as { __err?: boolean }).__err) continue;
    const wrapped = (...args: unknown[]): unknown => {
      for (const a of args) { const e = firstError(a); if (e) return e; }
      return fn(...args);
    };
    (wrapped as { __err?: boolean }).__err = true;
    fns[name] = wrapped;
  }
}

// Functions of numbers: a text argument that is not a number is #VALUE!.
const NUMERIC_FNS = (
  "ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR EVEN ODD SQRT EXP LN LOG LOG10 POWER MOD QUOTIENT " +
  "SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH ASINH ACOSH ATANH DEGREES RADIANS FACT FACTDOUBLE COMBIN PERMUT " +
  "PMT PV FV NPER RATE IPMT PPMT CUMIPMT CUMPRINC SLN SYD DB DDB EFFECT NOMINAL BITAND BITOR BITXOR DEC2HEX DEC2BIN DEC2OCT"
).split(" ");
// Functions that take one value per argument: an error argument is the result.
const SCALAR_ERROR_FNS = [...NUMERIC_FNS, ...(
  "LEFT RIGHT MID LEN UPPER LOWER PROPER TRIM CLEAN SUBSTITUTE REPLACE REPT FIND SEARCH EXACT CONCAT CONCATENATE " +
  "TEXTJOIN TEXT VALUE FIXED DOLLAR CODE CHAR YEAR MONTH DAY WEEKDAY HOUR MINUTE SECOND EDATE EOMONTH DATE TIME"
).split(" ")];

/** Make scalar functions return an error argument, and numeric ones refuse text that is not a number. */
export function guardScalarArgs(parser: unknown): void {
  const p = parser as { functions?: Record<string, (...a: unknown[]) => unknown>; funsNeedContext?: string[]; funsNeedContextAndNoDataRetrieve?: string[] };
  const fns = p.functions;
  if (!fns) return;
  const numeric = new Set(NUMERIC_FNS);
  for (const name of SCALAR_ERROR_FNS) {
    const fn = fns[name];
    if (!fn || p.funsNeedContextAndNoDataRetrieve?.includes(name) || p.funsNeedContext?.includes(name) || (fn as { __guard?: boolean }).__guard) continue;
    const isNum = numeric.has(name);
    const wrapped = (...args: unknown[]): unknown => {
      for (const a of args) {
        const w = a as { value?: unknown; omitted?: boolean } | null;
        if (!w || typeof w !== "object" || w.omitted || !("value" in w)) continue;
        const v = w.value;
        if (isErrValue(v)) return v;
        if (isNum && typeof v === "string" && (v.trim() === "" || !Number.isFinite(Number(v)))) return FE.VALUE;
      }
      return fn(...args);
    };
    (wrapped as { __guard?: boolean }).__guard = true;
    fns[name] = wrapped;
  }
}

type Helpers = { accept: (param: unknown, type?: unknown, defValue?: unknown, ...rest: unknown[]) => unknown; __blanks?: boolean };

/** A blank cell passed to a function is 0, "" or FALSE, as the function expects. The engine kept it
    as its wrapper object, so LEN(blank) was 15 ("[object Object]") and ROUND(blank,0) an error. */
export function acceptBlanks(FP: { FormulaHelpers?: Helpers; Types?: Record<string, unknown> }): void {
  const H = FP.FormulaHelpers, T = FP.Types;
  if (!H || !T || H.__blanks) return;
  const orig = H.accept.bind(H);
  H.accept = (param, type0, defValue, ...rest) => {
    const type = Array.isArray(type0) ? type0[0] : type0;
    if (param != null && typeof param === "object" && !Array.isArray(param) && "value" in param && (param as { value: unknown }).value == null) {
      if ((param as { omitted?: boolean }).omitted && defValue !== undefined) return defValue;
      if (type === T.STRING) return "";
      if (type === T.NUMBER || type === T.NUMBER_NO_BOOLEAN) return 0;
      if (type === T.BOOLEAN) return false;
    }
    return orig(param, type0, defValue, ...rest);
  };
  H.__blanks = true;
}
