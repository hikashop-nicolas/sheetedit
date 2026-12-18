// Implicit intersection for legacy (pre-dynamic-array) formulas, done on the formula text: a range
// where one value is expected (an operand, or an argument of a one-value function) becomes the cell
// on the formula's own row or column. Ranges passed whole to SUM, SUMPRODUCT, INDEX... stay ranges.

import { colToLetters, lettersToCol } from "./model";

// Functions that read one value per argument, so a range there is intersected.
const SCALAR = new Set((
  "LEN LEFT RIGHT MID UPPER LOWER PROPER TRIM CLEAN VALUE TEXT FIND SEARCH SUBSTITUTE REPLACE REPT EXACT CODE CHAR " +
  "UNICODE UNICHAR FIXED DOLLAR NUMBERVALUE ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR EVEN ODD " +
  "SQRT EXP LN LOG LOG10 POWER MOD QUOTIENT SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH ASINH ACOSH ATANH " +
  "DEGREES RADIANS FACT ISERROR ISERR ISNA ISNUMBER ISTEXT ISBLANK ISLOGICAL ISNONTEXT ISEVEN ISODD YEAR MONTH DAY " +
  "HOUR MINUTE SECOND WEEKDAY DATE TIME DATEVALUE TIMEVALUE EDATE EOMONTH NOT IF IFERROR IFNA N CHOOSE CONCATENATE " +
  "ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD DISC DOLLARDE DOLLARFR DURATION MDURATION INTRATE ISPMT ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PRICE PRICEDISC PRICEMAT RECEIVED RRI TBILLEQ TBILLPRICE TBILLYIELD VDB YIELD YIELDDISC YIELDMAT EUROCONVERT ERF.PRECISE ERFC.PRECISE PERMUT PERMUTATIONA CONVERT ASC JIS DBCS VALUETOTEXT HYPERLINK PHONETIC"
).split(" "));
// Functions whose listed arguments (0-based) read one value while the others take a reference.
const SCALAR_ARGS: Record<string, number[]> = {
  OFFSET: [1, 2, 3, 4], VLOOKUP: [0, 2, 3], HLOOKUP: [0, 2, 3], MATCH: [0, 2], INDEX: [1, 2, 3],
  LARGE: [1], SMALL: [1], PERCENTILE: [1], QUARTILE: [1], RANK: [0, 2],
  TRIMMEAN: [1], "PERCENTILE.EXC": [1], "QUARTILE.EXC": [1], "RANK.AVG": [0, 2], FORECAST: [0], "FORECAST.LINEAR": [0],
  "Z.TEST": [1, 2], ZTEST: [1, 2], "T.TEST": [2, 3], TTEST: [2, 3], PROB: [2, 3], LINEST: [2, 3], LOGEST: [2, 3],
  TREND: [3], GROWTH: [3], FVSCHEDULE: [0], "FORECAST.ETS": [3, 4, 5], "FORECAST.ETS.CONFINT": [3, 4, 5, 6],
  "FORECAST.ETS.STAT": [2, 3, 4, 5], "FORECAST.ETS.SEASONALITY": [2, 3],
};
// Functions whose arguments are arrays: an expression over a range inside them keeps the whole range.
const ARRAY_CONTEXT = new Set((
  "SUMPRODUCT MMULT TRANSPOSE FREQUENCY LOOKUP MATCH INDEX TREND GROWTH LINEST LOGEST MDETERM MINVERSE SUMX2MY2 " +
  "SUMX2PY2 SUMXMY2 TTEST T.TEST FTEST F.TEST CHITEST CHISQ.TEST CORREL PEARSON COVAR COVARIANCE.P COVARIANCE.S " +
  "SLOPE INTERCEPT RSQ STEYX FORECAST PROB SKEW SKEW.P MODE.MULT MINVERSE"
).split(" "));

const OPS = "+-*/^&=<>";
// A range, optionally sheet-qualified: A1:B2, A:B or 1:2.
const RANGE = /^(?:('(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?(\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![A-Za-z0-9_(!.])/;

function intersect(ref: string, row: number, col: number): string | null {
  let m = /^\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
  let c1: number, c2: number, r1: number, r2: number;
  if (m) { c1 = lettersToCol(m[1]!); r1 = Number(m[2]); c2 = lettersToCol(m[3]!); r2 = Number(m[4]); }
  else if ((m = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/.exec(ref))) { c1 = lettersToCol(m[1]!); c2 = lettersToCol(m[2]!); r1 = 1; r2 = 1048576; }
  else if ((m = /^\$?(\d+):\$?(\d+)$/.exec(ref))) { r1 = Number(m[1]); r2 = Number(m[2]); c1 = 1; c2 = 16384; }
  else return null;
  [r1, r2] = [Math.min(r1, r2), Math.max(r1, r2)];
  [c1, c2] = [Math.min(c1, c2), Math.max(c1, c2)];
  const r = r1 === r2 ? r1 : row >= r1 && row <= r2 ? row : -1;
  const c = c1 === c2 ? c1 : col >= c1 && col <= c2 ? col : -1;
  return r < 0 || c < 0 ? null : `${colToLetters(c)}${r}`;
}

/** The formula with each range in a one-value position replaced by its cell on (row, col), or #VALUE!. */
export function intersectScalarRanges(f: string, row: number, col: number): string {
  const stack: string[] = []; // enclosing calls, innermost last ("" for a plain parenthesis)
  const argAt: number[] = []; // the argument index inside each enclosing call
  let out = "";
  const prevSig = (): string => { for (let k = out.length - 1; k >= 0; k--) if (out[k] !== " ") return out[k]!; return ""; };
  for (let i = 0; i < f.length; ) {
    const ch = f[i]!;
    if (ch === '"') {
      let j = i + 1;
      while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1;
      out += f.slice(i, j + 1); i = j + 1; continue;
    }
    if (ch === "{") { const j = f.indexOf("}", i); const e = j < 0 ? f.length : j + 1; out += f.slice(i, e); i = e; continue; }
    const before = f[i - 1] ?? "";
    if (!/[A-Za-z0-9_.$']/.test(before)) {
      const m = RANGE.exec(f.slice(i, i + 300));
      if (m) {
        const tok = m[0];
        let k = i + tok.length;
        while (f[k] === " ") k++;
        const next = f[k] ?? "", prev = prevSig();
        const fn = [...stack].reverse().find((s) => s !== "") ?? "";
        const inner = stack[stack.length - 1] ?? "";
        const posScalar = inner !== "" && SCALAR_ARGS[inner]?.includes(argAt[argAt.length - 1] ?? 0) && (prev === "(" || prev === ",") && (next === ")" || next === ",");
        const operand = OPS.includes(next) || (OPS.includes(prev) && prev !== "");
        const top = stack.length === 0 || stack.every((s) => s === "");
        const scalar = top || SCALAR.has(fn) || posScalar || (operand && !ARRAY_CONTEXT.has(fn));
        if (scalar && next !== ":" && prev !== ":") {
          const cell = intersect(m[2]!, row, col);
          out += cell ? (m[1] ? `${m[1]}!` : "") + cell : "#VALUE!";
        } else out += tok;
        i += tok.length;
        continue;
      }
      const call = /^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/.exec(f.slice(i, i + 80));
      if (call) { stack.push(call[1]!.toUpperCase().replace(/^_XLFN\./, "")); argAt.push(0); out += call[0]; i += call[0].length; continue; }
    }
    if (ch === "(") { stack.push(""); argAt.push(0); }
    else if (ch === ")") { stack.pop(); argAt.pop(); }
    else if (ch === "," && argAt.length) argAt[argAt.length - 1]!++;
    out += ch;
    i++;
  }
  return out;
}
