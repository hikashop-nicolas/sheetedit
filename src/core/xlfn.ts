import { matchParen, splitArgs, substitute } from "./let-expand";

// Excel stores functions newer than Excel 2007 as _xlfn.NAME (FILTER and SORT as _xlfn._xlws.NAME)
// and LET / LAMBDA parameters as _xlpm.name; without them Excel reads the formula as #NAME?. A
// formula typed in the editor carries none of that, so the xlsx writer adds them here.

const FUTURE = new Set((
  "ACOT ACOTH AGGREGATE ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR " +
  "BITRSHIFT BITXOR CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST COMBINA " +
  "CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL ERF.PRECISE " +
  "ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS " +
  "FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST " +
  "GAMMA.INV GAMMALN.PRECISE GAUSS HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN " +
  "ISFORMULA ISOWEEKNUM LOGNORM.DIST LOGNORM.INV MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST " +
  "NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC " +
  "PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC RANK.AVG RANK.EQ RRI SEC " +
  "SECH SHEET SHEETS SKEW.P STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TEXTJOIN UNICHAR " +
  "UNICODE VAR.P VAR.S WEBSERVICE WEIBULL.DIST WORKDAY.INTL XOR Z.TEST ENCODEURL " +
  "ANCHORARRAY ARRAYTOTEXT BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK ISOMITTED LAMBDA LET " +
  "MAKEARRAY MAP RANDARRAY REDUCE SCAN SEQUENCE SINGLE SORT SORTBY TAKE TEXTAFTER TEXTBEFORE TEXTSPLIT TOCOL TOROW " +
  "UNIQUE VALUETOTEXT VSTACK WRAPCOLS WRAPROWS XLOOKUP XMATCH STOCKHISTORY GROUPBY PIVOTBY PERCENTOF TRIMRANGE " +
  "REGEXTEST REGEXEXTRACT REGEXREPLACE IMAGE TRANSLATE DETECTLANGUAGE COPILOT"
).split(" "));
const WORKSHEET_NS = new Set(["FILTER", "SORT"]);

const outsideStrings = (f: string, fn: (s: string) => string): string =>
  f.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : fn(part))).join("");

/** Prefix the parameter names of every LET and LAMBDA with _xlpm., in their bodies too. */
function prefixParams(f: string): string {
  let s = f;
  const re = /(?<![\w.])(?:_xlfn\.)?(LET|LAMBDA)\s*\(/gi;
  for (let from = 0, guard = 0; guard < 200; guard++) {
    re.lastIndex = from;
    let m: RegExpExecArray | null;
    // Skip matches inside string literals.
    do m = re.exec(s); while (m && (s.slice(0, m.index).split('"').length - 1) % 2 === 1);
    if (!m) break;
    const open = s.indexOf("(", m.index), close = matchParen(s, open);
    if (close < 0) break;
    const args = splitArgs(s.slice(open + 1, close));
    const isLet = m[1]!.toUpperCase() === "LET";
    const names = args.map((_, i) => (i < args.length - 1 && (!isLet || i % 2 === 0) ? i : -1)).filter((i) => i >= 0);
    for (const i of names) {
      const raw = args[i]!.trim();
      if (!/^[A-Za-z_][\w.]*$/.test(raw) || /^_xlpm\./i.test(raw)) continue;
      args[i] = args[i]!.replace(raw, `_xlpm.${raw}`);
      for (let j = i + 1; j < args.length; j++) {
        args[j] = substitute(args[j]!, raw, `_xlpm.${raw}`);
        args[j] = outsideStrings(args[j]!, (p) => p.replace(new RegExp(`(?<![\\w.])${raw.replace(/\./g, "\\.")}(?=\\s*\\()`, "gi"), `_xlpm.${raw}`));
      }
    }
    s = s.slice(0, open + 1) + args.join(",") + s.slice(close);
    from = open + 1;
  }
  return s;
}

/** A formula as an .xlsx file stores it: future functions and LET/LAMBDA parameters prefixed. */
export function toFileFormula(f: string): string {
  let out = outsideStrings(f, (s) => s.replace(/(?<![\w.])([A-Za-z][A-Za-z0-9.]*)(?=\s*\()/g, (name) => {
    const up = name.toUpperCase();
    if (!FUTURE.has(up)) return name;
    return (WORKSHEET_NS.has(up) ? "_xlfn._xlws." : "_xlfn.") + up;
  }));
  if (/(?:LET|LAMBDA)\s*\(/i.test(out)) out = prefixParams(out);
  return out;
}
