// ODF names Excel-only functions COM.MICROSOFT.<name> and old statistics LEGACY.<name>; its own FLOOR,
// CEILING, FDIST and FINV differ from Excel's. Recalc reads through these maps, the writer adds the prefixes back.

const MS_ONLY = (
  "CEILING.PRECISE ISO.CEILING FLOOR.PRECISE CONCAT TEXTJOIN IFS SWITCH MINIFS MAXIFS XLOOKUP XMATCH FILTER SORT " +
  "SORTBY UNIQUE SEQUENCE RANDARRAY LET WORKDAY.INTL NETWORKDAYS.INTL F.DIST F.DIST.RT F.INV F.INV.RT F.TEST " +
  "NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST CHISQ.DIST " +
  "CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST BETA.DIST BETA.INV BINOM.DIST BINOM.INV CONFIDENCE.NORM " +
  "CONFIDENCE.T COVARIANCE.P COVARIANCE.S EXPON.DIST GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST " +
  "LOGNORM.DIST LOGNORM.INV MODE.MULT MODE.SNGL NEGBINOM.DIST PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC " +
  "PERCENTRANK.INC POISSON.DIST QUARTILE.EXC QUARTILE.INC RANK.AVG RANK.EQ STDEV.P STDEV.S VAR.P VAR.S " +
  "WEIBULL.DIST Z.TEST ERF.PRECISE ERFC.PRECISE AGGREGATE FORECAST.LINEAR"
).split(" ");
const LEGACY = "CHIDIST CHIINV CHITEST NORMSDIST NORMSINV TDIST".split(" "); // FDIST/FINV typed in .ods keep ODF meaning

/** Apply `fn` to the parts of a formula outside string literals. */
function outsideStrings(f: string, fn: (chunk: string) => string): string {
  return f.split(/("(?:[^"]|"")*")/).map((part, i) => (i % 2 ? part : fn(part))).join("");
}

/** An ODF formula's function names as recalc evaluates them (the formula text itself is unchanged). */
export function odfNamesForCalc(f: string): string {
  if (!/FLOOR|CEILING|FDIST|FINV|\./i.test(f)) return f;
  return outsideStrings(f, (s) =>
    s
      .replace(/\bCOM\.MICROSOFT\.(FLOOR|CEILING)\s*\(/gi, (_m, n: string) => `${n.toUpperCase()}.XCL(`)
      .replace(/(?<![\w.])(FLOOR|CEILING|FDIST|FINV)\s*\(/gi, (_m, n: string) => `${n.toUpperCase()}.ODF(`)
      .replace(/\b(?:COM\.MICROSOFT|LEGACY|ORG\.OPENOFFICE)\.(?=[A-Z])/gi, ""),
  );
}

const MS_RE = new RegExp(`(?<![\\w.])(${MS_ONLY.map((n) => n.replace(/\./g, "\\.")).join("|")})(?=\\s*\\()`, "gi");
const LEGACY_RE = new RegExp(`(?<![\\w.])(${LEGACY.join("|")})(?=\\s*\\()`, "gi");

/** A typed (Excel-spelled) formula's function names as ODF writes them. */
export function excelNamesToOdf(f: string): string {
  return outsideStrings(f, (s) =>
    s.replace(MS_RE, (n) => `COM.MICROSOFT.${n.toUpperCase()}`).replace(LEGACY_RE, (n) => `LEGACY.${n.toUpperCase()}`),
  );
}
