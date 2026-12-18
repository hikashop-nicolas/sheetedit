// ODF names Excel-only functions COM.MICROSOFT.<name> and old statistics LEGACY.<name>; its own FLOOR,
// CEILING, FDIST and FINV differ from Excel's. Recalc reads through these maps, the writer adds the prefixes back.

const MS_ONLY = (
  "CEILING.PRECISE ISO.CEILING FLOOR.PRECISE CONCAT TEXTJOIN IFS SWITCH MINIFS MAXIFS XLOOKUP XMATCH FILTER SORT " +
  "SORTBY UNIQUE SEQUENCE RANDARRAY LET WORKDAY.INTL NETWORKDAYS.INTL F.DIST.RT F.INV.RT F.TEST " +
  "NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST CHISQ.DIST " +
  "CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST BETA.DIST BETA.INV BINOM.DIST BINOM.INV CONFIDENCE.NORM " +
  "CONFIDENCE.T COVARIANCE.P COVARIANCE.S EXPON.DIST GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST " +
  "LOGNORM.DIST LOGNORM.INV MODE.MULT MODE.SNGL NEGBINOM.DIST PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC " +
  "PERCENTRANK.INC POISSON.DIST QUARTILE.EXC QUARTILE.INC RANK.AVG RANK.EQ STDEV.P STDEV.S VAR.P VAR.S " +
  "WEIBULL.DIST Z.TEST ERF.PRECISE ERFC.PRECISE AGGREGATE FORECAST.LINEAR CEILING.MATH FLOOR.MATH " +
  "FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT ENCODEURL FILTERXML WEBSERVICE " +
  "CHOOSECOLS CHOOSEROWS DROP EXPAND HSTACK VSTACK TAKE TOCOL TOROW WRAPCOLS WRAPROWS TEXTAFTER TEXTBEFORE TEXTSPLIT " +
  // Excel functions LibreOffice does not know: COM.MICROSOFT. keeps them recognisable on the way back.
  "ARRAYTOTEXT VALUETOTEXT BAHTTEXT BINOM.DIST.RANGE BYCOL BYROW MAP REDUCE SCAN MAKEARRAY LAMBDA ISOMITTED " +
  "GROUPBY PIVOTBY PERCENTOF TRIMRANGE REGEXTEST REGEXEXTRACT REGEXREPLACE IMAGE STOCKHISTORY TRANSLATE " +
  "DETECTLANGUAGE COPILOT ANCHORARRAY SINGLE DBCS PHONETIC CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY " +
  "CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE RTD CALL REGISTER.ID"
).split(" ");
// OpenFormula names that differ from Excel's, and LibreOffice's own functions under their namespaces.
const RENAMED: Record<string, string> = { "F.DIST": "FDIST", "F.INV": "FINV", FORMULATEXT: "FORMULA", "SKEW.P": "SKEWP" };
const LO_OWN: Record<string, string> = Object.fromEntries([
  ..."CURRENT DAYSINMONTH DAYSINYEAR EASTERSUNDAY ERRORTYPE ISLEAPYEAR MONTHS ROT13 STYLE WEEKS WEEKSINYEAR YEARS"
    .split(" ").map((n) => [n, "ORG.OPENOFFICE." + n]),
  ..."COLOR FOURIER RAND.NV RANDBETWEEN.NV RAWSUBTRACT REGEX ROUNDSIG WEEKNUM_OOO FORECAST.ETS.ADD FORECAST.ETS.MULT FORECAST.ETS.PI.ADD FORECAST.ETS.PI.MULT FORECAST.ETS.STAT.ADD FORECAST.ETS.STAT.MULT"
    .split(" ").map((n) => [n, "ORG.LIBREOFFICE." + n]),
]);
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
      .replace(/\bORG\.OPENOFFICE\.CONVERT\s*\(/gi, "CONVERT.OOO(")
      .replace(/\b(?:COM\.MICROSOFT|LEGACY|ORG\.OPENOFFICE|ORG\.LIBREOFFICE)\.(?=[A-Z_])/gi, ""),
  );
}

const MS_RE = new RegExp(`(?<![\\w.])(${MS_ONLY.map((n) => n.replace(/\./g, "\\.")).join("|")})(?=\\s*\\()`, "gi");
const LEGACY_RE = new RegExp(`(?<![\\w.])(${LEGACY.join("|")})(?=\\s*\\()`, "gi");
const OTHER_RE = new RegExp(`(?<![\\w.])(${[...Object.keys(RENAMED), ...Object.keys(LO_OWN)].map((n) => n.replace(/\./g, "\\.")).join("|")})(?=\\s*\\()`, "gi");

/** A typed (Excel-spelled) formula's function names as ODF writes them. */
export function excelNamesToOdf(f: string): string {
  return outsideStrings(f, (s) =>
    s.replace(/(?<![\w.])_xl(?:fn|ws|pm)\./gi, "")
      .replace(MS_RE, (n) => `COM.MICROSOFT.${n.toUpperCase()}`).replace(LEGACY_RE, (n) => `LEGACY.${n.toUpperCase()}`)
      .replace(OTHER_RE, (n) => RENAMED[n.toUpperCase()] ?? LO_OWN[n.toUpperCase()]!),
  );
}
