import { broadcastOperators } from "./array-ops";
import FormulaParser from "fast-formula-parser";
import type { Cell, CellKind, Sheet, Workbook } from "./model";
import { MAX_ROW, colToLetters, commaDecimalText, ensureCell, lettersToCol, formatNumber, getCell, numToStr, parseA1Ref, shiftFormula, typedValue } from "./model";
import { isDateFmt } from "./dates";
import { dynamicArrayFunctions } from "./dynamic-arrays";
import { extraFunctions } from "./functions";
import { financialFunctions } from "./financial";
import { allowRawRefs, fixBlankCompare, fixBlankResults, fixIndexSheet, referenceFunctions } from "./reference-fns";
import { expandLet, hasLet } from "./let-expand";
import { expandTableRefs, hasTableRef, tableBodyRef } from "./table-refs";
import { deferredMayBeUncomputed, isSheetLoaded } from "./lazy-sheet";
import { expandValueNames, findName, forgetValueNames } from "./names";
import { SPAN_FUNCTIONS, expandSheetSpans, type SheetExtent } from "./sheet-span";
import { cutWholeColumnArgs, hasAnchoredLine, spelledWholeColumns, unanchorLines } from "./whole-lines";

/** "=A1:A9" in a pre-dynamic-array formula: the cell of that range on the formula's own row
    (or column), or #VALUE! when it has none, which is Excel's implicit intersection. */
function intersectInline(f: string, row: number, col: number): string {
  const m = /^((?:'[^']+'|[^!]+)!)?\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(f);
  if (!m) return f;
  const sheet = m[1] ?? "";
  const c1 = lettersToCol(m[2]!), r1 = Number(m[3]), c2 = lettersToCol(m[4]!), r2 = Number(m[5]);
  if (c1 === c2 && r1 === r2) return `${sheet}${m[2]}${r1}`; // one cell is just that cell
  if (c1 === c2 && row >= Math.min(r1, r2) && row <= Math.max(r1, r2)) return `${sheet}${m[2]}${row}`;
  if (r1 === r2 && col >= Math.min(c1, c2) && col <= Math.max(c1, c2)) return `${sheet}${colToLetters(col)}${r1}`;
  return "#VALUE!";
}

const FormulaErr = (FormulaParser as unknown as { FormulaError: new (code: string) => object }).FormulaError;

/** A cell as a formula reads it: an error cell is the error itself, so ISNA/IFERROR see it. */
function argValue(c: Cell | undefined): unknown {
  if (c?.kind === "e" && /^#[A-Z0-9/!?.]+$/.test(c.value)) return new FormulaErr(c.value);
  return typedValue(c);
}

/**
 * A name spelled like column letters (A, B, ATT) parses as a column, so put its target in
 * its place. Strings, quoted sheets, functions, A:A spans and qualified refs are left alone.
 */
function inlineColumnNames(f: string, names: Map<string, string> | undefined): string {
  if (!names?.size) return f;
  let cols: Map<string, string> | undefined;
  for (const [n, ref] of names) {
    if (/^[A-Za-z]{1,3}$/.test(n) && !ref.startsWith("#")) (cols ??= new Map()).set(n.toUpperCase(), ref);
  }
  if (!cols) return f;
  let out = "";
  for (let i = 0; i < f.length; ) {
    const ch = f[i]!;
    if (ch === '"' || ch === "'") { // copy a string or a quoted sheet name whole
      let j = i + 1;
      while (j < f.length && !(f[j] === ch && f[j + 1] !== ch)) j += f[j] === ch ? 2 : 1;
      out += f.slice(i, j + 1); i = j + 1; continue;
    }
    const m = /^[A-Za-z_\\][A-Za-z0-9_.\\]*/.exec(f.slice(i, i + 256));
    if (!m) { out += ch; i++; continue; }
    const word = m[0], prev = f[i - 1] ?? "", next = f[i + word.length] ?? "";
    const ref = cols.get(word.toUpperCase());
    const free = !/[A-Za-z0-9_.$!:\]]/.test(prev) && !/[(:!$\d]/.test(next);
    out += ref && free ? ref : word;
    i += word.length;
  }
  return out;
}

const SUBTOTAL_RE = /\b(?:SUBTOTAL|AGGREGATE)\s*\(/i;

type CellRef = { sheet: string; row: number; col: number };
type RangeRef = { sheet: string; from: { row: number; col: number }; to: { row: number; col: number } };

/** A name's target: the formula's own sheet-scoped name first, then the workbook's, any case. */
function nameTarget(wb: Workbook, name: string, sheet?: string): string | undefined {
  const low = name.toLowerCase();
  const local = sheet != null ? wb.localNames?.find((n) => n.sheet === sheet && n.name.toLowerCase() === low) : undefined;
  if (local) return local.ref;
  const k = findName(wb.definedNames, name);
  return k != null ? wb.definedNames!.get(k) : undefined;
}

// Parse a defined-name target ("Sheet1!$A$1:$B$2", "A1") into a cell or range reference for
// fast-formula-parser. The $ absolute markers and an optional (quoted) sheet prefix are handled.
function parseNameRef(ref: string, defaultSheet: string): CellRef | RangeRef | null {
  let sheet = defaultSheet;
  let body = ref.trim();
  const bang = body.lastIndexOf("!");
  if (bang >= 0) {
    sheet = body.slice(0, bang).replace(/^'|'$/g, "").replace(/''/g, "'");
    body = body.slice(bang + 1);
  }
  const parts = body.split(":");
  const a = parseA1Ref(parts[0]!.replace(/\$/g, ""));
  if (!a) return null;
  if (parts.length === 1) return { sheet, row: a.row, col: a.col };
  const b = parseA1Ref(parts[1]!.replace(/\$/g, ""));
  if (!b) return null;
  return {
    sheet,
    from: { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) },
    to: { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) },
  };
}
/** Each sheet's used extent for 3D ranges: scanned once, then widened by later writes (spills). */
function sheetExtents(wb: Workbook): SheetExtent {
  const scanned = new Map<Sheet, { rows: number; cols: number }>();
  return (name) => {
    const sheet = wb.sheets.find((s) => s.name === name);
    if (!sheet) return undefined;
    let e = scanned.get(sheet);
    if (!e) {
      e = { rows: 0, cols: 0 };
      for (const c of sheet.cells.values()) {
        if (c.row > e.rows) e.rows = c.row;
        if (c.col > e.cols) e.cols = c.col;
      }
      scanned.set(sheet, e);
    }
    return { rows: Math.max(e.rows, sheet.maxRow), cols: Math.max(e.cols, sheet.maxCol) };
  };
}

// Functions whose result cannot change when a whole column loses the blank rows past the data:
// blanks add nothing to them, and the lookups never land past the last value.
const WHOLE_COLUMN_SAFE = new Set([
  ...SPAN_FUNCTIONS, "SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "SUMPRODUCT",
  "VLOOKUP", "HLOOKUP", "MATCH", "XMATCH", "XLOOKUP", "INDEX",
  "IFERROR", "IFNA", "ROUND", "ROUNDUP", "ROUNDDOWN", "ABS", "INT",
]);

/** Whether a formula may read A:A as only the used rows: safe functions, no comparison (blank<5
    is TRUE) and not an array result. COUNTBLANK, COUNTIF(A:A,"") and ROWS keep the full column. */
function wholeColumnsCuttable(f: string): boolean {
  if (!/[A-Za-z]\s*:\s*\$?[A-Za-z]/.test(f)) return false;
  const bare = f.replace(/"(?:[^"]|"")*"/g, '""').replace(/'(?:[^']|'')*'/g, "''");
  if (/[<>=]/.test(bare)) return false;
  for (const m of bare.matchAll(/([A-Za-z_][A-Za-z0-9_.]*)\s*\(/g))
    if (!WHOLE_COLUMN_SAFE.has(m[1]!.toUpperCase().replace(/^_XLFN\./, "").replace(/^_XLWS\./, ""))) return false;
  return true;
}

/** The row every cuttable whole column stops at: the deepest used row of any sheet, so ranges
    from different sheets keep equal heights (SUMIF, SUMPRODUCT pair them up). */
function usedRowsOf(wb: Workbook, extentOf: SheetExtent): () => number {
  return () => wb.sheets.reduce((m, s) => Math.max(m, extentOf(s.name)?.rows ?? 0), 1);
}

// Past this many cells a range is cut to the sheet's used extent: materializing a whole sheet
// (A1:XFD1048576, or what a malformed range operator yields) would exhaust memory.
const HUGE_RANGE = 1 << 22;
type Pos = { row: number; col: number };
function capRange(from: Pos, to: Pos, sheetName: string | undefined, extentOf: SheetExtent): Pos {
  if ((to.row - from.row + 1) * (to.col - from.col + 1) <= HUGE_RANGE || sheetName == null) return to;
  const ext = extentOf(sheetName) ?? { rows: from.row, cols: from.col };
  return { row: Math.max(from.row, Math.min(to.row, ext.rows)), col: Math.max(from.col, Math.min(to.col, ext.cols)) };
}

// Parsed dependencies per (cell, prepared formula), kept across passes: an edit re-parses only
// what changed. Names resolve at parse time, so a change to them starts a fresh cache.
const depCaches = new WeakMap<Workbook, { sig: string; map: Map<string, Array<Record<string, unknown>>> }>();
function depCacheOf(wb: Workbook): Map<string, Array<Record<string, unknown>>> {
  const sig = JSON.stringify([[...(wb.definedNames ?? [])], wb.localNames ?? [], wb.tables?.length ?? 0]);
  let c = depCaches.get(wb);
  if (!c || c.sig !== sig) depCaches.set(wb, (c = { sig, map: new Map() }));
  return c.map;
}

// ---------------------------------------------------------------------------
// Recalc engine (shared)
// ---------------------------------------------------------------------------

export interface FNode {
  sheet: Sheet;
  cell: Cell;
  id: string;
  deps: Set<string>;
}

// Formulas whose result may be a 2-D array (so it must be requested whole and spilled).
const SPILL_FN_RE = /\b(?:UNIQUE|SORT|SORTBY|FILTER|SEQUENCE|TRANSPOSE|RANDARRAY|MMULT|MUNIT|TAKE|DROP|CHOOSEROWS|CHOOSECOLS|EXPAND|HSTACK|VSTACK|TOROW|TOCOL|WRAPROWS|WRAPCOLS|TEXTSPLIT)\s*\(/i;
// A bare range reference (optionally sheet-qualified), e.g. A1:C3 or Sheet2!$A$1:$B$9.
const BARE_RANGE_RE = /^(?:'[^']+'|[^!]+)?!?\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+$/;

export function applyResult(cell: Cell, res: unknown): void {
  let value: string;
  let kind: CellKind;
  if (res == null) {
    value = "";
    kind = "blank";
  } else if (typeof res === "number") {
    value = Number.isFinite(res) ? numToStr(res) : "#NUM!";
    kind = Number.isFinite(res) ? "n" : "e";
  } else if (typeof res === "boolean") {
    value = res ? "TRUE" : "FALSE";
    kind = "b";
  } else if (Array.isArray(res)) {
    applyResult(cell, (res[0] && (res[0] as unknown[])[0]) ?? "");
    return;
  } else if (typeof res === "object") {
    value = String(res); // FormulaError -> "#DIV/0!" etc.
    kind = "e";
  } else {
    value = String(res);
    kind = "s";
  }
  if (value !== cell.value || kind !== cell.kind) {
    cell.value = value;
    cell.kind = kind;
    cell.recomputed = true;
  }
  // Refresh the formatted display from the (possibly new) value.
  cell.display = kind === "n" && cell.numFmt != null ? formatNumber(cell.numFmt, value) ?? undefined : undefined;
  cell.displayRaw = undefined;
}

// ---------------------------------------------------------------------------
// Linear aggregate overrides. fast-formula-parser's built-in aggregates copy
// arrays per element while coercing arguments, which is quadratic on a range:
// one SUM over a 100k-row column took ~30s and froze the tab. These overrides
// receive the raw range arrays and run in a single pass. Semantics follow
// Excel: inside ranges only numbers count; direct literal booleans and
// numeric strings coerce; errors propagate.
// ---------------------------------------------------------------------------

interface AggState {
  sum: number;
  count: number;
  countA: number;
  min: number;
  max: number;
  err: unknown;
  /** Text typed as an argument that is not a number. */
  badText?: boolean;
}

function fastAggregates(): Record<string, (...args: unknown[]) => unknown> {
  const FE = (FormulaParser as unknown as { FormulaError: { new (n: string): object; DIV0: unknown; VALUE: unknown } }).FormulaError;
  const isErr = (v: unknown): boolean => v instanceof (FE as unknown as new (...a: never[]) => object);
  const feed = (agg: AggState, n: number) => {
    agg.sum += n;
    agg.count++;
    agg.countA++;
    if (n < agg.min) agg.min = n;
    if (n > agg.max) agg.max = n;
  };
  const walk = (v: unknown, inRange: boolean, agg: AggState): void => {
    if (agg.err || v == null) return;
    if (Array.isArray(v)) {
      for (const x of v) walk(x, true, agg);
      return;
    }
    if (typeof v === "object") {
      if (isErr(v)) {
        agg.err = v;
        return;
      }
      // Range/union wrappers carry their cells in .data; single results in .value.
      const o = v as { data?: unknown; value?: unknown; isCellRef?: boolean };
      if (o.data !== undefined) walk(o.data, true, agg);
      // A single-cell reference is a reference too: its text and booleans do not count.
      else if (o.value !== undefined) walk(o.value, inRange || o.isCellRef === true, agg);
      return;
    }
    if (typeof v === "number") {
      feed(agg, v);
      return;
    }
    if (!inRange && typeof v === "boolean") {
      feed(agg, v ? 1 : 0);
      return;
    }
    if (!inRange && typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v))) {
      feed(agg, Number(v));
      return;
    }
    if (!inRange && typeof v === "string") agg.badText = true; // =SUM("a") is #VALUE! in Excel; COUNT/COUNTA take it
    if (v !== "") agg.countA++; // non-numeric, non-empty: text or an in-range boolean
  };
  const run = (args: unknown[]): AggState => {
    const agg: AggState = { sum: 0, count: 0, countA: 0, min: Infinity, max: -Infinity, err: null };
    for (const a of args) walk(a, false, agg);
    return agg;
  };
  return {
    SUM: (...args) => {
      const a = run(args);
      return a.err ?? (a.badText ? FE.VALUE : a.sum);
    },
    AVERAGE: (...args) => {
      const a = run(args);
      if (a.err) return a.err;
      if (a.badText) return FE.VALUE;
      return a.count ? a.sum / a.count : FE.DIV0;
    },
    MIN: (...args) => {
      const a = run(args);
      return a.err ?? (a.badText ? FE.VALUE : a.count ? a.min : 0);
    },
    MAX: (...args) => {
      const a = run(args);
      return a.err ?? (a.badText ? FE.VALUE : a.count ? a.max : 0);
    },
    COUNT: (...args) => {
      const a = run(args);
      return a.err ?? a.count;
    },
    COUNTA: (...args) => {
      const a = run(args);
      return a.err ?? a.countA;
    },
    ...aFunctions(FE, isErr),
  };
}

// The "A" statistics (MAXA, VARA...): in a reference, text and FALSE count as 0 and TRUE as 1;
// a direct argument must be a number, a boolean or numeric text. The library left them empty.
function aFunctions(
  FE: { DIV0: unknown; VALUE?: unknown },
  isErr: (v: unknown) => boolean,
): Record<string, (...args: unknown[]) => unknown> {
  const collect = (args: unknown[]): number[] | { err: unknown } => {
    const vals: number[] = [];
    let err: unknown = null;
    const walk = (v: unknown, inRange: boolean): void => {
      if (err || v == null) return;
      if (Array.isArray(v)) {
        for (const x of v) walk(x, true);
        return;
      }
      if (typeof v === "object") {
        if (isErr(v)) {
          err = v;
          return;
        }
        const o = v as { data?: unknown; value?: unknown; isCellRef?: boolean; omitted?: boolean };
        if (o.omitted) return;
        if (o.data !== undefined) walk(o.data, true);
        else if (o.value !== undefined) walk(o.value, inRange || o.isCellRef === true);
        return;
      }
      if (typeof v === "number") vals.push(v);
      else if (typeof v === "boolean") vals.push(v ? 1 : 0);
      else if (typeof v === "string") {
        if (inRange) vals.push(0);
        else if (v.trim() !== "" && Number.isFinite(Number(v))) vals.push(Number(v));
        else err = FE.VALUE;
      }
    };
    for (const a of args) walk(a, false);
    return err ? { err } : vals;
  };
  const stat = (fn: (vals: number[]) => unknown) => (...args: unknown[]) => {
    const v = collect(args);
    return Array.isArray(v) ? fn(v) : v.err;
  };
  const variance = (v: number[], sample: boolean): number | unknown => {
    const n = v.length;
    if (n < (sample ? 2 : 1)) return FE.DIV0;
    const mean = v.reduce((a, b) => a + b, 0) / n;
    return v.reduce((a, b) => a + (b - mean) ** 2, 0) / (sample ? n - 1 : n);
  };
  const sqrt = (x: unknown) => (typeof x === "number" ? Math.sqrt(x) : x);
  return {
    MAXA: stat((v) => (v.length ? v.reduce((a, b) => (b > a ? b : a)) : 0)),
    MINA: stat((v) => (v.length ? v.reduce((a, b) => (b < a ? b : a)) : 0)),
    AVERAGEA: stat((v) => (v.length ? v.reduce((a, b) => a + b, 0) / v.length : FE.DIV0)),
    VARA: stat((v) => variance(v, true)),
    VARPA: stat((v) => variance(v, false)),
    STDEVA: stat((v) => sqrt(variance(v, true))),
    STDEVPA: stat((v) => sqrt(variance(v, false))),
  };
}

/**
 * Whether opening this workbook needs a calculation pass before anything is shown.
 *
 * True when a formula cell has no cached result: openpyxl and other libraries write the
 * formula and leave the value out, and a file is allowed to ship that way. Without this the
 * grid renders those cells empty, because rendering reads the cached value and only an edit
 * ever triggers the engine.
 *
 * False for the common case, where the producer stored every result, so a large workbook is
 * not recomputed for nothing on the way in.
 */
export function needsCalcOnLoad(wb: Workbook): boolean {
  // An unparsed sheet is asked through its bytes, so the check parses no sheet on open.
  return wb.sheets.some((sheet) => (isSheetLoaded(sheet) ? sheetNeedsCalc(sheet) : deferredMayBeUncomputed(sheet)));
}

/** Whether this sheet holds a formula stored without its result. Parses the sheet if needed. */
export function sheetNeedsCalc(sheet: Sheet): boolean {
  for (const cell of sheet.cells.values()) {
    if (cell.formula !== undefined && cell.uncomputed) return true;
  }
  return false;
}

export interface RecalcOptions {
  /** Leave every formula cell that already carries a result alone, computing only the blanks.
      The load pass uses this: this engine is not Excel, and a disagreement on a formula it
      renders differently would silently replace the file's own numbers with worse ones. */
  keepCached?: boolean;
}

/** Recompute every formula cell's cached value, in dependency order. */
export function recalc(wb: Workbook, opts: RecalcOptions = {}): void {
  forgetValueNames(wb.definedNames); // a name may point elsewhere since the last pass
  const FP = FormulaParser as unknown as {
    new (config: unknown): { parse(f: string, pos: unknown, allowReturnArray?: boolean): unknown };
    DepParser: new (config: unknown) => { parse(f: string, pos: unknown): Array<Record<string, unknown>> };
  };
  const FE = (FormulaParser as unknown as { FormulaError: { REF: unknown } }).FormulaError;
  const byName = new Map<string, Sheet>();
  for (const s of wb.sheets) byName.set(s.name, s);
  const sheetNames = wb.sheets.map((s) => s.name);
  const extentOf = sheetExtents(wb);
  const usedRows = usedRowsOf(wb, extentOf);
  let cutWhole = false; // set per formula: whole columns may stop at the used rows
  const defaultSheet = wb.sheets[0]?.name;
  /** Unknown sheet names are a reference error, not a silent read of sheet 1. */
  const sheetOf = (sheetName: string | undefined): Sheet | null | undefined => {
    if (sheetName == null) return defaultSheet ? byName.get(defaultSheet) : undefined;
    return byName.get(sheetName) ?? null; // null = named but missing
  };
  const lookup = (sheetName: string | undefined, r: number, c: number): Cell | undefined => {
    const sheet = sheetOf(sheetName);
    return sheet ? getCell(sheet, r, c) : undefined;
  };

  const nodes: FNode[] = [];
  const index = new Map<string, FNode>();
  const idOf = (sheetName: string, r: number, c: number) => `${sheetName} ${r}:${c}`;
  for (const sheet of wb.sheets) {
    for (const cell of sheet.cells.values()) {
      if (cell.formula == null) continue;
      cell.calcFailed = undefined; // re-diagnosed on every pass
      const node: FNode = { sheet, cell, id: idOf(sheet.name, cell.row, cell.col), deps: new Set() };
      nodes.push(node);
      index.set(node.id, node);
    }
  }
  if (!nodes.length) return;

  // Formula nodes per sheet, sorted by row, so a range dependency is found by binary-searching
  // the row band instead of scanning every formula cell (was O(refs x formulaCells)).
  const bySheet = new Map<string, FNode[]>();
  for (const node of nodes) {
    const arr = bySheet.get(node.sheet.name);
    if (arr) arr.push(node);
    else bySheet.set(node.sheet.name, [node]);
  }
  for (const arr of bySheet.values()) arr.sort((a, b) => a.cell.row - b.cell.row);

  // Resolve a defined name to a cell/range reference (null = unknown name -> #NAME?). A bare table
  // name is the other thing that looks like one: it means that table's data body.
  const nameToRef = (name: string, sheet?: string): CellRef | RangeRef | null => {
    const ref = nameTarget(wb, name, sheet);
    if (ref) return parseNameRef(ref, defaultSheet ?? "");
    const body = tableBodyRef(wb, name);
    return body ? parseNameRef(body, defaultSheet ?? "") : null;
  };

  /** What the parser actually sees: LET expanded, and structured table references turned into the
      plain ranges they name. Both are textual rewrites the engine has no notion of. */
  // The dependency pass and the evaluation pass prepare the same text: do it once.
  const prepared = new Map<string, string>();
  const prepare = (formula: string, row: number): string => {
    const key = `${usedRows()}|${hasTableRef(formula) ? row : ""}|${formula}`;
    const hit = prepared.get(key);
    if (hit !== undefined) return hit;
    const out = prepareOnce(formula, row);
    prepared.set(key, out);
    return out;
  };
  const prepareOnce = (formula: string, row: number): string => {
    let f = formula;
    if (hasTableRef(f)) f = expandTableRefs(f, wb, row);
    if (hasLet(f)) f = expandLet(f);
    f = expandSheetSpans(expandValueNames(inlineColumnNames(f, wb.definedNames), wb.definedNames), sheetNames, extentOf);
    if (hasAnchoredLine(f)) f = unanchorLines(f);
    return cutWholeColumnArgs(spelledWholeColumns(f), usedRows());
  };

  const depParser = new FP.DepParser({ onVariable: (name: string, sheet?: string) => nameToRef(name, sheet) });
  const depCache = depCacheOf(wb);
  for (const node of nodes) {
    let refs: Array<Record<string, unknown>> = [];
    try {
      const depSrc = prepare(node.cell.formula!, node.cell.row);
      const key = `${node.sheet.name}\u0001${node.cell.row}:${node.cell.col}\u0001${depSrc}`;
      const hit = depCache.get(key);
      if (hit) refs = hit;
      else {
        refs = depParser.parse(depSrc, { row: node.cell.row, col: node.cell.col, sheet: node.sheet.name });
        if (depCache.size > 200000) depCache.clear();
        depCache.set(key, refs);
      }
    } catch {
      refs = [];
    }
    for (const ref of refs) {
      const sName = (ref.sheet as string) ?? node.sheet.name;
      if (ref.from) {
        const from = ref.from as { row: number; col: number };
        const to = ref.to as { row: number; col: number };
        const arr = bySheet.get(sName);
        if (arr) {
          let lo = 0;
          let hi = arr.length;
          while (lo < hi) {
            const mid = (lo + hi) >> 1;
            if (arr[mid]!.cell.row < from.row) lo = mid + 1;
            else hi = mid;
          }
          for (let i = lo; i < arr.length && arr[i]!.cell.row <= to.row; i++) {
            const col = arr[i]!.cell.col;
            if (col >= from.col && col <= to.col) node.deps.add(arr[i]!.id);
          }
        }
      } else {
        const depId = idOf(sName, ref.row as number, ref.col as number);
        if (index.has(depId)) node.deps.add(depId);
      }
    }
  }

  // Kahn topological sort: dependencies evaluated before dependents.
  const indeg = new Map<string, number>();
  const dependents = new Map<string, string[]>();
  for (const node of nodes) indeg.set(node.id, node.deps.size);
  for (const node of nodes)
    for (const d of node.deps) {
      if (!dependents.has(d)) dependents.set(d, []);
      dependents.get(d)!.push(node.id);
    }
  const queue: string[] = [];
  for (const node of nodes) if ((indeg.get(node.id) ?? 0) === 0) queue.push(node.id);
  const order: FNode[] = [];
  while (queue.length) {
    const id = queue.shift()!;
    order.push(index.get(id)!);
    for (const dep of dependents.get(id) ?? []) {
      const d = (indeg.get(dep) ?? 1) - 1;
      indeg.set(dep, d);
      if (d === 0) queue.push(dep);
    }
  }
  if (order.length < nodes.length) {
    const seen = new Set(order.map((n) => n.id)); // cycles: best-effort single pass
    const leftovers = nodes.filter((n) => !seen.has(n.id));
    // A leftover merely DOWNSTREAM of a cycle computes (from stale inputs) and is
    // not itself circular; the true cycle members also survive a reverse peel
    // (repeatedly removing leftovers that nothing left depends on).
    const remaining = new Set(leftovers.map((n) => n.id));
    let changed = true;
    while (changed) {
      changed = false;
      for (const n of leftovers) {
        if (!remaining.has(n.id)) continue;
        const hasDependent = leftovers.some((m) => remaining.has(m.id) && m.deps.has(n.id));
        if (!hasDependent) {
          remaining.delete(n.id);
          changed = true;
        }
      }
    }
    for (const node of leftovers) {
      if (remaining.has(node.id)) node.cell.calcFailed = "circular"; // surfaced as a badge
      order.push(node);
    }
  }

  // Excel propagates a date format to a formula that reads a date (=A1+1 shows a date, not a
  // serial). Note the first date-formatted cell each formula reads, then inherit it for display.
  let sawDateFmt: string | number | undefined;
  let inSubtotal = false;
  const noteFmt = (c: Cell | undefined) => {
    if (c?.numFmt != null && isDateFmt(c.numFmt)) sawDateFmt ??= c.numFmt;
  };
  const parser = new FP({
    onVariable: (name: string, sheet?: string) => nameToRef(name, sheet),
    onCell: (ref: { sheet?: string; row: number; col: number }) => {
      if (sheetOf(ref.sheet) === null) return FE.REF;
      const c = lookup(ref.sheet, ref.row, ref.col);
      noteFmt(c);
      if (inSubtotal && c?.formula != null && SUBTOTAL_RE.test(c.formula)) return null; // SUBTOTAL skips other subtotals
      return argValue(c);
    },
    onRange: (ref: { sheet?: string; from: { row: number; col: number }; to: { row: number; col: number } }) => {
      if (sheetOf(ref.sheet) === null) return [[FE.REF]];
      const out: unknown[][] = [];
      const whole = cutWhole && ref.from.row === 1 && ref.to.row === MAX_ROW;
      const to = whole ? { row: usedRows(), col: ref.to.col } : capRange(ref.from, ref.to, ref.sheet ?? defaultSheet, extentOf);
      for (let r = ref.from.row; r <= to.row; r++) {
        const rowArr: unknown[] = [];
        for (let c = ref.from.col; c <= to.col; c++) {
          const cl = lookup(ref.sheet, r, c);
          noteFmt(cl);
          // SUBTOTAL and AGGREGATE leave out the subtotals inside their ranges, so totals do not count twice.
          rowArr.push(inSubtotal && cl?.formula != null && SUBTOTAL_RE.test(cl.formula) ? null : argValue(cl));
        }
        out.push(rowArr);
      }
      return out;
    },
    functions: { ...fastAggregates(), ...dynamicArrayFunctions(), ...extraFunctions(), ...financialFunctions(), ...referenceFunctions() },
  });
  allowRawRefs(parser);
  broadcastOperators(parser);
  fixIndexSheet(parser);
  fixBlankCompare(parser);
  fixBlankResults(parser);

  // Dynamic-array spill: a plain formula (no legacy arrayRef) whose result is a 2-D array with
  // more than one cell spills into the anchor + the range below/right of it. A non-empty obstacle
  // in that range yields #SPILL!. dynSpill on the anchor records the last spilled rectangle so a
  // later recalc can clear a stale/shrunk spill before writing the new one.
  const clearPrevSpill = (anchor: Cell, sheet: Sheet): void => {
    const prev = anchor.dynSpill;
    if (!prev) return;
    for (let r = anchor.row; r <= prev.r; r++)
      for (let c = anchor.col; c <= prev.c; c++) {
        if (r === anchor.row && c === anchor.col) continue;
        const t = getCell(sheet, r, c);
        if (t?.spill) {
          t.value = "";
          t.kind = "blank";
          t.display = undefined;
          t.spill = false;
          t.recomputed = true;
        }
      }
    anchor.dynSpill = undefined;
  };
  const spillDynamic = (node: FNode, grid: unknown[][], rows: number, cols: number): void => {
    const sheet = node.sheet;
    const r0 = node.cell.row;
    const c0 = node.cell.col;
    clearPrevSpill(node.cell, sheet);
    for (let i = 0; i < rows; i++)
      for (let j = 0; j < cols; j++) {
        if (i === 0 && j === 0) continue;
        const t = getCell(sheet, r0 + i, c0 + j);
        if (t && !t.spill && (t.value !== "" || t.formula != null)) {
          node.cell.value = "#SPILL!";
          node.cell.kind = "e";
          node.cell.display = undefined;
          node.cell.recomputed = true;
          return;
        }
      }
    applyResult(node.cell, grid[0]?.[0] ?? null);
    for (let i = 0; i < rows; i++)
      for (let j = 0; j < cols; j++) {
        if (i === 0 && j === 0) continue;
        const target = ensureCell(sheet, r0 + i, c0 + j);
        applyResult(target, grid[i]?.[j] ?? null);
        target.spill = true;
      }
    node.cell.dynSpill = { r: r0 + rows - 1, c: c0 + cols - 1 };
  };
  for (const node of order) {
    let res: unknown;
    sawDateFmt = undefined; // reset per formula; onCell/onRange set it while evaluating
    try {
      // Request the whole 2D result only for genuine spill candidates: a legacy array formula, a
      // dynamic-array producer, or a bare range reference. Requesting it for every formula would
      // change fast-formula-parser's error propagation on lone cell refs (a #REF! becomes #VALUE!).
      // LET has no runtime scope in the parser, so it is expanded away textually before parsing.
      let f = prepare(node.cell.formula!, node.cell.row);
      if (node.cell.implicit && node.cell.arrayRef == null && BARE_RANGE_RE.test(f)) f = intersectInline(f, node.cell.row, node.cell.col);
      const wantArray = node.cell.arrayRef != null || SPILL_FN_RE.test(f) || BARE_RANGE_RE.test(f);
      cutWhole = !wantArray && wholeColumnsCuttable(f);
      inSubtotal = SUBTOTAL_RE.test(f);
      res = parser.parse(f, { row: node.cell.row, col: node.cell.col, sheet: node.sheet.name }, wantArray);
    } catch (err) {
      // Unsupported function / parse error: keep the file's cached value, but
      // say so in the grid instead of silently showing a stale number. On the load pass a cell
      // that came with a result is not stale and nobody asked for it to be computed, so it is
      // not flagged: a blank template sheet whose dates are empty would open covered in badges.
      if (opts.keepCached && !node.cell.uncomputed) continue;
      if (node.cell.calcFailed !== "circular") {
        // The library throws "#ERROR! Function X is not implemented." for unknown names.
        const msg = `${String(err)} ${(err as { message?: string })?.message ?? ""}`;
        node.cell.calcFailed = /#NAME|not implemented/i.test(msg) ? "name" : "eval";
      }
      continue;
    }
    // The load pass fills the blanks and nothing else: a cell that arrived with a result keeps it,
    // and "" IS a result when the file stored one.
    if (opts.keepCached && !node.cell.uncomputed) continue;
    // A fresh recompute can error on blank inputs (e.g. DATEDIF on an empty date) even
    // though the file holds a valid cached result; keep that result rather than show an
    // error. A #NAME? is different: the function does not exist, so the stale value can
    // never refresh; badge it.
    const isErr = res != null && typeof res === "object" && !Array.isArray(res);
    if (isErr && node.cell.value !== "" && node.cell.kind !== "e") {
      if (String(res) === "#NAME?" && node.cell.calcFailed !== "circular") node.cell.calcFailed = "name";
      continue;
    }
    // Dynamic-array spill: a plain formula returning a multi-cell 2D array (UNIQUE/SORT/FILTER/
    // SEQUENCE/TRANSPOSE, a range ref, etc.) spills instead of collapsing to its top-left cell.
    if (!node.cell.arrayRef && Array.isArray(res)) {
      const grid = res as unknown[][];
      const rows = grid.length;
      const cols = grid.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 1), 0);
      if (rows * cols > 1) {
        spillDynamic(node, grid, rows, cols);
        continue;
      }
    }
    // A formula that previously spilled now returns a single value: clear its stale spill.
    if (!node.cell.arrayRef && node.cell.dynSpill) clearPrevSpill(node.cell, node.sheet);
    // A result that is an empty cell (=A9, INDEX, VLOOKUP onto a blank) shows 0, as in Excel.
    applyResult(node.cell, res ?? 0);
    // Legacy array formula: spill the 2D result across its ref range so the other cells stay
    // fresh (they are cached literals in the file and would otherwise go stale on recompute).
    if (node.cell.arrayRef && Array.isArray(res)) {
      const rng = parseNameRef(node.cell.arrayRef, node.sheet.name);
      if (rng && "from" in rng) {
        const grid = res as unknown[][];
        const gRows = grid.length, gCols = grid[0]?.length ?? 0;
        for (let i = 0; i <= rng.to.row - rng.from.row; i++)
          for (let j = 0; j <= rng.to.col - rng.from.col; j++) {
            if (i === 0 && j === 0) continue; // top-left already applied
            const target = ensureCell(node.sheet, rng.from.row + i, rng.from.col + j);
            // A one-row or one-column result repeats; past the result is #N/A; an empty element is 0.
            const gi = gRows === 1 ? 0 : i, gj = gCols === 1 ? 0 : j;
            applyResult(target, gi < gRows && gj < (grid[gi]?.length ?? 0) ? (grid[gi]![gj] ?? 0) : new FormulaErr("#N/A"));
            target.spill = true;
          }
      }
    }
    // Inherit a date format for display when the cell has none of its own and read a date
    // (Excel behaviour); display-only, so the file's format is not changed on save.
    if (node.cell.numFmt == null && node.cell.kind === "n" && sawDateFmt) {
      node.cell.display = formatNumber(sawDateFmt, node.cell.value) ?? undefined;
    } else if (node.cell.numFmt == null && node.cell.kind === "n" && node.sheet.csvCommaDecimal) {
      // A CSV that writes "1 234,56" should see its totals written the same way, or the sum of a
      // column looks like it belongs to another document. Display-only, as above.
      node.cell.display = commaDecimalText(node.cell.value);
    }
  }
}

// ---------------------------------------------------------------------------
// Reusable one-off evaluator: parse a single formula against the workbook's
// CURRENT cell values (no dependency ordering; CF reads results recalc already
// produced). Used to evaluate conditional-format expression rules and formula
// operands. `at` is the origin the formula was authored for; `shiftFormula`
// re-anchors relative refs per target cell before evaluation.
// ---------------------------------------------------------------------------

export interface FormulaEvaluator {
  /** Evaluate `formula` as if authored at (r0,c0) but applied at (r,c); returns the scalar result. */
  at(formula: string, r0: number, c0: number, r: number, c: number, sheetName: string): unknown;
}

export function makeFormulaEvaluator(wb: Workbook): FormulaEvaluator {
  forgetValueNames(wb.definedNames);
  const FP = FormulaParser as unknown as {
    new (config: unknown): { parse(f: string, pos: unknown, allowReturnArray?: boolean): unknown };
  };
  const FE = (FormulaParser as unknown as { FormulaError: { REF: unknown } }).FormulaError;
  const byName = new Map<string, Sheet>();
  for (const s of wb.sheets) byName.set(s.name, s);
  const defaultSheet = wb.sheets[0]?.name;
  const sheetOf = (name: string | undefined): Sheet | null | undefined =>
    name == null ? (defaultSheet ? byName.get(defaultSheet) : undefined) : byName.get(name) ?? null;
  const lookup = (name: string | undefined, r: number, c: number): Cell | undefined => {
    const sheet = sheetOf(name);
    return sheet ? getCell(sheet, r, c) : undefined;
  };
  const extentOf = sheetExtents(wb);
  const usedRows = usedRowsOf(wb, extentOf);
  let cutWhole = false; // set per formula: whole columns may stop at the used rows
  const nameToRef = (name: string, sheet?: string): CellRef | RangeRef | null => {
    const ref = nameTarget(wb, name, sheet) ?? tableBodyRef(wb, name);
    return ref ? parseNameRef(ref, defaultSheet ?? "") : null;
  };
  const parser = new FP({
    onVariable: (name: string, sheet?: string) => nameToRef(name, sheet),
    onCell: (ref: { sheet?: string; row: number; col: number }) => {
      if (sheetOf(ref.sheet) === null) return FE.REF;
      return argValue(lookup(ref.sheet, ref.row, ref.col));
    },
    onRange: (ref: { sheet?: string; from: { row: number; col: number }; to: { row: number; col: number } }) => {
      if (sheetOf(ref.sheet) === null) return [[FE.REF]];
      const out: unknown[][] = [];
      const whole = cutWhole && ref.from.row === 1 && ref.to.row === MAX_ROW;
      const to = whole ? { row: usedRows(), col: ref.to.col } : capRange(ref.from, ref.to, ref.sheet ?? defaultSheet, extentOf);
      for (let r = ref.from.row; r <= to.row; r++) {
        const rowArr: unknown[] = [];
        for (let c = ref.from.col; c <= to.col; c++) rowArr.push(argValue(lookup(ref.sheet, r, c)));
        out.push(rowArr);
      }
      return out;
    },
    functions: { ...fastAggregates(), ...dynamicArrayFunctions(), ...extraFunctions(), ...financialFunctions(), ...referenceFunctions() },
  });
  allowRawRefs(parser);
  broadcastOperators(parser);
  fixIndexSheet(parser);
  fixBlankCompare(parser);
  fixBlankResults(parser);
  return {
    at(formula, r0, c0, r, c, sheetName) {
      let f = shiftFormula(formula.replace(/^=/, ""), r - r0, c - c0);
      if (hasTableRef(f)) f = expandTableRefs(f, wb, r);
      if (hasLet(f)) f = expandLet(f);
      f = expandSheetSpans(expandValueNames(inlineColumnNames(f, wb.definedNames), wb.definedNames), wb.sheets.map((s) => s.name), extentOf);
      if (hasAnchoredLine(f)) f = unanchorLines(f);
      f = cutWholeColumnArgs(spelledWholeColumns(f), usedRows());
      try {
        cutWhole = wholeColumnsCuttable(f);
        return parser.parse(f, { row: r, col: c, sheet: sheetName }, false);
      } catch {
        return FE.REF;
      }
    },
  };
}

