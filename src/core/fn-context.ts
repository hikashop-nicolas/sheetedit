import FormulaParser from "fast-formula-parser";
import type { Cell, Sheet, Workbook } from "./model";
import { colToLetters, getCell, typedValue } from "./model";
import { quoteSheetName } from "./names";

// Functions that read the workbook itself rather than values: ISFORMULA, FORMULATEXT, SHEET(S),
// CELL, INFO, the spill reference (A1# = ANCHORARRAY), @ (SINGLE) and TRIMRANGE. They take their
// reference arguments unretrieved, so they see which cells were named, not only their values.

const FE = (FormulaParser as unknown as { FormulaError: { VALUE: object; NA: object; REF: object } }).FormulaError;

type Pos = { row: number; col: number; sheet?: string };
type CellRef = { sheet?: string; row: number; col: number };
type RangeRef = { sheet?: string; from: { row: number; col: number }; to: { row: number; col: number } };
interface Ctx { position?: Pos; retrieveRef(a: unknown): unknown; utils: { extractRefValue(a: unknown): { val: unknown } } }

const refOf = (a: unknown): CellRef | RangeRef | undefined => {
  const r = (a as { ref?: CellRef | RangeRef } | null)?.ref;
  return r && typeof r === "object" && ("row" in r || "from" in r) ? r : undefined;
};
const topLeft = (r: CellRef | RangeRef): { row: number; col: number } => ("from" in r ? r.from : r);
const valueOf = (ctx: Ctx, a: unknown): unknown => {
  if (a == null) return null;
  const v = typeof a === "object" && !(a as { ref?: unknown }).ref && "value" in (a as object) ? (a as { value: unknown }).value : ctx.utils.extractRefValue(a).val;
  return Array.isArray(v) ? (v[0] as unknown[])?.[0] ?? null : v;
};

/** Excel's CELL("format") code for a number format. */
function formatCode(fmt: string | number | undefined): string {
  const BUILTIN: Record<number, string> = {
    0: "G", 1: "F0", 2: "F2", 3: ",0", 4: ",2", 5: "C0", 6: "C0-", 7: "C2", 8: "C2-", 9: "P0", 10: "P2", 11: "S2", 12: "G", 13: "G",
    14: "D4", 15: "D1", 16: "D2", 17: "D3", 18: "D7", 19: "D6", 20: "D9", 21: "D8", 22: "D4", 37: ",0", 38: ",0-", 39: ",2", 40: ",2-",
    45: "D9", 46: "D8", 47: "D8", 48: "S1", 49: "G",
  };
  if (fmt == null) return "G";
  if (typeof fmt === "number") return BUILTIN[fmt] ?? "G";
  const f = fmt.split(";")[0]!.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "");
  const neg = /\[(Red|Color\d+|Blue|Green|Yellow|Magenta|Cyan|White|Black)\]/i.test(fmt.split(";")[1] ?? "") ? "-" : "";
  if (/^general$/i.test(f.trim()) || f.trim() === "") return "G";
  if (/[dmyhs]/i.test(f) && !/[0#]/.test(f)) {
    if (/h/i.test(f)) return /s/i.test(f) ? (/AM\/PM/i.test(f) ? "D6" : "D8") : /AM\/PM/i.test(f) ? "D7" : "D9";
    if (/y/i.test(f) && /d/i.test(f) && /m/i.test(f)) return /mmm/i.test(f) ? "D1" : "D4";
    if (/d/i.test(f) && /mmm/i.test(f)) return "D2";
    if (/m/i.test(f) && /y/i.test(f)) return "D3";
    return "D5";
  }
  const dec = (/\.([0#?]+)/.exec(f)?.[1]?.length ?? 0);
  if (/E[+-]/i.test(f)) return "S" + dec;
  if (/%/.test(f)) return "P" + dec;
  if (/[$€£¥]/.test(fmt)) return "C" + dec + neg;
  if (/,/.test(f)) return "," + dec + neg;
  return "F" + dec + neg;
}

/** The formula text as shown: no _xlfn./_xlpm. or ODF namespace storage prefixes. */
const shownFormula = (f: string): string => f.replace(/_xlfn\.|_xlws\.|_xlpm\.|\b(?:COM\.MICROSOFT|ORG\.OPENOFFICE|ORG\.LIBREOFFICE)\./gi, "");

export function contextFunctions(wb: Workbook): { functions: Record<string, (...a: unknown[]) => unknown>; raw: string[] } {
  const sheetByName = (name: string | undefined, pos?: Pos): Sheet | undefined => {
    const n = (name ?? pos?.sheet ?? wb.sheets[0]?.name ?? "").toLowerCase();
    return wb.sheets.find((s) => s.name.toLowerCase() === n);
  };
  const cellAt = (r: CellRef | RangeRef, pos?: Pos): Cell | undefined => {
    const s = sheetByName(r.sheet, pos);
    const tl = topLeft(r);
    return s ? getCell(s, tl.row, tl.col) : undefined;
  };
  const perCell = (ctx: Ctx, a: unknown, fn: (c: Cell | undefined) => unknown): unknown => {
    const r = refOf(a);
    if (!r) return FE.VALUE;
    if (!("from" in r)) return fn(cellAt(r, ctx.position));
    const s = sheetByName(r.sheet, ctx.position);
    const out: unknown[][] = [];
    for (let i = r.from.row; i <= r.to.row; i++) {
      const row: unknown[] = [];
      for (let j = r.from.col; j <= r.to.col; j++) row.push(fn(s ? getCell(s, i, j) : undefined));
      out.push(row);
    }
    return out.length === 1 && out[0]!.length === 1 ? out[0]![0] : out;
  };
  const formulaText = (ctx: Ctx, a: unknown): unknown => {
    const r = refOf(a);
    if (!r) return FE.NA;
    const c = cellAt(r, ctx.position);
    if (c?.formula == null) return FE.NA;
    const f = "=" + shownFormula(c.formula);
    return c.arrayRef ? `{${f}}` : f;
  };
  // Trim blank rows/columns off a reference's edges: 1 leading, 2 trailing, 3 both.
  const trim = (ctx: Ctx, a: unknown, rowsArg: unknown, colsArg: unknown): unknown => {
    const r = refOf(a);
    if (!r) return FE.VALUE;
    if (!("from" in r)) return { ref: r };
    const m = ctx.retrieveRef({ ref: r }) as unknown[][];
    const mode = (x: unknown): number => (x == null || (x as { omitted?: boolean }).omitted ? 3
      : Math.trunc(Number(typeof x === "object" && "value" in (x as object) ? (x as { value: unknown }).value : valueOf(ctx, x))));
    const tr = mode(rowsArg), tc = mode(colsArg);
    if (![0, 1, 2, 3].includes(tr) || ![0, 1, 2, 3].includes(tc)) return FE.VALUE;
    const filled = (v: unknown): boolean => v != null && v !== "";
    let r1 = 0, r2 = m.length - 1, c1 = 0, c2 = (m[0]?.length ?? 1) - 1;
    const rowHas = (i: number): boolean => (m[i] ?? []).some(filled);
    const colHas = (j: number): boolean => m.some((row) => filled(row[j]));
    if (!m.some((_, i) => rowHas(i))) return { ref: { sheet: r.sheet, row: r.from.row, col: r.from.col } };
    if (tr & 1) while (r1 < r2 && !rowHas(r1)) r1++;
    if (tr & 2) while (r2 > r1 && !rowHas(r2)) r2--;
    if (tc & 1) while (c1 < c2 && !colHas(c1)) c1++;
    if (tc & 2) while (c2 > c1 && !colHas(c2)) c2--;
    const from = { row: r.from.row + r1, col: r.from.col + c1 }, to = { row: r.from.row + r2, col: r.from.col + c2 };
    return from.row === to.row && from.col === to.col ? { ref: { sheet: r.sheet, ...from } } : { ref: { sheet: r.sheet, from, to } };
  };
  const functions: Record<string, (...a: unknown[]) => unknown> = {
    ISFORMULA: (ctx, a) => perCell(ctx as Ctx, a, (c) => c?.formula != null || !!c?.spill),
    FORMULATEXT: (ctx, a) => formulaText(ctx as Ctx, a),
    FORMULA: (ctx, a) => formulaText(ctx as Ctx, a), // ODF's name for FORMULATEXT
    SHEET: (ctx, a) => {
      const pos = (ctx as Ctx).position;
      if (a == null || (a as { omitted?: boolean }).omitted) return wb.sheets.findIndex((s) => s.name === pos?.sheet) + 1 || 1;
      const r = refOf(a);
      const name = r ? (r.sheet ?? pos?.sheet) : valueOf(ctx as Ctx, a);
      if (typeof name !== "string") return FE.NA;
      const i = wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
      return i < 0 ? FE.NA : i + 1;
    },
    SHEETS: (_ctx, a) => {
      if (a == null || (a as { omitted?: boolean }).omitted) return wb.sheets.length;
      return refOf(a) ? 1 : FE.REF;
    },
    CELL: (ctx, infoArg, refArg) => {
      const c0 = ctx as Ctx, pos = c0.position;
      const info = String(valueOf(c0, infoArg) ?? "").toLowerCase();
      const given = refArg != null && !(refArg as { omitted?: boolean }).omitted;
      const r: CellRef | RangeRef | undefined = given ? refOf(refArg) : pos ? { sheet: pos.sheet, row: pos.row, col: pos.col } : undefined;
      if (!r) return FE.VALUE;
      const tl = topLeft(r);
      const sheet = sheetByName(r.sheet, pos);
      const cell = cellAt(r, pos);
      const v = typedValue(cell);
      const fmt = typeof cell?.numFmt === "string" ? cell.numFmt : "";
      switch (info) {
        case "address": {
          const own = !r.sheet || r.sheet === pos?.sheet;
          const at = `$${colToLetters(tl.col)}$${tl.row}`;
          if (own) return at;
          // LibreOffice spells it $Sheet.$A$1.
          return wb.kind === "ods" ? `$${quoteSheetName(sheet?.name ?? r.sheet ?? "")}.${at}` : `${quoteSheetName(sheet?.name ?? r.sheet ?? "")}!${at}`;
        }
        case "col": return tl.col;
        case "row": return tl.row;
        case "contents": return cell?.kind === "e" ? new (FormulaParser as unknown as { FormulaError: new (c: string) => object }).FormulaError(cell.value) : v ?? 0;
        case "type": return v == null ? "b" : typeof v === "string" ? "l" : "v";
        case "format": return formatCode(cell?.numFmt);
        case "color": return /;\s*\[(Red|Color\d+|Blue|Green|Yellow|Magenta|Cyan)\]/i.test(fmt) ? 1 : 0;
        case "parentheses": return /^[^;]*\(/.test(fmt.replace(/"[^"]*"/g, "")) ? 1 : 0;
        case "prefix": {
          if (typeof v !== "string" || v === "") return "";
          const al = cell?.cellStyle?.align;
          return al === "right" ? '"' : al === "center" ? "^" : "'";
        }
        case "protect": return (cell as { locked?: boolean } | undefined)?.locked === false ? 0 : 1;
        case "width": {
          const px = sheet?.colWidths?.get(tl.col) ?? sheet?.defaultColWidth;
          const digit = sheet?.maxDigitWidth ?? 7;
          return px == null ? 8 : Math.max(0, Math.round((px - 5) / digit));
        }
        case "filename": return "";
        default: return FE.VALUE;
      }
    },
    INFO: (ctx, a) => {
      switch (String(valueOf(ctx as Ctx, a) ?? "").toLowerCase()) {
        case "numfile": return wb.sheets.length;
        case "origin": return "$A:$A$1";
        case "recalc": return "Automatic";
        case "release": return "16.0";
        case "system": return "pcdos";
        case "osversion": return "Web";
        case "directory": case "memavail": case "memused": case "totmem": return FE.NA; // not knowable in a browser
        default: return FE.VALUE;
      }
    },
    // A1#: the anchor's whole spill range, or the cell itself when it does not spill.
    ANCHORARRAY: (ctx, a) => {
      const r = refOf(a);
      if (!r) return FE.REF;
      const tl = topLeft(r);
      const c = cellAt(r, (ctx as Ctx).position);
      if (!c || c.formula == null) return FE.REF;
      const sp = c.dynSpill;
      return sp ? { ref: { sheet: r.sheet, from: { row: tl.row, col: tl.col }, to: { row: sp.r, col: sp.c } } } : { ref: { sheet: r.sheet, row: tl.row, col: tl.col } };
    },
    // @x: a range gives the cell on the formula's own row or column, an array its first value.
    SINGLE: (ctx, a) => {
      const c0 = ctx as Ctx, pos = c0.position;
      const r = refOf(a);
      if (!r) {
        const v = a && typeof a === "object" && "value" in (a as object) ? (a as { value: unknown }).value : a;
        return Array.isArray(v) ? ((v[0] as unknown[])?.[0] ?? (v as unknown[])[0] ?? null) : v;
      }
      if (!("from" in r)) return { ref: r };
      const { from, to } = r;
      const row = from.row === to.row ? from.row : pos && pos.row >= from.row && pos.row <= to.row ? pos.row : -1;
      const col = from.col === to.col ? from.col : pos && pos.col >= from.col && pos.col <= to.col ? pos.col : -1;
      return row < 0 || col < 0 ? FE.VALUE : { ref: { sheet: r.sheet, row, col } };
    },
    // GETPIVOTDATA(data_field, pivot_cell, [field, item]...): recomputed from the pivot's source rows.
    GETPIVOTDATA: (ctx, fieldArg, pivotArg, ...pairs) => {
      const c0 = ctx as Ctx;
      const r = refOf(pivotArg);
      if (!r) return FE.REF;
      const host = sheetByName(r.sheet, c0.position), tl = topLeft(r);
      const pt = host?.pivotTables?.find((p) => p.targetRange && tl.row >= p.targetRange.r1 && tl.row <= p.targetRange.r2 && tl.col >= p.targetRange.c1 && tl.col <= p.targetRange.c2);
      const src = pt?.sourceRange && sheetByName(pt.sourceSheet ?? host?.name, c0.position);
      if (!pt || !src) return FE.REF;
      const { r1, c1, r2, c2 } = pt.sourceRange!;
      const head: string[] = [];
      for (let c = c1; c <= c2; c++) head.push(String(typedValue(getCell(src, r1, c)) ?? "").trim().toLowerCase());
      const want = String(valueOf(c0, fieldArg) ?? "").trim().toLowerCase();
      const df = pt.dataFields.find((d) => d.name.trim().toLowerCase() === want) ??
        pt.dataFields.find((d) => { const n = d.name.trim().toLowerCase(); return head.some((h) => h === want && (n === h || n.endsWith(" of " + h))); });
      if (!df) return FE.REF;
      const dn = df.name.trim().toLowerCase();
      const col = head.findIndex((h) => dn === h || dn.endsWith(" of " + h));
      if (col < 0) return FE.REF;
      const conds: { col: number; item: unknown }[] = [];
      for (let i = 0; i + 1 < pairs.length; i += 2) {
        const k = head.indexOf(String(valueOf(c0, pairs[i]) ?? "").trim().toLowerCase());
        if (k < 0) return FE.REF;
        conds.push({ col: k, item: valueOf(c0, pairs[i + 1]) });
      }
      const same = (a: unknown, b: unknown): boolean => (typeof a === "number" || typeof b === "number" ? Number(a) === Number(b) : String(a ?? "").toLowerCase() === String(b ?? "").toLowerCase());
      const vals: unknown[] = [];
      for (let row = r1 + 1; row <= r2; row++) {
        if (!conds.every((k) => same(typedValue(getCell(src, row, c1 + k.col)), k.item))) continue;
        vals.push(typedValue(getCell(src, row, c1 + col)));
      }
      if (!vals.length) return FE.REF;
      const nums = vals.filter((v): v is number => typeof v === "number");
      switch ((df.func ?? "sum").toLowerCase()) {
        case "count": return vals.filter((v) => v != null && v !== "").length;
        case "countnums": return nums.length;
        case "average": return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : FE.REF;
        case "max": return nums.length ? Math.max(...nums) : 0;
        case "min": return nums.length ? Math.min(...nums) : 0;
        case "product": return nums.reduce((a, b) => a * b, 1);
        default: return nums.reduce((a, b) => a + b, 0);
      }
    },
    TRIMRANGE: (ctx, a, rows, cols) => trim(ctx as Ctx, a, rows, cols),
    // The trim-reference operators A1:.B9, A1.:B9 and A1.:.B9 as stored in files.
    "_TRO_ALL": (ctx, a) => trim(ctx as Ctx, a, null, null),
    "_TRO_LEADING": (ctx, a) => trim(ctx as Ctx, a, { value: 1 }, { value: 1 }),
    "_TRO_TRAILING": (ctx, a) => trim(ctx as Ctx, a, { value: 2 }, { value: 2 }),
  };
  return { functions, raw: Object.keys(functions).filter((n) => n !== "INFO") };
}
