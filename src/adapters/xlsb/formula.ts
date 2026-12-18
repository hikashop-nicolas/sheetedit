// BIFF12 formula tokens ([MS-XLSB] 2.2.2, 2.5.97) to and from the A1 text the xlsx side stores.
// The token set is BIFF8's with wider operands: 4-byte rows, 14-bit columns, UTF-16 strings.
import { colToLetters, lettersToCol } from "../../core/model";
import { CETAB, FTAB, FTAB_ARGC, ftabIndex } from "../xls/ftab";
import { PARAMS, REF_RESULT, VOLATILE, parse, tokenize, type Ctx, type Node } from "../xls/formula-write";
import { Rd } from "./records";

export const MAX_ROW = 0xfffff;
export const MAX_COL = 0x3fff;

export const ERRORS: Record<number, string> = { 0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!", 0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A", 0x2b: "#GETTING_DATA" };
export const ERR_CODE: Record<string, number> = Object.fromEntries(Object.entries(ERRORS).map(([k, v]) => [v, Number(k)]));
const BIN: Record<number, string> = { 0x03: "+", 0x04: "-", 0x05: "*", 0x06: "/", 0x07: "^", 0x08: "&", 0x09: "<", 0x0a: "<=", 0x0b: "=", 0x0c: ">=", 0x0d: ">", 0x0e: "<>", 0x0f: " ", 0x10: ",", 0x11: ":" };
const BIN_PTG: Record<string, number> = Object.fromEntries(Object.entries(BIN).map(([k, v]) => [v, Number(k)]));

export interface DecodeEnv {
  /** Position of the formula's cell (RefN / AreaN offsets). */
  row: number;
  col: number;
  /** An ExternSheet index as its prefix ("Sheet1!", "[1]Data!", "[1]!"), or null when deleted. */
  xti(ixti: number): string | null;
  /** A defined name by its 1-based index. */
  name(index: number): string | null;
  /** A name reached through an ExternSheet entry (another book's, an add-in's, another sheet's). */
  nameX(ixti: number, index: number): string | null;
}

export const numText = (n: number): string => {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  const s = String(parseFloat(n.toPrecision(15)));
  return s.replace("e+", "E+").replace("e-", "E-");
};
const strLit = (s: string): string => '"' + s.replace(/"/g, '""') + '"';

class Unsupported extends Error {}

/** A cell formula that is only a pointer to a shared / array formula (PtgExp), or null. */
export function expTarget(rgce: Uint8Array, rgcb: Uint8Array): { row: number; col: number } | null {
  if (rgce.length !== 5 || (rgce[0] !== 0x01 && rgce[0] !== 0x02) || rgcb.length < 4) return null;
  const r = new Rd(rgce, 1), c = new Rd(rgcb);
  return { row: r.u32(), col: c.u32() };
}

/** Token array plus extra data as formula text (no "="), or null when it cannot be decoded. */
export function decodeFormula(rgce: Uint8Array, rgcb: Uint8Array, env: DecodeEnv): string | null {
  try {
    return decode(rgce, rgcb, env);
  } catch {
    return null;
  }
}

function decode(rgce: Uint8Array, rgcb: Uint8Array, env: DecodeEnv): string {
  const c = new Rd(rgce);
  const extra = new Rd(rgcb);
  const st: string[] = [];
  const pop = (): string => {
    const v = st.pop();
    if (v === undefined) throw new Unsupported("stack");
    return v;
  };
  const cell = (row: number, col: number, rowRel: boolean, colRel: boolean): string =>
    (colRel ? "" : "$") + colToLetters(col + 1) + (rowRel ? "" : "$") + String(row + 1);
  const colWord = (): [number, boolean, boolean] => {
    const w = c.u16();
    return [w & 0x3fff, (w & 0x4000) !== 0, (w & 0x8000) !== 0];
  };
  const rel = (n: boolean, v: number, isRow: boolean, relFlag: boolean): number => {
    if (!n || !relFlag) return v;
    if (isRow) return (((env.row + (v | 0)) % (MAX_ROW + 1)) + MAX_ROW + 1) % (MAX_ROW + 1);
    return (((env.col + ((v << 18) >> 18)) % (MAX_COL + 1)) + MAX_COL + 1) % (MAX_COL + 1);
  };
  const ref = (n: boolean): string => {
    let row = c.u32();
    const [col0, colRel, rowRel] = colWord();
    row = rel(n, row, true, rowRel);
    return cell(row, rel(n, col0, false, colRel), rowRel, colRel);
  };
  const area = (n: boolean): string => {
    let r1 = c.u32(), r2 = c.u32();
    let [c1, c1Rel, r1Rel] = colWord();
    let [c2, c2Rel, r2Rel] = colWord();
    r1 = rel(n, r1, true, r1Rel); r2 = rel(n, r2, true, r2Rel);
    c1 = rel(n, c1, false, c1Rel); c2 = rel(n, c2, false, c2Rel);
    if (r1 === 0 && r2 === MAX_ROW && !(c1 === 0 && c2 === MAX_COL))
      return (c1Rel ? "" : "$") + colToLetters(c1 + 1) + ":" + (c2Rel ? "" : "$") + colToLetters(c2 + 1);
    if (c1 === 0 && c2 === MAX_COL && !(r1 === 0 && r2 === MAX_ROW))
      return (r1Rel ? "" : "$") + String(r1 + 1) + ":" + (r2Rel ? "" : "$") + String(r2 + 1);
    const a = cell(r1, c1, r1Rel, c1Rel), z = cell(r2, c2, r2Rel, c2Rel);
    return a === z ? a : a + ":" + z;
  };
  while (c.left > 0) {
    const ptg = c.u8();
    if (ptg >= 0x03 && ptg <= 0x11) {
      const b = pop(), a = pop();
      st.push(a + BIN[ptg] + b);
      continue;
    }
    switch (ptg) {
      case 0x01: case 0x02: throw new Unsupported("exp");
      case 0x12: st.push("+" + pop()); break;
      case 0x13: st.push("-" + pop()); break;
      case 0x14: st.push(pop() + "%"); break;
      case 0x15: st.push("(" + pop() + ")"); break;
      case 0x16: st.push(""); break;
      case 0x17: st.push(strLit(c.chars(c.u16()))); break;
      case 0x18: throw new Unsupported("extended"); // PtgList (table references) and friends
      case 0x19: {
        const grbit = c.u8();
        const w = c.u16();
        if (grbit & 0x04) { c.skip((w + 1) * 2); break; }
        if (grbit & 0x10) st.push("SUM(" + pop() + ")");
        break;
      }
      case 0x1c: st.push(ERRORS[c.u8()] ?? "#N/A"); break;
      case 0x1d: st.push(c.u8() ? "TRUE" : "FALSE"); break;
      case 0x1e: st.push(String(c.u16())); break;
      case 0x1f: st.push(numText(c.f64())); break;
      default: {
        if (ptg < 0x20 || ptg > 0x7f) throw new Unsupported("ptg " + ptg);
        const base = (ptg & 0x1f) | 0x20;
        switch (base) {
          case 0x20: c.skip(14); st.push(readArray(extra)); break;
          case 0x21: case 0x22: {
            let argc: number, iftab: number, ce = false;
            // fCeFunc: a macro sheet's command equivalent (ALERT, FORMULA...).
            if (base === 0x22) { argc = c.u8() & 0x7f; const tab = c.u16(); ce = (tab & 0x8000) !== 0; iftab = tab & 0x7fff; }
            else {
              iftab = c.u16();
              const n = FTAB_ARGC.get(iftab);
              if (n == null) throw new Unsupported("argc");
              argc = n;
            }
            const args: string[] = [];
            for (let i = 0; i < argc; i++) args.unshift(pop());
            if (ce) {
              const name = CETAB.get(iftab);
              if (!name) throw new Unsupported("command " + iftab);
              st.push(name + "(" + args.join(",") + ")");
            } else if (iftab === 255) st.push((args.shift() ?? "") + "(" + args.join(",") + ")");
            else {
              const name = FTAB[iftab];
              if (!name) throw new Unsupported("func " + iftab);
              st.push(name + "(" + args.join(",") + ")");
            }
            break;
          }
          case 0x23: { const nm = env.name(c.u32()); if (nm == null) throw new Unsupported("name"); st.push(nm); break; }
          case 0x24: st.push(ref(false)); break;
          case 0x25: st.push(area(false)); break;
          case 0x26: c.skip(6); { const n = extra.u32(); extra.skip(n * 16); } break;
          case 0x27: case 0x28: c.skip(6); break;
          case 0x29: case 0x2e: case 0x2f: c.skip(2); break;
          case 0x2a: c.skip(6); st.push("#REF!"); break;
          case 0x2b: c.skip(12); st.push("#REF!"); break;
          case 0x2c: st.push(ref(true)); break;
          case 0x2d: st.push(area(true)); break;
          case 0x39: {
            const ixti = c.u16(), idx = c.u32();
            const nm = env.nameX(ixti, idx);
            if (nm == null) throw new Unsupported("namex");
            st.push(nm);
            break;
          }
          case 0x3a: case 0x3b: {
            const p = env.xti(c.u16());
            const body = base === 0x3a ? ref(false) : area(false);
            st.push(p == null ? "#REF!" : p + body);
            break;
          }
          case 0x3c: { const p = env.xti(c.u16()); c.skip(6); st.push(p == null ? "#REF!" : p + "#REF!"); break; }
          case 0x3d: { const p = env.xti(c.u16()); c.skip(12); st.push(p == null ? "#REF!" : p + "#REF!"); break; }
          default: throw new Unsupported("ptg " + ptg);
        }
      }
    }
  }
  if (st.length !== 1) throw new Unsupported("stack " + st.length);
  return st[0]!;
}

/** A PtgArray's constants from the extra data (PtgExtraArray): {1,2;3,4}. */
function readArray(c: Rd): string {
  const rows = c.u32(), cols = c.u32();
  if (rows * cols > 1 << 20) throw new Unsupported("array size");
  const out: string[] = [];
  for (let r = 0; r < rows; r++) {
    const row: string[] = [];
    for (let k = 0; k < cols; k++) {
      const t = c.u8();
      if (t === 0x00) row.push(numText(c.f64()));
      else if (t === 0x01) row.push(strLit(c.chars(c.u16())));
      else if (t === 0x02) row.push(c.u8() ? "TRUE" : "FALSE");
      else if (t === 0x04) row.push(ERRORS[c.u8()] ?? "#N/A");
      else throw new Unsupported("array item");
    }
    out.push(row.join(","));
  }
  return "{" + out.join(";") + "}";
}

// ---------------------------------------------------------------------------
// Compiling
// ---------------------------------------------------------------------------

export class CompileError extends Error {}

export interface CompileEnv {
  /** Sheet index of a sheet name, or -1. */
  sheetIndex(name: string): number;
  /** ExternSheet index of a sheet range of this workbook, or of an external book's sheets. */
  xti(first: number, last: number, external?: { book: number; first: string; last: string }): number;
  /** 1-based index of a defined name as seen from the formula's sheet, or -1. */
  nameIndex(name: string): number;
  /** 1-based index of the hidden name record a future / user-defined function is called through. */
  funcName(name: string): number;
  /** PtgNameX target of another book's name ([n]!Name) or another sheet's name (Sheet!Name). */
  externName(book: number, name: string): { ixti: number; index: number };
  sheetName(sheet: string, name: string): { ixti: number; index: number };
  /** Sheet the formula lives on, or -1 for a defined name. */
  sheet: number;
}

class Out {
  b: number[] = [];
  x: number[] = [];
  u8(v: number, to = this.b): void { to.push(v & 255); }
  u16(v: number, to = this.b): void { to.push(v & 255, (v >> 8) & 255); }
  u32(v: number, to = this.b): void { to.push(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255); }
  f64(v: number, to = this.b): void {
    const d = new DataView(new ArrayBuffer(8));
    d.setFloat64(0, v, true);
    for (let i = 0; i < 8; i++) to.push(d.getUint8(i));
  }
  str(s: string, to = this.b): void { for (let i = 0; i < s.length; i++) this.u16(s.charCodeAt(i), to); }
}

const cls = (base: number, c: Ctx): number => base + (c === "R" ? 0 : c === "V" ? 0x20 : 0x40);
const unquote = (s: string): string => (s.startsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s);

interface Pt { row: number; col: number; rowRel: boolean; colRel: boolean }

/** Formula text (no "=") as rgce + rgcb. Throws CompileError when it cannot be stored. */
export function compileFormula(text: string, env: CompileEnv, top: Ctx = "V"): { rgce: Uint8Array; rgcb: Uint8Array } {
  let root: Node;
  try {
    root = parse(tokenize(text, true));
  } catch (e) {
    throw new CompileError(e instanceof Error ? e.message : "parse");
  }
  const o = new Out();
  let volatile = false;
  const emitRef = (text: string, c: Ctx): void => {
    let prefix = "", body = text;
    const bang = text.lastIndexOf("!");
    if (bang >= 0) { prefix = text.slice(0, bang); body = text.slice(bang + 1); }
    const parts = body.split(":");
    const cellPt = (s: string): Pt => {
      const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(s);
      if (!m) throw new CompileError("bad ref");
      return { col: lettersToCol(m[2]!.toUpperCase()) - 1, row: Number(m[4]) - 1, colRel: !m[1], rowRel: !m[3] };
    };
    let area: [Pt, Pt] | null = null, one: Pt | null = null;
    if (parts.length === 2 && /^\$?[A-Za-z]{1,3}$/.test(parts[0]!) && /^\$?[A-Za-z]{1,3}$/.test(parts[1]!)) {
      const col = (s: string): number => lettersToCol(s.replace("$", "").toUpperCase()) - 1;
      area = [{ row: 0, col: col(parts[0]!), rowRel: false, colRel: !parts[0]!.startsWith("$") }, { row: MAX_ROW, col: col(parts[1]!), rowRel: false, colRel: !parts[1]!.startsWith("$") }];
    } else if (parts.length === 2 && /^\$?\d+$/.test(parts[0]!) && /^\$?\d+$/.test(parts[1]!)) {
      const row = (s: string): number => Number(s.replace("$", "")) - 1;
      area = [{ row: row(parts[0]!), col: 0, rowRel: !parts[0]!.startsWith("$"), colRel: false }, { row: row(parts[1]!), col: MAX_COL, rowRel: !parts[1]!.startsWith("$"), colRel: false }];
    } else if (parts.length === 2) area = [cellPt(parts[0]!), cellPt(parts[1]!)];
    else one = cellPt(parts[0]!);
    for (const q of area ?? [one!]) if (q.row > MAX_ROW || q.col > MAX_COL || q.row < 0 || q.col < 0) throw new CompileError("outside the grid");
    const colWord = (q: Pt): number => (q.col & 0x3fff) | (q.colRel ? 0x4000 : 0) | (q.rowRel ? 0x8000 : 0);
    let ixti = -1;
    if (prefix) {
      const ext = /^'?\[(\d+)\]/.exec(prefix);
      if (ext) {
        const rest = unquote(prefix.replace(/^'?\[\d+\]/, (m) => (m.startsWith("'") ? "'" : "")));
        const [s1, s2] = rest.split(":");
        ixti = env.xti(0, 0, { book: Number(ext[1]), first: s1 ?? "", last: s2 ?? s1 ?? "" });
      } else {
        const names = unquote(prefix).split(":");
        const first = env.sheetIndex(names[0]!);
        const last = names[1] != null ? env.sheetIndex(names[1]) : first;
        if (first < 0 || last < 0) throw new CompileError("unknown sheet");
        ixti = env.xti(first, last);
      }
    }
    if (ixti >= 0) { o.u8(cls(area ? 0x3b : 0x3a, c)); o.u16(ixti); }
    else o.u8(cls(area ? 0x25 : 0x24, c));
    if (area) { o.u32(area[0].row); o.u32(area[1].row); o.u16(colWord(area[0])); o.u16(colWord(area[1])); }
    else { o.u32(one!.row); o.u16(colWord(one!)); }
  };
  const emit = (n: Node, c: Ctx): void => {
    switch (n.k) {
      case "num":
        if (Number.isInteger(n.v) && n.v >= 0 && n.v <= 0xffff) { o.u8(0x1e); o.u16(n.v); }
        else { o.u8(0x1f); o.f64(n.v); }
        return;
      case "str":
        if (n.v.length > 255) throw new CompileError("string longer than 255 characters");
        o.u8(0x17); o.u16(n.v.length); o.str(n.v);
        return;
      case "bool": o.u8(0x1d); o.u8(n.v ? 1 : 0); return;
      case "err":
        if (n.v === "#REF!") { o.u8(cls(0x2a, c)); o.u32(0); o.u16(0); return; }
        o.u8(0x1c); o.u8(ERR_CODE[n.v] ?? 0x2a); return;
      case "miss": o.u8(0x16); return;
      case "ref": emitRef(n.text, c); return;
      case "name": {
        const bang = n.v.lastIndexOf("!");
        const nm = bang >= 0 ? n.v.slice(bang + 1) : n.v;
        if (bang < 0) {
          const idx = env.nameIndex(nm);
          if (idx < 0) throw new CompileError("unknown name " + nm);
          o.u8(cls(0x23, c)); o.u32(idx);
          return;
        }
        const prefix = unquote(n.v.slice(0, bang));
        const ext = /^\[(\d+)\]$/.exec(prefix);
        const t = ext ? env.externName(Number(ext[1]), nm) : env.sheetName(prefix, nm);
        o.u8(cls(0x39, c)); o.u16(t.ixti); o.u32(t.index);
        return;
      }
      case "paren": emit(n.a, c); o.u8(0x15); return;
      case "un": emit(n.a, c === "R" ? "V" : c); o.u8(n.op === "-" ? 0x13 : 0x12); return;
      case "pct": emit(n.a, c === "R" ? "V" : c); o.u8(0x14); return;
      case "bin": {
        if (n.op === ":" || n.op === " " || n.op === ",") { emit(n.a, "R"); emit(n.b, "R"); o.u8(BIN_PTG[n.op]!); return; }
        const sub = c === "A" ? "A" : "V";
        emit(n.a, sub); emit(n.b, sub); o.u8(BIN_PTG[n.op]!);
        return;
      }
      case "array": {
        o.u8(cls(0x20, c === "R" ? "A" : c));
        for (let i = 0; i < 14; i++) o.u8(0);
        const rows = n.rows, cols = rows[0]?.length ?? 0;
        if (!cols || rows.some((r) => r.length !== cols)) throw new CompileError("ragged array");
        o.u32(rows.length, o.x); o.u32(cols, o.x);
        for (const r of rows) for (const v of r) {
          if (typeof v === "number") { o.u8(0, o.x); o.f64(v, o.x); }
          else if (typeof v === "string") { o.u8(1, o.x); o.u16(v.length, o.x); o.str(v, o.x); }
          else if (typeof v === "boolean") { o.u8(2, o.x); o.u8(v ? 1 : 0, o.x); }
          else { o.u8(4, o.x); o.u8(ERR_CODE[v.err] ?? 0x2a, o.x); }
        }
        return;
      }
      case "func": {
        const bare = n.name.replace(/^_xlfn\./i, "").replace(/^_xlws\./i, "");
        const upper = bare.toUpperCase();
        if (VOLATILE.has(upper)) volatile = true;
        const params = PARAMS[upper] ?? "";
        const argClass = (i: number, arg: Node): Ctx => {
          if (c === "A") return "A";
          return (params ? (params[i] ?? params[params.length - 1]!) : arg.k === "ref" || arg.k === "name" ? "R" : "V") as Ctx;
        };
        // A prefixed name (_xlfn.) is always called by name, like Excel stores it.
        const idx = n.name === bare ? ftabIndex(upper) : undefined;
        const ret: Ctx = c === "R" && !REF_RESULT.has(upper) ? "V" : c;
        if (idx == null) {
          o.u8(0x23); o.u32(env.funcName(n.name));
          n.args.forEach((a, i) => emit(a, argClass(i, a)));
          o.u8(cls(0x22, ret)); o.u8(n.args.length + 1); o.u16(255);
          return;
        }
        n.args.forEach((a, i) => emit(a, argClass(i, a)));
        const fixed = FTAB_ARGC.get(idx);
        if (fixed != null && fixed === n.args.length) { o.u8(cls(0x21, ret)); o.u16(idx); }
        else { o.u8(cls(0x22, ret)); o.u8(n.args.length); o.u16(idx); }
        return;
      }
    }
  };
  emit(root, top);
  let rgce = o.b;
  if (volatile) rgce = [0x19, 0x01, 0x00, 0x00, ...rgce];
  return { rgce: new Uint8Array(rgce), rgcb: new Uint8Array(o.x) };
}

/** A sheet name as a formula prefix needs it ("Sheet1", "'My sheet'"). */
export function quoteSheet(name: string): string {
  if (/^[A-Za-z_¡-￿][A-Za-z0-9_.¡-￿]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^R\d*C\d*$/i.test(name) && !/^(TRUE|FALSE)$/i.test(name)) return name;
  return "'" + name.replace(/'/g, "''") + "'";
}
