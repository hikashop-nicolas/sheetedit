// The xlsx parts of an edited .xlsb transcoded back to BIFF12. A part whose XML the editor left
// as it was read goes back as its original bytes; a changed one is rebuilt from its XML, with the
// records the XML does not carry put back where they were.
import { strFromU8, strToU8 } from "fflate";
import type { Workbook } from "../../core/model";
import { lettersToCol, parseXml } from "../../core/model";
import { isDateFmt, isTimeOnlyFmt } from "../../core/dates";
import { decodeXstring } from "../xlsx/read";
import { resolvePartPath } from "../xlsx/package";
import { compileFormula, CompileError, ERR_CODE, MAX_COL, MAX_ROW, type CompileEnv } from "./formula";
import { T, Wr } from "./records";
import {
  BORDER_STYLES, CT, PROT_ATTRS, PROT_DEFAULTS, WB_RANK, WS_RANK, parseRels, relsPathOf, relsXml, relTarget,
  type BookName, type Foreign, type PartKind, type Rel, type XlsbSource,
} from "./read";

const kids = (el: Element | undefined | null, local?: string): Element[] =>
  el ? Array.from(el.children).filter((e) => local == null || e.localName === local) : [];
const kid = (el: Element | undefined | null, local: string): Element | undefined => kids(el, local)[0];
const attr = (el: Element | undefined | null, name: string): string | null => el?.getAttribute(name) ?? null;
const num = (el: Element | undefined | null, name: string, dflt = 0): number => {
  const v = attr(el, name);
  const n = v == null ? NaN : Number(v);
  return Number.isFinite(n) ? n : dflt;
};
const bool = (el: Element | undefined | null, name: string, dflt = false): boolean => {
  const v = attr(el, name);
  return v == null ? dflt : v === "1" || v === "true";
};
const relId = (el: Element | undefined | null): string | null =>
  el?.getAttribute("r:id") ?? el?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? null;
const textOf = (el: Element | undefined | null): string => decodeXstring(el?.textContent ?? "");

/** "B3" -> [row, col], 0-based; null for anything else. */
function cellPos(ref: string): [number, number] | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim());
  if (!m) return null;
  return [Number(m[2]) - 1, lettersToCol(m[1]!.toUpperCase()) - 1];
}
/** "A1:C4" (or one cell) -> [r1, r2, c1, c2]. */
function rangePos(ref: string): [number, number, number, number] | null {
  const [a, b] = ref.split(":");
  const p = a ? cellPos(a) : null, q = b ? cellPos(b) : p;
  if (!p || !q) return null;
  return [Math.min(p[0], q[0]), Math.max(p[0], q[0]), Math.min(p[1], q[1]), Math.max(p[1], q[1])];
}
const rfx = (w: Wr, r: [number, number, number, number]): Wr => w.u32(r[0]).u32(r[1]).u32(r[2]).u32(r[3]);

// ---------------------------------------------------------------------------
// Colours and fonts
// ---------------------------------------------------------------------------

/** An xlsx colour element as BrtColor. */
function color(w: Wr, el: Element | undefined | null): Wr {
  const tint = Math.round(Math.max(-1, Math.min(1, num(el, "tint"))) * 32767);
  if (!el) return w.u8(0).u8(0).u16(0).u32(0);
  if (bool(el, "auto")) return w.u8(0).u8(0).u16(tint).u32(0xff000000);
  if (attr(el, "theme") != null) return w.u8(3 << 1).u8(num(el, "theme")).u16(tint).u32(0xff000000);
  if (attr(el, "indexed") != null) return w.u8(1 << 1).u8(num(el, "indexed")).u16(tint).u32(0xff000000);
  const rgb = (attr(el, "rgb") ?? "FF000000").padStart(8, "F");
  const v = (i: number): number => parseInt(rgb.slice(i, i + 2), 16) || 0;
  return w.u8((2 << 1) | 1).u8(0).u16(tint).u8(v(2)).u8(v(4)).u8(v(6)).u8(rgb.length === 8 ? v(0) : 255);
}

/** The formatting of a <font> or an <rPr>, as a comparable key and the record it makes. */
function fontKey(el: Element): string {
  const parts: string[] = [];
  for (const ch of kids(el)) {
    const local = ch.localName === "rFont" ? "name" : ch.localName;
    const a = Array.from(ch.attributes).map((x) => `${x.name}=${x.value}`).sort().join(",");
    parts.push(`${local}(${a})`);
  }
  return parts.sort().join(";");
}

function fontRec(el: Element): Uint8Array {
  const has = (n: string): boolean => { const e = kid(el, n); return !!e && attr(e, "val") !== "0" && attr(e, "val") !== "false"; };
  const u = kid(el, "u");
  const uv = u ? attr(u, "val") ?? "single" : "none";
  const uls = uv === "single" ? 1 : uv === "double" ? 2 : uv === "singleAccounting" ? 0x21 : uv === "doubleAccounting" ? 0x22 : 0;
  const va = attr(kid(el, "vertAlign"), "val");
  const grbit = (has("i") ? 2 : 0) | (has("strike") ? 8 : 0) | (has("outline") ? 0x10 : 0) | (has("shadow") ? 0x20 : 0) | (has("condense") ? 0x40 : 0) | (has("extend") ? 0x80 : 0);
  const w = new Wr();
  w.u16(Math.round(num(kid(el, "sz"), "val", 11) * 20)).u16(grbit).u16(has("b") ? 700 : 400).u16(va === "superscript" ? 1 : va === "subscript" ? 2 : 0);
  w.u8(uls).u8(num(kid(el, "family"), "val")).u8(num(kid(el, "charset"), "val")).u8(0);
  const col = kid(el, "color");
  if (col) color(w, col); else w.u8(0).u8(0).u16(0).u32(0xff000000);
  const sch = attr(kid(el, "scheme"), "val");
  w.u8(sch === "major" ? 1 : sch === "minor" ? 2 : 0);
  w.wstr(attr(kid(el, "name") ?? kid(el, "rFont"), "val") ?? "Calibri");
  return w.out();
}

// ---------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------

const PATTERNS = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"];
const H_ALIGN = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
const V_ALIGN = ["top", "center", "bottom", "justify", "distributed"];

/** The styles part as the writer needs it: fonts to match rich-text runs against, date formats. */
class StylesBook {
  doc: Document | undefined;
  fontKeys: string[] = [];
  /** Fonts that rich text needed and the part did not have. */
  added: Element[] = [];
  xfDate: boolean[] = [];
  constructor(xml: Uint8Array | undefined) {
    this.doc = xml ? parseXml(xml) : undefined;
    const root = this.doc?.documentElement;
    for (const f of kids(kid(root, "fonts"), "font")) this.fontKeys.push(fontKey(f));
    const fmts = new Map<number, string>();
    for (const nf of kids(kid(root, "numFmts"), "numFmt")) fmts.set(num(nf, "numFmtId"), attr(nf, "formatCode") ?? "");
    for (const xf of kids(kid(root, "cellXfs"), "xf")) {
      const id = num(xf, "numFmtId");
      const code = fmts.get(id) ?? id;
      this.xfDate.push(isDateFmt(code) && !isTimeOnlyFmt(code));
    }
  }
  /** Index of the font a run's <rPr> describes, adding it when there is none. */
  fontOf(rPr: Element | undefined): number {
    if (!rPr) return 0;
    const key = fontKey(rPr);
    let i = this.fontKeys.indexOf(key);
    if (i < 0) {
      i = this.fontKeys.length;
      this.fontKeys.push(key);
      this.added.push(rPr);
    }
    return i;
  }
}

function writeStyles(sb: StylesBook, foreign: Foreign[]): Uint8Array {
  const root = sb.doc?.documentElement;
  const w = new Wr();
  const fr = (rank: number): void => { for (const f of foreign) if (f.after === rank) w.bytes(f.bytes); };
  w.rec(T.BeginStyleSheet);
  fr(0);
  const fmts = kids(kid(root, "numFmts"), "numFmt");
  if (fmts.length) {
    w.rec(T.BeginFmts, new Wr().u32(fmts.length));
    for (const nf of fmts) w.rec(T.Fmt, new Wr().u16(num(nf, "numFmtId")).wstr(attr(nf, "formatCode") ?? ""));
    w.rec(T.EndFmts);
  }
  fr(1);
  const fonts = [...kids(kid(root, "fonts"), "font"), ...sb.added];
  w.rec(T.BeginFonts, new Wr().u32(fonts.length));
  for (const f of fonts) w.rec(T.Font, fontRec(f));
  w.rec(T.EndFonts);
  fr(2);
  const fills = kids(kid(root, "fills"), "fill");
  w.rec(T.BeginFills, new Wr().u32(fills.length));
  for (const f of fills) w.rec(T.Fill, fillRec(f));
  w.rec(T.EndFills);
  fr(3);
  const borders = kids(kid(root, "borders"), "border");
  w.rec(T.BeginBorders, new Wr().u32(borders.length));
  for (const b of borders) w.rec(T.Border, borderRec(b));
  w.rec(T.EndBorders);
  fr(4);
  const sxfs = kids(kid(root, "cellStyleXfs"), "xf");
  w.rec(T.BeginCellStyleXFs, new Wr().u32(sxfs.length || 1));
  if (!sxfs.length) w.rec(T.XF, xfRec(null, true));
  for (const x of sxfs) w.rec(T.XF, xfRec(x, true));
  w.rec(T.EndCellStyleXFs);
  fr(5);
  const cxfs = kids(kid(root, "cellXfs"), "xf");
  w.rec(T.BeginCellXFs, new Wr().u32(cxfs.length || 1));
  if (!cxfs.length) w.rec(T.XF, xfRec(null, false));
  for (const x of cxfs) w.rec(T.XF, xfRec(x, false));
  w.rec(T.EndCellXFs);
  fr(6);
  const cs = kids(kid(root, "cellStyles"), "cellStyle");
  w.rec(T.BeginStyles, new Wr().u32(cs.length || 1));
  if (!cs.length) w.rec(T.Style, new Wr().u32(0).u16(1).u8(0).u8(0xff).wstr("Normal"));
  for (const s of cs) {
    const builtin = attr(s, "builtinId");
    const grbit = (builtin != null ? 1 : 0) | (bool(s, "hidden") ? 2 : 0) | (bool(s, "customBuiltin") ? 4 : 0);
    w.rec(T.Style, new Wr().u32(num(s, "xfId")).u16(grbit).u8(builtin != null ? Number(builtin) : 0).u8(attr(s, "iLevel") != null ? num(s, "iLevel") : 0xff).wstr(attr(s, "name") ?? ""));
  }
  w.rec(T.EndStyles);
  fr(7);
  for (const f of foreign) if (f.after > 7) w.bytes(f.bytes);
  w.rec(T.EndStyleSheet);
  return w.out();
}

function fillRec(f: Element): Wr {
  const w = new Wr();
  const pat = kid(f, "patternFill"), grad = kid(f, "gradientFill");
  if (grad) {
    const stops = kids(grad, "stop");
    w.u32(0x28);
    color(w, kid(stops[0], "color")); color(w, kid(stops[stops.length - 1], "color"));
    w.u32(attr(grad, "type") === "path" ? 1 : 0).f64(num(grad, "degree")).f64(num(grad, "left")).f64(num(grad, "right")).f64(num(grad, "top")).f64(num(grad, "bottom"));
    w.u32(stops.length);
    for (const s of stops) { color(w, kid(s, "color")); w.f64(num(s, "position")); }
    return w;
  }
  const type = attr(pat, "patternType") ?? (pat ? "solid" : "none");
  const i = PATTERNS.indexOf(type);
  w.u32(i < 0 ? 0 : i);
  const fg = kid(pat, "fgColor"), bg = kid(pat, "bgColor");
  if (fg) color(w, fg); else w.u8(1 << 1).u8(64).u16(0).u32(0xff000000);
  if (bg) color(w, bg); else w.u8(1 << 1).u8(65).u16(0).u32(0xffffffff);
  w.u32(0).f64(0).f64(0).f64(0).f64(0).f64(0).u32(0);
  return w;
}

function borderRec(b: Element): Wr {
  const w = new Wr();
  w.u8((bool(b, "diagonalDown") ? 1 : 0) | (bool(b, "diagonalUp") ? 2 : 0));
  for (const side of ["top", "bottom", "left", "right", "diagonal"]) {
    const s = kid(b, side) ?? (side === "left" ? kid(b, "start") : side === "right" ? kid(b, "end") : undefined);
    const st = BORDER_STYLES.indexOf(attr(s, "style") ?? "");
    w.u8(st < 0 ? 0 : st).u8(0);
    const c = kid(s, "color");
    if (c) color(w, c); else w.u8(0).u8(0).u16(0).u32(0xff000000);
  }
  return w;
}

function xfRec(x: Element | null, style: boolean): Wr {
  const al = kid(x, "alignment"), pr = kid(x, "protection");
  const h = Math.max(0, H_ALIGN.indexOf(attr(al, "horizontal") ?? "general"));
  const v = V_ALIGN.indexOf(attr(al, "vertical") ?? "bottom");
  const ro = num(al, "readingOrder");
  let f = h | ((v < 0 ? 2 : v) << 3);
  if (bool(al, "wrapText")) f |= 0x40;
  if (bool(al, "justifyLastLine")) f |= 0x80;
  if (bool(al, "shrinkToFit")) f |= 0x100;
  f |= (ro & 3) << 10;
  if (bool(pr, "locked", true)) f |= 0x1000;
  if (bool(pr, "hidden")) f |= 0x2000;
  let atr = 0;
  ["applyNumberFormat", "applyFont", "applyAlignment", "applyBorder", "applyFill", "applyProtection"].forEach((n, i) => {
    const a = attr(x, n);
    if (style ? a === "0" || a === "false" : a === "1" || a === "true") atr |= 1 << i;
  });
  const w = new Wr();
  w.u16(style ? 0xffff : num(x, "xfId")).u16(num(x, "numFmtId")).u16(num(x, "fontId")).u16(num(x, "fillId")).u16(num(x, "borderId"));
  w.u8(num(al, "textRotation")).u8(num(al, "indent")).u16(f).u8(atr).u8(0);
  return w;
}

// ---------------------------------------------------------------------------
// Rich text
// ---------------------------------------------------------------------------

/** RichStr from an <si>, <is> or comment <text>. */
function richStr(w: Wr, el: Element, sb: StylesBook): Wr {
  let text = "";
  const runs: [number, number][] = [];
  for (const ch of kids(el)) {
    if (ch.localName === "t") text += textOf(ch);
    else if (ch.localName === "r") {
      const t = kids(ch, "t").map(textOf).join("");
      runs.push([text.length, sb.fontOf(kid(ch, "rPr"))]);
      text += t;
    }
  }
  const rich = runs.length > 0 && text.length < 0x10000;
  w.u8(rich ? 1 : 0).wstr(text);
  if (rich) { w.u32(runs.length); for (const [ich, f] of runs) w.u16(ich).u16(f); }
  return w;
}

// ---------------------------------------------------------------------------
// The workbook tables formulas index: names and ExternSheet entries
// ---------------------------------------------------------------------------

interface NameOut { name: string; itab: number; raw?: Uint8Array; text?: string; hidden?: boolean; comment?: string | null; func?: boolean; flags?: number }

class Tables {
  names: NameOut[] = [];
  xti: { sup: number; first: number; last: number }[];
  supCount: number;
  selfSup: number;
  addedSup = false;
  changed = false;
  constructor(public src: XlsbSource, public sheetNames: string[]) {
    this.xti = [];
    this.supCount = src.sups.length;
    this.selfSup = src.sups.findIndex((s) => s.kind === "self");
  }
  sheetIndex(name: string): number {
    const u = name.toUpperCase();
    return this.sheetNames.findIndex((s) => s.toUpperCase() === u);
  }
  xtiOf(sup: number, first: number, last: number): number {
    let i = this.xti.findIndex((x) => x.sup === sup && x.first === first && x.last === last);
    if (i < 0) { i = this.xti.length; this.xti.push({ sup, first, last }); this.changed = true; }
    return i;
  }
  self(): number {
    if (this.selfSup < 0) { this.selfSup = this.supCount++; this.addedSup = true; this.changed = true; }
    return this.selfSup;
  }
  nameIndex(name: string, sheet: number): number {
    const u = name.toUpperCase();
    let i = sheet >= 0 ? this.names.findIndex((n) => n.itab === sheet && n.name.toUpperCase() === u && !n.func) : -1;
    if (i < 0) i = this.names.findIndex((n) => n.itab === 0xffffffff && n.name.toUpperCase() === u && !n.func);
    return i < 0 ? -1 : i + 1;
  }
  funcName(name: string): number {
    const u = name.toUpperCase();
    const i = this.names.findIndex((n) => n.name.toUpperCase() === u && (n.func || n.itab === 0xffffffff));
    if (i >= 0) return i + 1;
    this.names.push({ name, itab: 0xffffffff, func: true, hidden: true, text: "#NAME?" });
    this.changed = true;
    return this.names.length;
  }
  env(sheet: number): CompileEnv {
    return {
      sheet,
      sheetIndex: (n) => this.sheetIndex(n),
      xti: (first, last, ext) => {
        if (!ext) return this.xtiOf(this.self(), first, last);
        const si = this.src.sups.findIndex((s) => s.kind === "external" && s.book === ext.book);
        if (si < 0) throw new CompileError("unknown external book");
        const sheets = this.src.sups[si]!.sheets;
        const f = ext.first ? sheets.findIndex((s) => s.toUpperCase() === ext.first.toUpperCase()) : -2;
        const l = ext.last ? sheets.findIndex((s) => s.toUpperCase() === ext.last.toUpperCase()) : f;
        if (f === -1 || l === -1) throw new CompileError("unknown external sheet");
        return this.xtiOf(si, f, l);
      },
      nameIndex: (n) => this.nameIndex(n, sheet),
      funcName: (n) => this.funcName(n),
      externName: () => { throw new CompileError("external name"); },
      sheetName: (s, n) => {
        const si = this.sheetIndex(s);
        const idx = this.nameIndex(n, si);
        if (si < 0 || idx < 0) throw new CompileError("unknown name");
        return { ixti: this.xtiOf(this.self(), si, si), index: idx };
      },
    };
  }
}

// ---------------------------------------------------------------------------
// Worksheets
// ---------------------------------------------------------------------------

interface SheetIn { doc: Document; index: number; foreign: Foreign[]; tables: Tables; sb: StylesBook; date1904: boolean; formulas: Map<string, string> }

const RK_MAX = 0x1fffffff;

function writeSheet(p: SheetIn): { bytes: Uint8Array; lost: number } {
  const root = p.doc.documentElement;
  const w = new Wr();
  let lost = 0;
  const fr = (rank: number): void => { for (const f of p.foreign) if (f.after === rank) w.bytes(f.bytes); };
  w.rec(T.BeginSheet);
  fr(0);
  w.rec(T.WsProp, wsProp(kid(root, "sheetPr")));
  fr(WS_RANK.sheetPr);
  // Rows and cells first, to size the dimension.
  const data = kid(root, "sheetData");
  const rows = kids(data, "row").map((r, i) => ({ el: r, r: num(r, "r", i + 1) - 1 })).filter((r) => r.r >= 0 && r.r <= MAX_ROW).sort((a, b) => a.r - b.r);
  let minR = Infinity, maxR = -1, minC = Infinity, maxC = -1;
  const rowCells = rows.map((row) => {
    let next = 0;
    const cells = kids(row.el, "c").map((c) => {
      const pos = cellPos(attr(c, "r") ?? "");
      const col = pos ? pos[1] : next;
      next = col + 1;
      return { el: c, col };
    }).filter((c) => c.col >= 0 && c.col <= MAX_COL).sort((a, b) => a.col - b.col);
    for (const c of cells) { minR = Math.min(minR, row.r); maxR = Math.max(maxR, row.r); minC = Math.min(minC, c.col); maxC = Math.max(maxC, c.col); }
    return cells;
  });
  w.rec(T.WsDim, maxR < 0 ? new Wr().u32(0).u32(0).u32(0).u32(0) : rfx(new Wr(), [minR, maxR, minC, maxC]));
  fr(WS_RANK.dimension);
  const views = kids(kid(root, "sheetViews"), "sheetView");
  w.rec(T.BeginWsViews);
  for (const v of views.length ? views : [null]) writeView(w, v);
  w.rec(T.EndWsViews);
  fr(WS_RANK.views);
  const fmt = kid(root, "sheetFormatPr");
  const defHt = Math.round(num(fmt, "defaultRowHeight", 15) * 20);
  {
    const x = new Wr();
    const dw = attr(fmt, "defaultColWidth");
    x.u32(dw != null ? Math.round(Number(dw) * 256) : 0xffffffff).u16(num(fmt, "baseColWidth", 8)).u16(defHt);
    x.u16((bool(fmt, "customHeight") ? 1 : 0) | (bool(fmt, "zeroHeight") ? 2 : 0) | (bool(fmt, "thickTop") ? 4 : 0) | (bool(fmt, "thickBottom") ? 8 : 0));
    x.u8(num(fmt, "outlineLevelRow")).u8(num(fmt, "outlineLevelCol"));
    w.rec(T.WsFmtInfo, x);
  }
  fr(WS_RANK.formatPr);
  const cols = kids(kid(root, "cols"), "col");
  if (cols.length) {
    w.rec(T.BeginColInfos);
    for (const c of cols) {
      const first = num(c, "min", 1) - 1, last = num(c, "max", first + 1) - 1;
      if (first < 0 || first > MAX_COL) continue;
      let f = (bool(c, "hidden") ? 1 : 0) | (bool(c, "customWidth") ? 2 : 0) | (bool(c, "bestFit") ? 4 : 0) | (bool(c, "phonetic") ? 8 : 0);
      f |= (num(c, "outlineLevel") & 7) << 8;
      if (bool(c, "collapsed")) f |= 0x1000;
      w.rec(T.ColInfo, new Wr().u32(first).u32(Math.min(last, MAX_COL)).u32(Math.round(num(c, "width", 8.43) * 256)).u32(num(c, "style")).u16(f));
    }
    w.rec(T.EndColInfos);
  }
  fr(WS_RANK.cols);
  // Array formulas: compiled up front, so each member cell can point at its anchor.
  const env = p.tables.env(p.index);
  const arrays: ArrayFmla[] = [];
  for (const row of rows) for (const c of kids(row.el, "c")) {
    const f = kid(c, "f");
    if (attr(f, "t") !== "array") continue;
    const at = cellPos(attr(c, "r") ?? "");
    const rg = rangePos(attr(f, "ref") ?? attr(c, "r") ?? "");
    if (!rg || !at || at[0] !== rg[0] || at[1] !== rg[2]) continue;
    try {
      const t = compileFormula(textOf(f), env, "A");
      arrays.push({ r: rg, row: rg[0], col: rg[2], rec: rfx(new Wr(), rg).u8(0).u32(t.rgce.length).bytes(t.rgce).u32(t.rgcb.length).bytes(t.rgcb) });
    } catch {
      /* written as a plain formula, or as its value */
    }
  }
  const arrayOf = (r: number, c: number): ArrayFmla | undefined =>
    arrays.find((a) => r >= a.r[0] && r <= a.r[1] && c >= a.r[2] && c <= a.r[3]);
  w.rec(T.BeginSheetData);
  rows.forEach((row, ri) => {
    const cells = rowCells[ri]!;
    const el = row.el;
    const custom = attr(el, "ht") != null;
    const ht = custom ? Math.round(num(el, "ht") * 20) : defHt;
    let f2 = num(el, "outlineLevel") & 7;
    if (bool(el, "collapsed")) f2 |= 8;
    if (bool(el, "hidden")) f2 |= 0x10;
    if (bool(el, "customHeight")) f2 |= 0x20;
    if (bool(el, "customFormat")) f2 |= 0x40;
    const hdr = new Wr().u32(row.r).u32(bool(el, "customFormat") ? num(el, "s") : 0).u16(ht).u8(0).u8(f2).u8(0);
    // One column span per 1024-column block holding cells.
    const spans = new Map<number, [number, number]>();
    for (const c of cells) {
      const b = c.col >> 10, s = spans.get(b);
      if (!s) spans.set(b, [c.col, c.col]); else s[1] = c.col;
    }
    hdr.u32(spans.size);
    for (const [, s] of [...spans].sort((a, b) => a[0] - b[0])) hdr.u32(s[0]).u32(s[1]);
    w.rec(T.RowHdr, hdr);
    for (const { el: c, col } of cells) lost += writeCell(w, c, row.r, col, p, env, arrayOf);
  });
  w.rec(T.EndSheetData);
  fr(WS_RANK.sheetData);
  fr(WS_RANK.calcPr);
  const prot = kid(root, "sheetProtection");
  if (prot && bool(prot, "sheet")) {
    const x = new Wr();
    const pw = attr(prot, "password");
    x.u16(pw ? parseInt(pw, 16) || 0 : 0).u32(1);
    PROT_ATTRS.forEach((n, i) => x.u32(bool(prot, n, PROT_DEFAULTS[i] === 1) ? 1 : 0));
    w.rec(T.SheetProtection, x);
  }
  fr(WS_RANK.protection);
  fr(WS_RANK.autoFilter);
  const merges = kids(kid(root, "mergeCells"), "mergeCell").map((m) => rangePos(attr(m, "ref") ?? "")).filter((m): m is [number, number, number, number] => !!m);
  if (merges.length) {
    w.rec(T.BeginMergeCells, new Wr().u32(merges.length));
    for (const m of merges) w.rec(T.MergeCell, rfx(new Wr(), m));
    w.rec(T.EndMergeCells);
  }
  fr(WS_RANK.mergeCells);
  fr(WS_RANK.cf);
  fr(WS_RANK.dv);
  for (const h of kids(kid(root, "hyperlinks"), "hyperlink")) {
    const rg = rangePos(attr(h, "ref") ?? "");
    if (!rg) continue;
    w.rec(T.HLink, rfx(new Wr(), rg).nwstr(relId(h) ?? null).wstr(attr(h, "location") ?? "").wstr(attr(h, "tooltip") ?? "").wstr(attr(h, "display") ?? ""));
  }
  fr(WS_RANK.hyperlinks);
  const po = kid(root, "printOptions");
  if (po) w.rec(T.PrintOptions, new Wr().u16((bool(po, "horizontalCentered") ? 1 : 0) | (bool(po, "verticalCentered") ? 2 : 0) | (bool(po, "headings") ? 4 : 0) | (bool(po, "gridLines") ? 8 : 0)));
  fr(WS_RANK.printOptions);
  const pm = kid(root, "pageMargins");
  if (pm) w.rec(T.Margins, new Wr().f64(num(pm, "left", 0.7)).f64(num(pm, "right", 0.7)).f64(num(pm, "top", 0.75)).f64(num(pm, "bottom", 0.75)).f64(num(pm, "header", 0.3)).f64(num(pm, "footer", 0.3)));
  fr(WS_RANK.margins);
  const ps = kid(root, "pageSetup");
  if (ps) w.rec(T.PageSetup, pageSetup(ps));
  fr(WS_RANK.pageSetup);
  const hf = kid(root, "headerFooter");
  if (hf) {
    const x = new Wr().u16((bool(hf, "differentOddEven") ? 1 : 0) | (bool(hf, "differentFirst") ? 2 : 0) | (bool(hf, "scaleWithDoc", true) ? 4 : 0) | (bool(hf, "alignWithMargins", true) ? 8 : 0));
    for (const tag of ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"]) { const e = kid(hf, tag); x.nwstr(e ? textOf(e) : null); }
    w.rec(T.BeginHeaderFooter, x).rec(T.EndHeaderFooter);
  }
  fr(WS_RANK.headerFooter);
  fr(WS_RANK.breaks);
  const dr = relId(kid(root, "drawing"));
  if (dr) w.rec(T.Drawing, new Wr().wstr(dr));
  fr(WS_RANK.drawing);
  const ld = relId(kid(root, "legacyDrawing"));
  if (ld) w.rec(T.LegacyDrawing, new Wr().wstr(ld));
  fr(WS_RANK.legacyDrawing);
  for (const f of p.foreign) if (f.after > WS_RANK.legacyDrawing) w.bytes(f.bytes);
  w.rec(T.EndSheet);
  return { bytes: w.out(), lost };
}

function wsProp(pr: Element | undefined): Wr {
  const ol = kid(pr, "outlinePr"), ps = kid(pr, "pageSetUpPr");
  let f = 0;
  if (bool(ps, "autoPageBreaks", true)) f |= 1;
  if (bool(ol, "applyStyles")) f |= 0x20;
  if (bool(ol, "summaryBelow", true)) f |= 0x40;
  if (bool(ol, "summaryRight", true)) f |= 0x80;
  if (bool(ps, "fitToPage")) f |= 0x100;
  if (bool(ol, "showOutlineSymbols", true)) f |= 0x400;
  if (bool(pr, "filterMode")) f |= 0x10000;
  if (bool(pr, "enableFormatConditionsCalculation", true)) f |= 0x20000;
  const w = new Wr().u8(f & 255).u8((f >> 8) & 255).u8((f >> 16) & 255);
  const tab = kid(pr, "tabColor");
  if (tab) color(w, tab); else w.u8(0x40).u8(0).u16(0).u32(0xff000000);
  return w.u32(0xffffffff).u32(0xffffffff).wstr(attr(pr, "codeName") ?? "");
}

const PANES = ["bottomRight", "topRight", "bottomLeft", "topLeft"];

function writeView(w: Wr, v: Element | null): void {
  let f = 0;
  if (bool(v, "windowProtection")) f |= 1;
  if (bool(v, "showFormulas")) f |= 2;
  if (bool(v, "showGridLines", true)) f |= 4;
  if (bool(v, "showRowColHeaders", true)) f |= 8;
  if (bool(v, "showZeros", true)) f |= 16;
  if (bool(v, "rightToLeft")) f |= 32;
  if (bool(v, "tabSelected")) f |= 64;
  if (bool(v, "showRuler", true)) f |= 128;
  if (bool(v, "showOutlineSymbols", true)) f |= 256;
  if (bool(v, "defaultGridColor", true)) f |= 512;
  if (!bool(v, "showWhiteSpace", true)) f |= 1024;
  const view = attr(v, "view");
  const tl = cellPos(attr(v, "topLeftCell") ?? "A1") ?? [0, 0];
  const x = new Wr().u16(f).u32(view === "pageBreakPreview" ? 1 : view === "pageLayout" ? 2 : 0).u32(tl[0]).u32(tl[1]);
  x.u8(attr(v, "colorId") != null ? num(v, "colorId") : 64).u8(0).u16(0);
  x.u16(num(v, "zoomScale", 100)).u16(num(v, "zoomScaleNormal")).u16(num(v, "zoomScaleSheetLayoutView")).u16(num(v, "zoomScalePageLayoutView")).u32(num(v, "workbookViewId"));
  w.rec(T.BeginWsView, x);
  const pane = kid(v, "pane");
  if (pane) {
    const ptl = cellPos(attr(pane, "topLeftCell") ?? "") ?? [num(pane, "ySplit"), num(pane, "xSplit")];
    const state = attr(pane, "state") ?? "split";
    const act = Math.max(0, PANES.indexOf(attr(pane, "activePane") ?? "topLeft"));
    w.rec(T.Pane, new Wr().f64(num(pane, "xSplit")).f64(num(pane, "ySplit")).u32(ptl[0]).u32(ptl[1]).u32(act).u8(state === "frozen" ? 1 : state === "frozenSplit" ? 3 : 0));
  }
  for (const s of kids(v, "selection")) {
    const pnn = Math.max(0, PANES.indexOf(attr(s, "pane") ?? "topLeft"));
    const ac = cellPos(attr(s, "activeCell") ?? "A1") ?? [0, 0];
    const refs = (attr(s, "sqref") ?? attr(s, "activeCell") ?? "A1").split(/\s+/).map(rangePos).filter((r): r is [number, number, number, number] => !!r);
    const x2 = new Wr().u32(pnn).u32(ac[0]).u32(ac[1]).u32(num(s, "activeCellId")).u32(refs.length);
    for (const r of refs) rfx(x2, r);
    w.rec(T.Sel, x2);
  }
  w.rec(T.EndWsView);
}

function pageSetup(ps: Element): Wr {
  let f = 0;
  if (attr(ps, "pageOrder") === "overThenDown") f |= 1;
  const orient = attr(ps, "orientation");
  if (orient === "landscape") f |= 2;
  if (bool(ps, "blackAndWhite")) f |= 8;
  if (bool(ps, "draft")) f |= 0x10;
  const cc = attr(ps, "cellComments");
  if (cc === "asDisplayed" || cc === "atEnd") f |= 0x20;
  if (cc === "atEnd") f |= 0x200;
  if (!orient || orient === "default") f |= 0x40;
  if (bool(ps, "useFirstPageNumber")) f |= 0x80;
  const err = ["displayed", "blank", "dash", "NA"].indexOf(attr(ps, "errors") ?? "displayed");
  f |= (err < 0 ? 0 : err) << 10;
  const w = new Wr().u32(num(ps, "paperSize", 1)).u32(num(ps, "scale", 100)).u32(num(ps, "horizontalDpi", 600)).u32(num(ps, "verticalDpi", 600));
  w.u32(num(ps, "copies", 1)).u32(num(ps, "firstPageNumber", 1)).u32(num(ps, "fitToWidth", 1)).u32(num(ps, "fitToHeight", 1)).u16(f);
  return w.nwstr(relId(ps));
}

/** One cell's record(s). Returns 1 when its formula could not be kept. */
interface ArrayFmla { r: [number, number, number, number]; row: number; col: number; rec: Wr }

function writeCell(w: Wr, c: Element, row: number, col: number, p: SheetIn, env: CompileEnv, arrayOf: (r: number, c: number) => ArrayFmla | undefined): number {
  const xf = num(c, "s") & 0xffffff;
  const t = attr(c, "t") ?? "n";
  const vEl = kid(c, "v");
  const v = vEl ? textOf(vEl) : null;
  const head = (x: Wr): Wr => x.u32(col).u32(xf);
  const shift = (n: number): number => (p.date1904 && p.sb.xfDate[xf] ? n - 1462 : n);
  const fEl = kid(c, "f");
  let lost = 0;
  // The formula: its own text, the model's for a shared-formula member, or a pointer to an array anchor.
  let tokens: { rgce: Uint8Array; rgcb: Uint8Array } | null = null;
  let arrayRec: Wr | null = null;
  const arr = arrayOf(row, col);
  const exp = (r: number, cc: number) => ({ rgce: new Wr().u8(0x01).u32(r).out(), rgcb: new Wr().u32(cc).out() });
  if (arr && arr.row === row && arr.col === col) {
    arrayRec = arr.rec;
    tokens = exp(row, col);
  } else if (arr) {
    tokens = exp(arr.row, arr.col);
  } else if (fEl && attr(fEl, "t") !== "dataTable") {
    const text = textOf(fEl) || p.formulas.get(`${row}:${col}`) || "";
    if (text) {
      try { tokens = compileFormula(text, env, "V"); } catch { lost = 1; }
    } else lost = 1;
  }
  if (tokens) {
    const x = head(new Wr());
    let type: number;
    if (t === "str" || t === "inlineStr") { type = T.FmlaString; x.wstr(v ?? (t === "inlineStr" ? textOf(kid(c, "is")) : "")); }
    else if (t === "b") { type = T.FmlaBool; x.u8(v === "1" || v === "true" ? 1 : 0); }
    else if (t === "e") { type = T.FmlaError; x.u8(ERR_CODE[v ?? ""] ?? 0x2a); }
    else { type = T.FmlaNum; x.f64(shift(Number(v ?? "0") || 0)); }
    x.u16(0).u32(tokens.rgce.length).bytes(tokens.rgce).u32(tokens.rgcb.length).bytes(tokens.rgcb);
    w.rec(type, x);
    if (arrayRec) w.rec(T.ArrFmla, arrayRec);
    return lost;
  }
  switch (t) {
    case "s": {
      if (v == null || v === "") { if (xf) w.rec(T.CellBlank, head(new Wr())); break; }
      w.rec(T.CellIsst, head(new Wr()).u32(Number(v) || 0));
      break;
    }
    case "inlineStr": {
      const is = kid(c, "is");
      if (!is) { if (xf) w.rec(T.CellBlank, head(new Wr())); break; }
      if (kids(is, "r").length) w.rec(T.CellRString, richStr(head(new Wr()), is, p.sb));
      else w.rec(T.CellSt, head(new Wr()).wstr(textOf(is)));
      break;
    }
    case "str": w.rec(T.CellSt, head(new Wr()).wstr(v ?? "")); break;
    case "b": w.rec(T.CellBool, head(new Wr()).u8(v === "1" || v === "true" ? 1 : 0)); break;
    case "e": w.rec(T.CellError, head(new Wr()).u8(ERR_CODE[v ?? ""] ?? 0x2a)); break;
    default: {
      if (v == null || v === "" || !Number.isFinite(Number(v))) { if (xf || v != null) w.rec(T.CellBlank, head(new Wr())); break; }
      const n = shift(Number(v));
      if (Number.isInteger(n) && Math.abs(n) <= RK_MAX) w.rec(T.CellRk, head(new Wr()).u32(((n << 2) | 2) >>> 0));
      else w.rec(T.CellReal, head(new Wr()).f64(n));
    }
  }
  return lost;
}

// ---------------------------------------------------------------------------
// Shared strings, comments, workbook
// ---------------------------------------------------------------------------

function writeSst(doc: Document, sb: StylesBook): Uint8Array {
  const items = kids(doc.documentElement, "si");
  const w = new Wr();
  w.rec(T.BeginSst, new Wr().u32(num(doc.documentElement, "count", items.length)).u32(items.length));
  for (const si of items) w.rec(T.SSTItem, richStr(new Wr(), si, sb));
  w.rec(T.EndSst);
  return w.out();
}

function writeComments(doc: Document, sb: StylesBook): Uint8Array {
  const root = doc.documentElement;
  const w = new Wr();
  w.rec(T.BeginComments).rec(T.BeginCommentAuthors);
  for (const a of kids(kid(root, "authors"), "author")) w.rec(T.CommentAuthor, new Wr().wstr(textOf(a)));
  w.rec(T.EndCommentAuthors).rec(T.BeginCommentList);
  for (const c of kids(kid(root, "commentList"), "comment")) {
    const rg = rangePos(attr(c, "ref") ?? "");
    if (!rg) continue;
    w.rec(T.BeginComment, rfx(new Wr().u32(num(c, "authorId")), rg).u32(0).u32(0).u32(0).u32(0));
    const text = kid(c, "text");
    w.rec(T.CommentText, text ? richStr(new Wr(), text, sb) : new Wr().u8(0).wstr(""));
    w.rec(T.EndComment);
  }
  w.rec(T.EndCommentList).rec(T.EndComments);
  return w.out();
}

function nameRec(n: NameOut, tables: Tables): Uint8Array | null {
  if (n.raw) return n.raw;
  let tokens: { rgce: Uint8Array; rgcb: Uint8Array };
  if (n.func) tokens = { rgce: new Uint8Array([0x1c, ERR_CODE["#NAME?"]!]), rgcb: new Uint8Array(0) };
  else {
    try { tokens = compileFormula(n.text ?? "", tables.env(-1), "R"); } catch { return null; }
  }
  let flags = (n.flags ?? 0) & ~0x3;
  if (n.hidden) flags |= 1;
  if (n.func) flags |= 2 | 0x20000 * (n.name.startsWith("_xlfn.") ? 1 : 0);
  if (/^_xlnm\./.test(n.name)) flags |= 0x20;
  const w = new Wr().u32(flags).u8(0).u32(n.itab).wstr(n.name);
  w.u32(tokens.rgce.length).bytes(tokens.rgce).u32(tokens.rgcb.length).bytes(tokens.rgcb).nwstr(n.comment ?? null);
  if (flags & 8) w.nwstr(null).nwstr(null).nwstr(null).nwstr(null);
  const out = new Wr();
  out.rec(T.Name, w);
  return out.out();
}

function writeBook(doc: Document, src: XlsbSource, tables: Tables, sheetRels: string[], fullCalc: boolean): Uint8Array {
  const root = doc.documentElement;
  const foreign = src.foreign.get("xl/workbook.xml") ?? [];
  const w = new Wr();
  const fr = (rank: number): void => { for (const f of foreign) if (f.after === rank) w.bytes(f.bytes); };
  const hasRank = (rank: number): boolean => foreign.some((f) => f.after === rank);
  w.rec(T.BeginBook);
  fr(0);
  fr(WB_RANK.fileVersion);
  // The workbook properties go back as read (they hold the 1904 flag), or are made from the XML.
  if (!hasRank(WB_RANK.wbPr)) {
    const pr = kid(root, "workbookPr");
    w.rec(T.WbProp, new Wr().u32((bool(pr, "date1904") ? 1 : 0) | 0x10000).u32(0).wstr(attr(pr, "codeName") ?? ""));
  }
  fr(WB_RANK.wbPr);
  const prot = kid(root, "workbookProtection");
  if (prot && (bool(prot, "lockStructure") || bool(prot, "lockWindows") || attr(prot, "workbookPassword"))) {
    const pw = attr(prot, "workbookPassword");
    w.rec(T.BookProtection, new Wr().u16(pw ? parseInt(pw, 16) || 0 : 0).u16(bool(prot, "lockStructure") ? 1 : 0).u16(bool(prot, "lockWindows") ? 1 : 0));
  }
  fr(WB_RANK.protection);
  const views = kids(kid(root, "bookViews"), "workbookView");
  w.rec(T.BeginBookViews);
  for (const v of views.length ? views : [null]) {
    const vis = attr(v, "visibility");
    const f = (vis === "hidden" ? 1 : 0) | (vis === "veryHidden" ? 2 : 0) | (bool(v, "minimized") ? 4 : 0) | (bool(v, "showHorizontalScroll", true) ? 8 : 0) |
      (bool(v, "showVerticalScroll", true) ? 16 : 0) | (bool(v, "showSheetTabs", true) ? 32 : 0) | (bool(v, "autoFilterDateGrouping", true) ? 64 : 0);
    w.rec(T.BookView, new Wr().u32(num(v, "xWindow")).u32(num(v, "yWindow")).u32(num(v, "windowWidth", 16384)).u32(num(v, "windowHeight", 8192))
      .u32(num(v, "tabRatio", 600)).u32(num(v, "firstSheet")).u32(num(v, "activeTab")).u8(f));
  }
  w.rec(T.EndBookViews);
  fr(WB_RANK.views);
  const sheets = kids(kid(root, "sheets"), "sheet");
  w.rec(T.BeginBundleShs);
  sheets.forEach((s, i) => {
    const st = attr(s, "state");
    const rid = sheetRels[i] && src.hiddenRels.get(sheetRels[i]!) !== "" ? sheetRels[i]! : null;
    w.rec(T.BundleSh, new Wr().u32(st === "hidden" ? 1 : st === "veryHidden" ? 2 : 0).u32(num(s, "sheetId", i + 1)).nwstr(rid).wstr(attr(s, "name") ?? `Sheet${i + 1}`));
  });
  w.rec(T.EndBundleShs);
  fr(WB_RANK.sheets);
  if (src.supRaw.length || tables.xti.length) {
    w.rec(T.BeginExternals);
    for (const r of src.supRaw) w.bytes(r);
    if (tables.addedSup) w.rec(T.SupSelf);
    const x = new Wr().u32(tables.xti.length);
    for (const e of tables.xti) x.u32(e.sup).u32(e.first >>> 0).u32(e.last >>> 0);
    w.rec(T.ExternSheet, x).rec(T.EndExternals);
  }
  fr(WB_RANK.externals);
  for (const n of tables.names) {
    const rec = nameRec(n, tables);
    if (rec) w.bytes(rec);
    else w.bytes(nameRec({ ...n, text: "#REF!" }, tables) ?? new Uint8Array(0));
  }
  fr(WB_RANK.names);
  const cp = kid(root, "calcPr");
  {
    const mode = attr(cp, "calcMode");
    let f = 0;
    if (fullCalc || bool(cp, "fullCalcOnLoad")) f |= 1;
    if (attr(cp, "refMode") !== "R1C1") f |= 2;
    if (bool(cp, "iterate")) f |= 4;
    if (bool(cp, "fullPrecision", true)) f |= 8;
    if (!bool(cp, "calcCompleted", true)) f |= 0x20;
    if (bool(cp, "calcOnSave", true)) f |= 0x40;
    if (bool(cp, "concurrentCalc", true)) f |= 0x80;
    if (attr(cp, "concurrentManualCount") != null) f |= 0x100;
    if (bool(cp, "forceFullCalc")) f |= 0x200;
    w.rec(T.CalcProp, new Wr().u32(num(cp, "calcId", 191029)).u32(mode === "manual" ? 0 : mode === "autoNoTable" ? 2 : 1).u32(num(cp, "iterateCount", 100))
      .f64(num(cp, "iterateDelta", 0.001)).u32(attr(cp, "concurrentManualCount") != null ? num(cp, "concurrentManualCount") : 0xffffffff).u16(f));
  }
  fr(WB_RANK.calcPr);
  for (const f of foreign) if (f.after > WB_RANK.calcPr) w.bytes(f.bytes);
  w.rec(T.EndBook);
  return w.out();
}

// ---------------------------------------------------------------------------
// The package
// ---------------------------------------------------------------------------

const BIN_TYPE: Record<string, PartKind> = Object.fromEntries(Object.entries(CT).map(([k, v]) => [v[1], k as PartKind]));

/** Content types: [overrides by part name, defaults by extension]. */
function readTypes(bytes: Uint8Array | undefined): { overrides: Map<string, string>; defaults: string[] } {
  const xml = bytes ? strFromU8(bytes) : "";
  const overrides = new Map<string, string>();
  for (const m of xml.matchAll(/<Override\b([^>]*)\/>/g)) {
    const pn = /PartName="([^"]*)"/.exec(m[1]!)?.[1], ct = /ContentType="([^"]*)"/.exec(m[1]!)?.[1];
    if (pn && ct) overrides.set(pn.replace(/^\//, ""), ct);
  }
  const defaults = [...xml.matchAll(/<Default\b[^>]*\/>/g)].map((m) => m[0]);
  return { overrides, defaults };
}

export interface XlsbWriteResult { files: Record<string, Uint8Array>; lostFormulas: number }

/** The .xlsb package of an edited workbook (after writeXlsx brought its XML up to date). */
export function writeXlsbFiles(wb: Workbook, src: XlsbSource): XlsbWriteResult {
  const files = wb.files;
  const types = readTypes(files["[Content_Types].xml"]);
  // Every XML part of a kind BIFF12 stores in binary, and where it goes.
  const kinds = new Map<string, PartKind>();
  for (const [p, ct] of types.overrides) { const k = BIN_TYPE[ct]; if (k && files[p]) kinds.set(p, k); }
  for (const [p, part] of src.parts) if (files[p] && !kinds.has(p)) kinds.set(p, part.kind);
  const binOf = new Map<string, string>();
  const taken = new Set(Object.keys(files));
  for (const [p, k] of kinds) {
    const orig = src.parts.get(p);
    if (orig) { binOf.set(p, orig.bin); continue; }
    let b = /\.xml$/i.test(p) ? p.slice(0, -4) + ".bin" : p + ".bin";
    while (taken.has(b)) b = b.slice(0, -4) + "_.bin";
    taken.add(b);
    binOf.set(p, b);
    void k;
  }
  const unchanged = (p: string): boolean => { const o = src.parts.get(p); return !!o && files[p] === o.xml && !!src.orig[o.bin]; };

  // Sheets in workbook order, with the relationship each came through.
  const wbDoc = parseXml(files["xl/workbook.xml"]!);
  const wbRels = parseRels(files["xl/_rels/workbook.xml.rels"]);
  const sheetEls = kids(kid(wbDoc.documentElement, "sheets"), "sheet");
  const sheetNames = sheetEls.map((s) => attr(s, "name") ?? "");
  const sheetRels = sheetEls.map((s) => relId(s) ?? "");
  const sheetPath = sheetRels.map((id) => { const r = wbRels.find((x) => x.id === id); return r && !src.hiddenRels.has(id) ? resolvePartPath("xl/", r.target) : ""; });
  // Which original sheet each one is, for the ExternSheet entries and sheet-scoped names.
  const origIndex = new Map<number, number>();
  src.sheets.forEach((s, i) => { if (s.relId) origIndex.set(i, sheetRels.indexOf(s.relId)); });
  const remap = (itab: number): number => (itab < 0 ? itab : origIndex.get(itab) ?? -1);

  const tables = new Tables(src, sheetNames);
  tables.xti = src.xti.map((x) => (src.sups[x.sup]?.kind === "self" ? { sup: x.sup, first: remap(x.first), last: remap(x.last) } : { ...x }));
  if (tables.xti.some((x, i) => x.first !== src.xti[i]!.first || x.last !== src.xti[i]!.last)) tables.changed = true;
  // Names: the originals keep their places (formulas count them); the XML says what each is now.
  const xmlNames = kids(kid(wbDoc.documentElement, "definedNames"), "definedName").map((d) => ({
    name: attr(d, "name") ?? "", itab: attr(d, "localSheetId") != null ? num(d, "localSheetId") : 0xffffffff, text: textOf(d).trim(),
    hidden: bool(d, "hidden"), comment: attr(d, "comment"), used: false,
  }));
  let namesCompacted = false;
  const sameName = (a: string, b: string): boolean => a.toUpperCase() === b.toUpperCase();
  const kept: NameOut[] = [];
  src.names.forEach((n: BookName) => {
    const itab = n.itab === 0xffffffff ? n.itab : remap(n.itab);
    if (n.flags & 2 || !n.name || n.text == null) {
      // Function names and names we could not read go back untouched.
      kept.push({ name: n.name, itab, raw: n.itab === itab ? n.raw : undefined, func: (n.flags & 2) !== 0, flags: n.flags, text: n.text ?? "#REF!", hidden: (n.flags & 1) !== 0, comment: n.comment });
      return;
    }
    const x = xmlNames.find((m) => !m.used && sameName(m.name, n.name) && m.itab === itab);
    if (!x) { namesCompacted = true; return; }
    x.used = true;
    const same = x.text === n.text && itab === n.itab && x.hidden === ((n.flags & 1) !== 0);
    kept.push(same ? { name: n.name, itab, raw: n.raw } : { name: x.name, itab, text: x.text, hidden: x.hidden, comment: x.comment, flags: n.flags });
    if (!same) tables.changed = true;
  });
  for (const x of xmlNames) if (!x.used && x.name) { kept.push({ name: x.name, itab: x.itab, text: x.text, hidden: x.hidden, comment: x.comment }); tables.changed = true; }
  tables.names = kept;
  if (namesCompacted) tables.changed = true;

  // Formulas changed: the calc chain is stale and the book recalculates on open.
  const formulasChanged = wb.sheets.some((s) => [...s.cells.values()].some((c) => c.fDirty));
  const sb = new StylesBook(files["xl/styles.xml"]);
  const out: Record<string, Uint8Array> = {};
  let lost = 0;
  const regenerated = new Set<string>();

  // Worksheets.
  sheetPath.forEach((p, i) => {
    if (!p || kinds.get(p) !== "worksheet") return;
    const bin = binOf.get(p)!;
    if (unchanged(p) && !namesCompacted) { out[bin] = src.orig[bin]!; return; }
    const sheet = wb.sheets[i];
    const formulas = new Map<string, string>();
    if (sheet) for (const c of sheet.cells.values()) if (c.formula != null) formulas.set(`${c.row - 1}:${c.col - 1}`, c.formula);
    const r = writeSheet({ doc: parseXml(files[p]!), index: i, foreign: src.foreign.get(p) ?? [], tables, sb, date1904: src.date1904, formulas });
    out[bin] = r.bytes;
    lost += r.lost;
    regenerated.add(p);
  });
  // Shared strings and comments.
  for (const [p, k] of kinds) {
    if (k !== "sst" && k !== "comments") continue;
    const bin = binOf.get(p)!;
    if (unchanged(p)) { out[bin] = src.orig[bin]!; continue; }
    const doc = parseXml(files[p]!);
    out[bin] = k === "sst" ? writeSst(doc, sb) : writeComments(doc, sb);
  }
  // Styles after everything that may have added a font.
  for (const [p, k] of kinds) {
    if (k !== "styles") continue;
    const bin = binOf.get(p)!;
    out[bin] = unchanged(p) && !sb.added.length ? src.orig[bin]! : writeStyles(sb, src.foreign.get(p) ?? []);
  }
  // Workbook last: the sheets may have added names and ExternSheet entries.
  const wbBin = binOf.get("xl/workbook.xml") ?? "xl/workbook.bin";
  const binSheetRels = sheetRels.map((id) => id);
  if (unchanged("xl/workbook.xml") && !tables.changed && !formulasChanged) out[wbBin] = src.orig[wbBin]!;
  else out[wbBin] = writeBook(wbDoc, src, tables, binSheetRels, formulasChanged);

  // Every other part, and the relationships with their targets back on the binary names.
  const dropped = new Set<string>();
  // The transcoded copies of kept macro sheets are for display only.
  for (const k of Object.keys(files)) if (k.startsWith("xl/xlsbKept/")) dropped.add(k);
  if (formulasChanged) for (const k of Object.keys(src.orig)) if (/^xl\/calcchain\.bin$/i.test(k)) dropped.add(k);
  for (const p of regenerated) {
    // A rebuilt sheet's binary index no longer matches it.
    const rels = parseRels(files[relsPathOf(p)]);
    for (const r of rels) if (/xlBinaryIndex$/.test(r.type)) dropped.add(resolvePartPath(p.slice(0, p.lastIndexOf("/") + 1), r.target));
  }
  const xmlToBin = (path: string): string => binOf.get(path) ?? path;
  for (const [name, data] of Object.entries(files)) {
    if (name === "[Content_Types].xml" || kinds.has(name) || dropped.has(name)) continue;
    if (/(^|\/)_rels\/[^/]*\.rels$/.test(name)) {
      const dir = name.slice(0, name.lastIndexOf("_rels/"));
      const owner = dir + name.slice(name.lastIndexOf("/") + 1, -5);
      const ownerBin = owner === "xl/workbook.xml" ? wbBin : xmlToBin(owner);
      const rels: Rel[] = [];
      for (const r of parseRels(data)) {
        if (src.hiddenRels.has(r.id) && owner === "xl/workbook.xml") { const t = src.hiddenRels.get(r.id)!; if (t) rels.push({ ...r, target: t }); continue; }
        if (r.mode === "External") { rels.push(r); continue; }
        const tp = resolvePartPath(dir, r.target);
        if (dropped.has(tp)) continue;
        rels.push(binOf.has(tp) || tp === "xl/workbook.xml" ? { ...r, target: relTarget(ownerBin, tp === "xl/workbook.xml" ? wbBin : binOf.get(tp)!) } : r);
      }
      const changed = rels.length !== parseRels(data).length || rels.some((r, i) => r.target !== parseRels(data)[i]!.target);
      out[relsPathOf(ownerBin)] = changed || owner !== ownerBin ? relsXml(rels) : data;
      continue;
    }
    out[name] = data;
  }
  // The original root relationships point at the binary workbook already.
  out["[Content_Types].xml"] = writeTypes(files["[Content_Types].xml"], kinds, binOf, out);
  const ordered: Record<string, Uint8Array> = { "[Content_Types].xml": out["[Content_Types].xml"]! };
  for (const [k, v] of Object.entries(out)) if (k !== "[Content_Types].xml") ordered[k] = v;
  return { files: ordered, lostFormulas: lost };
}

function writeTypes(bytes: Uint8Array | undefined, kinds: Map<string, PartKind>, binOf: Map<string, string>, out: Record<string, Uint8Array>): Uint8Array {
  let xml = bytes ? strFromU8(bytes) : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
  xml = xml.replace(/<Override\b[^>]*\/>/g, (m) => {
    const pn = (/PartName="([^"]*)"/.exec(m)?.[1] ?? "").replace(/^\//, "");
    if (kinds.has(pn)) return "";
    return out[pn] || out[decodeURIComponent(pn)] ? m : "";
  });
  const add = [...kinds].filter(([p]) => out[binOf.get(p)!]).map(([p, k]) => `<Override PartName="/${binOf.get(p)!}" ContentType="${CT[k][0]}"/>`).join("");
  return strToU8(xml.replace(/<\/Types>/, add + "</Types>"));
}

