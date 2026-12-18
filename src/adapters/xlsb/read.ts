// An .xlsb package as the xlsx parts sheetedit's xlsx reader understands. The binary workbook,
// sheets, shared strings, styles and comments are transcoded to their XML forms; every other part
// stays as it is. What the transcoding leaves out is remembered for the writer, which puts it back.
import { strFromU8, strToU8 } from "fflate";
import { colToLetters } from "../../core/model";
import { isDateFmt, isTimeOnlyFmt } from "../../core/dates";
import { resolvePartPath } from "../xlsx/package";
import { decodeFormula, expTarget, ERRORS, numText, quoteSheet, type DecodeEnv } from "./formula";
import { Rd, readRecords, T, XlsbError } from "./records";

const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export const REL_WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
export const REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";

/** Content types of the transcoded parts: binary and XML. */
export const CT = {
  workbook: ["application/vnd.ms-excel.sheet.binary.macroEnabled.main", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"],
  worksheet: ["application/vnd.ms-excel.worksheet", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"],
  sst: ["application/vnd.ms-excel.sharedStrings", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"],
  styles: ["application/vnd.ms-excel.styles", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"],
  comments: ["application/vnd.ms-excel.comments", "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"],
} as const;
export type PartKind = keyof typeof CT;

/** A run of records the transcoder does not model, put back after the modelled record it followed. */
export interface Foreign { after: number; bytes: Uint8Array }

/** One transcoded part: where its binary lived and the XML bytes handed to the xlsx reader. */
export interface XlsbPart {
  kind: PartKind;
  bin: string;
  xml: Uint8Array;
}

export interface SupBook {
  kind: "self" | "same" | "addin" | "external";
  /** External books: their sheet names, and their 1-based [n] in formula text. */
  sheets: string[];
  book?: number;
}

export interface XlsbSource {
  /** The package as read, binary part names included. */
  orig: Record<string, Uint8Array>;
  /** Transcoded parts by their XML path. */
  parts: Map<string, XlsbPart>;
  /** Records each part had that its XML does not carry, by XML path. */
  foreign: Map<string, Foreign[]>;
  /** Externals block: supporting books as raw records, and the ExternSheet entries. */
  supRaw: Uint8Array[];
  sups: SupBook[];
  xti: { sup: number; first: number; last: number }[];
  /** Relationship targets hidden from the xlsx reader (sheets kept as they are), by rel id. */
  hiddenRels: Map<string, string>;
  /** Sheets (chart, macro, dialog) that are kept as they are and cannot be edited. */
  keptSheets: string[];
  /** The workbook's sheets and names as read: formulas in kept sheets index them. */
  sheets: BookSheet[];
  names: BookName[];
  /** Formulas that could not be decoded: their cells keep the last value only. */
  lostFormulas: number;
  date1904: boolean;
  /** Formulas the last save could not compile, written as their values. */
  lostOnSave?: number;
}

export const esc = (s: string): string =>
  s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_")
    .replace(/[&<>"]/g, (c) => (c === "&" ? "&amp;" : c === "<" ? "&lt;" : c === ">" ? "&gt;" : "&quot;"))
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, "0").toUpperCase()}_`)
    .replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, "�");
const escText = (s: string): string => esc(s).replace(/\r/g, "_x000D_");
const tEl = (s: string): string => (/^\s|\s$|\n/.test(s) ? `<t xml:space="preserve">${escText(s)}</t>` : `<t>${escText(s)}</t>`);
const a1 = (r: number, c: number): string => colToLetters(c + 1) + (r + 1);
const rangeA1 = (r1: number, r2: number, c1: number, c2: number): string => (r1 === r2 && c1 === c2 ? a1(r1, c1) : a1(r1, c1) + ":" + a1(r2, c2));
const fmtNum = (n: number): string => (Number.isFinite(n) ? String(n) : "0");

// ---------------------------------------------------------------------------
// Package helpers
// ---------------------------------------------------------------------------

export interface Rel { id: string; type: string; target: string; mode: string }

export const parseRels = (bytes: Uint8Array | undefined): Rel[] => {
  if (!bytes) return [];
  const xml = strFromU8(bytes);
  return [...xml.matchAll(/<(?:\w+:)?Relationship\b([^>]*?)\/?>/g)].map((m) => {
    const a = (n: string): string => unXml(new RegExp(`\\b${n}\\s*=\\s*"([^"]*)"`).exec(m[1]!)?.[1] ?? "");
    return { id: a("Id"), type: a("Type"), target: a("Target"), mode: a("TargetMode") };
  });
};
const unXml = (s: string): string => s.replace(/&(lt|gt|quot|apos|amp);/g, (_, e: string) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" })[e]!);

export const relsXml = (rels: Rel[]): Uint8Array =>
  strToU8(HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    rels.map((r) => `<Relationship Id="${esc(r.id)}" Type="${esc(r.type)}" Target="${esc(r.target)}"${r.mode ? ` TargetMode="${esc(r.mode)}"` : ""}/>`).join("") + "</Relationships>");

/** The rels part of a part: "xl/worksheets/sheet1.bin" -> "xl/worksheets/_rels/sheet1.bin.rels". */
export const relsPathOf = (part: string): string => {
  const i = part.lastIndexOf("/");
  return part.slice(0, i + 1) + "_rels/" + part.slice(i + 1) + ".rels";
};
const dirOf = (part: string): string => part.slice(0, part.lastIndexOf("/") + 1);

/** Relative target from one part's folder to another part. */
export function relTarget(fromPart: string, toPart: string): string {
  const from = dirOf(fromPart).split("/").filter(Boolean);
  const to = toPart.split("/");
  let i = 0;
  while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
  return "../".repeat(from.length - i) + to.slice(i).join("/");
}

/** Whether these bytes are a zip holding a binary workbook part. */
export function looksLikeXlsbFiles(files: Record<string, Uint8Array>): boolean {
  if (files["xl/workbook.xml"]) return false;
  return Object.keys(files).some((k) => /^xl\/workbook\.bin$/i.test(k));
}

// ---------------------------------------------------------------------------
// Colours, fonts and rich text
// ---------------------------------------------------------------------------

/** BrtColor ([MS-XLSB] 2.5.11) as the attributes of an xlsx colour element. */
function colorAttrs(c: Rd): string {
  const b0 = c.u8(), index = c.u8(), tint = c.i16();
  const r = c.u8(), g = c.u8(), bl = c.u8(), alpha = c.u8();
  const type = b0 >> 1;
  const hex = (v: number): string => v.toString(16).padStart(2, "0").toUpperCase();
  let s: string;
  if (type === 0) s = 'auto="1"';
  else if (type === 1) s = `indexed="${index}"`;
  else if (type === 3) s = `theme="${index}"`;
  else s = `rgb="${hex(alpha)}${hex(r)}${hex(g)}${hex(bl)}"`;
  if (tint) s += ` tint="${numText(tint / 32767)}"`;
  return s;
}
const validColor = (c: Rd): boolean => { const t = c.b[c.p]! >> 1; return t <= 3; };

interface FontInfo { xml: string; rpr: string }

function readFont(d: Uint8Array): FontInfo {
  const c = new Rd(d);
  const height = c.u16(), grbit = c.u16(), bls = c.u16(), sss = c.u16(), uls = c.u8(), family = c.u8(), charset = c.u8();
  c.u8();
  const color = validColor(c) ? colorAttrs(c) : (c.skip(8), "");
  const scheme = c.u8();
  const name = c.wstr();
  let flags = "";
  if (bls >= 700) flags += "<b/>";
  if (grbit & 0x02) flags += "<i/>";
  if (grbit & 0x08) flags += "<strike/>";
  if (grbit & 0x40) flags += "<condense/>";
  if (grbit & 0x80) flags += "<extend/>";
  if (grbit & 0x10) flags += "<outline/>";
  if (grbit & 0x20) flags += "<shadow/>";
  const u = uls === 1 ? "<u/>" : uls === 2 ? '<u val="double"/>' : uls === 0x21 ? '<u val="singleAccounting"/>' : uls === 0x22 ? '<u val="doubleAccounting"/>' : "";
  const va = sss === 1 ? '<vertAlign val="superscript"/>' : sss === 2 ? '<vertAlign val="subscript"/>' : "";
  const sz = `<sz val="${numText(height / 20)}"/>`;
  const col = color ? `<color ${color}/>` : "";
  const tail = (family ? `<family val="${family}"/>` : "") + (charset ? `<charset val="${charset}"/>` : "") + (scheme === 1 ? '<scheme val="major"/>' : scheme === 2 ? '<scheme val="minor"/>' : "");
  return {
    xml: `<font>${flags}${u}${va}${sz}${col}<name val="${esc(name)}"/>${tail}</font>`,
    rpr: `<rPr>${flags}${u}${va}${sz}${col}<rFont val="${esc(name)}"/>${tail}</rPr>`,
  };
}

interface Rich { text: string; runs?: { ich: number; ifnt: number }[] }

/** RichStr ([MS-XLSB] 2.5.125): the text and its formatting runs (phonetic runs are skipped). */
function readRich(c: Rd): Rich {
  const flags = c.u8();
  const text = c.wstr();
  if (!(flags & 1) || c.left < 4) return { text };
  const n = c.u32();
  const runs: { ich: number; ifnt: number }[] = [];
  for (let i = 0; i < n && c.left >= 4; i++) runs.push({ ich: c.u16(), ifnt: c.u16() });
  return { text, runs };
}

/** The <r>/<t> children of an <si>, <is> or comment <text>. */
function richXml(s: Rich, fonts: FontInfo[]): string {
  if (!s.runs?.length) return tEl(s.text);
  const runs = s.runs.filter((r) => r.ich < s.text.length).sort((x, y) => x.ich - y.ich);
  let out = runs[0] && runs[0].ich > 0 ? `<r>${tEl(s.text.slice(0, runs[0].ich))}</r>` : "";
  runs.forEach((r, i) => {
    const end = runs[i + 1]?.ich ?? s.text.length;
    if (end <= r.ich) return;
    out += `<r>${fonts[r.ifnt]?.rpr ?? ""}${tEl(s.text.slice(r.ich, end))}</r>`;
  });
  return out || tEl(s.text);
}

// ---------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------

const PATTERNS = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"];
export const BORDER_STYLES = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
const H_ALIGN = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
const V_ALIGN = ["top", "center", "bottom", "justify", "distributed"];
const STYLE_SECTIONS: Record<number, number> = {
  [T.BeginFmts]: 1, [T.Fmt]: 1, [T.EndFmts]: 1, [T.BeginFonts]: 2, [T.Font]: 2, [T.EndFonts]: 2,
  [T.BeginFills]: 3, [T.Fill]: 3, [T.EndFills]: 3, [T.BeginBorders]: 4, [T.Border]: 4, [T.EndBorders]: 4,
  [T.BeginCellStyleXFs]: 5, [T.EndCellStyleXFs]: 5, [T.BeginCellXFs]: 6, [T.EndCellXFs]: 6,
  [T.BeginStyles]: 7, [T.Style]: 7, [T.EndStyles]: 7,
};

interface StylesOut { xml: string; fonts: FontInfo[]; fmts: Map<number, string>; xfFmt: number[]; foreign: Foreign[] }

function readStyles(bin: Uint8Array | undefined): StylesOut {
  const fmts = new Map<number, string>();
  const fonts: FontInfo[] = [], fills: string[] = [], borders: string[] = [], styleXfs: string[] = [], cellXfs: string[] = [], cellStyles: string[] = [];
  const xfFmt: number[] = [];
  const foreign: Foreign[] = [];
  let section = 0, xfList: "style" | "cell" | null = null, depth = 0;
  const recs = bin ? readRecords(bin) : [];
  let pending: Uint8Array[] = [];
  const flush = (): void => { if (pending.length) { foreign.push({ after: section, bytes: concat(pending) }); pending = []; } };
  for (const rec of recs) {
    const c = new Rd(rec.data);
    const known = STYLE_SECTIONS[rec.type];
    if (rec.type === T.BeginStyleSheet || rec.type === T.EndStyleSheet) { flush(); continue; }
    if (known == null && rec.type !== T.XF) {
      // Unmodelled sections (dxfs, table styles, colours, future records) are kept as they are.
      pending.push(bin!.subarray(rec.start, rec.end));
      continue;
    }
    flush();
    section = known ?? section;
    try {
      switch (rec.type) {
        case T.Fmt: { const id = c.u16(); fmts.set(id, c.wstr()); break; }
        case T.Font: fonts.push(readFont(rec.data)); break;
        case T.Fill: fills.push(readFill(c)); break;
        case T.Border: borders.push(readBorder(c)); break;
        case T.BeginCellStyleXFs: xfList = "style"; break;
        case T.BeginCellXFs: xfList = "cell"; break;
        case T.EndCellStyleXFs: case T.EndCellXFs: xfList = null; break;
        case T.XF: {
          const { xml, fmt } = readXf(c, xfList === "style");
          if (xfList === "style") styleXfs.push(xml);
          else { cellXfs.push(xml); xfFmt.push(fmt); }
          break;
        }
        case T.Style: {
          const ixf = c.u32(), grbit = c.u16(), builtin = c.u8(), level = c.u8(), name = c.wstr();
          let s = `<cellStyle name="${esc(name)}" xfId="${ixf}"`;
          if (grbit & 1) s += ` builtinId="${builtin}"`;
          if ((grbit & 1) && level !== 0xff && (builtin === 1 || builtin === 2)) s += ` iLevel="${level}"`;
          if (grbit & 2) s += ' hidden="1"';
          if (grbit & 4) s += ' customBuiltin="1"';
          cellStyles.push(s + "/>");
          break;
        }
      }
    } catch {
      /* a short record is skipped */
    }
    void depth;
  }
  flush();
  if (!fonts.length) fonts.push(readFontDefault());
  if (!fills.length) fills.push('<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>');
  if (!borders.length) borders.push("<border><left/><right/><top/><bottom/><diagonal/></border>");
  if (!styleXfs.length) styleXfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
  if (!cellXfs.length) { cellXfs.push('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'); xfFmt.push(0); }
  if (!cellStyles.length) cellStyles.push('<cellStyle name="Normal" xfId="0" builtinId="0"/>');
  const list = (tag: string, items: string[]): string => `<${tag} count="${items.length}">${items.join("")}</${tag}>`;
  const numFmts = [...fmts].map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${esc(code)}"/>`);
  const xml = HEAD + `<styleSheet xmlns="${SS}">` + (numFmts.length ? list("numFmts", numFmts) : "") + list("fonts", fonts.map((f) => f.xml)) + list("fills", fills) +
    list("borders", borders) + list("cellStyleXfs", styleXfs) + list("cellXfs", cellXfs) + list("cellStyles", cellStyles) + '<dxfs count="0"/></styleSheet>';
  return { xml, fonts, fmts, xfFmt, foreign };
}

function readFontDefault(): FontInfo {
  return { xml: '<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>', rpr: '<rPr><sz val="11"/><rFont val="Calibri"/><family val="2"/></rPr>' };
}

function readFill(c: Rd): string {
  const fls = c.u32();
  const fg = colorAttrs(c), bg = colorAttrs(c);
  if (fls === 0x28) {
    const type = c.u32(), degree = c.f64(), left = c.f64(), right = c.f64(), top = c.f64(), bottom = c.f64();
    const n = c.u32();
    let stops = "";
    for (let i = 0; i < n && c.left >= 16; i++) { const col = colorAttrs(c); stops += `<stop position="${numText(c.f64())}"><color ${col}/></stop>`; }
    const attrs = type === 1 ? ` type="path" left="${numText(left)}" right="${numText(right)}" top="${numText(top)}" bottom="${numText(bottom)}"` : degree ? ` degree="${numText(degree)}"` : "";
    return `<fill><gradientFill${attrs}>${stops}</gradientFill></fill>`;
  }
  const pat = PATTERNS[fls] ?? "none";
  if (pat === "none") return '<fill><patternFill patternType="none"/></fill>';
  return `<fill><patternFill patternType="${pat}"><fgColor ${fg}/><bgColor ${bg}/></patternFill></fill>`;
}

function readBorder(c: Rd): string {
  const flags = c.u8();
  const side = (): string[] => { const dg = c.u8(); c.u8(); const col = colorAttrs(c); return [BORDER_STYLES[dg] ?? "", col]; };
  const top = side(), bottom = side(), left = side(), right = side(), diag = side();
  const el = (tag: string, s: string[]): string => (s[0] ? `<${tag} style="${s[0]}"><color ${s[1]}/></${tag}>` : `<${tag}/>`);
  const attrs = (flags & 2 ? ' diagonalUp="1"' : "") + (flags & 1 ? ' diagonalDown="1"' : "");
  return `<border${attrs}>${el("left", left)}${el("right", right)}${el("top", top)}${el("bottom", bottom)}${el("diagonal", diag)}</border>`;
}

function readXf(c: Rd, style: boolean): { xml: string; fmt: number } {
  const parent = c.u16(), fmt = c.u16(), font = c.u16(), fill = c.u16(), border = c.u16(), rot = c.u8(), indent = c.u8();
  const f = c.u16(), atr = c.u8();
  const alc = f & 7, alcv = (f >> 3) & 7;
  let al = "";
  if (alc) al += ` horizontal="${H_ALIGN[alc]}"`;
  if (alcv !== 2) al += ` vertical="${V_ALIGN[alcv] ?? "bottom"}"`;
  if (rot) al += ` textRotation="${rot}"`;
  if (f & 0x40) al += ' wrapText="1"';
  if (indent) al += ` indent="${indent}"`;
  if (f & 0x80) al += ' justifyLastLine="1"';
  if (f & 0x100) al += ' shrinkToFit="1"';
  const ro = (f >> 10) & 3;
  if (ro) al += ` readingOrder="${ro}"`;
  let prot = "";
  if (!(f & 0x1000)) prot += ' locked="0"';
  if (f & 0x2000) prot += ' hidden="1"';
  let s = `<xf numFmtId="${fmt}" fontId="${font}" fillId="${fill}" borderId="${border}"`;
  if (!style) s += ` xfId="${parent === 0xffff ? 0 : parent}"`;
  const names = ["applyNumberFormat", "applyFont", "applyAlignment", "applyBorder", "applyFill", "applyProtection"];
  // Cell formats name what they set themselves; cell styles name what they leave out.
  names.forEach((n, i) => { if (atr & (1 << i)) s += ` ${n}="${style ? 0 : 1}"`; });
  const kids = (al ? `<alignment${al}/>` : "") + (prot ? `<protection${prot}/>` : "");
  return { xml: s + (kids ? `>${kids}</xf>` : "/>"), fmt };
}

export function concat(parts: Uint8Array[]): Uint8Array {
  let n = 0;
  for (const p of parts) n += p.length;
  const out = new Uint8Array(n);
  let o = 0;
  for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
}

// ---------------------------------------------------------------------------
// Workbook
// ---------------------------------------------------------------------------

export interface BookSheet { name: string; relId: string | null; state: number; tabId: number }
/** A BrtName as read; `raw` is the whole record, written back as is while the name is unchanged. */
export interface BookName { name: string; flags: number; itab: number; rgce: Uint8Array; rgcb: Uint8Array; comment: string | null; raw: Uint8Array; text?: string | null }

interface BookOut {
  sheets: BookSheet[];
  names: BookName[];
  date1904: boolean;
  supRaw: Uint8Array[];
  sups: SupBook[];
  supRels: (string | null)[];
  xti: { sup: number; first: number; last: number }[];
  /** The XML pieces of what is modelled; foreign runs anchored by section. */
  wbPr: string;
  views: string[];
  calcPr: string;
  protection: string;
  foreign: Foreign[];
}

// Section ranks of workbook.bin, in CT_Workbook order.
export const WB_RANK = { fileVersion: 1, wbPr: 2, protection: 3, views: 4, sheets: 5, externals: 6, names: 7, calcPr: 8 };

function readBook(bin: Uint8Array): BookOut {
  const out: BookOut = { sheets: [], names: [], date1904: false, supRaw: [], sups: [], supRels: [], xti: [], wbPr: "", views: [], calcPr: "", protection: "", foreign: [] };
  const recs = readRecords(bin);
  let section = 0, inExternals = false, inBlock = false;
  let pending: Uint8Array[] = [];
  const flush = (): void => { if (pending.length) { out.foreign.push({ after: section, bytes: concat(pending) }); pending = []; } };
  let wbPrFlags = 0, haveWbPr = false;
  for (const rec of recs) {
    const c = new Rd(rec.data);
    const raw = bin.subarray(rec.start, rec.end);
    try {
      if (inExternals) {
        if (rec.type === T.EndExternals) { inExternals = false; continue; }
        if (rec.type === T.ExternSheet) {
          const n = c.u32();
          for (let i = 0; i < n && c.left >= 12; i++) out.xti.push({ sup: c.u32(), first: c.i32(), last: c.i32() });
          continue;
        }
        out.supRaw.push(raw);
        const kind = rec.type === T.SupSelf ? "self" : rec.type === T.SupSame ? "same" : rec.type === T.SupAddin ? "addin" : rec.type === T.SupBookSrc ? "external" : null;
        if (kind) {
          out.sups.push({ kind, sheets: [] });
          out.supRels.push(kind === "external" ? c.nwstr() : null);
        }
        continue;
      }
      switch (rec.type) {
        case T.BeginBook: case T.EndBook: flush(); continue;
        case T.FileVersion: flush(); section = WB_RANK.fileVersion; pending.push(raw); flush(); continue;
        case T.WbProp: {
          flush(); section = WB_RANK.wbPr;
          wbPrFlags = c.u32(); haveWbPr = true;
          out.date1904 = (wbPrFlags & 1) !== 0;
          // Everything but the 1904 flag goes back as read.
          pending.push(raw); flush();
          continue;
        }
        case T.BookProtection: {
          flush(); section = WB_RANK.protection;
          const pwd = c.u16(), structure = c.u16(), windows = c.u16();
          let s = "<workbookProtection";
          if (pwd) s += ` workbookPassword="${pwd.toString(16).toUpperCase().padStart(4, "0")}"`;
          if (structure) s += ' lockStructure="1"';
          if (windows) s += ' lockWindows="1"';
          out.protection = s + "/>";
          continue;
        }
        case T.BeginBookViews: case T.EndBookViews: flush(); section = WB_RANK.views; inBlock = rec.type === T.BeginBookViews; continue;
        case T.BookView: {
          flush(); section = WB_RANK.views;
          const x = c.i32(), y = c.i32(), w = c.i32(), h = c.i32(), ratio = c.u32(), first = c.u32(), cur = c.u32(), f = c.u8();
          let s = `<workbookView xWindow="${x}" yWindow="${y}" windowWidth="${w}" windowHeight="${h}"`;
          if (ratio !== 600) s += ` tabRatio="${ratio}"`;
          if (first) s += ` firstSheet="${first}"`;
          if (cur) s += ` activeTab="${cur}"`;
          if (f & 1) s += ' visibility="hidden"';
          else if (f & 2) s += ' visibility="veryHidden"';
          if (f & 4) s += ' minimized="1"';
          if (!(f & 8)) s += ' showHorizontalScroll="0"';
          if (!(f & 16)) s += ' showVerticalScroll="0"';
          if (!(f & 32)) s += ' showSheetTabs="0"';
          if (!(f & 64)) s += ' autoFilterDateGrouping="0"';
          out.views.push(s + "/>");
          continue;
        }
        case T.BeginBundleShs: case T.EndBundleShs: flush(); section = WB_RANK.sheets; inBlock = rec.type === T.BeginBundleShs; continue;
        case T.BundleSh: {
          flush(); section = WB_RANK.sheets;
          // Some early writers put four more bytes before the tab id; try that layout too.
          const parse = (skip: number): BookSheet | null => {
            try {
              const r = new Rd(rec.data);
              const state = r.u32();
              r.skip(skip);
              const tabId = r.u32(), relId = r.nwstr(), name = r.wstr();
              return r.left === 0 ? { name, relId, state, tabId } : null;
            } catch {
              return null;
            }
          };
          const sh = parse(0) ?? parse(4);
          if (sh) out.sheets.push(sh);
          continue;
        }
        case T.BeginExternals: flush(); section = WB_RANK.externals; inExternals = true; continue;
        case T.Name: {
          flush(); section = WB_RANK.names;
          // A malformed name still takes its index, which formulas count by.
          try {
            const flags = c.u32();
            c.u8();
            const itab = c.u32(), name = c.wstr();
            const cce = c.u32(), rgce = c.bytes(cce), cb = c.u32(), rgcb = c.bytes(cb);
            const comment = c.left >= 4 ? c.nwstr() : null;
            out.names.push({ name, flags, itab, rgce, rgcb, comment, raw });
          } catch {
            out.names.push({ name: "", flags: 0, itab: 0xffffffff, rgce: new Uint8Array(0), rgcb: new Uint8Array(0), comment: null, raw });
          }
          continue;
        }
        case T.CalcProp: {
          flush(); section = WB_RANK.calcPr;
          const calcId = c.u32(), auto = c.u32(), count = c.u32(), delta = c.f64(), threads = c.i32(), f = c.u16();
          let s = `<calcPr calcId="${calcId}"`;
          if (auto === 0) s += ' calcMode="manual"';
          else if (auto === 2) s += ' calcMode="autoNoTable"';
          if (count !== 100) s += ` iterateCount="${count}"`;
          if (delta !== 0.001) s += ` iterateDelta="${numText(delta)}"`;
          if (f & 1) s += ' fullCalcOnLoad="1"';
          if (!(f & 2)) s += ' refMode="R1C1"';
          if (f & 4) s += ' iterate="1"';
          if (!(f & 8)) s += ' fullPrecision="0"';
          if (f & 0x20) s += ' calcCompleted="0"';
          if (!(f & 0x40) && f) s += ' calcOnSave="0"';
          if (!(f & 0x80)) s += ' concurrentCalc="0"';
          if (f & 0x100) s += ` concurrentManualCount="${threads}"`;
          if (f & 0x200) s += ' forceFullCalc="1"';
          out.calcPr = s + "/>";
          continue;
        }
        default:
          // Extras inside the regenerated view and sheet lists are not carried over.
          if (!inBlock) pending.push(raw);
      }
    } catch {
      // A malformed record is kept as it was rather than failing the whole open.
      if (!inExternals) pending.push(raw);
    }
  }
  flush();
  out.wbPr = haveWbPr ? wbPrXml(wbPrFlags) : "<workbookPr/>";
  return out;
}

function wbPrXml(f: number): string {
  let s = "<workbookPr";
  if (f & 1) s += ' date1904="1"';
  if (f & 4) s += ' hidePivotFieldList="1"';
  return s + "/>";
}

// ---------------------------------------------------------------------------
// Worksheets
// ---------------------------------------------------------------------------

// Section ranks of a worksheet stream, in CT_Worksheet order; foreign runs are anchored to them.
export const WS_RANK = {
  sheetPr: 1, dimension: 2, views: 3, formatPr: 4, cols: 5, sheetData: 6, calcPr: 7, protection: 8,
  autoFilter: 9, mergeCells: 10, cf: 11, dv: 12, hyperlinks: 13, printOptions: 14, margins: 15, pageSetup: 16,
  headerFooter: 17, breaks: 18, drawing: 19, legacyDrawing: 20, legacyDrawingHF: 21, tableParts: 22, end: 23,
};

const SHEET_RANK: Record<number, number> = {
  [T.WsProp]: WS_RANK.sheetPr, [T.WsDim]: WS_RANK.dimension,
  [T.BeginWsViews]: WS_RANK.views, [T.EndWsViews]: WS_RANK.views, [T.BeginWsView]: WS_RANK.views, [T.EndWsView]: WS_RANK.views, [T.Pane]: WS_RANK.views, [T.Sel]: WS_RANK.views,
  [T.WsFmtInfo]: WS_RANK.formatPr, [T.BeginColInfos]: WS_RANK.cols, [T.ColInfo]: WS_RANK.cols, [T.EndColInfos]: WS_RANK.cols,
  [T.BeginSheetData]: WS_RANK.sheetData, [T.EndSheetData]: WS_RANK.sheetData,
  [T.SheetProtection]: WS_RANK.protection,
  [T.BeginMergeCells]: WS_RANK.mergeCells, [T.MergeCell]: WS_RANK.mergeCells, [T.EndMergeCells]: WS_RANK.mergeCells,
  [T.HLink]: WS_RANK.hyperlinks, [T.PrintOptions]: WS_RANK.printOptions, [T.Margins]: WS_RANK.margins, [T.PageSetup]: WS_RANK.pageSetup,
  [T.BeginHeaderFooter]: WS_RANK.headerFooter, [T.EndHeaderFooter]: WS_RANK.headerFooter,
  [T.Drawing]: WS_RANK.drawing, [T.LegacyDrawing]: WS_RANK.legacyDrawing,
};

/** Cell and row records: inside the sheet data, everything else there is dropped on a rewrite. */
const CELL_TYPES = new Set<number>([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 62, T.ArrFmla, T.ShrFmla]);

export interface SheetCtx {
  sst: Rich[];
  fonts: FontInfo[];
  /** Format code of each cell format, for the 1904 shift of date values. */
  xfDate: boolean[];
  date1904: boolean;
  env: (row: number, col: number) => DecodeEnv;
}

interface SheetOut { xml: string; foreign: Foreign[]; lost: number }

function readSheet(bin: Uint8Array, ctx: SheetCtx): SheetOut {
  const recs = readRecords(bin);
  const foreign: Foreign[] = [];
  let pending: Uint8Array[] = [];
  let rank = 0, lost = 0;
  const flush = (): void => { if (pending.length) { foreign.push({ after: rank, bytes: concat(pending) }); pending = []; } };
  let sheetPr = "", dimension = "", formatPr = "", protection = "", printOptions = "", margins = "", pageSetup = "", headerFooter = "", drawing = "", legacyDrawing = "";
  const views: string[] = [];
  let curView: string | null = null, viewKids = "";
  const cols: string[] = [], merges: string[] = [], links: string[] = [];
  // Cells pointing at a shared or array formula (PtgExp) are resolved once the whole stream is read.
  type ExpCell = { head: string; val: string; t: string; row: number; col: number; target: { row: number; col: number } };
  const rows: { head: string; cells: (string | ExpCell)[] }[] = [];
  let inData = false, inHF = false;
  let rowHead: string | null = null, rowCells: (string | ExpCell)[] = [], rowNum = -1, lastCol = -1;
  let defaultHt = 300;
  const shared = new Map<string, { rgce: Uint8Array; rgcb: Uint8Array }>();
  const arrays = new Map<string, { ref: string; text: string | null }>();
  const closeRow = (): void => {
    if (rowHead != null) rows.push({ head: rowHead, cells: rowCells });
    rowHead = null; rowCells = [];
  };
  const fmlaText = (rgce: Uint8Array, rgcb: Uint8Array, row: number, col: number): string | null => decodeFormula(rgce, rgcb, ctx.env(row, col));
  for (const rec of recs) {
    const raw = bin.subarray(rec.start, rec.end);
    const c = new Rd(rec.data);
    if (inData) {
      if (rec.type === T.EndSheetData) { closeRow(); inData = false; continue; }
      if (!CELL_TYPES.has(rec.type)) continue; // row descents, cell metadata: not carried over
      try {
        if (rec.type === T.RowHdr) {
          closeRow();
          const rw = c.u32(), ixfe = c.u32(), miy = c.u16();
          c.u8();
          const f2 = c.u8();
          rowNum = rw; lastCol = -1;
          if (rw > 0xfffff) { rowHead = null; continue; }
          let s = `<row r="${rw + 1}"`;
          if (f2 & 0x40) s += ` s="${ixfe}" customFormat="1"`;
          if (miy && (miy !== defaultHt || f2 & 0x20)) s += ` ht="${numText(miy / 20)}"`;
          if (f2 & 0x20) s += ' customHeight="1"';
          if (f2 & 0x10) s += ' hidden="1"';
          if (f2 & 7) s += ` outlineLevel="${f2 & 7}"`;
          if (f2 & 8) s += ' collapsed="1"';
          rowHead = s;
          continue;
        }
        if (rec.type === T.ShrFmla) {
          const r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32();
          const cce = c.u32(), rgce = c.bytes(cce), cb = c.u32(), rgcb = c.bytes(cb);
          void r2; void c2;
          shared.set(`${r1}:${c1}`, { rgce, rgcb });
          continue;
        }
        if (rec.type === T.ArrFmla) {
          const r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32();
          c.u8();
          const cce = c.u32(), rgce = c.bytes(cce), cb = c.u32(), rgcb = c.bytes(cb);
          const text = fmlaText(rgce, rgcb, r1, c1);
          arrays.set(`${r1}:${c1}`, { ref: rangeA1(r1, r2, c1, c2), text });
          continue;
        }
        if (rowHead == null) continue;
        const short = rec.type >= 12 && rec.type <= 18;
        const col = short ? lastCol + 1 : c.u32();
        const sw = c.u32();
        lastCol = col;
        if (col > 0x3fff) continue;
        const xf = sw & 0xffffff;
        const head = `<c r="${a1(rowNum, col)}"${xf ? ` s="${xf}"` : ""}`;
        const num = (v: number): string => fmtNum(ctx.date1904 && ctx.xfDate[xf] ? v + 1462 : v);
        switch (rec.type) {
          case T.CellBlank: case T.ShortBlank: if (xf) rowCells.push(head + "/>"); break;
          case T.CellRk: case T.ShortRk: rowCells.push(`${head}><v>${num(c.rk())}</v></c>`); break;
          case T.CellReal: case T.ShortReal: rowCells.push(`${head}><v>${num(c.f64())}</v></c>`); break;
          case T.CellError: case T.ShortError: rowCells.push(`${head} t="e"><v>${ERRORS[c.u8()] ?? "#N/A"}</v></c>`); break;
          case T.CellBool: case T.ShortBool: rowCells.push(`${head} t="b"><v>${c.u8() ? 1 : 0}</v></c>`); break;
          case T.CellIsst: case T.ShortIsst: {
            const i = c.u32();
            if (i < ctx.sst.length) rowCells.push(`${head} t="s"><v>${i}</v></c>`);
            else if (xf) rowCells.push(head + "/>");
            break;
          }
          case T.CellSt: case T.ShortSt: rowCells.push(`${head} t="inlineStr"><is>${tEl(c.wstr())}</is></c>`); break;
          case T.CellRString: rowCells.push(`${head} t="inlineStr"><is>${richXml(readRich(c), ctx.fonts)}</is></c>`); break;
          case T.FmlaString: case T.FmlaNum: case T.FmlaBool: case T.FmlaError: {
            let t = "", val: string;
            if (rec.type === T.FmlaString) { t = ' t="str"'; val = escText(c.wstr()); }
            else if (rec.type === T.FmlaNum) val = num(c.f64());
            else if (rec.type === T.FmlaBool) { t = ' t="b"'; val = String(c.u8() ? 1 : 0); }
            else { t = ' t="e"'; val = ERRORS[c.u8()] ?? "#N/A"; }
            c.u16();
            const cce = c.u32(), rgce = c.bytes(cce), cb = c.left >= 4 ? c.u32() : 0, rgcb = c.bytes(Math.min(cb, c.left));
            const vEl = val === "" && t === ' t="str"' ? "" : `<v>${val}</v>`;
            const target = expTarget(rgce, rgcb);
            if (target) { rowCells.push({ head, val: vEl, t, row: rowNum, col, target }); break; }
            const text = fmlaText(rgce, rgcb, rowNum, col);
            if (text == null) { lost++; rowCells.push(`${head}${t}>${vEl}</c>`); }
            else rowCells.push(`${head}${t}><f>${escText(text)}</f>${vEl}</c>`);
            break;
          }
        }
      } catch {
        /* a short cell record is skipped */
      }
      continue;
    }
    const known = SHEET_RANK[rec.type];
    if (known == null && rec.type !== T.BeginSheet && rec.type !== T.EndSheet && rec.type !== T.BeginHeaderFooter) {
      if (inHF) continue;
      if (curView != null) continue; // per-view extras (pivot selections) are not kept
      pending.push(raw);
      continue;
    }
    flush();
    if (known != null) rank = known;
    try {
      switch (rec.type) {
        case T.WsProp: sheetPr = readWsProp(c); break;
        case T.WsDim: { const r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32(); dimension = `<dimension ref="${rangeA1(r1, Math.min(r2, 0xfffff), c1, Math.min(c2, 0x3fff))}"/>`; break; }
        case T.BeginWsView: curView = readWsView(c); viewKids = ""; break;
        case T.Pane: viewKids = readPane(c) + viewKids; break;
        case T.Sel: viewKids += readSel(c); break;
        case T.EndWsView: if (curView != null) views.push(viewKids ? `${curView}>${viewKids}</sheetView>` : `${curView}/>`); curView = null; break;
        case T.WsFmtInfo: { const r = readFmtInfo(c); formatPr = r.xml; defaultHt = r.ht; break; }
        case T.ColInfo: cols.push(readColInfo(c)); break;
        case T.BeginSheetData: inData = true; break;
        case T.SheetProtection: protection = readSheetProtection(c); break;
        case T.MergeCell: { const r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32(); merges.push(`<mergeCell ref="${rangeA1(r1, r2, c1, c2)}"/>`); break; }
        case T.HLink: links.push(readHLink(c)); break;
        case T.PrintOptions: { const f = c.u16(); let s = ""; if (f & 1) s += ' horizontalCentered="1"'; if (f & 2) s += ' verticalCentered="1"'; if (f & 4) s += ' headings="1"'; if (f & 8) s += ' gridLines="1"'; printOptions = s ? `<printOptions${s}/>` : ""; break; }
        case T.Margins: { const v = [c.f64(), c.f64(), c.f64(), c.f64(), c.f64(), c.f64()].map(numText); margins = `<pageMargins left="${v[0]}" right="${v[1]}" top="${v[2]}" bottom="${v[3]}" header="${v[4]}" footer="${v[5]}"/>`; break; }
        case T.PageSetup: pageSetup = readPageSetup(c); break;
        case T.BeginHeaderFooter: inHF = true; headerFooter = readHeaderFooter(c); break;
        case T.EndHeaderFooter: inHF = false; break;
        case T.Drawing: drawing = `<drawing r:id="${esc(c.wstr())}"/>`; break;
        case T.LegacyDrawing: legacyDrawing = `<legacyDrawing r:id="${esc(c.wstr())}"/>`; break;
      }
    } catch {
      /* a short record is dropped */
    }
  }
  flush();
  // An array formula's anchor carries it, its other cells only their values; a shared formula
  // is decoded from each cell's own position.
  const expXml = (p: ExpCell): string => {
    const key = `${p.target.row}:${p.target.col}`;
    const arr = arrays.get(key);
    if (arr) {
      if (p.target.row !== p.row || p.target.col !== p.col) return `${p.head}${p.t}>${p.val}</c>`;
      if (arr.text == null) { lost++; return `${p.head}${p.t}>${p.val}</c>`; }
      return `${p.head}${p.t}><f t="array" ref="${arr.ref}">${escText(arr.text)}</f>${p.val}</c>`;
    }
    const sh = shared.get(key);
    const text = sh ? fmlaText(sh.rgce, sh.rgcb, p.row, p.col) : null;
    if (text == null) { lost++; return `${p.head}${p.t}>${p.val}</c>`; }
    return `${p.head}${p.t}><f>${escText(text)}</f>${p.val}</c>`;
  };
  const rowsXml = rows.map((r) => (r.cells.length ? `${r.head}>${r.cells.map((c) => (typeof c === "string" ? c : expXml(c))).join("")}</row>` : `${r.head}/>`)).join("");
  const xml = HEAD + `<worksheet xmlns="${SS}" xmlns:r="${R}">` + sheetPr + dimension +
    (views.length ? `<sheetViews>${views.join("")}</sheetViews>` : "") + formatPr +
    (cols.length ? `<cols>${cols.join("")}</cols>` : "") + `<sheetData>${rowsXml}</sheetData>` + protection +
    (merges.length ? `<mergeCells count="${merges.length}">${merges.join("")}</mergeCells>` : "") +
    (links.length ? `<hyperlinks>${links.join("")}</hyperlinks>` : "") + printOptions + margins + pageSetup + headerFooter + drawing + legacyDrawing + "</worksheet>";
  return { xml, foreign, lost };
}

function readWsProp(c: Rd): string {
  const f0 = c.u8(), f1 = c.u8(), f2 = c.u8();
  const flags = f0 | (f1 << 8) | (f2 << 16);
  let tab = "";
  if (c.left >= 8) { if (validColor(c) && (c.b[c.p]! >> 1) !== 0) tab = `<tabColor ${colorAttrs(c)}/>`; else c.skip(8); }
  let code = "";
  if (c.left >= 12) { c.skip(8); code = c.wstr(); }
  let attrs = "";
  if (code) attrs += ` codeName="${esc(code)}"`;
  if (flags & 0x10000) attrs += ' filterMode="1"';
  if (!(flags & 0x20000)) attrs += ' enableFormatConditionsCalculation="0"';
  let outline = "";
  if (!(flags & 0x40)) outline += ' summaryBelow="0"';
  if (!(flags & 0x80)) outline += ' summaryRight="0"';
  if (!(flags & 0x400)) outline += ' showOutlineSymbols="0"';
  if (flags & 0x20) outline += ' applyStyles="1"';
  const kids = tab + (outline ? `<outlinePr${outline}/>` : "") + (flags & 0x100 ? '<pageSetUpPr fitToPage="1"/>' : !(flags & 1) ? '<pageSetUpPr autoPageBreaks="0"/>' : "");
  return kids || attrs ? `<sheetPr${attrs}${kids ? `>${kids}</sheetPr>` : "/>"}` : "";
}

function readWsView(c: Rd): string {
  const f = c.u16(), view = c.u32(), top = c.u32(), left = c.u32(), icv = c.u8();
  c.skip(3);
  const scale = c.u16(), scaleNormal = c.u16(), scaleSLV = c.u16(), scalePLV = c.u16(), wb = c.left >= 4 ? c.u32() : 0;
  let s = "<sheetView";
  if (f & 1) s += ' windowProtection="1"';
  if (f & 2) s += ' showFormulas="1"';
  if (!(f & 4)) s += ' showGridLines="0"';
  if (!(f & 8)) s += ' showRowColHeaders="0"';
  if (!(f & 16)) s += ' showZeros="0"';
  if (f & 32) s += ' rightToLeft="1"';
  if (f & 64) s += ' tabSelected="1"';
  if (!(f & 128)) s += ' showRuler="0"';
  if (!(f & 256)) s += ' showOutlineSymbols="0"';
  if (!(f & 512)) s += ' defaultGridColor="0"';
  if (f & 1024) s += ' showWhiteSpace="0"';
  if (view === 1) s += ' view="pageBreakPreview"';
  else if (view === 2) s += ' view="pageLayout"';
  if (top || left) s += ` topLeftCell="${a1(Math.min(top, 0xfffff), Math.min(left, 0x3fff))}"`;
  if (!(f & 512) && icv !== 64) s += ` colorId="${icv}"`;
  if (scale && scale !== 100) s += ` zoomScale="${scale}"`;
  if (scaleNormal) s += ` zoomScaleNormal="${scaleNormal}"`;
  if (scaleSLV) s += ` zoomScaleSheetLayoutView="${scaleSLV}"`;
  if (scalePLV) s += ` zoomScalePageLayoutView="${scalePLV}"`;
  return s + ` workbookViewId="${wb}"`;
}

const PANES = ["bottomRight", "topRight", "bottomLeft", "topLeft"];

function readPane(c: Rd): string {
  const x = c.f64(), y = c.f64(), top = c.u32(), left = c.u32(), act = c.u32(), f = c.u8();
  let s = "<pane";
  if (x) s += ` xSplit="${numText(x)}"`;
  if (y) s += ` ySplit="${numText(y)}"`;
  s += ` topLeftCell="${a1(Math.min(top, 0xfffff), Math.min(left, 0x3fff))}"`;
  if (act !== 3) s += ` activePane="${PANES[act] ?? "bottomRight"}"`;
  if (f & 1) s += ` state="${f & 2 ? "frozenSplit" : "frozen"}"`;
  return s + "/>";
}

function readSel(c: Rd): string {
  const pnn = c.u32(), row = c.u32(), col = c.u32(), iref = c.u32(), n = c.u32();
  const refs: string[] = [];
  for (let i = 0; i < n && c.left >= 16; i++) { const r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32(); refs.push(rangeA1(Math.min(r1, 0xfffff), Math.min(r2, 0xfffff), Math.min(c1, 0x3fff), Math.min(c2, 0x3fff))); }
  let s = "<selection";
  if (pnn !== 3) s += ` pane="${PANES[pnn] ?? "bottomRight"}"`;
  const active = a1(Math.min(row, 0xfffff), Math.min(col, 0x3fff));
  if (active !== "A1" || refs.join(" ") !== "A1") s += ` activeCell="${active}"`;
  if (iref) s += ` activeCellId="${iref}"`;
  if (refs.length && refs.join(" ") !== "A1") s += ` sqref="${refs.join(" ")}"`;
  return s + "/>";
}

function readFmtInfo(c: Rd): { xml: string; ht: number } {
  const dx = c.u32(), base = c.u16(), ht = c.u16(), f = c.u16(), olR = c.u8(), olC = c.u8();
  let s = "<sheetFormatPr";
  if (base !== 8) s += ` baseColWidth="${base}"`;
  if (dx !== 0xffffffff) s += ` defaultColWidth="${numText(dx / 256)}"`;
  s += ` defaultRowHeight="${numText(ht / 20)}"`;
  if (f & 1) s += ' customHeight="1"';
  if (f & 2) s += ' zeroHeight="1"';
  if (f & 4) s += ' thickTop="1"';
  if (f & 8) s += ' thickBottom="1"';
  if (olR) s += ` outlineLevelRow="${olR}"`;
  if (olC) s += ` outlineLevelCol="${olC}"`;
  return { xml: s + "/>", ht };
}

function readColInfo(c: Rd): string {
  const first = c.u32(), last = c.u32(), dx = c.u32(), xf = c.u32(), f = c.u16();
  let s = `<col min="${Math.min(first, 0x3fff) + 1}" max="${Math.min(last, 0x3fff) + 1}" width="${numText(dx / 256)}"`;
  if (xf) s += ` style="${xf}"`;
  if (f & 1) s += ' hidden="1"';
  if (f & 4) s += ' bestFit="1"';
  if (f & 2) s += ' customWidth="1"';
  if (f & 8) s += ' phonetic="1"';
  const ol = (f >> 8) & 7;
  if (ol) s += ` outlineLevel="${ol}"`;
  if (f & 0x1000) s += ' collapsed="1"';
  return s + "/>";
}

const PROT_ATTRS = ["objects", "scenarios", "formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort", "autoFilter", "pivotTables", "selectUnlockedCells"];
// Defaults of the xlsx attributes: where the stored flag equals them, nothing is written.
const PROT_DEFAULTS = [0, 0, 1, 1, 1, 1, 1, 1, 1, 1, 0, 1, 1, 1, 0];
export { PROT_ATTRS, PROT_DEFAULTS };

function readSheetProtection(c: Rd): string {
  const pwd = c.u16(), locked = c.u32();
  if (!locked) return "";
  let s = '<sheetProtection sheet="1"';
  if (pwd) s += ` password="${pwd.toString(16).toUpperCase().padStart(4, "0")}"`;
  PROT_ATTRS.forEach((n, i) => { if (c.left < 4) return; const v = c.u32() ? 1 : 0; if (v !== PROT_DEFAULTS[i]) s += ` ${n}="${v}"`; });
  return s + "/>";
}

function readHLink(c: Rd): string {
  const r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32();
  const rel = c.nwstr(), loc = c.wstr(), tip = c.wstr(), disp = c.wstr();
  let s = `<hyperlink ref="${rangeA1(r1, r2, c1, c2)}"`;
  if (rel) s += ` r:id="${esc(rel)}"`;
  if (loc) s += ` location="${esc(loc)}"`;
  if (tip) s += ` tooltip="${esc(tip)}"`;
  if (disp) s += ` display="${esc(disp)}"`;
  return s + "/>";
}

function readPageSetup(c: Rd): string {
  const paper = c.u32(), scale = c.u32(), res = c.i32(), vres = c.i32(), copies = c.u32(), start = c.i32(), fitW = c.u32(), fitH = c.u32(), f = c.u16();
  const rel = c.left >= 4 ? c.nwstr() : null;
  let s = "<pageSetup";
  if (paper !== 1) s += ` paperSize="${paper}"`;
  if (scale !== 100) s += ` scale="${scale}"`;
  if (f & 0x80) s += ` firstPageNumber="${start}"`;
  if (fitW !== 1) s += ` fitToWidth="${fitW}"`;
  if (fitH !== 1) s += ` fitToHeight="${fitH}"`;
  if (f & 1) s += ' pageOrder="overThenDown"';
  if (!(f & 0x40)) s += ` orientation="${f & 2 ? "landscape" : "portrait"}"`;
  if (f & 8) s += ' blackAndWhite="1"';
  if (f & 0x10) s += ' draft="1"';
  if (f & 0x20) s += ` cellComments="${f & 0x200 ? "atEnd" : "asDisplayed"}"`;
  if (f & 0x80) s += ' useFirstPageNumber="1"';
  const err = (f >> 10) & 3;
  if (err) s += ` errors="${["displayed", "blank", "dash", "NA"][err]}"`;
  if (res > 0) s += ` horizontalDpi="${res}"`;
  if (vres > 0) s += ` verticalDpi="${vres}"`;
  if (copies !== 1) s += ` copies="${copies}"`;
  if (rel) s += ` r:id="${esc(rel)}"`;
  return s + "/>";
}

function readHeaderFooter(c: Rd): string {
  const f = c.u16();
  const parts = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"].map((tag) => { const v = c.left >= 4 ? c.nwstr() : null; return v ? `<${tag}>${escText(v)}</${tag}>` : ""; });
  let s = "<headerFooter";
  if (f & 1) s += ' differentOddEven="1"';
  if (f & 2) s += ' differentFirst="1"';
  if (!(f & 4)) s += ' scaleWithDoc="0"';
  if (!(f & 8)) s += ' alignWithMargins="0"';
  const body = parts.join("");
  return body || s !== "<headerFooter" ? `${s}${body ? `>${body}</headerFooter>` : "/>"}` : "";
}

// ---------------------------------------------------------------------------
// Shared strings and comments
// ---------------------------------------------------------------------------

function readSst(bin: Uint8Array | undefined): Rich[] {
  const out: Rich[] = [];
  if (!bin) return out;
  for (const rec of readRecords(bin)) {
    if (rec.type !== T.SSTItem) continue;
    try { out.push(readRich(new Rd(rec.data))); } catch { out.push({ text: "" }); }
  }
  return out;
}

function sstXml(sst: Rich[], fonts: FontInfo[]): string {
  return HEAD + `<sst xmlns="${SS}" count="${sst.length}" uniqueCount="${sst.length}">` + sst.map((s) => `<si>${richXml(s, fonts)}</si>`).join("") + "</sst>";
}

function readComments(bin: Uint8Array, fonts: FontInfo[]): string {
  const authors: string[] = [];
  const list: string[] = [];
  let cur: { ref: string; author: number } | null = null;
  for (const rec of readRecords(bin)) {
    const c = new Rd(rec.data);
    try {
      if (rec.type === T.CommentAuthor) authors.push(`<author>${escText(c.wstr())}</author>`);
      else if (rec.type === T.BeginComment) {
        const author = c.u32(), r1 = c.u32(), r2 = c.u32(), c1 = c.u32(), c2 = c.u32();
        cur = { ref: rangeA1(r1, r2, c1, c2), author };
      } else if (rec.type === T.CommentText && cur) {
        list.push(`<comment ref="${cur.ref}" authorId="${cur.author}"><text>${richXml(readRich(c), fonts)}</text></comment>`);
        cur = null;
      }
    } catch {
      /* skip */
    }
  }
  return HEAD + `<comments xmlns="${SS}"><authors>${authors.join("")}</authors><commentList>${list.join("")}</commentList></comments>`;
}

// ---------------------------------------------------------------------------
// The package
// ---------------------------------------------------------------------------

/** Read the binary parts of an .xlsb into xlsx parts, plus what the writer needs to put it back. */
export function xlsbToXlsx(input: Record<string, Uint8Array>): { files: Record<string, Uint8Array>; src: XlsbSource } {
  // Part names are matched without regard to case, as Excel does.
  const lower = new Map<string, string>();
  for (const k of Object.keys(input)) lower.set(k.toLowerCase(), k);
  const get = (p: string): Uint8Array | undefined => input[p] ?? input[lower.get(p.toLowerCase()) ?? ""];
  const realName = (p: string): string => (input[p] ? p : lower.get(p.toLowerCase()) ?? p);
  const wbPath = realName("xl/workbook.bin");
  const wbBin = get(wbPath);
  if (!wbBin) throw new XlsbError("not an .xlsb: xl/workbook.bin is missing");
  const files: Record<string, Uint8Array> = { ...input };
  const parts = new Map<string, XlsbPart>();
  const foreign = new Map<string, Foreign[]>();
  const hiddenRels = new Map<string, string>();
  const keptSheets: string[] = [];
  const renames = new Map<string, string>(); // binary path -> XML path

  const xmlName = (bin: string): string => {
    let x = /\.bin$/i.test(bin) ? bin.slice(0, -4) + ".xml" : bin + ".xml";
    while (input[x] || parts.has(x)) x = x.slice(0, -4) + "_.xml";
    return x;
  };
  const put = (kind: PartKind, bin: string, xml: string, xmlPath?: string): string => {
    const path = xmlPath ?? xmlName(bin);
    const bytes = strToU8(xml);
    delete files[bin];
    files[path] = bytes;
    parts.set(path, { kind, bin, xml: bytes });
    renames.set(bin, path);
    return path;
  };

  const wbRelsPath = relsPathOf(wbPath);
  const wbRels = parseRels(get(wbRelsPath));
  const target = (rel: Rel, from: string): string => realName(resolvePartPath(dirOf(from), rel.target));
  const relOfType = (rels: Rel[], suffix: string): Rel | undefined => rels.find((r) => r.type.endsWith(suffix));

  // Styles and shared strings first: the sheets need both.
  const stylesRel = relOfType(wbRels, "/styles");
  const stylesPath = stylesRel ? target(stylesRel, wbPath) : undefined;
  const styles = readStyles(stylesPath ? get(stylesPath) : undefined);
  if (stylesPath && get(stylesPath)) { put("styles", stylesPath, styles.xml, "xl/styles.xml"); foreign.set("xl/styles.xml", styles.foreign); }
  const sstRel = relOfType(wbRels, "/sharedStrings");
  const sstPath = sstRel ? target(sstRel, wbPath) : undefined;
  const sst = readSst(sstPath ? get(sstPath) : undefined);
  if (sstPath && get(sstPath)) put("sst", sstPath, sstXml(sst, styles.fonts), "xl/sharedStrings.xml");

  const book = readBook(wbBin);
  // External books: their sheet names, read from each externalLink part.
  let extN = 0;
  book.sups.forEach((s, i) => {
    if (s.kind !== "external") return;
    s.book = ++extN;
    const rel = wbRels.find((r) => r.id === book.supRels[i]);
    const link = rel ? get(target(rel, wbPath)) : undefined;
    if (!link) return;
    for (const rec of readRecords(link)) {
      if (rec.type !== 359) continue; // BrtSupTabs
      try { const c = new Rd(rec.data); const n = c.u32(); for (let k = 0; k < n && c.left >= 4; k++) s.sheets.push(c.wstr()); } catch { /* skip */ }
      break;
    }
  });
  const sheetNames = book.sheets.map((s) => s.name);
  const prefixOf = (x: { sup: number; first: number; last: number } | undefined): string | null => {
    if (!x) return null;
    const sup = book.sups[x.sup];
    if (!sup) return null;
    if (sup.kind === "external") {
      const b = `[${sup.book}]`;
      if (x.first < 0) return x.first === -2 ? b + "!" : null;
      const s1 = sup.sheets[x.first] ?? `Sheet${x.first + 1}`, s2 = sup.sheets[x.last] ?? s1;
      const body = s1 === s2 ? s1 : s1 + ":" + s2;
      return quoteSheet(body) !== body ? `'${b}${body.replace(/'/g, "''")}'!` : `${b}${body}!`;
    }
    if (sup.kind !== "self" && sup.kind !== "same") return null;
    if (x.first === -2) return "";
    if (x.first < 0 || x.last < 0) return null;
    const s1 = sheetNames[x.first], s2 = sheetNames[x.last];
    if (s1 == null || s2 == null) return null;
    if (s1 === s2) return quoteSheet(s1) + "!";
    const body = s1 + ":" + s2;
    return (quoteSheet(s1) === s1 && quoteSheet(s2) === s2 ? body : `'${body.replace(/'/g, "''")}'`) + "!";
  };
  const nameText = (i: number): string | null => book.names[i - 1]?.name ?? null;
  const envAt = (row: number, col: number): DecodeEnv => ({
    row, col,
    xti: (i) => prefixOf(book.xti[i]),
    name: nameText,
    nameX: (ixti, i) => {
      const x = book.xti[ixti], sup = x ? book.sups[x.sup] : undefined;
      if (!sup) return null;
      if (sup.kind === "addin") return nameText(i);
      if (sup.kind === "self" || sup.kind === "same") { const p = prefixOf(x); const n = nameText(i); return p != null && n ? p + n : n; }
      return null;
    },
  });

  // Workbook XML.
  const defined: string[] = [];
  let lost = 0;
  book.names.forEach((n) => {
    if (n.flags & 2 || !n.name) return; // function names: written back as they are
    if (!n.rgce.length) return;
    const text = decodeFormula(n.rgce, n.rgcb, envAt(0, 0));
    n.text = text;
    if (text == null) { lost++; return; }
    let s = `<definedName name="${esc(n.name)}"`;
    if (n.itab !== 0xffffffff) s += ` localSheetId="${n.itab}"`;
    if (n.flags & 1) s += ' hidden="1"';
    if (n.comment) s += ` comment="${esc(n.comment)}"`;
    defined.push(s + `>${escText(text)}</definedName>`);
  });
  const wbXmlRels: Rel[] = wbRels.map((r) => ({ ...r }));
  const sheetEls: string[] = [];
  const xfDate = styles.xfFmt.map((id) => {
    const code = styles.fmts.get(id) ?? id;
    return isDateFmt(code) && !isTimeOnlyFmt(code);
  });
  const ctx: SheetCtx = { sst, fonts: styles.fonts, xfDate, date1904: book.date1904, env: envAt };
  book.sheets.forEach((s, i) => {
    const rel = wbRels.find((r) => r.id === s.relId);
    const path = rel ? target(rel, wbPath) : undefined;
    const bin = path ? get(path) : undefined;
    const state = s.state === 1 ? ' state="hidden"' : s.state === 2 ? ' state="veryHidden"' : "";
    const rid = rel ? rel.id : `rIdXlsbNone${i + 1}`;
    sheetEls.push(`<sheet name="${esc(s.name)}" sheetId="${s.tabId || i + 1}"${state} r:id="${esc(rid)}"/>`);
    // Chart sheets, macro sheets, dialog sheets and unreadable ones are kept as they are, shown as an empty tab.
    const keep = (): void => {
      keptSheets.push(s.name);
      const xr = wbXmlRels.find((r) => r.id === rid);
      const fake = `xlsbKept/${encodeURIComponent(rid)}.xml`;
      if (xr) { hiddenRels.set(rid, xr.target); xr.target = fake; }
      else { hiddenRels.set(rid, ""); wbXmlRels.push({ id: rid, type: REL_WORKSHEET, target: fake, mode: "" }); }
    };
    // A macro sheet holds a worksheet's records: shown read-only from a transcoded copy, saved as it was.
    if (rel && bin && /\/xl(?:Intl)?Macrosheet$/i.test(rel.type) && /\.bin$/i.test(path ?? "")) {
      keep();
      try { files[`xl/xlsbKept/${encodeURIComponent(rid)}.xml`] = strToU8(readSheet(bin, ctx).xml); } catch { /* shown empty */ }
      return;
    }
    if (!rel || !path || !bin || !rel.type.endsWith("/worksheet") || !/\.bin$/i.test(path)) { keep(); return; }
    let out: SheetOut;
    try {
      out = readSheet(bin, ctx);
    } catch {
      keep();
      return;
    }
    lost += out.lost;
    const xmlPath = put("worksheet", path, out.xml);
    foreign.set(xmlPath, out.foreign);
    // Its relationships: comments are transcoded too.
    const sRelsPath = relsPathOf(path);
    const sRels = parseRels(get(sRelsPath));
    if (get(sRelsPath)) {
      for (const r of sRels) {
        if (!r.type.endsWith("/comments") || r.mode === "External") continue;
        const cPath = target(r, path);
        const cBin = get(cPath);
        if (!cBin || !/\.bin$/i.test(cPath)) continue;
        const cXml = renames.get(cPath) ?? put("comments", cPath, readComments(cBin, styles.fonts));
        r.target = relTarget(xmlPath, cXml);
      }
      delete files[realName(sRelsPath)];
      files[relsPathOf(xmlPath)] = relsXml(sRels);
    }
  });
  for (const r of wbXmlRels) {
    if (hiddenRels.has(r.id) || r.mode === "External") continue;
    const p = target(r, wbPath);
    const x = renames.get(p);
    if (x) r.target = relTarget("xl/workbook.xml", x);
  }
  const views = book.views.length ? `<bookViews>${book.views.join("")}</bookViews>` : "";
  const wbXml = HEAD + `<workbook xmlns="${SS}" xmlns:r="${R}">` + book.wbPr + book.protection + views + `<sheets>${sheetEls.join("")}</sheets>` +
    (defined.length ? `<definedNames>${defined.join("")}</definedNames>` : "") + (book.calcPr || '<calcPr calcId="191029"/>') + "</workbook>";
  put("workbook", wbPath, wbXml, "xl/workbook.xml");
  foreign.set("xl/workbook.xml", book.foreign);
  delete files[realName(wbRelsPath)];
  files["xl/_rels/workbook.xml.rels"] = relsXml(wbXmlRels);
  files["[Content_Types].xml"] = retypeContent(get("[Content_Types].xml"), parts);
  return {
    files,
    src: { orig: input, parts, foreign, supRaw: book.supRaw, sups: book.sups, xti: book.xti, hiddenRels, keptSheets, sheets: book.sheets, names: book.names, lostFormulas: lost, date1904: book.date1904 },
  };
}

/** [Content_Types].xml with the transcoded parts under their XML names and types. */
function retypeContent(ct: Uint8Array | undefined, parts: Map<string, XlsbPart>): Uint8Array {
  let xml = ct ? strFromU8(ct) : HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
  const binNames = new Set([...parts.values()].map((p) => "/" + p.bin.toLowerCase()));
  xml = xml.replace(/<Override\b[^>]*\/>/g, (m) => {
    const name = /PartName="([^"]*)"/.exec(m)?.[1] ?? "";
    return binNames.has(unXml(name).toLowerCase()) ? "" : m;
  });
  const add = [...parts].map(([path, p]) => `<Override PartName="/${esc(path)}" ContentType="${CT[p.kind][1]}"/>`).join("");
  if (!/<Default\b[^>]*Extension="xml"/i.test(xml)) xml = xml.replace(/<\/Types>/, '<Default Extension="xml" ContentType="application/xml"/></Types>');
  return strToU8(xml.replace(/<\/Types>/, add + "</Types>"));
}

