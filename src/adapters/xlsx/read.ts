import type { Cell, CellKind, CellStyle, Phonetic, Sheet, Workbook } from "../../core/model";
import { colToLetters, ensureCell, firstByLocal, formatNumber, key, noteExtent, numToStr, parseA1Ref, parseXml, parseXmlOpt, parseXmlText, shiftFormula } from "../../core/model";
import { resolvePartPath } from "./package";
import { parseDxfs, readCondFormats } from "./condformat";
import { readCharts } from "./chart-read";
import { readImages } from "./image-read";
import { readShapes, readShapeStyleScheme } from "./shape-read";
import { readSlicers } from "./slicer-read";
import { readXlsxSlicerStyles } from "./slicer-style-read";
import { readTimelines } from "./timeline-read";
import { readSparklines } from "./sparkline-read";
import { readXlsxPivots } from "./pivot-read";
import { isDateFmt, isoToSerial } from "../../core/dates";
import { SHEET_LOCKS, type ProtectionPassword, type SheetLock, type SheetProtection } from "../../core/protection";
import type { ThemeColorRef } from "../../core/theme";
import { readXlsxTheme } from "./theme-read";
import { readSheetControls } from "./control-read";
import { readOleObjects } from "./ole-read";
import { readSheetConnections } from "./connection-read";
import { deferSheet } from "../../core/lazy-sheet";
import { deferRows, ScanFallback, scanSharedStrings, scanSheetData, sheetDataSpan, type RawCell, type RawRow } from "./sheet-rows";
import { strFromU8, strToU8 } from "fflate";
import { readVbaProject, vbaPartOf } from "../../core/vba";
import { readSheetPrintNames, readXlsxPrintSetup } from "./print-read";

/** "A1:D10" (or "A1") -> a 1-based inclusive range, or null. */
function parseRangeRef(ref: string): { r1: number; c1: number; r2: number; c2: number } | null {
  const [a, b] = ref.replace(/\$/g, "").split(":");
  const p1 = parseA1Ref(a ?? "");
  const p2 = b ? parseA1Ref(b) : p1;
  if (!p1 || !p2) return null;
  return { r1: Math.min(p1.row, p2.row), c1: Math.min(p1.col, p2.col), r2: Math.max(p1.row, p2.row), c2: Math.max(p1.col, p2.col) };
}
// ---------------------------------------------------------------------------
// xlsx read: workbook/worksheet parsing, style pools resolution
// ---------------------------------------------------------------------------

/** An OOXML boolean attribute, or undefined when the attribute is absent (= take the default). */
function xmlBool(el: Element, name: string): boolean | undefined {
  const v = el.getAttribute(name);
  if (v == null) return undefined;
  return v === "1" || v === "true";
}

/** The password hash on a (sheet|workbook)Protection element, preserved so a re-save keeps it. */
function readProtectionPassword(el: Element, legacyAttr: string): ProtectionPassword | undefined {
  const pw: ProtectionPassword = {};
  const legacy = el.getAttribute(legacyAttr);
  if (legacy) pw.legacy = legacy;
  const hash = el.getAttribute("hashValue");
  if (hash) {
    pw.hash = hash;
    pw.algorithmName = el.getAttribute("algorithmName") ?? undefined;
    pw.saltValue = el.getAttribute("saltValue") ?? undefined;
    pw.spinCount = el.getAttribute("spinCount") ?? undefined;
  }
  return pw.legacy || pw.hash ? pw : undefined;
}

/** <sheetProtection> -> the model's blocked-action flags. */
function readSheetProtection(el: Element): SheetProtection {
  const locks: Partial<Record<SheetLock, boolean>> = {};
  for (const flag of SHEET_LOCKS) {
    const v = xmlBool(el, flag);
    if (v !== undefined) locks[flag] = v;
  }
  return {
    sheet: xmlBool(el, "sheet") ?? false,
    ...(Object.keys(locks).length ? { locks } : {}),
    ...(readProtectionPassword(el, "password") ? { password: readProtectionPassword(el, "password") } : {}),
  };
}

export interface RichString {
  text: string; // base text (plain <t> and <r> runs)
  phonetic?: Phonetic[]; // <rPh> furigana runs, if any
  runs?: import("../../core/model").TextRun[]; // per-run styling when the string is multi-format
}

// Parse a rich-text container (<si> in sharedStrings or <is> for an inline string) into its
// base text and any phonetic (furigana) runs. rPh runs carry the reading over base[sb..eb);
// they must not be folded into the text (that is the "東京トウキョウ" concatenation bug).
/** Text with Excel's _xHHHH_ escapes resolved: "_x000D_" is a carriage return, "_x005F_" a literal "_". */
export function decodeXstring(text: string): string {
  return text.includes("_x") ? text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16))) : text;
}
const tText = (el: Element | undefined): string => decodeXstring(el?.textContent ?? "");

export function parseRichString(el: Element): RichString {
  let text = "";
  const phonetic: Phonetic[] = [];
  const runs: import("../../core/model").TextRun[] = [];
  let styledRuns = 0;
  for (const ch of Array.from(el.children)) {
    if (ch.localName === "t") { const tx = tText(ch); text += tx; runs.push({ text: tx }); }
    else if (ch.localName === "r") {
      let rtext = "";
      for (const rc of Array.from(ch.children)) if (rc.localName === "t") rtext += tText(rc);
      text += rtext;
      const rPr = Array.from(ch.children).find((x) => x.localName === "rPr");
      const run: import("../../core/model").TextRun = { text: rtext };
      if (rPr) {
        styledRuns++;
        run.own = true;
        const has = (n: string): boolean => { const e = Array.from(rPr.children).find((x) => x.localName === n); return e != null && e.getAttribute("val") !== "0" && e.getAttribute("val") !== "false"; };
        if (has("b")) run.bold = true;
        if (has("i")) run.italic = true;
        if (has("u")) run.underline = true;
        if (has("strike")) run.strike = true;
        const sz = Array.from(rPr.children).find((x) => x.localName === "sz")?.getAttribute("val"); if (sz) run.size = Number(sz);
        const colEl = Array.from(rPr.children).find((x) => x.localName === "color");
        const col = colEl && (argbToCss(colEl.getAttribute("rgb")) ?? undefined); if (col) run.color = col;
        const font = Array.from(rPr.children).find((x) => x.localName === "rFont")?.getAttribute("val"); if (font) run.font = font;
      }
      runs.push(run);
    } else if (ch.localName === "rPh") {
      const rt = Array.from(ch.children).find((x) => x.localName === "t");
      phonetic.push({ sb: Number(ch.getAttribute("sb") || "0"), eb: Number(ch.getAttribute("eb") || "0"), reading: tText(rt) });
    }
  }
  const out: RichString = { text };
  if (phonetic.length) out.phonetic = phonetic;
  // Only carry runs when there is real per-run formatting (a multi-format string).
  if (styledRuns > 0 && runs.length > 1) out.runs = runs;
  return out;
}

export function readSharedStrings(file: Uint8Array | undefined): RichString[] {
  if (!file) return [];
  const items = scanSharedStrings(file);
  if (items) {
    // Rich items are parsed together in one small document of just them.
    const rich = items.filter((x): x is { xml: string } => typeof x !== "string");
    const ns = /<sst\b[^>]*>/.exec(strFromU8(file.subarray(0, 4096)))?.[0].match(/\sxmlns(?::\w+)?\s*=\s*("[^"]*"|'[^']*')/g)?.join("") ?? "";
    const doc = rich.length ? parseXmlOpt(strToU8(`<sst${ns}>${rich.map((x) => x.xml).join("")}</sst>`)) : undefined;
    if (!rich.length || doc) {
      const parsed = doc ? Array.from(doc.getElementsByTagName("si")).map(parseRichString) : [];
      let k = 0;
      if (parsed.length === rich.length) return items.map((x) => (typeof x === "string" ? { text: decodeXstring(x) } : parsed[k++]!));
    }
  }
  const doc = parseXmlOpt(file);
  if (!doc) return [];
  return Array.from(doc.getElementsByTagName("si")).map(parseRichString);
}

export interface XlsxStyles {
  customFmt: Map<number, string>; // numFmtId -> format code (custom, id >= 164)
  xfNumFmtIds: number[]; // cellXfs index (the cell @s) -> numFmtId
  xfStyles: (CellStyle | undefined)[]; // cellXfs index (the cell @s) -> resolved style
  normalFontSize?: number; // <fonts>' first entry, which is the Normal style's font
  normalFontName?: string; // and its family: what every cell that states no font of its own uses
}

// ARGB ("FFRRGGBB" or "RRGGBB") -> CSS "#rrggbb".
// A split pane's offset is in twips (1/20 pt = 1/15 px at 96dpi); walk the line sizes until the
// offset is used up to learn which line the divider sits on.
const DEFAULT_COL_PX = 64;
const DEFAULT_ROW_PX = 20;
function linesForTwips(twips: number, sizePx: (line: number) => number): number {
  let px = twips / 15, n = 0;
  while (px > 0 && n < 16384) { px -= sizePx(n + 1); if (px < 0) break; n++; }
  return n;
}

export function argbToCss(argb: string | null | undefined): string | undefined {
  if (!argb) return undefined;
  const h = argb.length === 8 ? argb.slice(2) : argb;
  return /^[0-9a-fA-F]{6}$/.test(h) ? "#" + h.toLowerCase() : undefined;
}

// Excel tint: negative darkens toward black, positive lightens toward white.
export function applyTint(hex: string, tint: number): string {
  const ch = (i: number) => {
    const c = parseInt(hex.slice(i, i + 2), 16);
    const v = tint < 0 ? c * (1 + tint) : c * (1 - tint) + 255 * tint;
    return Math.max(0, Math.min(255, Math.round(v)))
      .toString(16)
      .padStart(2, "0");
  };
  return "#" + ch(1) + ch(3) + ch(5);
}

export const findByLocal = (doc: Document, local: string): Element | undefined =>
  Array.from(doc.getElementsByTagName("*")).find((e) => e.localName === local);

/** theme1.xml <clrScheme> -> a name->CSS map (accent1, dk1, lt1, ... plus tx1/bg1 aliases), for
    resolving DrawingML <a:schemeClr val="accentN"/> references in charts. */
export function readThemeMap(file: Uint8Array | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  const doc = file ? parseXmlOpt(file) : undefined;
  const scheme = doc && findByLocal(doc, "clrScheme");
  if (scheme) for (const el of Array.from(scheme.children)) {
    const c = el.firstElementChild;
    const css = c && (c.localName === "srgbClr" ? argbToCss(c.getAttribute("val")) : argbToCss(c.getAttribute("lastClr")));
    if (el.localName && css) out[el.localName] = css;
  }
  // Chart schemeClr often uses tx1/bg1/tx2/bg2 aliases for dk1/lt1/dk2/lt2.
  out.tx1 ??= out.dk1; out.bg1 ??= out.lt1; out.tx2 ??= out.dk2; out.bg2 ??= out.lt2;
  return out;
}

// theme1.xml <clrScheme> -> array indexed by a <color theme="N"> index.
export function readTheme(file: Uint8Array | undefined): string[] {
  const fallback = ["#ffffff", "#000000", "#e7e6e6", "#44546a", "#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47", "#0563c1", "#954f72"];
  if (!file) return fallback;
  try {
    const themeDoc = parseXmlOpt(file);
    if (!themeDoc) return [];
    const scheme = findByLocal(themeDoc, "clrScheme");
    if (!scheme) return fallback;
    const byName: Record<string, string> = {};
    for (const el of Array.from(scheme.children)) {
      const c = el.firstElementChild;
      const css = c && (c.localName === "srgbClr" ? argbToCss(c.getAttribute("val")) : argbToCss(c.getAttribute("lastClr")));
      if (el.localName && css) byName[el.localName] = css;
    }
    // theme index order swaps dk/lt 1 and 2 vs the clrScheme element order.
    const order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
    return order.map((nm, i) => byName[nm] ?? fallback[i]!);
  } catch {
    return fallback;
  }
}

// Resolve a <color> element (rgb, or theme + tint) to a CSS colour.
export function resolveColor(el: Element | undefined, theme: string[]): string | undefined {
  if (!el) return undefined;
  const rgb = el.getAttribute("rgb");
  if (rgb) return argbToCss(rgb);
  const t = el.getAttribute("theme");
  if (t != null) {
    const base = theme[Number(t)] ?? "#000000";
    const tint = Number(el.getAttribute("tint") || "0");
    return tint ? applyTint(base, tint) : base;
  }
  return undefined;
}

/** The theme reference a <color> element carries, if it is a theme colour rather than a literal. */
export function themeRefOf(el: Element | undefined): ThemeColorRef | undefined {
  const t = el?.getAttribute("theme");
  if (t == null || el?.getAttribute("rgb")) return undefined;
  const index = Number(t);
  if (!Number.isFinite(index)) return undefined;
  const tint = Number(el!.getAttribute("tint") || "0");
  return tint ? { index, tint } : { index };
}

/** The maximum digit width, in px at 96dpi, of the workbook's normal font at `pt`. Calibri 11
    gives Excel's familiar 7; a workbook whose Normal style is 14pt gets 9, and its columns are
    that much wider, so the number cannot be hardcoded. */
export const maxDigitWidth = (pt: number | undefined): number =>
  Math.max(1, Math.round(((pt || 11) * 4) / 3 / 2));

/** ECMA-376's character-units to pixels. `mdw` is the normal font's maximum digit width. */
export const colWidthToPx = (width: number, mdw = 7): number =>
  Math.trunc(((256 * width + Math.trunc(128 / mdw)) / 256) * mdw);

export function readXlsxStyles(doc: Document | undefined, theme: string[]): XlsxStyles {
  const customFmt = new Map<number, string>();
  const xfNumFmtIds: number[] = [];
  const xfStyles: (CellStyle | undefined)[] = [];
  if (!doc) return { customFmt, xfNumFmtIds, xfStyles };
  for (const nf of Array.from(doc.getElementsByTagName("numFmt"))) {
    const id = Number(nf.getAttribute("numFmtId"));
    const code = nf.getAttribute("formatCode");
    if (Number.isFinite(id) && code != null) customFmt.set(id, code);
  }

  const pool = (local: string) => {
    const parent = firstByLocal(doc.documentElement, local);
    return parent ? Array.from(parent.children).filter((e) => e.localName === local.replace(/s$/, "")) : [];
  };
  const fonts = pool("fonts").map((f) => ({
    bold: !!firstByLocal(f, "b"),
    italic: !!firstByLocal(f, "i"),
    underline: !!firstByLocal(f, "u"),
    // <u val="double"/> etc.; xlsx has no dotted/dashed, so only double is a distinct flavour.
    underlineStyle: firstByLocal(f, "u") && /double/i.test(firstByLocal(f, "u")!.getAttribute("val") || "single") ? "double" : undefined,
    strike: !!firstByLocal(f, "strike"),
    size: Number(firstByLocal(f, "sz")?.getAttribute("val")) || undefined,
    name: firstByLocal(f, "name")?.getAttribute("val") || undefined,
    color: resolveColor(firstByLocal(f, "color"), theme),
    colorRef: themeRefOf(firstByLocal(f, "color")),
    // <scheme val="minor"/> means "the theme's body font"; the <name> beside it is only a cache.
    scheme: firstByLocal(f, "scheme")?.getAttribute("val") as "major" | "minor" | undefined,
  }));
  const fills = pool("fills").map((fl) => {
    const pat = firstByLocal(fl, "patternFill");
    if (pat?.getAttribute("patternType") !== "solid") return undefined;
    const fg = firstByLocal(pat, "fgColor");
    return { css: resolveColor(fg, theme), ref: themeRefOf(fg) };
  });
  const borders = pool("borders").map((bd) => {
    const side = (name: string): { css?: string; ref?: ThemeColorRef } => {
      const s = firstByLocal(bd, name);
      if (!s?.getAttribute("style")) return {};
      const c = firstByLocal(s, "color");
      return { css: resolveColor(c, theme) ?? "#444", ref: themeRefOf(c) };
    };
    const b = { top: side("top"), right: side("right"), bottom: side("bottom"), left: side("left") };
    return b.top.css || b.right.css || b.bottom.css || b.left.css ? b : undefined;
  });

  // The cell @s indexes <cellXfs>, not <cellStyleXfs>; read that list specifically.
  const cellXfs = doc.getElementsByTagName("cellXfs")[0];
  if (cellXfs) {
    for (const xf of Array.from(cellXfs.children)) {
      if (xf.localName !== "xf") continue;
      xfNumFmtIds.push(Number(xf.getAttribute("numFmtId") || "0"));
      const st: CellStyle = {};
      const font = fonts[Number(xf.getAttribute("fontId") || "0")];
      if (font) {
        if (font.bold) st.bold = true;
        if (font.italic) st.italic = true;
        if (font.underline) st.underline = true;
        if (font.underlineStyle) st.underlineStyle = font.underlineStyle;
        if (font.strike) st.strike = true;
        // Size/name only when they differ from the default font, so plain cells
        // keep an undefined cellStyle and the grid's own defaults.
        if (font.size && font.size !== fonts[0]?.size) st.fontSize = font.size;
        if (font.name && font.name !== fonts[0]?.name) st.fontFamily = font.name;
        if (font.color) st.color = font.color;
        if (font.colorRef) st.colorRef = font.colorRef;
        if (font.scheme === "major" || font.scheme === "minor") st.fontScheme = font.scheme;
      }
      const fill = fills[Number(xf.getAttribute("fillId") || "0")];
      if (fill?.css) st.bg = fill.css;
      if (fill?.ref) st.bgRef = fill.ref;
      const border = borders[Number(xf.getAttribute("borderId") || "0")];
      if (border) {
        st.borders = { top: border.top.css, right: border.right.css, bottom: border.bottom.css, left: border.left.css };
        const refs: NonNullable<CellStyle["borderRefs"]> = {};
        for (const side of ["top", "right", "bottom", "left"] as const) if (border[side].ref) refs[side] = border[side].ref;
        if (Object.keys(refs).length) st.borderRefs = refs;
      }
      const alignEl = firstByLocal(xf, "alignment");
      const align = alignEl?.getAttribute("horizontal");
      if (align === "center" || align === "right" || align === "left") st.align = align;
      const valign = alignEl?.getAttribute("vertical");
      if (valign === "top" || valign === "bottom") st.valign = valign;
      else if (valign === "center") st.valign = "middle";
      const wrap = alignEl?.getAttribute("wrapText");
      if (wrap === "1" || wrap === "true") st.wrap = true;
      const rot = Number(alignEl?.getAttribute("textRotation") ?? "0");
      if (Number.isFinite(rot) && rot > 0 && rot <= 255) st.rot = rot;
      // Cell protection: both default to locked / not hidden, so only the explicit opt-outs matter.
      const protEl = firstByLocal(xf, "protection");
      if (protEl) {
        const locked = protEl.getAttribute("locked");
        if (locked === "0" || locked === "false") st.unlocked = true;
        const hidden = protEl.getAttribute("hidden");
        if (hidden === "1" || hidden === "true") st.formulaHidden = true;
      }
      xfStyles.push(Object.keys(st).length ? st : undefined);
    }
  }
  return { customFmt, xfNumFmtIds, xfStyles, normalFontSize: fonts[0]?.size, normalFontName: fonts[0]?.name };
}

/** Resolve a cell's number format (code or built-in id), or undefined for General. */
export function resolveXlsxFmt(styles: XlsxStyles, s: string | undefined): string | number | undefined {
  if (s == null) return undefined;
  const numFmtId = styles.xfNumFmtIds[Number(s)];
  if (numFmtId == null || numFmtId === 0) return undefined; // 0 = General
  const custom = styles.customFmt.get(numFmtId);
  if (custom != null) return custom === "General" ? undefined : custom;
  return numFmtId; // built-in id; SSF resolves it
}

export function readXlsx(files: Record<string, Uint8Array>, opts: { lazySheets?: boolean } = {}): Workbook {
  const wb: Workbook = { kind: "xlsx", sheets: [], files };
  const wbXml = files["xl/workbook.xml"];
  if (!wbXml) throw new Error("not an .xlsx: xl/workbook.xml missing");
  const wbDoc = parseXml(wbXml);
  // Workbook-level defined names: <definedNames><definedName name="X">Sheet1!$A$1:$A$10<...
  // Skip sheet-scoped names (localSheetId) and function/print built-ins; recalc reads the map.
  const definedNames = new Map<string, string>();
  const sheetTabs = Array.from(wbDoc.getElementsByTagName("sheet")).map((el) => el.getAttribute("name") ?? "");
  for (const dn of Array.from(wbDoc.getElementsByTagName("definedName"))) {
    const name = dn.getAttribute("name");
    const target = dn.textContent?.trim();
    if (!name || !target || name.startsWith("_xlnm")) continue;
    const local = dn.getAttribute("localSheetId");
    if (local == null) definedNames.set(name, target);
    else if (sheetTabs[Number(local)] != null) (wb.localNames ??= []).push({ name, sheet: sheetTabs[Number(local)]!, ref: target });
  }
  if (definedNames.size) wb.definedNames = definedNames;
  // <workbookProtection lockStructure="1" lockWindows="1"/>: the sheet set / window layout is locked.
  const wbProt = wbDoc.getElementsByTagName("workbookProtection")[0];
  if (wbProt) {
    const structure = xmlBool(wbProt, "lockStructure");
    const windows = xmlBool(wbProt, "lockWindows");
    const password = readProtectionPassword(wbProt, "workbookPassword");
    if (structure || windows || password) wb.protection = { ...(structure ? { structure } : {}), ...(windows ? { windows } : {}), ...(password ? { password } : {}) };
  }
  const rels = new Map<string, string>();
  const relTypes = new Map<string, string>();
  const relsFile = files["xl/_rels/workbook.xml.rels"];
  const relsDoc = relsFile ? parseXmlOpt(relsFile) : undefined;
  if (relsDoc) {
    for (const r of Array.from(relsDoc.getElementsByTagName("Relationship"))) {
      const id = r.getAttribute("Id");
      const target = r.getAttribute("Target");
      if (id && target) rels.set(id, target);
      if (id) relTypes.set(id, r.getAttribute("Type") ?? "");
    }
  }
  const shared = readSharedStrings(files["xl/sharedStrings.xml"]);
  const theme = readTheme(files["xl/theme/theme1.xml"]);
  const themeMap = readThemeMap(files["xl/theme/theme1.xml"]);
  const shapeStyles = readShapeStyleScheme(files["xl/theme/theme1.xml"]);
  wb.stylesDoc = files["xl/styles.xml"] ? parseXmlOpt(files["xl/styles.xml"]) : undefined;
  const styles = readXlsxStyles(wb.stylesDoc, theme);
  const dxfs = parseDxfs(wb.stylesDoc, theme);
  const mdw = maxDigitWidth(styles.normalFontSize);
  // <workbookView activeTab="1">: the sheet the author left the file on.
  const view = wbDoc.getElementsByTagName("workbookView")[0];
  const activeTab = Number(view?.getAttribute("activeTab") ?? NaN);
  if (Number.isFinite(activeTab) && activeTab > 0) wb.activeSheet = activeTab;
  // The Normal style's font is what every cell that names none is set in. Rendering those in the
  // UI's own face instead sizes the text against columns the file measured for a different font.
  if (styles.normalFontName) wb.defaultFontName = styles.normalFontName;

  const ctx: SheetContext = { files, shared, styles, dxfs, theme, themeMap, shapeStyles, mdw };
  let n = 0;
  for (const sheetEl of Array.from(wbDoc.getElementsByTagName("sheet"))) {
    n++;
    const name = sheetEl.getAttribute("name") ?? `Sheet${n}`;
    const rid = sheetEl.getAttribute("r:id") ?? sheetEl.getAttributeNS(
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "id",
    );
    let target = (rid && rels.get(rid)) || `worksheets/sheet${n}.xml`;
    const path = resolvePartPath("xl/", target);
    const wsFile = files[path];
    // <sheet state="hidden"|"veryHidden">: a tab the workbook does not show.
    const state = (sheetEl.getAttribute("state") ?? "").toLowerCase();
    const sheet: Sheet = { name, cells: new Map(), maxRow: 0, maxCol: 0, path };
    if (state === "hidden") sheet.visibility = "hidden";
    else if (state === "veryhidden") sheet.visibility = "veryHidden";
    // A chart or dialog sheet, or a tab whose part is missing, has no cells a save could keep.
    const relType = (rid && relTypes.get(rid)) || "";
    if (!wsFile || /\/(?:chartsheet|dialogsheet)$/.test(relType)) sheet.noCells = true;
    // An Excel 4.0 macro sheet (<xm:macrosheet>): its cells show, read-only and never evaluated.
    else if (/\/xl(?:Intl)?Macrosheet$/i.test(relType)) {
      sheet.macroSheet = true;
      if (/Intl/i.test(relType)) sheet.macroIntl = true;
    }
    const index = n - 1;
    const load = (): void => {
      if (wsFile) loadXlsxSheetPart(sheet, wsFile, ctx);
      readSheetControls(sheet, files); // form controls: the worksheet <controls>, ctrlProps and the VML
      readOleObjects(sheet, files); // embedded objects, drawn as their preview pictures
      readSheetConnections(sheet, index, files); // external data ranges sheetedit keeps but does not refresh
      readSheetPrintNames(sheet, index, wbDoc); // after the sheet's own print setup, which the names extend
    };
    if (opts.lazySheets && wsFile) {
      readSheetTab(sheet, wsFile, theme);
      deferSheet(wb, sheet, load, () => mayHoldUncomputed(wsFile));
    } else {
      load();
    }
    wb.sheets.push(sheet);
  }
  readXlsxPivots(wb, files);
  readSlicers(wb, files); // after pivots: a slicer borrows its pivot cache to label items
  // Macros: read the source so it can be shown. The part itself is never rewritten.
  const vbaBin = vbaPartOf(files);
  if (vbaBin) wb.vba = readVbaProject(vbaBin);
  wb.theme = readXlsxTheme(files["xl/theme/theme1.xml"]);
  wb.themeStyles = styles.xfStyles; // the resolved pool, so a theme switch can re-resolve it
  readXlsxSlicerStyles(wb, files, theme); // user-defined slicer styles, so the overlay can colour by name
  readTimelines(wb, files);
  return wb;
}

interface SheetContext {
  files: Record<string, Uint8Array>;
  shared: RichString[];
  styles: XlsxStyles;
  dxfs: ReturnType<typeof parseDxfs>;
  theme: string[];
  themeMap: ReturnType<typeof readThemeMap>;
  shapeStyles: ReturnType<typeof readShapeStyleScheme>;
  mdw: number;
}

/** Fill a sheet from its worksheet part: the rows by a byte scan, the rest of the part as a DOM. */
function loadXlsxSheetPart(sheet: Sheet, bytes: Uint8Array, ctx: SheetContext): void {
  // The root tag: its prefix (the Open XML SDK writes x:worksheet) and namespace declarations.
  const head = strFromU8(bytes.subarray(0, Math.min(bytes.length, 16384))).replace(/<\?[^]*?\?>|<!--[^]*?-->/g, (m) => " ".repeat(m.length));
  const root = /<([A-Za-z_][\w.-]*)(?::([A-Za-z_][\w.-]*))?\b[^>]*>/.exec(head);
  const prefix = root?.[2] ? root[1]! : "";
  const decls = root?.[0].match(/\sxmlns(?::[\w.-]+)?\s*=\s*("[^"]*"|'[^']*')/g)?.join("") ?? "";
  const span = root && (!prefix || root[2] === "worksheet") ? sheetDataSpan(bytes, prefix) : null;
  if (span) {
    const rows: ScannedRows = { attrs: [], r: [], start: [], end: [], implicit: [] };
    const acc = sharedFormulas();
    try {
      scanSheetData(bytes, span.inner, span.close, (row, start, end) => {
        rows.attrs.push({ ...row });
        rows.r.push(row.r);
        rows.start.push(start);
        rows.end.push(end);
        if (row.implicit) rows.implicit.push(row.r);
      }, (raw) => addCell(sheet, raw, raw.hasIs ? inlineRich(raw.isXml, decls) : undefined, undefined, ctx.shared, ctx.styles, acc), prefix);
    } catch (e) {
      if (!(e instanceof ScanFallback)) throw e;
      sheet.cells = new Map();
      sheet.maxRow = sheet.maxCol = 0;
      loadXlsxSheet(sheet, parseXml(bytes), ctx);
      return;
    }
    const doc = parseXmlText(strFromU8(bytes.subarray(0, span.inner)) + strFromU8(bytes.subarray(span.close)));
    // A prefixed root the DOM reader could not strip reads as before; for one it did, the rows
    // drop the prefix as they leave the part, so a save never mixes prefixed and unprefixed names.
    if (prefix && doc.documentElement.prefix) {
      sheet.cells = new Map();
      sheet.maxRow = sheet.maxCol = 0;
      loadXlsxSheet(sheet, parseXml(bytes), ctx);
      return;
    }
    acc.resolve();
    loadXlsxSheet(sheet, doc, ctx, rows);
    deferRows(sheet, bytes, rows, doc.documentElement, prefix);
    return;
  }
  loadXlsxSheet(sheet, parseXml(bytes), ctx);
}

interface ScannedRows { attrs: RawRow[]; r: number[]; start: number[]; end: number[]; implicit: number[] }

/** Fill a sheet from its parsed worksheet part. With `scanned`, the cells are already read. */
function loadXlsxSheet(sheet: Sheet, doc: Document, ctx: SheetContext, scanned?: ScannedRows): void {
  const { files, shared, styles, dxfs, theme, themeMap, shapeStyles, mdw } = ctx;
  const path = sheet.path!;
  const sheetData = doc.getElementsByTagName("sheetData")[0];
  sheet.doc = doc;
  sheet.sheetData = sheetData;
  // <sheetFormatPr>: what a row/column with no size of its own measures. Ignoring it left
  // every unsized row at the grid's own height, which drifts anchored objects down the sheet.
  const fmtPr = doc.getElementsByTagName("sheetFormatPr")[0];
  const defHt = Number(fmtPr?.getAttribute("defaultRowHeight") || "0");
  if (defHt > 0) sheet.defaultRowHeight = Math.round((defHt * 4) / 3);
  const defW = Number(fmtPr?.getAttribute("defaultColWidth") || "0");
  if (defW > 0) sheet.defaultColWidth = colWidthToPx(defW, mdw);
  // Column widths: <cols><col min max width/></cols>. The width is in CHARACTER units, and
  // ECMA-376 gives the conversion exactly: truncate(((256*width + truncate(128/MDW))/256)*MDW),
  // where MDW is the NORMAL STYLE FONT's maximum digit width, not a constant: a workbook set
  // in Calibri 14 has MDW 9, and hardcoding Calibri 11's 7 ran its every column ~28% narrow.
  // That compounds across a sheet, since an anchored object's position is the sum of the
  // widths to its left, so a wrong MDW pulls every control out of place.
  sheet.maxDigitWidth = mdw;
  const colsEl = doc.getElementsByTagName("cols")[0];
  if (colsEl) {
    const cw = new Map<number, number>();
    const hiddenCols = new Set<number>();
    const colOutline = new Map<number, number>();
    const colCollapsed = new Set<number>();
    for (const col of Array.from(colsEl.children)) {
      if (col.localName !== "col") continue;
      const min = Number(col.getAttribute("min") || "0");
      const max = Number(col.getAttribute("max") || "0");
      const width = Number(col.getAttribute("width") || "0");
      if (!min) continue;
      const last = Math.min(max || min, min + 1000);
      const hidden = col.getAttribute("hidden") === "1" || col.getAttribute("hidden") === "true";
      const level = Number(col.getAttribute("outlineLevel") || "0");
      const collapsed = col.getAttribute("collapsed") === "1" || col.getAttribute("collapsed") === "true";
      for (let c = min; c <= last; c++) {
        if (width) cw.set(c, colWidthToPx(width, mdw));
        if (hidden) hiddenCols.add(c);
        if (level > 0) colOutline.set(c, level);
        if (collapsed) colCollapsed.add(c);
      }
    }
    if (cw.size) sheet.colWidths = cw;
    if (hiddenCols.size) sheet.hiddenCols = hiddenCols;
    if (colOutline.size) sheet.colOutline = colOutline;
    if (colCollapsed.size) sheet.colCollapsed = colCollapsed;
  }
  // Row heights: <row r ht customHeight hidden/>. ht is in points; convert to px (~4/3 px/pt).
  if (sheetData) {
    const rh = new Map<number, number>();
    const autoRows = new Set<number>();
    const hiddenRows = new Set<number>();
    const rowOutline = new Map<number, number>();
    const rowCollapsed = new Set<number>();
    const rowAttrs: RawRow[] = scanned?.attrs.filter((a) => a.explicit) ?? Array.from(sheetData.children)
      .filter((el) => el.localName === "row")
      .map((el) => ({ r: Number(el.getAttribute("r") || "0"), explicit: true, implicit: false, ht: el.getAttribute("ht"), customHeight: el.getAttribute("customHeight"), hidden: el.getAttribute("hidden"), outlineLevel: el.getAttribute("outlineLevel"), collapsed: el.getAttribute("collapsed") }));
    for (const a of rowAttrs) {
      const r = a.r;
      if (!r) continue;
      const ht = Number(a.ht || "0");
      if (ht) rh.set(r, Math.round((ht * 4) / 3));
      if (ht && !/^(1|true)$/.test(a.customHeight ?? "")) autoRows.add(r);
      if (a.hidden === "1" || a.hidden === "true") hiddenRows.add(r);
      const level = Number(a.outlineLevel || "0");
      if (level > 0) rowOutline.set(r, level);
      if (a.collapsed === "1" || a.collapsed === "true") rowCollapsed.add(r);
    }
    if (rh.size) sheet.rowHeights = rh;
    if (autoRows.size) sheet.autoRows = autoRows;
    if (hiddenRows.size) sheet.hiddenRows = hiddenRows;
    if (rowOutline.size) sheet.rowOutline = rowOutline;
    if (rowCollapsed.size) sheet.rowCollapsed = rowCollapsed;
  }
  // <sheetPr codeName>: the name a sheet goes by in VBA, which is what its event module is
  // called. Excel keeps it stable when the visible tab is renamed, so it cannot be derived.
  const sheetPrEl = doc.getElementsByTagName("sheetPr")[0];
  const codeName = sheetPrEl?.getAttribute("codeName");
  if (codeName) sheet.codeName = codeName;
  // <sheetPr><outlinePr summaryBelow summaryRight/>: which side of a group its summary sits on.
  const outlinePr = doc.getElementsByTagName("outlinePr")[0];
  if (outlinePr) {
    const flag = (n: string): boolean => { const v = outlinePr.getAttribute(n); return v == null || v === "1" || v === "true"; };
    sheet.summaryBelow = flag("summaryBelow");
    sheet.summaryRight = flag("summaryRight");
  }
  // Autofilter range: <autoFilter ref="A1:D10"/>.
  const afEl = doc.getElementsByTagName("autoFilter")[0];
  const afRef = afEl?.getAttribute("ref");
  if (afRef) {
    const rng = parseRangeRef(afRef);
    if (rng) sheet.autoFilter = rng;
  }
  readXlsxPrintSetup(sheet, doc);
  // Sheet protection: <sheetProtection sheet="1" .../>. Every boolean attribute names an action
  // that is BLOCKED, and each has its own default, so only the stated ones are recorded.
  const spEl = doc.getElementsByTagName("sheetProtection")[0];
  if (spEl) sheet.protection = readSheetProtection(spEl);
  // <sheetView showGridLines="0">: the author laid this sheet out as a document rather than a
  // grid, so only the borders the cells carry are meant to be drawn.
  const viewEl = doc.getElementsByTagName("sheetView")[0];
  if (viewEl && xmlBool(viewEl, "showGridLines") === false) sheet.hideGridLines = true;
  // <sheetPr><tabColor rgb="FFFFFF00"/>: a coloured tab is how a workbook flags one sheet
  // among many, so it has to survive the trip to the tab strip.
  const tabEl = doc.getElementsByTagName("tabColor")[0];
  const tabCss = resolveColor(tabEl, theme);
  if (tabCss) sheet.tabColor = tabCss;
  // Frozen panes: <sheetView><pane xSplit ySplit state="frozen"/></sheetView>.
  // xSplit / ySplit are the counts of frozen leading columns / rows.
  const pane = doc.getElementsByTagName("pane")[0];
  if (pane) {
    const state = pane.getAttribute("state");
    if (state === "frozen" || state === "frozenSplit") {
      const rows = Math.max(0, Math.floor(Number(pane.getAttribute("ySplit") || "0")));
      const cols = Math.max(0, Math.floor(Number(pane.getAttribute("xSplit") || "0")));
      if (rows > 0 || cols > 0) sheet.freeze = { rows, cols };
    } else if (state === "split" || state == null) {
      // A draggable split measures xSplit / ySplit in TWIPS (1/20 pt), not in line counts, so
      // the boundary is the line the offset falls on. topLeftCell names it directly when the
      // bottom-right pane is not scrolled; scrolled, it lies past the boundary, so take the nearer.
      const x = Number(pane.getAttribute("xSplit") || "0");
      const y = Number(pane.getAttribute("ySplit") || "0");
      if (x > 0 || y > 0) {
        const tl = pane.getAttribute("topLeftCell");
        const at = tl ? parseA1Ref(tl) : null;
        const byX = x > 0 ? linesForTwips(x, (c) => (sheet.colWidths?.get(c) ?? sheet.defaultColWidth ?? DEFAULT_COL_PX)) : 0;
        const byY = y > 0 ? linesForTwips(y, (r) => (sheet.rowHeights?.get(r) ?? sheet.defaultRowHeight ?? DEFAULT_ROW_PX)) : 0;
        const cols = at ? Math.min(at.col - 1, byX) : byX;
        const rows = at ? Math.min(at.row - 1, byY) : byY;
        if (rows > 0 || cols > 0) { sheet.freeze = { rows: Math.max(0, rows), cols: Math.max(0, cols) }; sheet.paneSplit = true; }
      }
    }
  }
  // Merged ranges: <mergeCells><mergeCell ref="B1:C1"/></mergeCells>.
  const mergeEls = doc.getElementsByTagName("mergeCell");
  if (mergeEls.length) {
    const merges: { r1: number; c1: number; r2: number; c2: number }[] = [];
    for (const m of Array.from(mergeEls)) {
      const ref = m.getAttribute("ref");
      const [a, b] = (ref ?? "").split(":");
      const p1 = a ? parseA1Ref(a) : null;
      const p2 = b ? parseA1Ref(b) : null;
      if (p1 && p2) merges.push({ r1: p1.row, c1: p1.col, r2: p2.row, c2: p2.col });
    }
    if (merges.length) sheet.merges = merges;
  }
  if (sheetData && !scanned) readSheetData(sheet, sheetData, shared, styles);
  readHyperlinks(sheet, doc, files, path);
  readDataValidations(sheet, doc);
  readCondFormats(sheet, doc, dxfs, theme);
  readComments(sheet, files, path);
  readCharts(sheet, files, path, themeMap);
  readImages(sheet, files, path);
  readShapes(sheet, files, path, themeMap, shapeStyles);
  readSparklines(sheet, doc);
}

/** The tab colour, read from the head of an unparsed worksheet so the tab strip parses nothing. */
function readSheetTab(sheet: Sheet, bytes: Uint8Array, theme: string[]): void {
  const head = new TextDecoder().decode(bytes.subarray(0, 4096));
  const pr = /<sheetPr\b[^>]*\/>|<sheetPr\b[^>]*>[\s\S]*?<\/sheetPr>/.exec(head)?.[0];
  const tab = pr && /<tabColor\b[^>]*\/>/.exec(pr)?.[0];
  if (!tab) return;
  const css = resolveColor(new DOMParser().parseFromString(tab, "application/xml").documentElement, theme);
  if (css) sheet.tabColor = css;
}

/** Whether a worksheet may hold a formula stored without its result. A false alarm costs only a recalc. */
export function mayHoldUncomputed(bytes: Uint8Array): boolean {
  const xml = new TextDecoder().decode(bytes);
  // Compact unprefixed XML, what nearly every producer writes, is searched with plain strings:
  // the regular expressions below cost several times more on a large sheet.
  const compact = xml.includes("<c ") && !["\n</c>", " </c>", "\t</c>", "\r</c>"].some((s) => xml.includes(s));
  // A formula closed straight by its cell, with no <v> at all.
  if (compact) {
    if (xml.includes("</f></c>")) return true;
    for (let i = xml.indexOf("/></c>"); i >= 0; i = xml.indexOf("/></c>", i + 1)) {
      const tag = xml.lastIndexOf("<", i);
      if (xml.startsWith("<f ", tag) || xml.startsWith("<f/", tag)) return true;
    }
  } else if (/(?:<\/(?:\w+:)?f>|<(?:\w+:)?f\b[^>]*\/>)\s*<\/(?:\w+:)?c>/.test(xml)) return true;
  // An empty <v> is a placeholder only on a number cell: on t="str" it is the computed "".
  const empty = compact ? /<v ?\/>|<v><\/v>/g : /<(?:\w+:)?v\s*\/>|<(?:\w+:)?v>\s*<\/(?:\w+:)?v>/g;
  for (let m = empty.exec(xml); m; m = empty.exec(xml)) {
    const open = Math.max(xml.lastIndexOf("<c ", m.index), xml.lastIndexOf(":c ", m.index));
    if (open < 0) return true;
    const cell = xml.slice(open, m.index);
    const type = /^[^>]*\st="([^"]*)"/.exec(cell)?.[1];
    if ((!type || type === "n") && /<(?:\w+:)?f[\s>/]/.test(cell)) return true;
  }
  return false;
}

/** Read the worksheet's <hyperlinks> and attach a link to each cell in every referenced range.
    External targets resolve through the sheet's rels; internal ones use the location attribute. */
function readHyperlinks(sheet: Sheet, doc: Document, files: Record<string, Uint8Array>, path: string): void {
  const links = doc.getElementsByTagName("hyperlink");
  if (!links.length) return;
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
  const relsDoc = files[relsPath] ? parseXmlOpt(files[relsPath]) : undefined;
  const url = new Map<string, string>();
  if (relsDoc)
    for (const r of Array.from(relsDoc.getElementsByTagName("Relationship"))) {
      const id = r.getAttribute("Id");
      const tgt = r.getAttribute("Target");
      if (id && tgt) url.set(id, tgt);
    }
  for (const h of Array.from(links)) {
    const ref = h.getAttribute("ref");
    if (!ref) continue;
    const rid = h.getAttribute("r:id") ?? h.getAttributeNS(REL, "id");
    const location = h.getAttribute("location");
    const tip = h.getAttribute("tooltip") ?? undefined;
    let href: string | undefined;
    let internal = false;
    if (rid && url.has(rid)) {
      href = url.get(rid)!;
      if (location) href += `#${location}`;
    } else if (location) {
      href = location;
      internal = true;
    }
    if (!href) continue;
    const [a, b] = ref.split(":");
    const p1 = parseA1Ref(a ?? "");
    const p2 = b ? parseA1Ref(b) : p1;
    if (!p1 || !p2) continue;
    for (let r = p1.row; r <= p2.row; r++)
      for (let c = p1.col; c <= p2.col; c++) ensureCell(sheet, r, c).link = { href, internal, tip };
  }
}

/** Read <dataValidation> entries into sheet.validations: list dropdowns plus the constraint types
    (whole / decimal / date / time / textLength / custom), so all drive the grid's invalid outline. */
function readDataValidations(sheet: Sheet, doc: Document): void {
  const dvs = doc.getElementsByTagName("dataValidation");
  if (!dvs.length) return;
  const KNOWN = new Set(["list", "whole", "decimal", "date", "time", "textLength", "custom"]);
  const out: NonNullable<Sheet["validations"]> = [];
  for (const dv of Array.from(dvs)) {
    const type = (dv.getAttribute("type") || "list") as NonNullable<import("../../core/model").DataValidation["type"]>;
    if (!KNOWN.has(type)) continue;
    const sqref = dv.getAttribute("sqref") || (dv.getAttributeNS("http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", "sqref") ?? "");
    if (!sqref) continue;
    const allowBlank = dv.getAttribute("allowBlank") === "1" || dv.getAttribute("allowBlank") === "true";
    const f1 = firstByLocal(dv, "formula1")?.textContent?.trim() ?? "";
    const f2 = firstByLocal(dv, "formula2")?.textContent?.trim() ?? "";
    const ranges: { r1: number; c1: number; r2: number; c2: number }[] = [];
    for (const range of sqref.split(/\s+/)) {
      const [a, b] = range.split(":");
      const p1 = parseA1Ref(a ?? "");
      const p2 = b ? parseA1Ref(b) : p1;
      if (p1 && p2) ranges.push({ r1: p1.row, c1: p1.col, r2: p2.row, c2: p2.col });
    }
    if (!ranges.length) continue;
    // The rule's own words: what it says when it refuses input, and what it offers on select.
    const msgs = {
      errorTitle: dv.getAttribute("errorTitle") || undefined,
      errorMessage: dv.getAttribute("error") || undefined,
      errorStyle: dv.getAttribute("errorStyle") || undefined,
      promptTitle: dv.getAttribute("promptTitle") || undefined,
      promptMessage: dv.getAttribute("prompt") || undefined,
    };
    if (type === "list") {
      let values: string[] | undefined, rangeRef: string | undefined;
      if (f1.startsWith('"') && f1.endsWith('"')) values = f1.slice(1, -1).split(",").map((s) => s.trim());
      else if (f1) rangeRef = f1;
      else continue;
      out.push({ ranges, values, rangeRef, allowBlank, type: "list", ...msgs });
    } else {
      out.push({ ranges, allowBlank, type, operator: (dv.getAttribute("operator") || undefined) as import("../../core/model").DataValidation["operator"], formula1: f1 || undefined, formula2: f2 || undefined, ...msgs });
    }
  }
  if (out.length) sheet.validations = out;
}

/** Read legacy comments (comments*.xml) and threaded comments for a sheet, attaching each to its
    cell. Both parts are referenced from the sheet's rels; threaded-comment authors resolve
    through xl/persons/*.xml. The comment parts round-trip untouched; this only reads them. */
function readComments(sheet: Sheet, files: Record<string, Uint8Array>, path: string): void {
  const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
  const relsDoc = files[relsPath] ? parseXmlOpt(files[relsPath]) : undefined;
  if (!relsDoc) return;
  const resolve = (tgt: string): string => {
    if (tgt.startsWith("/")) return tgt.slice(1);
    const parts: string[] = [];
    for (const seg of `xl/worksheets/${tgt}`.split("/")) { if (seg === "..") parts.pop(); else if (seg !== ".") parts.push(seg); }
    return parts.join("/");
  };
  const targets = new Set<string>();
  for (const r of Array.from(relsDoc.getElementsByTagName("Relationship"))) {
    const tgt = r.getAttribute("Target") ?? "";
    if (/comments\d*\.xml$/i.test(tgt) || /threadedComment/i.test(tgt)) targets.add(resolve(tgt));
  }
  if (!targets.size) return;
  const allByLocal = (root: Element | Document, local: string): Element[] =>
    Array.from(root.getElementsByTagName("*")).filter((e) => e.localName === local);
  // Persons map (threaded-comment authors).
  const persons = new Map<string, string>();
  for (const [fp, data] of Object.entries(files))
    if (/^xl\/persons\/.*\.xml$/i.test(fp)) { const pd = parseXmlOpt(data); if (pd) for (const p of allByLocal(pd, "person")) { const id = p.getAttribute("id"); if (id) persons.set(id, p.getAttribute("displayName") ?? ""); } }
  const add = (ref: string, author: string | undefined, text: string): void => {
    const p = parseA1Ref(ref);
    if (!p || !text) return;
    const cell = ensureCell(sheet, p.row, p.col);
    (cell.comments ??= []).push({ author: author || undefined, text });
  };
  for (const cp of targets) {
    const data = files[cp];
    const cd = data ? parseXmlOpt(data) : undefined;
    if (!cd) continue;
    if (allByLocal(cd, "commentList").length) {
      const authors = allByLocal(cd, "author").map((a) => a.textContent ?? "");
      for (const cm of allByLocal(cd, "comment")) {
        const ref = cm.getAttribute("ref");
        if (!ref) continue;
        const text = allByLocal(cm, "t").map((t) => t.textContent ?? "").join("").trim();
        add(ref, authors[Number(cm.getAttribute("authorId") || "0")], text);
      }
    } else {
      for (const tc of allByLocal(cd, "threadedComment")) {
        const ref = tc.getAttribute("ref");
        if (!ref) continue;
        const text = (allByLocal(tc, "text")[0]?.textContent ?? "").trim();
        add(ref, persons.get(tc.getAttribute("personId") ?? ""), text);
      }
    }
  }
}

export function readSheetData(sheet: Sheet, sheetData: Element, shared: RichString[], styles: XlsxStyles): void {
  const acc = sharedFormulas();
  const raw: RawCell = { row: 0, col: 0, t: null, s: null, cm: false, hasF: false, fText: "", fT: null, fRef: null, fSi: null, hasV: false, vText: "", hasIs: false, isXml: "" };
  let prevRow = 0;
  for (const rowEl of Array.from(sheetData.getElementsByTagName("row"))) {
    const rAttr = rowEl.getAttribute("r");
    // A row without r is the one after the previous row, as Excel reads it.
    let rowNum = rAttr ? Number(rAttr) : prevRow + 1;
    if (!rAttr) rowEl.setAttribute("r", String(rowNum)); // the writer finds rows by r
    prevRow = rowNum;
    let colCursor = 0;
    // A sibling walk: indexing a live children list is quadratic on 16384-cell rows in jsdom.
    for (let c = rowEl.firstElementChild; c; c = c.nextElementSibling) {
      if (c.localName !== "c") continue;
      const ref = c.getAttribute("r");
      let row = rowNum;
      let col: number;
      if (ref) {
        const p = parseA1Ref(ref);
        if (!p) continue;
        row = p.row;
        col = p.col;
        colCursor = col;
      } else {
        col = ++colCursor;
        if (row) c.setAttribute("r", colToLetters(col) + row);
      }
      if (!row) continue;
      const fEl = firstByLocal(c, "f");
      const vEl = firstByLocal(c, "v");
      const isEl = firstByLocal(c, "is");
      raw.row = row;
      raw.col = col;
      raw.t = c.getAttribute("t");
      raw.s = c.getAttribute("s");
      raw.cm = c.hasAttribute("cm");
      raw.hasF = !!fEl;
      raw.fText = fEl?.textContent ?? "";
      raw.fT = fEl?.getAttribute("t") ?? null;
      raw.fRef = fEl?.getAttribute("ref") ?? null;
      raw.fSi = fEl?.getAttribute("si") ?? null;
      raw.hasV = !!vEl;
      raw.vText = vEl?.textContent ?? "";
      raw.hasIs = !!isEl;
      addCell(sheet, raw, isEl ? parseRichString(isEl) : undefined, c, shared, styles, acc);
    }
  }
  acc.resolve();
}

/** Shared formulas: children of a group take the master's text, shifted by their offset. */
function sharedFormulas(): { masters: Map<string, { row: number; col: number; formula: string }>; children: Cell[]; resolve: () => void } {
  const masters = new Map<string, { row: number; col: number; formula: string }>();
  const children: Cell[] = [];
  return {
    masters,
    children,
    resolve: () => {
      for (const cell of children) {
        const m = masters.get(cell.sharedSi!);
        if (m) cell.formula = shiftFormula(m.formula, cell.row - m.row, cell.col - m.col);
      }
    },
  };
}

const plainInline = /^<is>(?:<t>([^<&]*)<\/t>|<t xml:space="preserve">([^<&]*)<\/t>)<\/is>$/;

/** An inline string from its raw <is> markup: plain text directly, anything richer through a DOM. */
function inlineRich(xml: string, decls: string): RichString {
  const m = plainInline.exec(xml);
  if (m) return { text: decodeXstring((m[1] ?? m[2] ?? "").replace(/\r\n?/g, "\n")) };
  // Wrapped in an element declaring the worksheet's namespaces, so its prefixes resolve.
  const doc = new DOMParser().parseFromString(`<w${decls}>${xml}</w>`, "application/xml");
  const el = doc.documentElement.firstElementChild;
  return doc.getElementsByTagName("parsererror").length || !el ? { text: "" } : parseRichString(el);
}

/** One cell of the model from what its <c> holds. */
function addCell(
  sheet: Sheet,
  raw: RawCell,
  rich: RichString | undefined,
  el: Element | undefined,
  shared: RichString[],
  styles: XlsxStyles,
  acc: ReturnType<typeof sharedFormulas>,
): void {
  const { row, col, t } = raw;
  const formulaText = raw.hasF ? decodeXstring(raw.fText).trim() : undefined;
  const formula = formulaText ? formulaText : undefined;
  const vText = raw.vText;

  let value = "";
  let kind: CellKind = "blank";
  let phonetic: Phonetic[] | undefined;
  let richRuns: import("../../core/model").TextRun[] | undefined;
  if (t === "s") {
    const ss = shared[Number(raw.hasV ? vText : "0")] ?? { text: "" };
    value = ss.text;
    phonetic = ss.phonetic;
    richRuns = ss.runs;
    kind = "s";
  } else if (t === "inlineStr") {
    const ss = rich ?? { text: "" };
    value = ss.text;
    phonetic = ss.phonetic;
    richRuns = ss.runs;
    kind = "s";
  } else if (t === "str") {
    value = decodeXstring(vText);
    kind = "s";
  } else if (t === "b") {
    value = vText === "1" ? "TRUE" : "FALSE";
    kind = "b";
  } else if (t === "e") {
    value = vText;
    kind = "e";
  } else if (t === "d") {
    // ISO 8601 date cell: model it as a serial so formulas and formats work.
    const iso = vText;
    const serial = iso === "" ? null : isoToSerial(iso);
    if (serial != null) {
      value = numToStr(serial);
      kind = "n";
    } else {
      value = iso;
      kind = iso === "" ? "blank" : "s";
    }
  } else {
    value = vText;
    kind = value === "" ? "blank" : "n";
  }

  // Every field set below is declared up front, so a cell stays one compact object.
  const cell: Cell = { row, col, value, kind, formula, style: raw.s ?? undefined, phonetic, richRuns, numFmt: undefined, display: undefined, cellStyle: undefined };
  // A formula with no <v> at all shipped without a result. An empty <v> is a result only on
  // a string cell (t="str"), which is what IF(x="","",...) computes to and must be kept; on a
  // number cell it is an empty placeholder, as openpyxl writes for every formula.
  if (formula && ((!raw.hasV && !raw.hasIs) || (raw.hasV && vText === "" && (t == null || t === "" || t === "n")))) cell.uncomputed = true;
  if (el) cell.el = el;
  // Legacy array formula: the top-left cell carries <f t="array" ref="A1:C3">.
  if (raw.fT === "array") cell.arrayRef = raw.fRef ?? undefined;
  // Excel marks a dynamic-array formula with cell metadata (cm); one without it is read the old way.
  else if (formula && !raw.cm) cell.implicit = true;
  // A formula cell takes its style's format even with no number cached yet: an openpyxl
  // total arrives empty, and the value computed on open must still show as the file says.
  if (kind !== "n" && formula) {
    const fmt = resolveXlsxFmt(styles, cell.style);
    if (fmt != null) cell.numFmt = fmt;
  }
  if (kind === "n") {
    const fmt = resolveXlsxFmt(styles, cell.style);
    if (fmt != null) {
      cell.numFmt = fmt;
      const d = formatNumber(fmt, value);
      if (d != null) cell.display = d;
    }
    // A t="d" cell whose style has no date format still must display as a date.
    if (t === "d" && !isDateFmt(cell.numFmt)) {
      cell.numFmt = vText.includes("T") ? "yyyy-mm-dd hh:mm:ss" : "yyyy-mm-dd";
      cell.numFmtDirty = true;
      const d = formatNumber(cell.numFmt, value);
      if (d != null) cell.display = d;
    }
  }
  if (cell.style != null) cell.cellStyle = styles.xfStyles[Number(cell.style)];
  if (raw.hasF && raw.fT === "shared") {
    const si = raw.fSi;
    if (si != null) {
      cell.sharedSi = si;
      if (formula) acc.masters.set(si, { row, col, formula });
      else acc.children.push(cell);
    }
  }
  sheet.cells.set(key(row, col), cell);
  noteExtent(sheet, row, col);
}
