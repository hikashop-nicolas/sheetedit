import type { Cell, CellKind, CellStyle, CondFormat, Phonetic, Sheet, TextRun, Workbook } from "../../core/model";
import { strFromU8 } from "fflate";
import { MAX_COL, MAX_ROW, colToLetters, formatNumber, getCell, key, lettersToCol, noteExtent, numToStr, parseA1Ref, parseXml, parseXmlOpt, parseXmlText, shiftFormula } from "../../core/model";
import { pivotColumnItems, type PivotFunc } from "../../core/pivot";
import { durationToSerial, isoToSerial } from "../../core/dates";
import { isInvariantText } from "../../core/regional";
import type { SheetLock, SheetProtection } from "../../core/protection";
import { readOdsPrintSetup } from "./print-read";

const ODF_TO_FUNC: Record<string, PivotFunc> = { sum: "sum", count: "count", countnums: "countNums", average: "average", min: "min", max: "max" };
import { readOdsCharts } from "./chart-read";
import { readOdsImages, readOdsOleObjects } from "./image-read";
import { readOdsShapes } from "./shape-read";
import { REPEAT_CAP, odfLinkToA1, odfToA1, replaceOutsideStrings, odsBorderColor, odsCellComments, odsCellLink, odsCellRich, odsCellText, odsColorOf, odsLenToPx, odsLinkIsWholeCell } from "./shared";
// ---------------------------------------------------------------------------
// ods read: content.xml parsing (tables, rows, styles)
// ---------------------------------------------------------------------------

export interface OdsStyles {
  cell: Map<string, CellStyle>; // family table-cell -> resolved style
  colW: Map<string, number>; // family table-column -> width px
  rowH: Map<string, number>; // family table-row -> height px
  rowAuto: Set<string>; // row styles whose height follows the content
  // family table-cell -> its <style:map> conditional-format entries (standard ODF CF).
  cfMap: Map<string, { cond: string; apply: string }[]>;
  // style:display-name -> style:name. calcext names a style by its DISPLAY name while
  // <style:map> uses the escaped style:name ("ConditionalStyle_1" vs "ConditionalStyle_5f_1"),
  // so a calcext rule's fill is only findable through this.
  displayName: Map<string, string>;
  text: Map<string, CellStyle>; // family text -> resolved run style (for in-cell <text:span>)
}

// Parse <style:style> from the given docs (content.xml automatic styles + styles.xml),
// resolving table-cell parent chains, and the column/row dimension styles.
export function parseOdsStyles(docs: Document[]): OdsStyles {
  const raw = new Map<string, { el: Element; parent?: string }>();
  const rawText = new Map<string, { el: Element; parent?: string }>();
  const colW = new Map<string, number>();
  const rowH = new Map<string, number>();
  const rowAuto = new Set<string>();
  const cfMap = new Map<string, { cond: string; apply: string }[]>();
  const displayName = new Map<string, string>();
  for (const doc of docs) {
    for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
      const name = st.getAttribute("style:name");
      if (!name) continue;
      const family = st.getAttribute("style:family");
      if (family === "table-cell") {
        raw.set(name, { el: st, parent: st.getAttribute("style:parent-style-name") || undefined });
        const disp = st.getAttribute("style:display-name");
        if (disp) displayName.set(disp, name);
        const maps = Array.from(st.getElementsByTagName("style:map"));
        if (maps.length) cfMap.set(name, maps.map((m) => ({ cond: m.getAttribute("style:condition") ?? "", apply: m.getAttribute("style:apply-style-name") ?? "" })).filter((x) => x.cond && x.apply));
      } else if (family === "text") {
        rawText.set(name, { el: st, parent: st.getAttribute("style:parent-style-name") || undefined });
      } else if (family === "table-column") {
        const p = st.getElementsByTagName("style:table-column-properties")[0];
        const w = odsLenToPx(p?.getAttribute("style:column-width"));
        if (w) colW.set(name, w);
      } else if (family === "table-row") {
        const p = st.getElementsByTagName("style:table-row-properties")[0];
        const h = odsLenToPx(p?.getAttribute("style:row-height"));
        if (h) rowH.set(name, h);
        if (h && p?.getAttribute("style:use-optimal-row-height") === "true") rowAuto.add(name);
      }
    }
  }
  const ownStyle = (el: Element): CellStyle => {
    const s: CellStyle = {};
    const cp = el.getElementsByTagName("style:table-cell-properties")[0];
    if (cp) {
      const bg = odsColorOf(cp.getAttribute("fo:background-color"));
      if (bg) s.bg = bg;
      const all = cp.getAttribute("fo:border");
      const sides: CellStyle["borders"] = {};
      const top = odsBorderColor(cp.getAttribute("fo:border-top") ?? all);
      const right = odsBorderColor(cp.getAttribute("fo:border-right") ?? all);
      const bottom = odsBorderColor(cp.getAttribute("fo:border-bottom") ?? all);
      const left = odsBorderColor(cp.getAttribute("fo:border-left") ?? all);
      if (top) sides.top = top;
      if (right) sides.right = right;
      if (bottom) sides.bottom = bottom;
      if (left) sides.left = left;
      if (top || right || bottom || left) s.borders = sides;
      if (cp.getAttribute("fo:wrap-option") === "wrap") s.wrap = true;
      const va = cp.getAttribute("style:vertical-align");
      if (va === "top" || va === "middle" || va === "bottom") s.valign = va;
      // ODF states the rotation as anticlockwise degrees, which is OOXML's 1..90 range; past 90 it
      // keeps counting anticlockwise where OOXML switches to clockwise, so fold it into that.
      const rot = Number(cp.getAttribute("style:rotation-angle") ?? "0") % 360;
      if (rot > 0) s.rot = rot <= 90 ? rot : rot >= 270 ? 360 - rot + 90 : 90;
      // style:cell-protect is a space-separated set; "none" (or no "protected") = unlocked.
      const cprot = cp.getAttribute("style:cell-protect");
      if (cprot != null) {
        const parts = cprot.split(/\s+/);
        if (!parts.includes("protected") && !parts.includes("hidden-and-protected")) s.unlocked = true;
        if (parts.includes("formula-hidden") || parts.includes("hidden-and-protected")) s.formulaHidden = true;
      }
    }
    const tp = el.getElementsByTagName("style:text-properties")[0];
    if (tp) {
      if (tp.getAttribute("fo:font-weight") === "bold") s.bold = true;
      if (tp.getAttribute("fo:font-style") === "italic") s.italic = true;
      const us = tp.getAttribute("style:text-underline-style");
      if (us && us !== "none") {
        s.underline = true;
        // ODF underline style/type -> CSS text-decoration-style (double via text-underline-type).
        const flavour =
          tp.getAttribute("style:text-underline-type") === "double"
            ? "double"
            : us === "dotted"
              ? "dotted"
              : /dash/.test(us)
                ? "dashed"
                : us === "wave"
                  ? "wavy"
                  : undefined;
        if (flavour) s.underlineStyle = flavour;
      }
      const ls = tp.getAttribute("style:text-line-through-style");
      if (ls && ls !== "none") s.strike = true;
      const fs = parseFloat(tp.getAttribute("fo:font-size") ?? "");
      if (fs && (tp.getAttribute("fo:font-size") ?? "").endsWith("pt")) s.fontSize = fs;
      const ff = tp.getAttribute("fo:font-family") ?? tp.getAttribute("style:font-name");
      if (ff) s.fontFamily = ff.replace(/^['"]|['"]$/g, "");
      const col = odsColorOf(tp.getAttribute("fo:color"));
      if (col) s.color = col;
    }
    const pp = el.getElementsByTagName("style:paragraph-properties")[0];
    const ta = pp?.getAttribute("fo:text-align");
    if (ta === "center") s.align = "center";
    else if (ta === "end" || ta === "right") s.align = "right";
    else if (ta === "start" || ta === "left") s.align = "left";
    return s;
  };
  const cell = new Map<string, CellStyle>();
  const resolve = (name: string, depth = 0): CellStyle => {
    const cached = cell.get(name);
    if (cached) return cached;
    const entry = raw.get(name);
    if (!entry || depth > 8) return {};
    const base = entry.parent ? resolve(entry.parent, depth + 1) : {};
    const merged = { ...base, ...ownStyle(entry.el) };
    cell.set(name, merged);
    return merged;
  };
  for (const name of raw.keys()) resolve(name);
  const text = new Map<string, CellStyle>();
  const resolveText = (name: string, depth = 0): CellStyle => {
    const cached = text.get(name);
    if (cached) return cached;
    const entry = rawText.get(name);
    if (!entry || depth > 8) return {};
    const base = entry.parent ? resolveText(entry.parent, depth + 1) : {};
    const merged = { ...base, ...ownStyle(entry.el) };
    text.set(name, merged);
    return merged;
  };
  for (const name of rawText.keys()) resolveText(name);
  return { cell, colW, rowH, rowAuto, cfMap, displayName, text };
}

// Per-sheet view settings live in settings.xml (ODF view settings), keyed by sheet name: what is
// frozen, and whether the grid is drawn. SplitMode 2 = "frozen" (1 = split, 0 = none); the
// SplitPosition is the count of frozen columns / rows.
interface OdsView { rows: number; cols: number; split?: boolean; hideGrid?: boolean }
function readOdsViews(files: Record<string, Uint8Array>): Map<string, OdsView> {
  const out = new Map<string, OdsView>();
  const f = files["settings.xml"];
  if (!f) return out;
  const doc = parseXmlOpt(f);
  if (!doc) return out;
  const tablesMaps = Array.from(doc.getElementsByTagName("config:config-item-map-named")).filter(
    (m) => m.getAttribute("config:name") === "Tables",
  );
  for (const tables of tablesMaps) {
    for (const entry of Array.from(tables.children)) {
      if (entry.localName !== "config-item-map-entry") continue;
      const name = entry.getAttribute("config:name");
      if (!name) continue;
      const text = (key: string): string | undefined => {
        for (const ci of Array.from(entry.children))
          if (ci.localName === "config-item" && ci.getAttribute("config:name") === key) return ci.textContent ?? undefined;
        return undefined;
      };
      const item = (key: string): number => Number(text(key) || "0");
      // ShowGrid false: the sheet is laid out as a document, so only its own borders are drawn.
      const hideGrid = text("ShowGrid") === "false";
      const hMode = item("HorizontalSplitMode"), vMode = item("VerticalSplitMode");
      // Mode 2 = frozen: the position IS the line count. Mode 1 = a draggable split, whose position
      // is a view-pixel offset; PositionRight / PositionBottom name the trailing pane's first line,
      // which gives the boundary without having to know that pixel unit.
      const cols = hMode === 2 ? Math.max(0, Math.floor(item("HorizontalSplitPosition"))) : hMode === 1 ? Math.max(0, Math.floor(item("PositionRight"))) : 0;
      const rows = vMode === 2 ? Math.max(0, Math.floor(item("VerticalSplitPosition"))) : vMode === 1 ? Math.max(0, Math.floor(item("PositionBottom"))) : 0;
      const split = hMode === 1 || vMode === 1;
      if (rows > 0 || cols > 0 || hideGrid) out.set(name, { rows, cols, split, ...(hideGrid ? { hideGrid } : {}) });
    }
  }
  return out;
}

// Sheet protection: table:protected on the table, with the granular flags in a LibreOffice
// extension element. Those state PERMISSIONS, the inverse of the model's blocked-action flags, and
// ODF covers only a subset (the rest keep their defaults, i.e. blocked).
const ODF_LOCK_BY_PERMISSION: Record<string, SheetLock> = {
  "select-protected-cells": "selectLockedCells",
  "select-unprotected-cells": "selectUnlockedCells",
  "insert-columns": "insertColumns",
  "insert-rows": "insertRows",
  "delete-columns": "deleteColumns",
  "delete-rows": "deleteRows",
};

function readOdsProtection(table: Element): SheetProtection | undefined {
  if (table.getAttribute("table:protected") !== "true") return undefined;
  const prot: SheetProtection = { sheet: true };
  const key = table.getAttribute("table:protection-key");
  if (key) prot.password = { hash: key, algorithmName: table.getAttribute("table:protection-key-digest-algorithm") ?? undefined };
  const ext = Array.from(table.children).find((e) => e.localName === "table-protection");
  if (ext) {
    const locks: Partial<Record<SheetLock, boolean>> = {};
    for (const [perm, flag] of Object.entries(ODF_LOCK_BY_PERMISSION)) {
      const v = ext.getAttribute(`loext:${perm}`);
      if (v != null) locks[flag] = !(v === "true" || v === "1"); // permission granted = not blocked
    }
    if (Object.keys(locks).length) prot.locks = locks;
  }
  return prot;
}

// One ODF cell address ("$Sheet1.$A$1" or ".$A$1") -> A1 ("Sheet1!A1" or "A1").
function odfRefToA1(part: string, keepAbs = false): string {
  const dot = part.indexOf(".");
  const sheet = dot > 0 ? part.slice(0, dot).replace(/^\$/, "").replace(/^'|'$/g, "") : "";
  const cell = keepAbs ? part.slice(dot + 1) : part.slice(dot + 1).replace(/\$/g, "");
  return sheet ? `${sheet}!${cell}` : cell;
}
// An ODF cell-range-address -> an A1 reference ("Sheet1!A1:B2"); the end cell drops its sheet.
function odfAddrToA1(addr: string, keepAbs = false): string {
  const parts = addr.split(":");
  const first = odfRefToA1(parts[0]!, keepAbs);
  if (parts.length === 1) return first;
  const second = odfRefToA1(parts[1]!, keepAbs);
  return `${first}:${second.includes("!") ? second.split("!")[1] : second}`;
}

// LibreOffice's Err:NNN codes (any language's prefix) as the Excel error each becomes in .xlsx.
const ODF_ERR: Record<string, string> = { "502": "#NUM!", "503": "#NUM!", "504": "#VALUE!", "519": "#VALUE!", "522": "#VALUE!", "523": "#NUM!", "524": "#REF!", "525": "#NAME?", "532": "#DIV/0!" };

/** An error result's text as an Excel error value. */
function odfErrorValue(text: string): string {
  const t = text.trim();
  if (/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA)$/.test(t)) return t;
  const code = /(\d{3})$/.exec(t)?.[1];
  return (code && ODF_ERR[code]) || "#VALUE!";
}

/**
 * content.xml, or when it is not well-formed because elements were left open or closed out of
 * order (a truncated or hand-made file), the same text with its tags balanced.
 */
function parseOdsContent(file: Uint8Array): Document {
  try {
    return parseXml(file);
  } catch (e) {
    try { return parseXmlText(balanceXmlTags(strFromU8(file))); } catch { throw e; }
  }
}

/** Close every element left open, and drop end tags that close nothing. */
export function balanceXmlTags(text: string): string {
  const tag = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<[?!][\s\S]*?>|<(\/?)([^\s/>]+)(?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*(\/?)>/g;
  const stack: string[] = [];
  let out = "", at = 0;
  for (let m = tag.exec(text); m; m = tag.exec(text)) {
    const name = m[2];
    if (!name) continue; // comment, CDATA, declaration
    out += text.slice(at, m.index);
    at = m.index + m[0].length;
    if (m[3]) out += m[0];
    else if (!m[1]) { stack.push(name); out += m[0]; }
    else if (stack.includes(name)) {
      while (stack.length && stack[stack.length - 1] !== name) out += `</${stack.pop()}>`;
      stack.pop();
      out += m[0];
    }
  }
  out += text.slice(at);
  while (stack.length) out += `</${stack.pop()}>`;
  return out;
}

export function readOds(files: Record<string, Uint8Array>): Workbook {
  const manifest = files["META-INF/manifest.xml"];
  if (manifest && /encryption-data/.test(new TextDecoder().decode(manifest))) throw new Error("password-protected .ods (ODF encryption) is not supported");
  const contentFile = files["content.xml"];
  if (!contentFile) throw new Error("not an .ods: content.xml missing");
  const contentDoc = parseOdsContent(contentFile);
  const docs = [contentDoc];
  const odsStylesDoc = files["styles.xml"] ? parseXmlOpt(files["styles.xml"]) : undefined;
  if (odsStylesDoc) docs.push(odsStylesDoc);
  const styles = parseOdsStyles(docs);
  const viewByName = readOdsViews(files);
  const wb: Workbook = { kind: "ods", sheets: [], files, contentDoc, contentPath: "content.xml" };
  // Defined names: <table:named-range table:name="X" table:cell-range-address="$Sheet1.$A$1:.$B$2"/>.
  // Convert the ODF address to an A1 reference ("Sheet1!A1:B2") for recalc.
  // A named range inside a table is that sheet's own; named expressions hold a constant or formula.
  const definedNames = new Map<string, string>();
  const namedEls = [...Array.from(contentDoc.getElementsByTagName("table:named-range")), ...Array.from(contentDoc.getElementsByTagName("table:named-expression"))];
  for (const nr of namedEls) {
    const name = nr.getAttribute("table:name");
    const range = nr.localName === "named-range";
    const raw = range ? nr.getAttribute("table:cell-range-address") : nr.getAttribute("table:expression");
    if (!name || !raw) continue;
    // Relative parts count from the name's base cell; rebase them onto A1, which is how recalc reads them.
    let target = range ? odfAddrToA1(raw, true) : odfToA1(raw);
    const base = /\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(nr.getAttribute("table:base-cell-address") ?? "");
    if (base) target = shiftFormula(target, 1 - Number(base[2]), 1 - lettersToCol(base[1]!.toUpperCase()), true);
    const table = nr.parentElement?.parentElement;
    if (table?.localName === "table") (wb.localNames ??= []).push({ name, sheet: table.getAttribute("table:name") ?? "", ref: target });
    else definedNames.set(name, target);
  }
  if (definedNames.size) wb.definedNames = definedNames;
  // Workbook structure protection sits on <office:spreadsheet>.
  const spreadsheetEl = contentDoc.getElementsByTagName("office:spreadsheet")[0];
  if (spreadsheetEl?.getAttribute("table:structure-protected") === "true") {
    const key = spreadsheetEl.getAttribute("table:protection-key");
    wb.protection = { structure: true, ...(key ? { password: { hash: key, algorithmName: spreadsheetEl.getAttribute("table:protection-key-digest-algorithm") ?? undefined } } : {}) };
  }
  const validationDefs = parseOdsValidations(contentDoc);
  const condFormats = parseOdsCondFormats(contentDoc, styles);
  const budget = { cells: REPEATED_CELLS_MAX };
  for (const table of Array.from(contentDoc.getElementsByTagName("table:table"))) {
    const name = table.getAttribute("table:name") ?? `Sheet${wb.sheets.length + 1}`;
    const sheet: Sheet = { name, cells: new Map(), maxRow: 0, maxCol: 0, tableEl: table };
    // ODF keeps sheet visibility in the TABLE STYLE, not on the table element: LibreOffice ignores
    // a table:display attribute written directly on <table:table>. There is no "very hidden".
    if (tableHidden(contentDoc, table)) sheet.visibility = "hidden";
    const view = viewByName.get(name);
    if (view) {
      if (view.rows > 0 || view.cols > 0) sheet.freeze = { rows: view.rows, cols: view.cols };
      if (view.split) sheet.paneSplit = true;
      if (view.hideGrid) sheet.hideGridLines = true;
    }
    const prot = readOdsProtection(table);
    if (prot) sheet.protection = prot;
    readOdsTable(sheet, table, styles, budget);
    buildOdsValidations(sheet, validationDefs);
    // Conditional formats whose target sheet is this one (empty sheet name = single-sheet target).
    const cfs = condFormats.get(name) ?? (wb.sheets.length === 0 ? condFormats.get("") : undefined);
    if (cfs?.length) sheet.condFormats = cfs;
    buildOdsStyleMapCf(sheet, styles); // standard <style:map> CF (the interoperable mechanism)
    wb.sheets.push(sheet);
  }
  readOdsPrintSetup(wb, files); // page setup lives in styles.xml, keyed through the table style
  readOdsCharts(wb, files);
  readOdsImages(wb, files);
  readOdsOleObjects(wb, files);
  readOdsShapes(wb);
  readOdsSparklines(wb);
  readOdsAutoFilter(wb);
  readOdsPivots(wb);
  return wb;
}

// Parse the document-level <table:content-validation> definitions (name -> spec).
type DvType = NonNullable<import("../../core/model").DataValidation["type"]>;
type DvOp = NonNullable<import("../../core/model").DataValidation["operator"]>;
type OdsValidationDef = { values?: string[]; rangeRef?: string; raw?: string; allowBlank?: boolean; type?: DvType; operator?: DvOp; formula1?: string; formula2?: string; errorTitle?: string; errorMessage?: string; errorStyle?: string; promptTitle?: string; promptMessage?: string };

/** The help / error messages a content-validation carries, so a rule can explain itself. */
function odsDvMessages(cv: Element): Pick<OdsValidationDef, "errorTitle" | "errorMessage" | "errorStyle" | "promptTitle" | "promptMessage"> {
  const out: Pick<OdsValidationDef, "errorTitle" | "errorMessage" | "errorStyle" | "promptTitle" | "promptMessage"> = {};
  const textOf = (el: Element): string =>
    Array.from(el.getElementsByTagName("text:p")).map((p) => p.textContent ?? "").join("\n").trim();
  for (const child of Array.from(cv.children)) {
    if (child.localName === "error-message") {
      out.errorTitle = child.getAttribute("table:title") || undefined;
      out.errorMessage = textOf(child) || undefined;
      out.errorStyle = child.getAttribute("table:message-type") || undefined;
    } else if (child.localName === "help-message") {
      out.promptTitle = child.getAttribute("table:title") || undefined;
      out.promptMessage = textOf(child) || undefined;
    }
  }
  return out;
}

// ODF 1.3 Part 3, 19.619 table:condition: a validation is a list, a text-length test, an
// is-true-formula, or a data type "and" a comparison. Operands are OpenFormula expressions, so
// they can hold calls, references and strings: arguments are split at top level, never by regex.

/** Split `s` at top-level `;` / `,`, respecting (), [] and "..." (with "" escapes). */
function splitTop(s: string): string[] {
  const out: string[] = [];
  let depth = 0, cur = "", q = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]!;
    if (q) { cur += ch; if (ch === '"') { if (s[i + 1] === '"') { cur += '"'; i++; } else q = false; } continue; }
    if (ch === '"') q = true;
    else if (ch === "(" || ch === "[") depth++;
    else if (ch === ")" || ch === "]") depth--;
    else if ((ch === ";" || ch === ",") && depth === 0) { out.push(cur.trim()); cur = ""; continue; }
    cur += ch;
  }
  out.push(cur.trim());
  return out;
}

/** `name(args) rest` at the start of s: the inside of the balanced parentheses and what follows. */
function callAt(s: string, name: string): { inner: string; rest: string } | null {
  if (!s.startsWith(name + "(")) return null;
  let depth = 0, q = false;
  for (let i = name.length; i < s.length; i++) {
    const ch = s[i]!;
    if (q) { if (ch === '"') q = s[i + 1] === '"' ? (i++, true) : false; continue; }
    if (ch === '"') q = true;
    else if (ch === "(") depth++;
    else if (ch === ")" && --depth === 0) return { inner: s.slice(name.length + 1, i), rest: s.slice(i + 1).trim() };
  }
  return null;
}

const DV_OPS: Record<string, DvOp> = { ">=": "greaterThanOrEqual", "<=": "lessThanOrEqual", "<>": "notEqual", "!=": "notEqual", ">": "greaterThan", "<": "lessThan", "=": "equal" };
const operand = (s: string): string => odfToA1(s.trim());

/** `fn() OP value`, `fn-is-between(a;b)` or `fn-is-not-between(a;b)` -> operator and operands. */
function comparison(s: string, fn: string): { operator: DvOp; formula1: string; formula2?: string } | null {
  for (const [suffix, operator] of [["-is-between", "between"], ["-is-not-between", "notBetween"]] as const) {
    const call = callAt(s, fn + suffix);
    if (call && !call.rest) {
      const args = splitTop(call.inner);
      return args.length === 2 ? { operator, formula1: operand(args[0]!), formula2: operand(args[1]!) } : null;
    }
  }
  const head = callAt(s, fn);
  if (!head || head.inner.trim()) return null;
  const m = /^(>=|<=|<>|!=|>|<|=)\s*(.+)$/s.exec(head.rest);
  return m ? { operator: DV_OPS[m[1]!]!, formula1: operand(m[2]!) } : null;
}

/** Parse a typed (non-list) ODF content-validation condition into type / operator / operands. */
function parseTypedCond(cond: string): { type: DvType; operator?: DvOp; formula1?: string; formula2?: string } | null {
  const custom = callAt(cond, "is-true-formula");
  if (custom && !custom.rest) return { type: "custom", formula1: operand(custom.inner) };
  const len = comparison(cond, "cell-content-text-length");
  if (len) return { type: "textLength", ...len };
  const typed = /^cell-content-is-(whole-number|decimal-number|date|time)\(\)\s+and\s+(.+)$/s.exec(cond);
  if (!typed) return null;
  const TYPE: Record<string, DvType> = { "whole-number": "whole", "decimal-number": "decimal", date: "date", time: "time" };
  const cmp = comparison(typed[2]!.trim(), "cell-content");
  return cmp ? { type: TYPE[typed[1]!]!, ...cmp } : null;
}

/** The condition with its namespace prefixes (of:, oooc:) dropped outside string literals. */
const bareCondition = (cond: string): string =>
  replaceOutsideStrings(cond.trim(), (chunk) => chunk.replace(/\b(?:of|oooc|ooow|msoxl):(?=[a-z])/g, "")).trim();

function parseOdsValidations(doc: Document): Map<string, OdsValidationDef> {
  const map = new Map<string, OdsValidationDef>();
  for (const cv of Array.from(doc.getElementsByTagName("table:content-validation"))) {
    const name = cv.getAttribute("table:name");
    if (!name) continue;
    const raw = cv.getAttribute("table:condition") ?? "";
    const cond = bareCondition(raw);
    const allowBlank = cv.getAttribute("table:allow-empty-cell") !== "false";
    const msgs = odsDvMessages(cv);
    const list = callAt(cond, "cell-content-is-in-list");
    if (list && !list.rest) {
      const arg = list.inner.trim();
      const items = splitTop(arg);
      if (/^\[[^\]]*\]$/.test(arg)) map.set(name, { rangeRef: odfAddrToA1(arg.slice(1, -1)), allowBlank, type: "list", ...msgs });
      else if (items.every((v) => /^"(?:[^"]|"")*"$/.test(v))) map.set(name, { values: items.map((v) => v.slice(1, -1).replace(/""/g, '"')), allowBlank, type: "list", ...msgs });
      // A named range is a range reference by another name; the dropdown resolves it.
      else if (/^[A-Za-z_\\][\w.]*$/.test(arg) && !/^[A-Za-z]{1,3}\d+$/.test(arg)) map.set(name, { rangeRef: arg, allowBlank, type: "list", ...msgs });
      else map.set(name, { raw, allowBlank, ...msgs });
      continue;
    }
    const typed = cond ? parseTypedCond(cond) : null;
    map.set(name, typed ? { ...typed, allowBlank, ...msgs } : { ...(cond ? { raw } : {}), allowBlank, ...msgs });
  }
  return map;
}

// Group a sheet's cells by their content-validation-name into sheet.validations (one per name).
function buildOdsValidations(sheet: Sheet, defs: Map<string, OdsValidationDef>): void {
  if (!defs.size) return;
  const byName = new Map<string, { r: number; c: number }[]>();
  for (const cell of sheet.cells.values()) {
    if (!cell.odsValidationName) continue;
    (byName.get(cell.odsValidationName) ?? byName.set(cell.odsValidationName, []).get(cell.odsValidationName)!).push({ r: cell.row, c: cell.col });
  }
  const out: NonNullable<Sheet["validations"]> = [];
  for (const [name, cells] of byName) {
    const def = defs.get(name);
    // list validations drive a dropdown; typed ones drive the invalid outline. A condition outside
    // those shapes stays in the untouched block and is surfaced as written, so the cell says so.
    if (!def || (!def.values && !def.rangeRef && !def.type && !def.raw)) continue;
    const ranges = cells.map((p) => ({ r1: p.r, c1: p.c, r2: p.r, c2: p.c }));
    const msgs = { errorTitle: def.errorTitle, errorMessage: def.errorMessage, errorStyle: def.errorStyle, promptTitle: def.promptTitle, promptMessage: def.promptMessage };
    if (def.raw) out.push({ ranges, raw: def.raw, allowBlank: def.allowBlank, ...msgs });
    else if (def.type && def.type !== "list") out.push({ ranges, allowBlank: def.allowBlank, type: def.type, operator: def.operator, formula1: def.formula1, formula2: def.formula2, ...msgs });
    else out.push({ ranges, values: def.values, rangeRef: def.rangeRef, allowBlank: def.allowBlank, type: "list", ...msgs });
  }
  if (out.length) sheet.validations = out;
}

// A standard ODF <style:map> condition ("cell-content()>5", "cell-content-is-between(1,10)",
// "is-true-formula(...)") -> the rule it describes. Forms we do not recognise return null and
// are left to pass through untouched rather than rendered wrongly.
function parseStyleMapCondition(cond: string): { type?: string; operator?: string; formulas: string[] } | null {
  const c = cond.trim();
  // An arbitrary formula, which is how LibreOffice stores Excel's "expression" rules. The
  // interoperable half of the pair: it also mirrors this into calcext as formula-is(...).
  const formula = /^(?:of:)?is-true-formula\((.+)\)$/is.exec(c);
  if (formula) return { type: "expression", formulas: [odfToA1(formula[1]!.trim())] };
  const btw = /^cell-content-is-between\((.+),(.+)\)$/i.exec(c);
  if (btw) return { operator: "between", formulas: [btw[1]!.trim(), btw[2]!.trim()] };
  const nbtw = /^cell-content-is-not-between\((.+),(.+)\)$/i.exec(c);
  if (nbtw) return { operator: "notBetween", formulas: [nbtw[1]!.trim(), nbtw[2]!.trim()] };
  const m = /^cell-content\(\)\s*(<=|>=|!=|<>|<|>|=)\s*(.+)$/.exec(c);
  if (!m) return null;
  const op = { "<": "lessThan", ">": "greaterThan", "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual", "=": "equal", "!=": "notEqual", "<>": "notEqual" }[m[1]!]!;
  return { operator: op, formulas: [m[2]!.trim()] };
}

// Standard ODF conditional formatting: cells whose base style carries <style:map> entries.
// Grouped by style (each producing a CondFormat over its cells), the map's apply-style resolved
// to a dxf. This is the interoperable mechanism; calcext (below) only adds colour scales etc.
function buildOdsStyleMapCf(sheet: Sheet, styles: OdsStyles): void {
  if (!styles.cfMap.size) return;
  const byStyle = new Map<string, { r: number; c: number }[]>();
  for (const cell of sheet.cells.values())
    if (cell.style && styles.cfMap.has(cell.style)) (byStyle.get(cell.style) ?? byStyle.set(cell.style, []).get(cell.style)!).push({ r: cell.row, c: cell.col });
  const out: NonNullable<Sheet["condFormats"]> = sheet.condFormats ? [...sheet.condFormats] : [];
  // Rules already read from calcext, with the cells they cover: a file that states the same rule
  // in both halves (which is what LibreOffice writes) must not end up with it twice.
  const seen = new Map<string, { r1: number; c1: number; r2: number; c2: number }[]>();
  for (const cf of out)
    for (const r of cf.rules) {
      const k = ruleKey(r);
      seen.set(k, [...(seen.get(k) ?? []), ...cf.ranges]);
    }
  const coveredBySeen = (k: string, cells: { r: number; c: number }[]): boolean => {
    const ranges = seen.get(k);
    return !!ranges && cells.every((p) => ranges.some((g) => p.r >= g.r1 && p.r <= g.r2 && p.c >= g.c1 && p.c <= g.c2));
  };
  for (const [styleName, cells] of byStyle) {
    const rules: CondFormat["rules"] = [];
    let priority = 1;
    for (const m of styles.cfMap.get(styleName)!) {
      const parsed = parseStyleMapCondition(m.cond);
      const cs = styles.cell.get(m.apply);
      // A formula rule carries no operator; everything else is a value comparison (cellIs).
      if (!parsed || !cs) continue;
      const rule = { type: parsed.type ?? "cellIs", priority: priority++, ...(parsed.operator ? { operator: parsed.operator } : {}), formulas: parsed.formulas, dxf: { bg: cs.bg, color: cs.color, bold: cs.bold, italic: cs.italic } };
      if (!coveredBySeen(ruleKey(rule), cells)) rules.push(rule);
    }
    if (rules.length) out.push({ ranges: cells.map((p) => ({ r1: p.r, c1: p.c, r2: p.r, c2: p.c })), rules });
  }
  if (out.length) sheet.condFormats = out;
}

// --- conditional formatting (LibreOffice calcext extension) ----------------
const attrByLocal = (el: Element, local: string): string | null => {
  for (const a of Array.from(el.attributes)) if (a.localName === local) return a.value;
  return null;
};
const kidsByLocal = (el: Element, local: string): Element[] => Array.from(el.children).filter((c) => c.localName === local);

/** A quoted calcext operand; "" is an escaped quote inside it. */
function unquote(arg: string): string {
  const a = arg.trim();
  return a.startsWith('"') && a.endsWith('"') ? a.slice(1, -1).replace(/""/g, '"') : a;
}

/**
 * A calcext:condition value -> the rule it states.
 *
 * This is the ONLY place a LibreOffice file says which cells a conditional format covers.
 * The <style:map> half names an automatic style that LibreOffice never applies to any cell, so
 * looking for cells carrying that style (which is what the interoperable path does, correctly,
 * for files that DO apply it) finds nothing at all in a LibreOffice-written file. Reading only
 * the standard half therefore dropped every rule such a file carries.
 *
 * The grammar is LibreOffice's own, taken from its xlsx -> ods conversion of one Excel rule of
 * each kind rather than guessed: `>20`, `between(15,35)`, `contains-text("ap")`,
 * `formula-is(MOD(ROW();2)=0)`, `duplicate`, `top-elements(2)`, `above-average`.
 */
function parseCalcextCondition(value: string): { type: string; operator?: string; formulas?: string[]; text?: string; rank?: number; percent?: boolean; bottom?: boolean; aboveAverage?: boolean; equalAverage?: boolean } | null {
  const v = value.trim();
  const textual = /^(contains-text|not-contains-text|begins-with|ends-with)\((.*)\)$/is.exec(v);
  if (textual) {
    const TYPE: Record<string, string> = {
      "contains-text": "containsText",
      "not-contains-text": "notContainsText",
      "begins-with": "beginsWith",
      "ends-with": "endsWith",
    };
    return { type: TYPE[textual[1]!.toLowerCase()]!, text: unquote(textual[2]!) };
  }
  const formula = /^formula-is\((.*)\)$/is.exec(v);
  if (formula) return { type: "expression", formulas: [odfToA1(formula[1]!.trim())] };
  const between = /^(not-)?between\((.+),(.+)\)$/is.exec(v);
  if (between) return { type: "cellIs", operator: between[1] ? "notBetween" : "between", formulas: [unquote(between[2]!), unquote(between[3]!)] };
  const cmp = /^(<=|>=|!=|<>|<|>|=)\s*(.+)$/.exec(v);
  if (cmp) {
    const OPS: Record<string, string> = { "<": "lessThan", ">": "greaterThan", "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual", "=": "equal", "!=": "notEqual", "<>": "notEqual" };
    return { type: "cellIs", operator: OPS[cmp[1]!]!, formulas: [unquote(cmp[2]!)] };
  }
  if (/^duplicate$/i.test(v)) return { type: "duplicateValues" };
  if (/^unique$/i.test(v)) return { type: "uniqueValues" };
  const rank = /^(top|bottom)-(elements|percent)\((\d+)\)$/i.exec(v);
  if (rank) return { type: "top10", rank: Number(rank[3]), percent: /percent/i.test(rank[2]!), bottom: /bottom/i.test(rank[1]!) };
  // LibreOffice spells the "or equal to the average" variants with -equal- in the middle.
  const avg = /^(above|below)(-equal)?-average$/i.exec(v);
  if (avg) return { type: "aboveAverage", aboveAverage: /above/i.test(avg[1]!), equalAverage: !!avg[2] };
  return null;
}

/**
 * The time periods a calcext date-is rule names, against the xlsx spelling of the same thing.
 * Taken from LibreOffice's own xlsx -> ods conversion of one rule per period.
 */
export const CALCEXT_DATE_PERIODS: Record<string, string> = {
  today: "today",
  yesterday: "yesterday",
  tomorrow: "tomorrow",
  "last-7-days": "last7Days",
  "this-week": "thisWeek",
  "last-week": "lastWeek",
  "next-week": "nextWeek",
  "this-month": "thisMonth",
  "last-month": "lastMonth",
  "next-month": "nextMonth",
};

/** Identity of a rule, so the same one read from both halves of a file is not counted twice. */
const ruleKey = (r: CondFormat["rules"][number]): string =>
  [r.type, r.operator ?? "", JSON.stringify(r.formulas ?? []), r.text ?? "", r.rank ?? "", r.aboveAverage ?? "", r.equalAverage ?? ""].join("|");

// Parse <calcext:conditional-formats> into per-sheet CondFormat lists, resolving a condition's
// apply-style-name to a dxf via the cell-style map, and reading colour scales / data bars / icons.
function parseOdsCondFormats(doc: Document, styles: OdsStyles): Map<string, CondFormat[]> {
  const bySheet = new Map<string, CondFormat[]>();
  // Map calcext threshold types onto the ones the renderer's stopValue understands.
  const cfvoType: Record<string, string> = { minimum: "min", maximum: "max", number: "num", value: "num", "auto-minimum": "min", "auto-maximum": "max" };
  const cfvo = (e: Element): { type: string; val?: number } => {
    const type = attrByLocal(e, "type") ?? "value";
    const raw = attrByLocal(e, "value");
    const n = raw != null ? Number(raw) : undefined;
    return { type: cfvoType[type] ?? type, val: Number.isFinite(n) ? n : undefined };
  };
  const colorOf = (e: Element): string => attrByLocal(e, "color") ?? "#ffffff";
  for (const cf of Array.from(doc.getElementsByTagName("*")).filter((e) => e.localName === "conditional-format")) {
    const target = attrByLocal(cf, "target-range-address");
    if (!target) continue;
    // "Sheet1.A1:Sheet1.A5 Sheet1.C1" -> per-sheet rects.
    const perSheet = new Map<string, { r1: number; c1: number; r2: number; c2: number }[]>();
    for (const addr of target.split(/\s+/)) {
      const a1 = odfAddrToA1(addr.replace(/^\[/, "").replace(/\]$/, ""));
      const bang = a1.indexOf("!");
      const sheetName = bang >= 0 ? a1.slice(0, bang) : "";
      const body = (bang >= 0 ? a1.slice(bang + 1) : a1).replace(/\$/g, "");
      const [a, b] = body.split(":");
      const p1 = parseA1Ref(a ?? ""); const p2 = b ? parseA1Ref(b) : p1;
      if (!p1 || !p2) continue;
      (perSheet.get(sheetName) ?? perSheet.set(sheetName, []).get(sheetName)!).push({ r1: Math.min(p1.row, p2.row), c1: Math.min(p1.col, p2.col), r2: Math.max(p1.row, p2.row), c2: Math.max(p1.col, p2.col) });
    }
    const rules: CondFormat["rules"] = [];
    let priority = 1;
    for (const child of Array.from(cf.children)) {
      const l = child.localName;
      // calcext:condition carries the rule AND, through its parent's target-range-address, the
      // cells it covers - which the <style:map> half cannot supply in a LibreOffice file, since
      // the style it names is applied to nothing. Read it here; buildOdsStyleMapCf then skips
      // any rule already found, so a file stating one rule in both halves yields one rule.
      if (l === "condition") {
        const parsed = parseCalcextCondition(attrByLocal(child, "value") ?? "");
        const applied = attrByLocal(child, "apply-style-name") ?? "";
        // The two halves name the style differently: calcext by display name, style:map by the
        // escaped style:name. Try the raw name first, then resolve it as a display name.
        const cs = parsed ? (styles.cell.get(applied) ?? styles.cell.get(styles.displayName.get(applied) ?? "")) : undefined;
        if (parsed && cs) rules.push({ ...parsed, priority: priority++, dxf: { bg: cs.bg, color: cs.color, bold: cs.bold, italic: cs.italic } });
      } else if (l === "date-is") {
        // A time-period rule, which is its own element rather than a condition - and names the
        // style it applies with calcext:style, NOT the apply-style-name every sibling uses.
        const period = CALCEXT_DATE_PERIODS[(attrByLocal(child, "date") ?? "").toLowerCase()];
        const applied = attrByLocal(child, "style") ?? attrByLocal(child, "apply-style-name") ?? "";
        const cs = styles.cell.get(applied) ?? styles.cell.get(styles.displayName.get(applied) ?? "");
        if (period && cs) rules.push({ type: "timePeriod", priority: priority++, timePeriod: period, dxf: { bg: cs.bg, color: cs.color, bold: cs.bold, italic: cs.italic } });
      } else if (l === "color-scale") {
        const entries = kidsByLocal(child, "color-scale-entry");
        rules.push({ type: "colorScale", priority: priority++, colorScale: { cfvo: entries.map(cfvo), colors: entries.map(colorOf) } });
      } else if (l === "data-bar") {
        const entries = kidsByLocal(child, "formatting-entry");
        rules.push({ type: "dataBar", priority: priority++, dataBar: { color: attrByLocal(child, "positive-color") ?? "#638ec6", min: entries[0] ? cfvo(entries[0]) : { type: "min" }, max: entries[entries.length - 1] ? cfvo(entries[entries.length - 1]!) : { type: "max" } } });
      } else if (l === "icon-set") {
        const entries = kidsByLocal(child, "formatting-entry");
        rules.push({ type: "iconSet", priority: priority++, iconSet: { set: attrByLocal(child, "icon-set-type") ?? "3TrafficLights1", cfvo: entries.map((e) => ({ ...cfvo(e), gte: true })) } });
      }
    }
    if (!rules.length) continue;
    for (const [sheetName, ranges] of perSheet)
      (bySheet.get(sheetName) ?? bySheet.set(sheetName, []).get(sheetName)!).push({ ranges, rules });
  }
  return bySheet;
}

// AutoFilter: an ODF <table:database-range table:display-filter-buttons="true"> whose
// target-range-address names the sheet + range -> sheet.autoFilter (shows the filter carets).
function readOdsAutoFilter(wb: Workbook): void {
  const doc = wb.contentDoc;
  if (!doc) return;
  for (const dr of Array.from(doc.getElementsByTagName("*")).filter((e) => e.localName === "database-range")) {
    if (dr.getAttribute("table:display-filter-buttons") !== "true" && attrByLocal(dr, "display-filter-buttons") !== "true") continue;
    const target = attrByLocal(dr, "target-range-address");
    if (!target) continue;
    const a1 = odfAddrToA1(target.replace(/\$/g, ""));
    const bang = a1.indexOf("!");
    const sheetName = bang >= 0 ? a1.slice(0, bang) : "";
    const body = (bang >= 0 ? a1.slice(bang + 1) : a1).split(":");
    const p1 = parseA1Ref(body[0] ?? ""); const p2 = body[1] ? parseA1Ref(body[1]) : p1;
    const sheet = wb.sheets.find((s) => s.name === sheetName) ?? (sheetName === "" ? wb.sheets[0] : undefined);
    if (!sheet || !p1 || !p2) continue;
    sheet.autoFilter = { r1: Math.min(p1.row, p2.row), c1: Math.min(p1.col, p2.col), r2: Math.max(p1.row, p2.row), c2: Math.max(p1.col, p2.col) };
  }
}

// LibreOffice sparklines: <calcext:sparkline-groups> is a child of <table:table> (after the rows).
// Each group carries the type + colours; each <calcext:sparkline> binds a host cell-address to a
// data-range. Populates sheet.sparklines (rendered by the same mini-chart drawer as xlsx).
function readOdsSparklines(wb: Workbook): void {
  const doc = wb.contentDoc;
  if (!doc) return;
  for (const group of Array.from(doc.getElementsByTagName("*")).filter((e) => e.localName === "sparkline-group")) {
    let t: Element | null = group.parentElement;
    while (t && t.localName !== "table") t = t.parentElement;
    const sheet = t ? wb.sheets.find((s) => s.tableEl === t) : undefined;
    if (!sheet) continue;
    const type = (attrByLocal(group, "type") as "line" | "column" | "stacked") || "line";
    const colorRaw = attrByLocal(group, "color-series") || "#376092";
    const color = colorRaw.startsWith("#") ? colorRaw : `#${colorRaw}`;
    const negRaw = attrByLocal(group, "color-negative");
    const negColor = negRaw ? (negRaw.startsWith("#") ? negRaw : `#${negRaw}`) : undefined;
    for (const sp of Array.from(group.getElementsByTagName("*")).filter((e) => e.localName === "sparkline")) {
      const addr = attrByLocal(sp, "cell-address");
      const data = attrByLocal(sp, "data-range");
      if (!addr || !data) continue;
      const hostA1 = odfRefToA1(addr.replace(/\$/g, ""));
      const p = parseA1Ref((hostA1.includes("!") ? hostA1.split("!")[1]! : hostA1).split(":")[0]!);
      if (!p) continue;
      (sheet.sparklines ??= []).push({ type, color, negColor, host: { r: p.row, c: p.col }, dataRef: odfAddrToA1(data.replace(/\$/g, "")) });
    }
  }
}

// One ODF range/address -> { sheet, r1..c2 } (1-based inclusive), or null.
function odfRange(addr: string | null): { sheet: string; r1: number; c1: number; r2: number; c2: number } | null {
  if (!addr) return null;
  const a1 = odfAddrToA1(addr.replace(/\$/g, ""));
  const bang = a1.indexOf("!");
  const sheet = bang >= 0 ? a1.slice(0, bang) : "";
  const body = (bang >= 0 ? a1.slice(bang + 1) : a1).split(":");
  const p1 = parseA1Ref(body[0] ?? ""); const p2 = body[1] ? parseA1Ref(body[1]) : p1;
  if (!p1 || !p2) return null;
  return { sheet, r1: Math.min(p1.row, p2.row), c1: Math.min(p1.col, p2.col), r2: Math.max(p1.row, p2.row), c2: Math.max(p1.col, p2.col) };
}

// Data-pilot (pivot) tables: <table:data-pilot-table> carries the output target-range-address and,
// per source field, an orientation (row/column/data/page). Read-only: the output already renders as
// the cells LibreOffice materialised; this models the definition so the UI can surface it.
function readOdsPivots(wb: Workbook): void {
  const doc = wb.contentDoc;
  if (!doc) return;
  for (const pt of Array.from(doc.getElementsByTagName("*")).filter((e) => e.localName === "data-pilot-table")) {
    const target = odfRange(attrByLocal(pt, "target-range-address"));
    const host = target ? (wb.sheets.find((s) => s.name === target.sheet) ?? (target.sheet === "" ? wb.sheets[0] : undefined)) : wb.sheets[0];
    if (!host) continue;
    const info: import("../../core/model").PivotTableInfo = { name: attrByLocal(pt, "name") ?? "DataPilot", rowFields: [], colFields: [], pageFields: [], dataFields: [] };
    if (target) info.targetRange = { r1: target.r1, c1: target.c1, r2: target.r2, c2: target.c2 };
    const src = Array.from(pt.children).find((c) => c.localName === "source-cell-range");
    const srcR = src ? odfRange(attrByLocal(src, "cell-range-address")) : null;
    if (srcR) { info.sourceSheet = srcR.sheet; info.sourceRange = { r1: srcR.r1, c1: srcR.c1, r2: srcR.r2, c2: srcR.c2 }; }
    info.hostSheet = host.name;
    // Map source-field-name -> column offset within the source range, to reconstruct the spec.
    const srcSheet = srcR ? wb.sheets.find((s) => s.name === srcR.sheet) : undefined;
    const nameOff = new Map<string, number>();
    if (srcR && srcSheet) for (let c = 0; c <= srcR.c2 - srcR.c1; c++) { const nm = (getCell(srcSheet, srcR.r1, srcR.c1 + c)?.value ?? "").trim(); if (nm && !nameOff.has(nm)) nameOff.set(nm, c); }
    const rows: number[] = [], cols: number[] = [], values: { field: number; func: import("../../core/pivot").PivotFunc }[] = [], pages: { field: number; item: number | null }[] = [];
    let subtotals = false, resolvable = !!(srcR && srcSheet);
    const hasSubtotal = (f: Element): boolean => Array.from(f.getElementsByTagName("*")).some((e) => e.localName === "data-pilot-subtotal" || e.localName === "data-pilot-subtotals");
    const pageMember = (f: Element): number | null => {
      const mem = Array.from(f.getElementsByTagName("*")).find((e) => e.localName === "data-pilot-member" && attrByLocal(e, "display") === "true");
      const off = nameOff.get(attrByLocal(f, "source-field-name") ?? "");
      if (!mem || off == null || !srcSheet || !srcR) return null;
      const nm = attrByLocal(mem, "name");
      const items = pivotColumnItems(srcSheet, { r1: srcR.r1, c1: srcR.c1, r2: srcR.r2, c2: srcR.c2 }, off);
      const i = items.findIndex((it) => String(it.value) === nm);
      return i >= 0 ? i : null;
    };
    for (const f of Array.from(pt.children)) {
      if (f.localName !== "data-pilot-field") continue;
      const name = attrByLocal(f, "source-field-name");
      if (!name) continue; // the values-layout placeholder has no source field
      const orient = attrByLocal(f, "orientation");
      const off = nameOff.get(name);
      if (off == null) resolvable = false;
      if (orient === "row") { info.rowFields.push(name); if (off != null) rows.push(off); if (hasSubtotal(f)) subtotals = true; }
      else if (orient === "column") { info.colFields.push(name); if (off != null) cols.push(off); if (hasSubtotal(f)) subtotals = true; }
      else if (orient === "page") { info.pageFields.push(name); if (off != null) pages.push({ field: off, item: pageMember(f) }); }
      else if (orient === "data") {
        const fn = (attrByLocal(f, "function") ?? "").toLowerCase();
        info.dataFields.push({ name, func: fn && fn !== "auto" ? fn : "sum" });
        if (off != null) values.push({ field: off, func: ODF_TO_FUNC[fn] ?? "sum" });
      }
    }
    if (resolvable && srcR && values.length) info.authorSpec = { source: { r1: srcR.r1, c1: srcR.c1, r2: srcR.r2, c2: srcR.c2 }, rows, cols, values, pages: pages.length ? pages : undefined, subtotals: subtotals || undefined };
    (host.pivotTables ??= []).push(info);
  }
}

/** Cells a workbook may make out of repeat counts: more is a decompression bomb, not a sheet. */
const REPEATED_CELLS_MAX = 1_000_000;

export function readOdsTable(sheet: Sheet, table: Element, styles: OdsStyles, budget = { cells: REPEATED_CELLS_MAX }): void {
  // Column widths + hidden state: walk <table:table-column> (each may repeat) and map to px.
  const cols = new Map<number, number>();
  const hiddenCols = new Set<number>();
  const isHidden = (el: Element): boolean => {
    const v = el.getAttribute("table:visibility");
    return v === "collapse" || v === "filter";
  };
  let colIdx = 0;
  const colOutline = new Map<number, number>();
  // ODF nests grouped columns in <table:table-column-group>; the nesting depth IS the outline level,
  // and a group with table:display="false" is collapsed (its columns are hidden).
  const collectCols = (parent: Element, depth = 0, groupHidden = false) => {
    for (const ch of Array.from(parent.children)) {
      if (ch.localName === "table-column") {
        const rep = Math.max(1, Number(ch.getAttribute("table:number-columns-repeated") || "1"));
        const w = styles.colW.get(ch.getAttribute("table:style-name") ?? "");
        const hidden = isHidden(ch) || groupHidden;
        for (let i = 0; i < Math.min(rep, REPEAT_CAP); i++) {
          colIdx++;
          if (w) cols.set(colIdx, w);
          if (hidden) hiddenCols.add(colIdx);
          if (depth > 0) colOutline.set(colIdx, depth);
        }
      } else if (ch.localName === "table-column-group") {
        collectCols(ch, depth + 1, groupHidden || ch.getAttribute("table:display") === "false");
      } else if (ch.localName === "table-header-columns" || ch.localName === "table-columns") {
        collectCols(ch, depth, groupHidden);
      }
    }
  };
  collectCols(table);
  if (cols.size) sheet.colWidths = cols;
  if (hiddenCols.size) sheet.hiddenCols = hiddenCols;
  if (colOutline.size) sheet.colOutline = colOutline;

  let rowNum = 0;
  const rows: { el: Element; header: boolean; depth: number; groupHidden: boolean }[] = [];
  let headerGroupEl: Element | undefined;
  const collect = (parent: Element, header = false, depth = 0, groupHidden = false) => {
    for (const ch of Array.from(parent.children)) {
      if (ch.localName === "table-row") rows.push({ el: ch, header, depth, groupHidden });
      else if (ch.localName === "table-row-group") {
        collect(ch, header, depth + 1, groupHidden || ch.getAttribute("table:display") === "false");
      } else if (ch.localName === "table-header-rows" || ch.localName === "table-rows") {
        if (ch.localName === "table-header-rows") headerGroupEl = ch;
        collect(ch, header || ch.localName === "table-header-rows", depth, groupHidden);
      }
    }
  };
  collect(table);
  const rowOutline = new Map<number, number>();
  const rowHeights = new Map<number, number>();
  const autoRows = new Set<number>();
  const hiddenRows = new Set<number>();
  const rowStyles = new Map<number, string>();
  const rowEls = new Map<number, Element>();
  const rowRuns: { from: number; to: number; el: Element; styleOnly?: boolean }[] = [];
  const rowTails = new Map<number, { startCol: number; el: Element }>();
  const coveredEls = new Map<string, Element>();
  const merges: { r1: number; c1: number; r2: number; c2: number }[] = [];
  let headerFrom = 0;
  let headerTo = 0;
  for (const { el: rowEl, header, depth, groupHidden } of rows) {
    if (rowNum >= MAX_ROW) break; // rows past the sheet's last are dropped, as LibreOffice does
    const rrep = Math.min(MAX_ROW - rowNum, Math.max(1, Number(rowEl.getAttribute("table:number-rows-repeated") || "1")));
    const rowStyle = rowEl.getAttribute("table:style-name") ?? undefined;
    const rh = styles.rowH.get(rowStyle ?? "");
    const parsedCells = parseOdsRow(rowEl, styles);
    const rowHasContent = parsedCells.some((c) => c.has);
    const tail = parsedCells.find((c) => c.tailEl);
    // Formatting-only rows repeated many times stay one element too, like long content runs.
    const styleRun = rrep > STYLE_RUN_MAX && parsedCells.every((c) => !c.has || c.styleOnly) && (rowHasContent || !!tail);
    const copies = rowHasContent && !styleRun ? Math.min(rrep, REPEAT_CAP) : 0;
    if (styleRun) rowRuns.push({ from: rowNum + 1, to: rowNum + rrep, el: rowEl, styleOnly: true });
    else if (tail) for (let k = 0; k < Math.min(rrep, REPEAT_CAP); k++) rowTails.set(rowNum + 1 + k, { startCol: tail.startCol, el: tail.tailEl! });
    if (header) {
      if (!headerFrom) headerFrom = rowNum + 1;
      headerTo = Math.max(headerTo, rowNum + rrep);
    }
    // Keep the original row element per expanded index so its attributes
    // (visibility, default-cell-style-name, ...) survive a rebuild.
    const worthKeeping = Array.from(rowEl.attributes).some((a) => a.name !== "table:number-rows-repeated");
    if (worthKeeping) for (let k = 0; k < Math.min(rrep, REPEAT_CAP); k++) rowEls.set(rowNum + 1 + k, rowEl);
    // A content run repeated beyond the cap: the un-expanded tail is preserved verbatim.
    if (rowHasContent && rrep > REPEAT_CAP) rowRuns.push({ from: rowNum + 1 + REPEAT_CAP, to: rowNum + rrep, el: rowEl });
    const rowHidden = isHidden(rowEl) || groupHidden;
    // A grouped row is in the outline even when it holds no cells, so the gutter bar stays whole.
    if (depth > 0) for (let k = 0; k < Math.min(rrep, REPEAT_CAP); k++) rowOutline.set(rowNum + 1 + k, depth);
    if (rowHidden) for (let k = 0; k < Math.min(rrep, REPEAT_CAP); k++) hiddenRows.add(rowNum + 1 + k);
    // Charge what the repeats would build before building it.
    for (const pc of parsedCells) if (pc.has && copies * pc.span > 1) budget.cells -= copies * pc.span;
    if (budget.cells < 0) throw new Error("this .ods expands to over a million repeated cells, too many to open");
    for (let k = 0; k < copies; k++) {
      const r = rowNum + 1 + k;
      if (rh) rowHeights.set(r, rh);
      if (rh && styles.rowAuto.has(rowStyle!)) autoRows.add(r);
      if (rowHidden) hiddenRows.add(r);
      if (rowStyle) rowStyles.set(r, rowStyle);
      for (const pc of parsedCells) {
        if (!pc.has) {
          // A covered (merged-away) cell may still carry content/attributes; keep it.
          if (pc.coveredEl) for (let j = 0; j < pc.span; j++) coveredEls.set(key(r, pc.startCol + j), pc.coveredEl);
          continue;
        }
        const c = pc.cell!;
        if ((pc.colSpan ?? 1) > 1 || (pc.rowSpan ?? 1) > 1) {
          merges.push({ r1: r, c1: c.col, r2: r + (pc.rowSpan ?? 1) - 1, c2: c.col + (pc.colSpan ?? 1) - 1 });
        }
        const m = pc.matrix;
        const arrayRef = m ? `${colToLetters(c.col)}${r}:${colToLetters(c.col + m.cols - 1)}${r + m.rows - 1}` : undefined;
        for (let j = 0; j < pc.span; j++) {
          sheet.cells.set(key(r, c.col + j), arrayRef && j === 0 ? { ...c, row: r, col: c.col, arrayRef } : { ...c, row: r, col: c.col + j });
          noteExtent(sheet, r, c.col + j);
        }
      }
    }
    rowNum += rrep;
  }
  if (rowHeights.size) sheet.rowHeights = rowHeights;
  if (autoRows.size) sheet.autoRows = autoRows;
  if (hiddenRows.size) sheet.hiddenRows = hiddenRows;
  if (rowOutline.size) sheet.rowOutline = rowOutline;
  if (rowStyles.size) sheet.odsRowStyles = rowStyles;
  if (rowEls.size) sheet.odsRowEls = rowEls;
  if (rowRuns.length) sheet.odsRowRuns = rowRuns;
  if (rowTails.size) sheet.odsRowTails = rowTails;
  if (coveredEls.size) sheet.odsCoveredEls = coveredEls;
  if (headerGroupEl && headerFrom) sheet.odsHeaderRows = { el: headerGroupEl, from: headerFrom, to: headerTo };
  if (merges.length) sheet.merges = merges;
}

export interface ParsedOdsCell {
  has: boolean;
  span: number;
  startCol: number;
  colSpan?: number;
  rowSpan?: number;
  cell?: Cell;
  /** A covered-table-cell that carries content or attributes, preserved on save. */
  coveredEl?: Element;
  /** Styled but empty: formatting only, no value, formula, link, note or validation. */
  styleOnly?: boolean;
  /** A long styleOnly run ending the row, kept whole rather than expanded into cells. */
  tailEl?: Element;
  /** A matrix (array) formula's size, from table:number-matrix-*-spanned. */
  matrix?: { cols: number; rows: number };
}

/** Styled empty runs longer than this stay one element (LibreOffice pads rows to column 16384). */
const STYLE_RUN_MAX = 64;

// Per-run rich text: the first <text:p>'s text nodes + <text:span> runs, each span's style resolved
// to bold/italic/underline/strike/colour/size/font. Returned only when there is real per-run
// variation (>1 run and at least one styled span), mirroring the xlsx rich-text path.
function odsCellRuns(cellEl: Element, styles: OdsStyles): TextRun[] | undefined {
  const p = Array.from(cellEl.children).find((c) => c.localName === "p");
  if (!p) return undefined;
  const runs: TextRun[] = [];
  let styled = 0;
  for (const node of Array.from(p.childNodes)) {
    if (node.nodeType === 3) { const t = node.textContent ?? ""; if (t) runs.push({ text: t }); continue; }
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    if (el.localName === "span") {
      const cs = styles.text.get(el.getAttribute("text:style-name") ?? "") ?? {};
      const run: TextRun = { text: el.textContent ?? "" };
      if (cs.bold) run.bold = true;
      if (cs.italic) run.italic = true;
      if (cs.underline) run.underline = true;
      if (cs.strike) run.strike = true;
      if (cs.color) run.color = cs.color;
      if (cs.fontSize) run.size = cs.fontSize;
      if (cs.fontFamily) run.font = cs.fontFamily;
      if (run.bold || run.italic || run.underline || run.strike || run.color || run.size || run.font) styled++;
      if (run.text) runs.push(run);
    } else if (el.localName === "a") {
      // A link on part of the text. Keeping it as a run's own property is what lets a cell carry
      // several, and lets an edit elsewhere in the cell leave them where they were.
      const href = el.getAttribute("xlink:href") ?? "";
      const run: TextRun = { text: el.textContent ?? "" };
      if (href) run.link = href.startsWith("#") ? { href: odfLinkToA1(href), internal: true } : { href };
      // A styled anchor carries its style on an inner span, or on itself.
      const cs = styles.text.get(el.getAttribute("text:style-name") ?? "") ?? {};
      if (cs.bold) run.bold = true;
      if (cs.italic) run.italic = true;
      if (cs.color) run.color = cs.color;
      if (run.text) { runs.push(run); if (run.link) styled++; }
    } else if (el.localName === "s") {
      runs.push({ text: " ".repeat(Math.min(32767, Math.max(1, Number(el.getAttribute("text:c")) || 1))) });
    }
  }
  // Runs are worth keeping when the cell is made of several pieces and at least one of them is
  // distinctive; a single anchor covering everything is the whole-cell link the reader already has.
  return styled > 0 && runs.length > 1 ? runs : undefined;
}

export function parseOdsRow(rowEl: Element, styles: OdsStyles): ParsedOdsCell[] {
  const out: ParsedOdsCell[] = [];
  let col = 0;
  for (const cellEl of Array.from(rowEl.children)) {
    const local = cellEl.localName;
    if (local !== "table-cell" && local !== "covered-table-cell") continue;
    // Columns past the last one a sheet can have are dropped, as LibreOffice drops them.
    if (col >= MAX_COL) break;
    const crep = Math.min(MAX_COL - col, Math.max(1, Number(cellEl.getAttribute("table:number-columns-repeated") || "1")));
    const startCol = col + 1;
    col += crep;
    if (local === "covered-table-cell") {
      // Merged-away cell: keep it when it carries anything beyond the repeat count.
      const worth = cellEl.children.length > 0 || Array.from(cellEl.attributes).some((a) => a.name !== "table:number-columns-repeated");
      out.push({ has: false, span: Math.min(crep, REPEAT_CAP), startCol, coveredEl: worth ? cellEl : undefined });
      continue;
    }
    const colSpan = Math.max(1, Number(cellEl.getAttribute("table:number-columns-spanned") || "1"));
    const rowSpan = Math.max(1, Number(cellEl.getAttribute("table:number-rows-spanned") || "1"));
    const valueType = cellEl.getAttribute("office:value-type");
    const formulaRaw = cellEl.getAttribute("table:formula") ?? undefined;
    const style = cellEl.getAttribute("table:style-name") ?? undefined;
    const text = odsCellText(cellEl);
    let value = "";
    let kind: CellKind = "blank";
    let display: string | undefined;
    let numFmt: string | undefined;
    let odsValueType: string | undefined;
    let odsCurrency: string | undefined;
    let phonetic: Phonetic[] | undefined;
    if (valueType === "float" || valueType === "percentage" || valueType === "currency") {
      value = cellEl.getAttribute("office:value") ?? text;
      // ODF stores the producer's formatted text in <text:p>; use it as the display.
      if (text !== "" && text !== value) display = text;
      kind = "n";
      if (valueType !== "float") {
        odsValueType = valueType;
        odsCurrency = cellEl.getAttribute("office:currency") ?? undefined;
        if (valueType === "percentage") numFmt = "0.00%";
      }
    } else if (valueType === "boolean") {
      value = cellEl.getAttribute("office:boolean-value") === "true" ? "TRUE" : "FALSE";
      kind = "b";
    } else if (valueType === "error" && formulaRaw) {
      // Excel's ODF export states an error result with its own (non-standard) value type.
      value = odfErrorValue(cellEl.getAttribute("office:string-value") || text);
      kind = "e";
    } else if (valueType === "string" && formulaRaw && cellEl.getAttribute("calcext:value-type") === "error") {
      // LibreOffice stores an error result as an empty string, with the error's (localised) text shown.
      value = odfErrorValue(text);
      kind = "e";
    } else if (valueType === "string") {
      const rich = odsCellRich(cellEl); // base text + furigana (text:ruby), not the reading folded in
      value = cellEl.getAttribute("office:string-value") ?? rich.text;
      phonetic = rich.phonetic;
      kind = "s";
    } else if (valueType === "date") {
      // Model dates as serials so arithmetic and re-formatting work; the
      // producer's formatted <text:p> stays as the display.
      const iso = cellEl.getAttribute("office:date-value") ?? "";
      const serial = iso === "" ? null : isoToSerial(iso);
      if (serial != null) {
        value = numToStr(serial);
        kind = "n";
        odsValueType = "date";
        numFmt = iso.includes("T") ? "yyyy-mm-dd hh:mm:ss" : "yyyy-mm-dd";
      } else {
        value = iso || text;
        kind = value === "" ? "blank" : "s";
      }
      if (text !== "" && text !== value) display = text;
    } else if (valueType === "time") {
      const dur = cellEl.getAttribute("office:time-value") ?? "";
      const serial = dur === "" ? null : durationToSerial(dur);
      if (serial != null) {
        value = numToStr(serial);
        kind = "n";
        odsValueType = "time";
        numFmt = "hh:mm:ss";
      } else {
        value = dur || text;
        kind = value === "" ? "blank" : "s";
      }
      if (text !== "" && text !== value) display = text;
    } else {
      const rich = odsCellRich(cellEl);
      value = rich.text;
      phonetic = rich.phonetic;
      kind = value === "" ? "blank" : "s";
    }
    const link = odsCellLink(cellEl);
    const linkPartial = link ? !odsLinkIsWholeCell(cellEl) : undefined;
    const comments = odsCellComments(cellEl);
    const richRuns = kind === "s" && !phonetic ? odsCellRuns(cellEl, styles) : undefined;
    const odsValidationName = cellEl.getAttribute("table:content-validation-name") ?? undefined;
    // A cell that anchors a picture, an object or a shape keeps its element even when it holds no
    // value, so typing into it patches the element rather than building one without the frame.
    const anchorsDrawing = Array.from(cellEl.children).some((c) => c.localName !== "p" && c.localName !== "annotation");
    const has = value !== "" || formulaRaw != null || style != null || link != null || comments != null || odsValidationName != null || anchorsDrawing;
    const styleOnly = has && value === "" && formulaRaw == null && link == null && comments == null && odsValidationName == null && cellEl.children.length === 0;
    if (styleOnly && crep > STYLE_RUN_MAX && !cellEl.nextElementSibling && colSpan === 1 && rowSpan === 1) {
      out.push({ has: false, span: crep, startCol, styleOnly, tailEl: cellEl });
      continue;
    }
    if (!has) {
      out.push({ has: false, span: crep, startCol });
      continue;
    }
    const cell: Cell = {
      row: 0,
      col: startCol,
      value,
      kind,
      display: display ?? (kind === "n" && numFmt != null ? formatNumber(numFmt, value) ?? undefined : undefined),
      // An English-style producer text can still follow the user's region; any other is kept as is.
      displayRaw: display != null && !(kind === "n" && odsValueType !== "date" && odsValueType !== "time" && isInvariantText(display, value)) ? true : undefined,
      numFmt,
      odsValueType,
      odsCurrency,
      formula: formulaRaw ? odfToA1(formulaRaw) : undefined,
      // ODF states a formula cell's result with office:value-type. Without one, the producer
      // stored the formula and no result, and the grid has nothing to draw until it is computed.
      ...(formulaRaw && !valueType ? { uncomputed: true } : {}),
      odfFormula: formulaRaw,
      style,
      cellStyle: style ? styles.cell.get(style) : undefined,
      el: cellEl,
      phonetic,
      link,
      linkPartial,
      comments,
      richRuns,
      odsValidationName,
    };
    const mCols = Number(cellEl.getAttribute("table:number-matrix-columns-spanned") || "0");
    const mRows = Number(cellEl.getAttribute("table:number-matrix-rows-spanned") || "0");
    const matrix = formulaRaw && (mCols > 0 || mRows > 0) ? { cols: Math.max(1, mCols), rows: Math.max(1, mRows) } : undefined;
    // LibreOffice never spills: a formula outside a matrix reads a range on its own row/column.
    if (formulaRaw && !matrix) cell.implicit = true;
    out.push({ has: true, span: Math.min(crep, REPEAT_CAP), startCol, colSpan, rowSpan, cell, styleOnly, matrix });
  }
  return out;
}


/** Whether a sheet's table style says `table:display="false"`. */
function tableHidden(doc: Document, table: Element): boolean {
  const name = table.getAttribute("table:style-name");
  if (!name) return false;
  for (const st of Array.from(doc.getElementsByTagName("style:style"))) {
    if (st.getAttribute("style:name") !== name || st.getAttribute("style:family") !== "table") continue;
    const props = Array.from(st.children).find((e) => e.localName === "table-properties");
    return props?.getAttribute("table:display") === "false";
  }
  return false;
}
