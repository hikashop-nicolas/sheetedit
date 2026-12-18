import type { Cell, Sheet } from "../../core/model";
import { key, parseA1Ref, colToLetters } from "../../core/model";
import { strToU8 } from "fflate";

// A worksheet's <sheetData> is read straight from the part's bytes, without building a DOM for it.
// Its rows stay as byte ranges of the original part until an edit needs one as an element, and a
// save splices the untouched ones back verbatim, so a big sheet never holds its cells twice.

/** Thrown when the rows use XML the byte scanner does not follow; the caller parses a DOM instead. */
export class ScanFallback extends Error {}

/** One <c> as the scanner saw it; reused between cells, so copy what you keep. */
export interface RawCell {
  row: number;
  col: number;
  t: string | null;
  s: string | null;
  cm: boolean;
  hasF: boolean;
  fText: string;
  fT: string | null;
  fRef: string | null;
  fSi: string | null;
  hasV: boolean;
  vText: string;
  hasIs: boolean;
  /** The raw <is>...</is> markup of an inline string, decoded by the caller. */
  isXml: string;
}

/** The attributes of a <row> the reader keeps. */
export interface RawRow {
  r: number;
  explicit: boolean;
  /** The row or one of its cells leaves its position implicit (no r). */
  implicit: boolean;
  ht: string | null;
  customHeight: string | null;
  hidden: string | null;
  outlineLevel: string | null;
  collapsed: string | null;
}

interface PendingRows {
  bytes: Uint8Array;
  r: Int32Array;
  start: Int32Array;
  end: Int32Array;
  done: Uint8Array;
  /** Rows that give no r for themselves or a cell; a save spells their positions out. */
  implicit: number[];
  left: number;
  /** The root's namespace declarations, so a row parsed on its own resolves its prefixes. */
  xmlns: string;
  /** The root's own prefix (x: from the Open XML SDK), dropped from rows as they leave the part. */
  prefix: string;
}

const pending = new WeakMap<Sheet, PendingRows>();

const LT = 60, GT = 62, SLASH = 47, EQ = 61, DQ = 34, SQ = 39, AMP = 38, BANG = 33, QM = 63, COLON = 58;
const N_OTHER = 0, N_ROW = 1, N_C = 2, N_F = 3, N_V = 4, N_IS = 5;
const isWs = (c: number): boolean => c === 32 || c === 9 || c === 10 || c === 13;
const utf8 = new TextDecoder("utf-8", { ignoreBOM: true }); // a value may start with U+FEFF

function indexOfSeq(b: Uint8Array, seq: number[], from: number, to: number): number {
  const first = seq[0]!;
  outer: for (let i = b.indexOf(first, from); i >= 0 && i + seq.length <= to; i = b.indexOf(first, i + 1)) {
    for (let k = 1; k < seq.length; k++) if (b[i + k] !== seq[k]) continue outer;
    return i;
  }
  return -1;
}
function lastIndexOfSeq(b: Uint8Array, seq: number[], min: number): number {
  outer: for (let i = b.lastIndexOf(seq[0]!); i >= min; i = b.lastIndexOf(seq[0]!, i - 1)) {
    for (let k = 1; k < seq.length; k++) if (b[i + k] !== seq[k]) continue outer;
    return i;
  }
  return -1;
}
const bytesOf = (s: string): number[] => [...s].map((c) => c.charCodeAt(0));
const SD_OPEN = bytesOf("<sheetData");
const SD_CLOSE = bytesOf("</sheetData>");

const ENT: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
function decodeEntities(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (m, e: string) => {
    if (e[0] !== "#") return ENT[e] ?? m;
    const n = e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
    return Number.isFinite(n) ? String.fromCodePoint(n) : m;
  });
}

/** Text between two offsets as an XML parser reports it: UTF-8, entities resolved, line ends as \n. */
function text(b: Uint8Array, s: number, e: number): string {
  if (s >= e) return "";
  let ascii = true, amp = false, cr = false;
  for (let i = s; i < e; i++) {
    const c = b[i]!;
    if (c >= 0x80) { ascii = false; break; }
    if (c === AMP) amp = true;
    else if (c === 13) cr = true;
  }
  let out: string;
  if (ascii && e - s <= 16) { out = ""; for (let k = s; k < e; k++) out += String.fromCharCode(b[k]!); }
  else if (ascii && e - s < 2048) out = String.fromCharCode.apply(null, b.subarray(s, e) as unknown as number[]);
  else {
    out = utf8.decode(b.subarray(s, e));
    amp = out.includes("&");
    cr = out.includes("\r");
  }
  if (cr) out = out.replace(/\r\n?/g, "\n");
  if (amp) out = decodeEntities(out);
  return out;
}

/** Where the rows of a worksheet part sit: the bytes between <sheetData> and </sheetData>. */
export function sheetDataSpan(b: Uint8Array, prefix = ""): { open: number; inner: number; close: number } | null {
  // A prefixed root may still hold an unprefixed <sheetData> under a default namespace.
  if (prefix && indexOfSeq(b, bytesOf(`<${prefix}:sheetData`), 0, b.length) < 0) prefix = "";
  const openSeq = prefix ? bytesOf(`<${prefix}:sheetData`) : SD_OPEN;
  const open = indexOfSeq(b, openSeq, 0, b.length);
  if (open < 0 || indexOfSeq(b, bytesOf("<!DOCTYPE"), 0, open) >= 0) return null;
  const gt = b.indexOf(GT, open);
  if (gt < 0 || b[gt - 1] === SLASH) return null; // <sheetData/>: nothing to scan
  const after = b[open + openSeq.length]!;
  if (after !== GT && !isWs(after)) return null;
  const close = lastIndexOfSeq(b, prefix ? bytesOf(`</${prefix}:sheetData>`) : SD_CLOSE, gt + 1);
  if (close < 0) return null;
  return { open, inner: gt + 1, close };
}

type Slot = "r" | "t" | "s" | "cm" | "ht" | "customHeight" | "hidden" | "outlineLevel" | "collapsed" | "ref" | "si";
type Attrs = { [K in Exclude<Slot, "cm">]: string | null } & { cm: boolean };

const eq = (b: Uint8Array, at: number, word: string): boolean => {
  for (let k = 0; k < word.length; k++) if (b[at + k] !== word.charCodeAt(k)) return false;
  return true;
};
/** Which kept attribute a name is, read from its bytes; null for the ones the reader ignores. */
function attrSlot(b: Uint8Array, at: number, len: number): Slot | null {
  const c = b[at];
  switch (len) {
    case 1: return c === 114 ? "r" : c === 116 ? "t" : c === 115 ? "s" : null;
    case 2: return eq(b, at, "cm") ? "cm" : eq(b, at, "ht") ? "ht" : eq(b, at, "si") ? "si" : null;
    case 3: return eq(b, at, "ref") ? "ref" : null;
    case 6: return eq(b, at, "hidden") ? "hidden" : null;
    case 9: return eq(b, at, "collapsed") ? "collapsed" : null;
    case 12: return eq(b, at, "customHeight") ? "customHeight" : eq(b, at, "outlineLevel") ? "outlineLevel" : null;
    default: return null;
  }
}

/**
 * Walk the rows and cells between `from` and `to`, reporting each. Anything the scanner does not
 * model (comments, CDATA, prefixed names, rows out of order) throws ScanFallback.
 */
export function scanSheetData(
  b: Uint8Array,
  from: number,
  to: number,
  onRow: (row: RawRow, start: number, end: number) => void,
  onCell: (cell: RawCell, cacheStart: number, cacheEnd: number) => void,
  prefix = "",
): void {
  // The root's own prefix, which the DOM reader strips; other prefixes are not followed.
  const pre = bytesOf(prefix);
  const cell: RawCell = { row: 0, col: 0, t: null, s: null, cm: false, hasF: false, fText: "", fT: null, fRef: null, fSi: null, hasV: false, vText: "", hasIs: false, isXml: "" };
  const row: RawRow = { r: 0, explicit: false, implicit: false, ht: null, customHeight: null, hidden: null, outlineLevel: null, collapsed: null };
  let i = from;
  let prevRow = 0;
  const at: Attrs = { r: null, t: null, s: null, cm: false, ht: null, customHeight: null, hidden: null, outlineLevel: null, collapsed: null, ref: null, si: null };

  // Reads a tag name at i (just past "<") as one of the N_ codes, leaving i after the name.
  const readName = (): number => {
    let s = i;
    while (i < to) {
      const c = b[i]!;
      if (isWs(c) || c === GT || c === SLASH) break;
      if (c === COLON) {
        if (!pre.length || i - s !== pre.length || !pre.every((x, k) => b[s + k] === x)) throw new ScanFallback("prefixed name");
        s = i + 1;
      }
      i++;
    }
    const len = i - s, c0 = b[s];
    if (len === 1) return c0 === 99 ? N_C : c0 === 102 ? N_F : c0 === 118 ? N_V : N_OTHER;
    if (len === 3 && c0 === 114 && b[s + 1] === 111 && b[s + 2] === 119) return N_ROW;
    if (len === 2 && c0 === 105 && b[s + 1] === 115) return N_IS;
    return N_OTHER;
  };
  // Reads attributes up to ">" or "/>" into `at`; returns whether the element closed itself.
  const readAttrs = (): boolean => {
    at.r = at.t = at.s = at.ht = at.customHeight = at.hidden = at.outlineLevel = at.collapsed = at.ref = at.si = null;
    at.cm = false;
    for (;;) {
      while (i < to && isWs(b[i]!)) i++;
      if (i >= to) throw new ScanFallback("truncated tag");
      const c = b[i]!;
      if (c === GT) { i++; return false; }
      if (c === SLASH) {
        if (b[i + 1] !== GT) throw new ScanFallback("bad tag");
        i += 2;
        return true;
      }
      const ns = i;
      while (i < to && b[i] !== EQ && !isWs(b[i]!) && b[i] !== GT) i++;
      // An attribute in the root's prefix stops the DOM reader from stripping it, so it stops here too.
      if (pre.length && b[ns + pre.length] === COLON && pre.every((x, k) => b[ns + k] === x)) throw new ScanFallback("prefixed attribute");
      const slot = attrSlot(b, ns, i - ns);
      while (i < to && isWs(b[i]!)) i++;
      if (b[i] !== EQ) throw new ScanFallback("attribute without value");
      i++;
      while (i < to && isWs(b[i]!)) i++;
      const q = b[i];
      if (q !== DQ && q !== SQ) throw new ScanFallback("unquoted attribute");
      const vs = ++i;
      const ve = b.indexOf(q, vs);
      if (ve < 0 || ve >= to) throw new ScanFallback("unterminated attribute");
      i = ve + 1;
      if (slot == null) continue;
      if (slot === "cm") { at.cm = true; continue; }
      let v = text(b, vs, ve);
      if (v.includes("\t") || v.includes("\n")) v = v.replace(/[\t\n]/g, " "); // attribute value normalization
      at[slot] = v;
    }
  };
  // Expects "</name>" at i.
  const readClose = (name: number): void => {
    if (b[i] !== LT || b[i + 1] !== SLASH) throw new ScanFallback("mixed content");
    i += 2;
    const n = readName();
    while (i < to && isWs(b[i]!)) i++;
    if (n !== name || b[i] !== GT) throw new ScanFallback("mismatched close");
    i++;
  };
  // Skips an element whose start tag was just read (not self-closed), nested content included.
  const skipElement = (): void => {
    let depth = 1;
    while (depth > 0) {
      const lt = b.indexOf(LT, i);
      if (lt < 0 || lt >= to) throw new ScanFallback("truncated element");
      i = lt + 1;
      const c = b[i];
      if (c === BANG || c === QM) throw new ScanFallback("markup declaration");
      if (c === SLASH) { i++; readName(); const gt = b.indexOf(GT, i); i = gt + 1; depth--; continue; }
      readName();
      if (!readAttrs()) depth++;
    }
  };
  // The element's text content (no child elements), after its start tag.
  const readText = (name: number, selfClosed: boolean): string => {
    if (selfClosed) return "";
    const lt = b.indexOf(LT, i);
    if (lt < 0 || lt >= to) throw new ScanFallback("truncated text");
    const s = text(b, i, lt);
    i = lt;
    readClose(name);
    return s;
  };

  while (i < to) {
    const lt = b.indexOf(LT, i);
    if (lt < 0 || lt >= to) break; // trailing whitespace
    i = lt + 1;
    const c0 = b[i];
    if (c0 === BANG || c0 === QM) throw new ScanFallback("markup declaration");
    if (c0 === SLASH) throw new ScanFallback("stray close tag");
    const name = readName();
    if (name !== N_ROW) throw new ScanFallback("unexpected element in sheetData");
    const rowStart = lt;
    const selfClosed = readAttrs();
    const rAttr = at.r;
    // A row without r is the one after the previous row, as Excel reads it.
    const rowNum = rAttr ? Number(rAttr) : prevRow + 1;
    if (!Number.isInteger(rowNum) || rowNum <= prevRow) throw new ScanFallback("rows out of order");
    prevRow = rowNum;
    row.r = rowNum;
    row.explicit = !!rAttr;
    row.implicit = !rAttr;
    row.ht = at.ht;
    row.customHeight = at.customHeight;
    row.hidden = at.hidden;
    row.outlineLevel = at.outlineLevel;
    row.collapsed = at.collapsed;
    let colCursor = 0;
    if (!selfClosed) {
      for (;;) {
        const lt2 = b.indexOf(LT, i);
        if (lt2 < 0 || lt2 >= to) throw new ScanFallback("truncated row");
        i = lt2 + 1;
        const c1 = b[i];
        if (c1 === BANG || c1 === QM) throw new ScanFallback("markup declaration");
        if (c1 === SLASH) { i = lt2; readClose(N_ROW); break; }
        const cname = readName();
        if (cname !== N_C) throw new ScanFallback("unexpected element in row");
        const cSelf = readAttrs();
        const ref = at.r;
        let r = rowNum, col: number;
        let skip = false;
        if (ref) {
          const at = parseA1Ref(ref);
          if (!at) { skip = true; col = 0; }
          else { r = at.row; col = colCursor = at.col; }
        } else { col = ++colCursor; row.implicit = true; }
        if (r !== rowNum) throw new ScanFallback("cell outside its row");
        cell.row = r;
        cell.col = col;
        cell.t = at.t;
        cell.s = at.s;
        cell.cm = at.cm;
        cell.hasF = cell.hasV = cell.hasIs = false;
        cell.fText = cell.vText = cell.isXml = "";
        cell.fT = cell.fRef = cell.fSi = null;
        // The only safe byte replacement is a formula followed by zero or one
        // value elements. Anything more complicated uses the normal DOM writer.
        let cacheStart = -1, cacheEnd = -1, children = 0;
        if (!cSelf) {
          for (;;) {
            const lt3 = b.indexOf(LT, i);
            if (lt3 < 0 || lt3 >= to) throw new ScanFallback("truncated cell");
            i = lt3 + 1;
            const c2 = b[i];
            if (c2 === BANG || c2 === QM) throw new ScanFallback("markup declaration");
            if (c2 === SLASH) { i = lt3; readClose(N_C); break; }
            const ename = readName();
            const eSelf = readAttrs();
            children++;
            // The first of each kind wins, as firstByLocal finds it.
            if (ename === N_F) {
              const fT = at.t, fRef = at.ref, fSi = at.si;
              const ft = readText(N_F, eSelf);
              if (children === 1) cacheStart = cacheEnd = i;
              if (!cell.hasF) { cell.hasF = true; cell.fText = ft; cell.fT = fT; cell.fRef = fRef; cell.fSi = fSi; }
            } else if (ename === N_V) {
              const vt = readText(N_V, eSelf);
              if (children === 2 && cacheStart >= 0) { cacheStart = lt3; cacheEnd = i; }
              if (!cell.hasV) { cell.hasV = true; cell.vText = vt; }
            } else if (ename === N_IS) {
              const s = lt3;
              if (!eSelf) skipElement(); // to its own close, prefixed or not
              if (!cell.hasIs) { cell.hasIs = true; cell.isXml = utf8.decode(b.subarray(s, i)); }
            } else if (!eSelf) skipElement();
          }
        }
        if (!skip && r) onCell(cell, cell.hasF && children === (cell.hasV ? 2 : 1) ? cacheStart : -1, cacheEnd);
      }
    }
    onRow(row, rowStart, i);
  }
}

/** Keep a sheet's rows as byte ranges of `bytes` until something needs them as elements. */
export function deferRows(sheet: Sheet, bytes: Uint8Array, rows: { r: number[]; start: number[]; end: number[]; implicit: number[] }, root: Element, prefix = ""): void {
  const n = rows.r.length;
  if (!n) return;
  let xmlns = "";
  for (const a of Array.from(root.attributes))
    if (a.name === "xmlns" || a.name.startsWith("xmlns:")) xmlns += ` ${a.name}="${a.value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")}"`;
  pending.set(sheet, {
    bytes,
    r: Int32Array.from(rows.r),
    start: Int32Array.from(rows.start),
    end: Int32Array.from(rows.end),
    done: new Uint8Array(n),
    implicit: rows.implicit,
    left: n,
    xmlns,
    prefix,
  });
}

/** Whether some of the sheet's rows are still unparsed. */
export const hasDeferredRows = (sheet: Sheet): boolean => (pending.get(sheet)?.left ?? 0) > 0;

function findRow(p: PendingRows, r: number): number {
  let lo = 0, hi = p.r.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const v = p.r[mid]!;
    if (v === r) return mid;
    if (v < r) lo = mid + 1;
    else hi = mid - 1;
  }
  return -1;
}

/** Whether the file has this row and it is still unparsed. */
export function isRowDeferred(sheet: Sheet, r: number): boolean {
  const p = pending.get(sheet);
  if (!p || !p.left) return false;
  const i = findRow(p, r);
  return i >= 0 && !p.done[i];
}

const rowNumOf = (el: Element): number => Number(el.getAttribute("r") || "0");

/**
 * Parse these rows (or all, with "all") into the sheet's DOM, in row order, and point the model's
 * cells at their <c> elements. Rows already parsed or absent from the file are skipped.
 */
export function materializeRows(sheet: Sheet, rows: Iterable<number> | "all"): void {
  const p = pending.get(sheet);
  const sd = sheet.sheetData, doc = sheet.doc;
  if (!p || !p.left || !sd || !doc) return;
  const idx: number[] = [];
  if (rows === "all") { for (let i = 0; i < p.r.length; i++) if (!p.done[i]) idx.push(i); }
  else {
    for (const r of rows) { const i = findRow(p, r); if (i >= 0 && !p.done[i]) { p.done[i] = 1; idx.push(i); } }
    for (const i of idx) p.done[i] = 0;
    idx.sort((a, b) => a - b);
  }
  if (!idx.length) return;
  // One parse for the batch: the rows' own bytes, concatenated, under the root's namespaces.
  const parts: Uint8Array[] = [];
  let len = 0;
  for (const i of idx) { const part = p.bytes.subarray(p.start[i]!, p.end[i]!); parts.push(part); len += part.length; }
  const joined = new Uint8Array(len);
  let off = 0;
  for (const part of parts) { joined.set(part, off); off += part.length; }
  const xml = `<sheetData${p.xmlns}>${utf8.decode(unprefixed(joined, p.prefix))}</sheetData>`;
  const frag = new DOMParser().parseFromString(xml, "application/xml");
  if (frag.getElementsByTagName("parsererror").length) throw new Error("corrupt workbook XML");
  const parsed: Element[] = [];
  for (let el = frag.documentElement.firstElementChild; el; el = el.nextElementSibling) parsed.push(el);
  // Merge into the rows already in the DOM, which are in ascending order.
  const existing: Element[] = [];
  for (let el = sd.firstElementChild; el; el = el.nextElementSibling) if (el.localName === "row") existing.push(el);
  let e = 0;
  parsed.forEach((src, k) => {
    const i = idx[k]!;
    const r = p.r[i]!;
    const rowEl = doc.importNode(src, true) as Element;
    if (!rowEl.hasAttribute("r")) rowEl.setAttribute("r", String(r)); // the writer finds rows by r
    while (e < existing.length && rowNumOf(existing[e]!) < r) e++;
    // The indentation around the row in the part comes along, as a full parse keeps it.
    const ws = (from: number, step: number): string => {
      let k = from;
      while (k >= 0 && k < p.bytes.length && isWs(p.bytes[k]!)) k += step;
      return step < 0 ? utf8.decode(p.bytes.subarray(k + 1, from + 1)) : utf8.decode(p.bytes.subarray(from, k));
    };
    const before = ws(p.start[i]! - 1, -1);
    if (before) sd.insertBefore(doc.createTextNode(before), existing[e] ?? null);
    sd.insertBefore(rowEl, existing[e] ?? null);
    const after = i === p.r.length - 1 ? ws(p.end[i]!, 1) : "";
    if (after) sd.insertBefore(doc.createTextNode(after), existing[e] ?? null);
    let colCursor = 0;
    for (let c = rowEl.firstElementChild; c; c = c.nextElementSibling) {
      if (c.localName !== "c") continue;
      const ref = c.getAttribute("r");
      let col: number;
      if (ref) { const at = parseA1Ref(ref); if (!at) continue; col = colCursor = at.col; }
      else { col = ++colCursor; c.setAttribute("r", colToLetters(col) + r); }
      const cell = sheet.cells.get(key(r, col));
      if (cell && !cell.el) cell.el = c;
    }
    p.done[i] = 1;
    p.left--;
  });
  if (!p.left) pending.delete(sheet);
}

/** Drop the deferred state, for a sheet whose DOM was replaced wholesale. */
export const forgetDeferredRows = (sheet: Sheet): void => { pending.delete(sheet); };

interface CachePatch { start: number; end: number; value: string }

/**
 * Recalculation can fill thousands of previously empty caches after one edit.
 * Re-scan just those deferred rows, without retaining offsets on every cell at
 * open. A row is either patched in full or materialized in full, never both.
 */
export function planFormulaCaches(sheet: Sheet, candidates: Map<number, Cell[]>, rows: Set<number>): CachePatch[] {
  const p = pending.get(sheet);
  const patches: CachePatch[] = [];
  if (!candidates.size) return patches;
  if (p?.implicit.length) materializeRows(sheet, p.implicit);
  for (const [r, cells] of candidates) {
    if (rows.has(r)) continue;
    const i = p ? findRow(p, r) : -1;
    if (!p || p.prefix || i < 0 || p.done[i]) {
      rows.add(r);
      continue;
    }
    const before = patches.length;
    const wanted = new Map(cells.map(cell => [cell.col, cell.value]));
    let valid = true;
    let previousCol = 0;
    scanSheetData(p.bytes, p.start[i]!, p.end[i]!, () => {}, (raw, start, end) => {
      if (raw.col <= previousCol) valid = false;
      previousCol = raw.col;
      const value = wanted.get(raw.col);
      if (value === undefined) return;
      if (start < 0 || (raw.t !== null && raw.t !== "n")) valid = false;
      wanted.delete(raw.col);
      patches.push({ start, end, value });
    });
    if (!valid || wanted.size || patches.length - before !== cells.length) {
      patches.length = before;
      rows.add(r);
    }
  }
  return patches.sort((a, b) => a.start - b.start);
}

/**
 * Serialize the DOM and splice in deferred rows, changing only planned numeric caches.
 */
export function serializeSheet(sheet: Sheet, serialize: (doc: Document) => string, patches: CachePatch[] = []): Uint8Array {
  const doc = sheet.doc!;
  // Rows without r are written with it, as a full parse would, so nothing depends on position.
  const implicit = pending.get(sheet)?.implicit;
  if (implicit?.length) materializeRows(sheet, implicit);
  const p = pending.get(sheet);
  const sd = sheet.sheetData;
  if (!p || !p.left || !sd) return strToU8(serialize(doc));
  // A marker comment stands in for each run of unparsed rows between parsed ones.
  const runs: [number, number][] = [];
  const markers: Comment[] = [];
  const existing: Element[] = [];
  for (let el = sd.firstElementChild; el; el = el.nextElementSibling) if (el.localName === "row") existing.push(el);
  let e = 0, i = 0;
  const n = p.r.length;
  while (i < n) {
    if (p.done[i]) { i++; continue; }
    const r = p.r[i]!;
    while (e < existing.length && rowNumOf(existing[e]!) < r) e++;
    const bound = e < existing.length ? rowNumOf(existing[e]!) : Infinity;
    const from = i;
    while (i < n && !p.done[i] && p.r[i]! < bound) i++;
    const m = doc.createComment(`sheetedit-rows-${runs.length}`);
    // The run keeps the indentation before it, and after it when it ends the sheet data.
    let s0 = p.start[from]!, t0 = p.end[i - 1]!;
    while (s0 > 0 && isWs(p.bytes[s0 - 1]!)) s0--;
    if (i === n) while (t0 < p.bytes.length && isWs(p.bytes[t0]!)) t0++;
    runs.push([s0, t0]);
    markers.push(m);
    // Before the indentation that leads the next parsed row, so each keeps its own.
    let at: Node | null = existing[e] ?? null;
    while (at?.previousSibling?.nodeType === 3 && !/\S/.test(at.previousSibling.nodeValue ?? "")) at = at.previousSibling;
    sd.insertBefore(m, at);
  }
  let xml: string;
  try { xml = serialize(doc); } finally { for (const m of markers) m.parentNode?.removeChild(m); }
  const pieces: Uint8Array[] = [];
  const re = /<!--sheetedit-rows-(\d+)-->/g;
  let last = 0, patch = 0;
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    pieces.push(strToU8(xml.slice(last, m.index)));
    const [s, t] = runs[Number(m[1])]!;
    let cursor = s;
    while (patch < patches.length && patches[patch]!.start < t) {
      const { start, end, value } = patches[patch++]!;
      if (start < cursor || end > t) throw new Error("invalid worksheet cache offset");
      pieces.push(p.bytes.subarray(cursor, start), strToU8(`<v>${value}</v>`));
      cursor = end;
    }
    pieces.push(unprefixed(p.bytes.subarray(cursor, t), p.prefix));
    last = m.index + m[0].length;
  }
  if (patch !== patches.length) throw new Error("missing worksheet cache row");
  pieces.push(strToU8(xml.slice(last)));
  const out = new Uint8Array(pieces.reduce((k, x) => k + x.length, 0));
  let off = 0;
  for (const x of pieces) { out.set(x, off); off += x.length; }
  return out;
}

/**
 * Row bytes with the root's prefix dropped from their tag names, so they sit in the unprefixed
 * DOM's default namespace. Safe: the scanner refused any other prefixed name or a prefixed attribute.
 */
function unprefixed(b: Uint8Array, prefix: string): Uint8Array {
  if (!prefix) return b;
  const pre = bytesOf(prefix + ":");
  const out = new Uint8Array(b.length);
  let o = 0;
  for (let i = 0; i < b.length; i++) {
    const c = b[i]!;
    out[o++] = c;
    if (c !== LT) continue;
    const j = b[i + 1] === SLASH ? i + 2 : i + 1;
    if (j === i + 2) out[o++] = SLASH;
    let k = 0;
    while (k < pre.length && b[j + k] === pre[k]) k++;
    i = k === pre.length ? j + k - 1 : j - 1;
  }
  return out.subarray(0, o);
}

const SI_OPEN = bytesOf("<si");
const SI_CLOSE = bytesOf("</si>");
const T_OPEN = bytesOf("<t");
const T_END = bytesOf("</t></si>");

/**
 * The items of a sharedStrings part without a DOM: a plain <t> item as its text, anything richer
 * (runs, phonetics) as its raw <si> markup for the caller to parse. Null for an unusual part.
 */
export function scanSharedStrings(b: Uint8Array): (string | { xml: string })[] | null {
  const root = indexOfSeq(b, bytesOf("<sst"), 0, b.length);
  if (root < 0 || (b[root + 4] !== GT && !isWs(b[root + 4]!))) return null;
  if (indexOfSeq(b, bytesOf("<!DOCTYPE"), 0, root) >= 0) return null; // declared entities: the DOM reader's call
  const out: (string | { xml: string })[] = [];
  let i = root;
  for (;;) {
    const s = indexOfSeq(b, SI_OPEN, i, b.length);
    if (s < 0) break;
    const after = b[s + 3]!;
    if (after !== GT && after !== SLASH && !isWs(after)) { i = s + 3; continue; } // not <si>
    const gt = b.indexOf(GT, s);
    if (gt < 0) return null;
    if (b[gt - 1] === SLASH) { out.push(""); i = gt + 1; continue; }
    const e = indexOfSeq(b, SI_CLOSE, gt + 1, b.length);
    if (e < 0) return null;
    const end = e + SI_CLOSE.length;
    i = end;
    // <si><t>text</t></si> or <si><t xml:space="preserve">text</t></si>
    let j = gt + 1;
    if (b[j] === LT && b[j + 1] === T_OPEN[1] && (b[j + 2] === GT || isWs(b[j + 2]!))) {
      const tgt = b.indexOf(GT, j);
      const head = String.fromCharCode.apply(null, b.subarray(j, tgt + 1) as unknown as number[]);
      if (b[tgt - 1] !== SLASH && /^<t(?:\s+xml:space\s*=\s*["']preserve["'])?\s*>$/.test(head)) {
        j = tgt + 1;
        const lt = b.indexOf(LT, j);
        if (lt >= 0 && lt + T_END.length === end && indexOfSeq(b, T_END, lt, end) === lt) {
          out.push(text(b, j, lt));
          continue;
        }
      }
    }
    out.push({ xml: utf8.decode(b.subarray(s, end)) });
  }
  return out;
}
