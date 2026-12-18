import { strFromU8, strToU8, unzipSync, zipSync, type AsyncZippable, type Zippable } from "fflate";
import type { Sheet, Workbook } from "./model";
import { zipAsync } from "./zip";
import { commaDecimalValue, ensureCell, firstByLocal, formatNumber, getCell, isCommaDecimal, isNumeric, numToStr, parseXmlOpt, serializeXml } from "./model";
import { isDateFmt, parseDateInput } from "./dates";
import { regional } from "./regional";
import { readCsv, writeCsv } from "../adapters/csv";
import { readOds, writeOds } from "../adapters/ods";
import { writeOdsCharts } from "../adapters/ods/chart-write";
import { writeOdsImages } from "../adapters/ods/image-write";
import { writeOdsSparklines } from "../adapters/ods/sparkline-write";
import { writeOdsShapes } from "../adapters/ods/shape-write";
import { recalc } from "./recalc";
import { normalizeSheetSpans } from "./sheet-span";
import { readXlsx, writeXlsx } from "../adapters/xlsx";
import { normalizeXlsxPackage } from "../adapters/xlsx/package";
import { looksLikeXls, readXls, writeXls } from "../adapters/xls";
import { looksLikeXlsbFiles, readXlsb, writeXlsb } from "../adapters/xlsb";
import { readSheetText, sniffSheetText } from "../adapters/tabular";
// ---------------------------------------------------------------------------
// Public read / write
// ---------------------------------------------------------------------------

export interface ReadOptions {
  /** Route plain-text input explicitly (a .csv/.tsv extension known to the host). */
  formatHint?: "csv" | "tsv";
  /** xlsx: parse each worksheet only when first used, so opening costs the sheet on screen. */
  lazySheets?: boolean;
  /** The password of an encrypted .xls. Without it (or with a wrong one) reading throws an
      XlsPasswordError whose code is "password-required" or "password-wrong". */
  password?: string;
}

const readCsvBytes = (bytes: Uint8Array, hint?: "csv" | "tsv"): Workbook => {
  const text = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
  const wb = readCsv(text, hint === "tsv" ? "\t" : undefined);
  // CSV formulas carry no cached results; compute them once on open.
  const hasFormula = wb.sheets.some((s) => [...s.cells.values()].some((c) => c.formula != null));
  if (hasFormula) recalc(wb);
  return wb;
};

/** Text-looking bytes (no control chars beyond tab/newline in the head) may be
    CSV; zips, CFB containers and binary junk never qualify. */
const looksTextual = (bytes: Uint8Array): boolean => {
  const n = Math.min(bytes.length, 4096);
  for (let i = 0; i < n; i++) {
    const b = bytes[i]!;
    if (b < 0x20 && b !== 0x09 && b !== 0x0a && b !== 0x0d) return false;
  }
  return n > 0;
};

export function readWorkbook(bytes: Uint8Array, opts: ReadOptions = {}, preunzipped?: Record<string, Uint8Array>): Workbook {
  if (opts.formatHint === "csv" || opts.formatHint === "tsv") return readCsvBytes(bytes, opts.formatHint);
  // Legacy binary .xls (and encrypted .xlsx) are CFB containers, not zips; BIFF2-4 are raw streams.
  if (looksLikeXls(bytes)) return readXls(bytes, { password: opts.password, lazySheets: opts.lazySheets });
  // HTML tables and Excel 2003 XML, which many sites and tools export under an .xls name.
  if (!preunzipped && bytes[0] !== 0x50) {
    const kind = sniffSheetText(bytes, "xls");
    if (kind) return readSheetText(bytes, kind)!;
  }
  let files: Record<string, Uint8Array>;
  try {
    files = preunzipped ?? unzipSync(bytes);
  } catch {
    if (looksTextual(bytes)) return readCsvBytes(bytes);
    throw new Error("not a valid workbook file (unreadable archive)");
  }
  // Excel binary workbooks: their parts are transcoded to xlsx ones.
  if (looksLikeXlsbFiles(files)) return readXlsb(files, { lazySheets: opts.lazySheets });
  if (!files["xl/workbook.xml"] && Object.keys(files).some((k) => /^_rels[\\/]\.rels$/i.test(k))) files = normalizeXlsxPackage(files);
  else if (files["xl/workbook.xml"] && Object.keys(files).some((k) => k.includes("\\"))) files = normalizeXlsxPackage(files);
  if (files["xl/workbook.xml"]) return readXlsx(files, { lazySheets: opts.lazySheets });
  if (files["content.xml"]) {
    const mt = files["mimetype"] ? strFromU8(files["mimetype"]) : "";
    // An encrypted package says so in its manifest whatever its type: readOds reports it.
    const encrypted = !!files["META-INF/manifest.xml"] && strFromU8(files["META-INF/manifest.xml"]).includes("encryption-data");
    if (!mt || mt.includes("spreadsheet") || (encrypted && mt.includes("calc"))) return readOds(files);
  }
  throw new Error("unrecognized workbook: expected .xlsx or .ods");
}

// After a formula was added/changed/removed, xl/calcChain.xml is stale (a known
// Excel "repair" trigger) and cached values may be too: drop the chain, detach its
// content-type/relationship entries, and ask for a full recalc on open.
export function dropStaleCalcChain(wb: Workbook): void {
  let formulasChanged = false;
  outer: for (const s of wb.sheets)
    for (const c of s.cells.values())
      if (c.fDirty) {
        formulasChanged = true;
        break outer;
      }
  if (!formulasChanged) return;
  if (wb.files["xl/calcChain.xml"]) {
    delete wb.files["xl/calcChain.xml"];
    const ct = wb.files["[Content_Types].xml"];
    const ctDoc = ct ? parseXmlOpt(ct) : undefined;
    if (ctDoc) {
      const doc = ctDoc;
      for (const o of Array.from(doc.getElementsByTagName("Override")))
        if (o.getAttribute("PartName") === "/xl/calcChain.xml") o.parentNode?.removeChild(o);
      wb.files["[Content_Types].xml"] = serializeXml(doc);
    }
    const relsPath = "xl/_rels/workbook.xml.rels";
    const relsDoc2 = wb.files[relsPath] ? parseXmlOpt(wb.files[relsPath]!) : undefined;
    if (relsDoc2) {
      const doc = relsDoc2;
      for (const r of Array.from(doc.getElementsByTagName("Relationship")))
        if ((r.getAttribute("Target") ?? "").endsWith("calcChain.xml")) r.parentNode?.removeChild(r);
      wb.files[relsPath] = serializeXml(doc);
    }
  }
  const wbXml = wb.files["xl/workbook.xml"];
  const wbDoc2 = wbXml ? parseXmlOpt(wbXml) : undefined;
  if (wbDoc2) {
    const doc = wbDoc2;
    const root = doc.documentElement;
    let calcPr = firstByLocal(root, "calcPr");
    if (!calcPr) {
      calcPr = doc.createElementNS(root.namespaceURI, "calcPr");
      // CT_Workbook is a strict sequence: insert before the first element that follows calcPr.
      const after = ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
      let anchor: Element | null = null;
      for (const ch of Array.from(root.children))
        if (after.includes(ch.localName)) {
          anchor = ch;
          break;
        }
      root.insertBefore(calcPr, anchor);
    }
    calcPr.setAttribute("fullCalcOnLoad", "1");
    wb.files["xl/workbook.xml"] = serializeXml(doc);
  }
}

// Assemble the workbook: recalc, serialize the sheets, and return either the final
// bytes (CSV needs no zip) or the zippable file map for the caller to compress with
// the sync or the worker-backed async zip. Splitting this out lets writeWorkbook and
// writeWorkbookAsync share every step except the final compression.
type Packable = { bytes: Uint8Array } | { files: Zippable };

function assembleWorkbook(wb: Workbook): Packable {
  recalc(wb);
  if (wb.kind === "csv") return { bytes: strToU8(writeCsv(wb)) };
  if (wb.xls) return { bytes: writeXls(wb) };
  if (wb.xlsb) {
    writeXlsx(wb);
    return { files: writeXlsb(wb) };
  }
  if (wb.kind === "xlsx") {
    writeXlsx(wb);
    dropStaleCalcChain(wb);
    return { files: wb.files };
  }
  writeOdsImages(wb); // patch moved/resized picture frames in contentDoc before it is serialized
  writeOdsShapes(wb); // author/patch drawing shapes on the live contentDoc (into table:shapes)
  writeOds(wb);
  writeOdsSparklines(wb); // rebuild authored sparkline-groups (after the rows) once content.xml exists
  writeOdsCharts(wb); // persist created/edited charts (embedded objects) after content.xml is built
  // ODF requires the "mimetype" entry first and stored (uncompressed).
  const repacked: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {};
  if (wb.files["mimetype"]) repacked["mimetype"] = [wb.files["mimetype"], { level: 0 }];
  for (const [name, data] of Object.entries(wb.files)) {
    if (name === "mimetype") continue;
    repacked[name] = data;
  }
  return { files: repacked };
}

export function writeWorkbook(wb: Workbook): Uint8Array {
  const p = assembleWorkbook(wb);
  return "bytes" in p ? p.bytes : zipSync(p.files);
}

// Same output as writeWorkbook, but the zip runs off the main thread. Used by the live
// editor's getBytes so saving a big workbook does not freeze the UI.
export async function writeWorkbookAsync(wb: Workbook): Promise<Uint8Array> {
  const p = assembleWorkbook(wb);
  return "bytes" in p ? p.bytes : zipAsync(p.files as AsyncZippable);
}

/** Commit a raw grid edit (the text a user typed) into the model. */
export function setCellInput(sheet: Sheet, row: number, col: number, raw: string): void {
  const existing = getCell(sheet, row, col);
  if (raw.startsWith("=")) {
    const cell = ensureCell(sheet, row, col);
    const nf = normalizeSheetSpans(raw.slice(1).trim());
    if (cell.formula !== nf) cell.fDirty = true;
    cell.formula = nf;
    cell.odfFormula = undefined;
    cell.implicit = undefined;
    cell.edited = true;
    // The new content replaces any per-run rich text / furigana the old string carried.
    cell.richRuns = undefined;
    cell.phonetic = undefined;
    return;
  }
  if (existing == null && raw === "") return;
  const cell = ensureCell(sheet, row, col);
  if (cell.formula != null) cell.fDirty = true;
  cell.formula = undefined;
  cell.odfFormula = undefined;
  cell.arrayRef = undefined; // a cleared array anchor no longer spans its old range
  cell.edited = true;
  // The new content replaces any per-run rich text / furigana the old string carried.
  cell.richRuns = undefined;
  cell.phonetic = undefined;
  // A CSV stores exactly what the user typed; typed dates/percents stay text.
  const csv = sheet.csvRows != null;
  // A CSV whose numbers are European ("1 234,56") takes them as numbers, like the rows it was
  // read from; any other CSV stores exactly what was typed.
  const csvComma = csv && sheet.csvCommaDecimal === true && isCommaDecimal(raw);
  const commaDecimal = csvComma || (!csv && regional().decimal === "," && /^[-+]?\d+,\d+$/.test(raw.trim()));
  const pct = !csv && /^[-+]?\d+(?:[.,]\d+)?\s?%$/.test(raw.trim());
  const date = csv || isNumeric(raw) || commaDecimal || pct ? null : parseDateInput(raw, regional().dayOrder);
  if (raw === "") {
    cell.value = "";
    cell.kind = "blank";
  } else if (isNumeric(raw) || commaDecimal) {
    cell.value = commaDecimal ? commaDecimalValue(raw) : raw.trim();
    cell.kind = "n";
  } else if (pct) {
    // "50%" -> 0.5 with a percent format (decimals follow the typed precision).
    const num = Number(raw.trim().replace(",", ".").replace(/\s?%$/, ""));
    cell.value = numToStr(num / 100);
    cell.kind = "n";
    if (!/%/.test(String(cell.numFmt ?? ""))) {
      cell.numFmt = /[.,]/.test(raw) ? "0.00%" : "0%";
      cell.numFmtDirty = true;
      cell.odsValueType = "percentage";
    }
  } else if (date) {
    cell.value = numToStr(date.serial);
    cell.kind = "n";
    // Keep an existing date format; otherwise adopt one matching what was typed.
    if (!isDateFmt(cell.numFmt)) {
      cell.numFmt = date.fmt;
      cell.numFmtDirty = true;
    }
    cell.odsValueType = date.timeOnly ? "time" : "date";
  } else if (raw.toUpperCase() === "TRUE" || raw.toUpperCase() === "FALSE") {
    cell.value = raw.toUpperCase();
    cell.kind = "b";
  } else {
    cell.value = raw;
    cell.kind = "s";
  }
  // Re-apply the cell's number format (a typed value keeps the cell's format, like Excel).
  cell.display =
    cell.kind === "n" && cell.numFmt != null
      ? formatNumber(cell.numFmt, cell.value) ?? undefined
      : // A European number keeps what was typed, which is what the file is written in.
        csvComma
        ? raw.trim()
        : undefined;
  cell.displayRaw = csvComma ? true : undefined;
}

