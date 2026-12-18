// Excel binary workbooks (.xlsb, BIFF12): the binary parts are transcoded to xlsx parts on open,
// so every xlsx editing path applies, and transcoded back on save. Parts the editor did not
// change, and records the transcoding does not model, are written back as they were.
import { unzipSync } from "fflate";
import type { Workbook } from "../../core/model";
import { readXlsx } from "../xlsx/read";
import { looksLikeXlsbFiles, xlsbToXlsx, type XlsbSource } from "./read";
import { XlsbError } from "./records";
import { writeXlsbFiles } from "./write";

export type { XlsbSource } from "./read";
export { XlsbError } from "./records";
export { looksLikeXlsbFiles } from "./read";

/** Read an .xlsb (its bytes, or its already unzipped parts) into a workbook the editor treats as xlsx. */
export function readXlsb(input: Uint8Array | Record<string, Uint8Array>, opts: { lazySheets?: boolean } = {}): Workbook {
  let files: Record<string, Uint8Array>;
  if (input instanceof Uint8Array) {
    try {
      files = unzipSync(input);
    } catch {
      throw new XlsbError("not a valid .xlsb file (unreadable archive)");
    }
  } else files = input;
  if (!looksLikeXlsbFiles(files)) throw new XlsbError("not an .xlsb: xl/workbook.bin is missing");
  const { files: xml, src } = xlsbToXlsx(files);
  const wb = readXlsx(xml, { lazySheets: opts.lazySheets });
  wb.xlsb = src;
  return wb;
}

/** The parts of an .xlsb for a workbook read from one (writeXlsx must have run first). */
export function writeXlsb(wb: Workbook): Record<string, Uint8Array> {
  if (!wb.xlsb) throw new XlsbError("not a workbook read from .xlsb");
  const r = writeXlsbFiles(wb, wb.xlsb);
  wb.xlsb.lostOnSave = r.lostFormulas;
  return r.files;
}

/** What saving this .xlsb cannot keep, as i18n keys (the same shape as the .xls warnings). */
export function xlsbSaveWarnings(wb: Workbook): { key: string; n?: number; names?: string }[] {
  const x: XlsbSource | undefined = wb.xlsb;
  if (!x) return [];
  const out: { key: string; n?: number; names?: string }[] = [];
  if (x.keptSheets.length) out.push({ key: "xlsbKeepsSheets", names: x.keptSheets.join(", ") });
  if (x.lostFormulas) out.push({ key: "xlsbFormulasAsValues", n: x.lostFormulas });
  return out;
}
