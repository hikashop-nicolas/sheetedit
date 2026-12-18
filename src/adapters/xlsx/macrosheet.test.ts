// Excel 4.0 (XLM) macro sheets: shown read-only from the cached values, never evaluated, kept as read.
import { strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { getCell } from "../../core/model";
import { gridlessMessage, isBlocked, isGridless } from "../../core/protection";
import { needsCalcOnLoad, recalc } from "../../core/recalc";
import { readWorkbook, setCellInput, writeWorkbook } from "../../core/workbook";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS = "http://schemas.microsoft.com/office/2006/relationships";
const RELNS = "http://schemas.openxmlformats.org/package/2006/relationships";

const MACRO = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xm:macrosheet xmlns="${MAIN}" xmlns:r="${R}" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
  `<sheetData><row r="1"><c r="A1"><f>ALERT("hi")</f><v>42</v></c></row><row r="2"><c r="A2" t="b"><f>RETURN()</f><v>0</v></c></row></sheetData></xm:macrosheet>`;

/** An .xlsm with a worksheet "Data" and a macro sheet "Macro1" (plus an international one if asked). */
function xlsm(macro = MACRO, intl = false): Uint8Array {
  const data = `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>Macro1!A1</f><v>7</v></c><c r="C1"><f>A1*2</f><v>0</v></c></row></sheetData></worksheet>`;
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/><Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${RELNS}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(`<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Macro1" sheetId="2" r:id="rId2"/>${intl ? '<sheet name="Intl1" sheetId="3" r:id="rId3"/>' : ""}</sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="${RELNS}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${MS}/xlMacrosheet" Target="macrosheets/sheet1.xml"/>` +
      (intl ? `<Relationship Id="rId3" Type="${MS}/xlIntlMacrosheet" Target="macrosheets/intlsheet1.xml"/>` : "") + `</Relationships>`),
    "xl/worksheets/sheet1.xml": strToU8(data),
    "xl/macrosheets/sheet1.xml": strToU8(macro),
    ...(intl ? { "xl/macrosheets/intlsheet1.xml": strToU8(macro) } : {}),
  });
}

describe("xlsx macro sheets", () => {
  it("shows the cells and formulas of a macro sheet, flagged read-only", () => {
    const wb = readWorkbook(xlsm(MACRO, true));
    const [data, macro, intl] = wb.sheets;
    expect(data!.macroSheet).toBeFalsy();
    expect(macro!.macroSheet).toBe(true);
    expect(macro!.macroIntl).toBeFalsy();
    expect(intl!.macroIntl).toBe(true);
    expect(getCell(macro!, 1, 1)?.formula).toBe('ALERT("hi")');
    expect(getCell(macro!, 1, 1)?.value).toBe("42");
    expect(isGridless(macro)).toBe(true);
    expect(gridlessMessage(macro)).toBe("macroSheetReadOnly");
    expect(gridlessMessage(wb.sheets[0])).toBe("noCellsSheet");
    expect(isBlocked(macro, "formatCells")).toBe(true);
    expect(isBlocked(macro, "selectLockedCells")).toBe(false);
  });

  it("never evaluates a macro sheet, and what reads one keeps its stored result", () => {
    const wb = readWorkbook(xlsm());
    recalc(wb);
    const [data, macro] = wb.sheets;
    expect(getCell(macro!, 1, 1)?.value).toBe("42");
    expect(getCell(macro!, 1, 1)?.calcFailed).toBeUndefined();
    expect(getCell(macro!, 1, 1)?.recomputed).toBeFalsy();
    expect(getCell(data!, 1, 2)?.value).toBe("7"); // =Macro1!A1 keeps the file's result
    expect(getCell(data!, 1, 3)?.value).toBe("10"); // an ordinary formula still computes
  });

  it("does not ask for a calculation pass for a macro formula stored without a result", () => {
    const bare = MACRO.replace("<v>42</v>", "");
    const wb = readWorkbook(xlsm(bare).slice());
    expect(getCell(wb.sheets[1]!, 1, 1)?.formula).toBe('ALERT("hi")');
    expect(needsCalcOnLoad(wb)).toBe(false);
    recalc(wb);
    expect(getCell(wb.sheets[1]!, 1, 1)?.recomputed).toBeFalsy();
  });

  it("writes the macro sheet part back byte for byte after an edit elsewhere", () => {
    const src = xlsm(MACRO, true);
    const before = unzipSync(src);
    const wb = readWorkbook(src);
    setCellInput(wb.sheets[0]!, 3, 1, "edited");
    recalc(wb);
    const after = unzipSync(writeWorkbook(wb));
    expect(after["xl/macrosheets/sheet1.xml"]).toEqual(before["xl/macrosheets/sheet1.xml"]);
    expect(after["xl/macrosheets/intlsheet1.xml"]).toEqual(before["xl/macrosheets/intlsheet1.xml"]);
    const back = readWorkbook(zipSync(after));
    expect(back.sheets[1]!.macroSheet).toBe(true);
    expect(getCell(back.sheets[0]!, 3, 1)?.value).toBe("edited");
  });
});
