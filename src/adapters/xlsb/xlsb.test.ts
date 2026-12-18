import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { getCell, type Workbook } from "../../core/model";
import { loadSheet } from "../../core/lazy-sheet";
import { readWorkbook, setCellInput, writeWorkbook } from "../../core/workbook";
import { capabilitiesOf } from "../../core/capabilities";
import { buildXlsb } from "./fixture";
import { compileFormula, decodeFormula, type CompileEnv, type DecodeEnv } from "./formula";
import { readRecords, T, Wr } from "./records";
import { xlsbSaveWarnings } from ".";

const open = (bytes: Uint8Array): Workbook => {
  const wb = readWorkbook(bytes);
  for (const s of wb.sheets) loadSheet(s);
  return wb;
};
const at = (wb: Workbook, sheet: number, a1: string) => {
  const m = /^([A-Z]+)(\d+)$/.exec(a1)!;
  const col = [...m[1]!].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  return getCell(wb.sheets[sheet]!, Number(m[2]), col);
};

describe("xlsb read", () => {
  const wb = open(buildXlsb());

  it("opens as an xlsx-backed workbook flagged with its BIFF12 origin", () => {
    expect(wb.kind).toBe("xlsx");
    expect(wb.xlsb).toBeTruthy();
    expect(wb.sheets.map((s) => s.name)).toEqual(["Data", "Other"]);
    expect(capabilitiesOf(wb).tables).toBe(false);
    expect(capabilitiesOf(wb).maxRows).toBe(1048576);
  });

  it("reads values of every kind", () => {
    expect(at(wb, 0, "A1")?.value).toBe("Hello");
    expect(at(wb, 0, "B1")?.value).toBe("42");
    expect(at(wb, 0, "C1")?.value).toBe("3.5");
    expect(at(wb, 0, "D1")?.kind).toBe("b");
    expect(at(wb, 0, "E1")?.value).toBe("#DIV/0!");
    expect(at(wb, 0, "F1")?.value).toBe("inline");
    expect(at(wb, 0, "A3")?.value).toBe("Bold tail");
    expect(at(wb, 0, "A3")?.richRuns?.[0]?.bold).toBe(true);
  });

  it("decodes formulas, shared and array formulas, 3D references and names", () => {
    expect(at(wb, 0, "A2")?.formula).toBe("B1*2");
    expect(at(wb, 0, "B2")?.formula).toBe("SUM(B1:C1)");
    expect(at(wb, 0, "C2")?.formula).toBe('"x"&A1');
    expect(at(wb, 0, "D2")?.formula).toBe("Other!$A$1");
    expect(at(wb, 0, "E2")?.formula).toBe("SUM(MyRange)");
    expect(["A5", "A6", "A7"].map((r) => at(wb, 0, r)?.formula)).toEqual(["B5*2", "B6*2", "B7*2"]);
    expect(at(wb, 0, "D5")?.formula).toBe("B5:B6*10");
    expect(at(wb, 0, "D6")?.value).toBe("20");
    expect(wb.definedNames?.get("MyRange")).toBe("Data!$B$1:$C$1");
  });

  it("reads styles, layout, merges, links, panes and notes", () => {
    const s = wb.sheets[0]!;
    const a1 = at(wb, 0, "A1")!;
    expect(a1.cellStyle?.bold).toBe(true);
    expect(a1.cellStyle?.bg).toBe("#ff0000");
    expect(a1.cellStyle?.align).toBe("center");
    expect(a1.cellStyle?.borders?.top).toBeTruthy();
    expect(at(wb, 0, "C1")?.numFmt).toBe("0.000");
    expect(s.colWidths?.get(2)).toBeGreaterThan(100);
    expect(s.rowHeights?.get(3)).toBe(40);
    expect(s.hiddenRows?.has(4)).toBe(true);
    expect(s.merges).toEqual([{ r1: 9, c1: 1, r2: 9, c2: 2 }]);
    expect(at(wb, 0, "A10")?.link?.href).toBe("https://example.com/");
    expect(s.freeze).toEqual({ rows: 1, cols: 1 });
    expect(a1.comments?.[0]?.text).toContain("Note");
  });
});

describe("xlsb write", () => {
  it("writes an untouched part back byte for byte", () => {
    const src = buildXlsb();
    const wb = open(src);
    setCellInput(wb.sheets[1]!, 2, 2, "8");
    const out = unzipSync(writeWorkbook(wb));
    const orig = unzipSync(src);
    expect(out["xl/worksheets/sheet1.bin"]).toEqual(orig["xl/worksheets/sheet1.bin"]);
    expect(out["xl/styles.bin"]).toEqual(orig["xl/styles.bin"]);
    expect(out["xl/worksheets/sheet2.bin"]).not.toEqual(orig["xl/worksheets/sheet2.bin"]);
    expect(Object.keys(out).some((k) => k.endsWith(".xml") && k.startsWith("xl/worksheets"))).toBe(false);
    expect(strFromU8(out["[Content_Types].xml"]!)).toContain('PartName="/xl/worksheets/sheet2.bin" ContentType="application/vnd.ms-excel.worksheet"');
  });

  it("round-trips every cell, formula and setting through a rebuilt sheet", () => {
    const wb = open(buildXlsb({ foreign: true }));
    setCellInput(wb.sheets[0]!, 8, 3, "=SUM(Other!A1:A2)+MyRange*0");
    setCellInput(wb.sheets[0]!, 8, 4, "=_xlfn.CONCAT(A1,\"!\")");
    setCellInput(wb.sheets[0]!, 8, 5, "=IF(B1>40,{1,2;3,4},\"no\")");
    const bytes = writeWorkbook(wb);
    const files = unzipSync(bytes);
    // The record the writer does not model is still there.
    expect(readRecords(files["xl/worksheets/sheet1.bin"]!).some((r) => r.type === 663)).toBe(true);
    const back = open(bytes);
    for (const ref of ["A1", "B1", "C1", "E1", "F1", "A2", "B2", "C2", "D2", "E2", "A3", "A5", "A6", "A7", "D5", "D6", "A9", "A10"]) {
      expect([ref, at(back, 0, ref)?.value, at(back, 0, ref)?.formula]).toEqual([ref, at(wb, 0, ref)?.value, at(wb, 0, ref)?.formula]);
    }
    expect(at(back, 0, "C8")?.formula).toBe("SUM(Other!A1:A2)+MyRange*0");
    expect(at(back, 0, "D8")?.formula).toBe('_xlfn.CONCAT(A1,"!")');
    expect(at(back, 0, "E8")?.formula).toBe('IF(B1>40,{1,2;3,4},"no")');
    const s = back.sheets[0]!;
    expect(s.freeze).toEqual({ rows: 1, cols: 1 });
    expect(s.merges).toEqual([{ r1: 9, c1: 1, r2: 9, c2: 2 }]);
    expect(s.rowHeights?.get(3)).toBe(40);
    expect(s.hiddenRows?.has(4)).toBe(true);
    expect(at(back, 0, "A10")?.link?.href).toBe("https://example.com/");
    expect(at(back, 0, "A1")?.cellStyle?.bg).toBe("#ff0000");
    expect(at(back, 0, "A3")?.richRuns?.[0]?.bold).toBe(true);
    expect(at(back, 0, "A1")?.comments?.[0]?.text).toContain("Note");
    expect(back.definedNames?.get("MyRange")).toBe("Data!$B$1:$C$1");
    // A changed formula drops the stale calc chain and asks for a recalculation on open.
    const calc = readRecords(files["xl/workbook.bin"]!).find((r) => r.type === T.CalcProp)!;
    expect(calc.data[24]! & 1).toBe(1);
  });

  it("keeps the 1904 date system and its date values", () => {
    const wb = open(buildXlsb({ date1904: true }));
    expect(at(wb, 1, "A2")?.value).toBe("1463");
    setCellInput(wb.sheets[1]!, 1, 1, "8");
    const files = unzipSync(writeWorkbook(wb));
    const wbp = readRecords(files["xl/workbook.bin"]!).find((r) => r.type === T.WbProp)!;
    expect(wbp.data[0]! & 1).toBe(1);
    const rk = readRecords(files["xl/worksheets/sheet2.bin"]!).filter((r) => r.type === T.CellRk);
    expect(new DataView(rk[1]!.data.buffer, rk[1]!.data.byteOffset).getUint32(8, true) >> 2).toBe(1);
    expect(at(open(writeWorkbook(open(buildXlsb({ date1904: true })))), 1, "A2")?.value).toBe("1463");
  });

  it("renames, adds and removes names without breaking untouched formulas", () => {
    const wb = open(buildXlsb());
    wb.definedNames!.set("Extra", "Other!$A$1");
    wb.namesDirty = true;
    setCellInput(wb.sheets[1]!, 3, 1, "=Extra*2");
    const back = open(writeWorkbook(wb));
    expect(at(back, 0, "E2")?.formula).toBe("SUM(MyRange)");
    expect(at(back, 1, "A3")?.formula).toBe("Extra*2");
    expect(back.definedNames?.get("Extra")).toBe("Other!$A$1");
  });

  it("saves a formula BIFF12 cannot encode as its value", () => {
    const wb = open(buildXlsb());
    setCellInput(wb.sheets[1]!, 3, 1, "=SUM(Table1[Col])");
    const back = open(writeWorkbook(wb));
    expect(wb.xlsb?.lostOnSave).toBe(1);
    expect(at(back, 1, "A3")?.formula).toBeUndefined();
  });

  it("names what it cannot keep through the save warnings", () => {
    expect(xlsbSaveWarnings(open(buildXlsb()))).toEqual([]);
  });

  it("fails cleanly on malformed input", () => {
    const files = unzipSync(buildXlsb());
    files["xl/worksheets/sheet1.bin"] = files["xl/worksheets/sheet1.bin"]!.slice(0, 200);
    files["xl/workbook.bin"] = files["xl/workbook.bin"]!.slice(0, 150);
    const { zipSync } = require("fflate") as typeof import("fflate");
    expect(() => open(zipSync(files))).not.toThrow();
    expect(() => readWorkbook(new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3]))).toThrow();
  });
});

describe("BIFF12 formula tokens", () => {
  const sheets = ["Data", "My Sheet", "Other"];
  const names = ["MyRange", "_xlfn.CONCAT"];
  const xti: [number, number][] = [];
  const cenv: CompileEnv = {
    sheet: 0,
    sheetIndex: (n) => sheets.findIndex((s) => s.toUpperCase() === n.toUpperCase()),
    xti: (f, l) => { let i = xti.findIndex(([a, b]) => a === f && b === l); if (i < 0) { i = xti.length; xti.push([f, l]); } return i; },
    nameIndex: (n) => names.indexOf(n) + 1 || -1,
    funcName: (n) => { if (!names.includes(n)) names.push(n); return names.indexOf(n) + 1; },
    externName: () => ({ ixti: 0, index: 1 }),
    sheetName: () => ({ ixti: 0, index: 1 }),
  };
  const denv: DecodeEnv = {
    row: 0, col: 0,
    xti: (i) => { const [f, l] = xti[i]!; const q = (s: string): string => (/ /.test(s) ? `'${s}'` : s); return f === l ? q(sheets[f]!) + "!" : `${sheets[f]}:${sheets[l]}!`; },
    name: (i) => names[i - 1] ?? null,
    nameX: () => null,
  };
  const cases = [
    "1+2*3", "-A1%", "A1:B2 B2:C3", "(A1,B2)", "$A$1+A$1+$A1", "XFD1048576", "A:A", "$3:$5", "SUM(A1:A10)", "IF(A1>0,\"yes\",\"no\")",
    "Other!A1", "'My Sheet'!$B$2:$C$3", "Data:Other!A1", "MyRange*2", "_xlfn.CONCAT(A1,B1)", "MYUDF(1)", "{1,2;3,\"x\"}", "{TRUE,#N/A}",
    "#REF!", "#DIV/0!", "TRUE", "1.5E+25", "0.25", "NOW()", "INDEX(A1:C3,2,2)", "VLOOKUP(A1,B1:C9,2,FALSE)", "EDATE(A1,1)", "IFERROR(1/0,0)",
  ];
  for (const f of cases) it(f, () => {
    const t = compileFormula(f, cenv);
    expect(decodeFormula(t.rgce, t.rgcb, denv)).toBe(f);
  });
});

describe("xlsb macro sheets", () => {
  // The fixture with its "Other" sheet made an Excel 4.0 macro sheet holding =ALERT("x") over a cached 7.
  const withMacroSheet = (): Uint8Array => {
    const files = unzipSync(buildXlsb());
    const rgce = [0x17, 1, 0, 0x78, 0, 0x42, 1, 0x76, 0x80]; // "x", PtgFuncVar ALERT (fCeFunc)
    const row = new Wr().u32(0).u32(0).u16(300).u8(0).u8(0).u8(0).u32(1).u32(0).u32(0);
    const cell = new Wr().u32(0).u32(0).f64(7).u16(0).u32(rgce.length).bytes(new Uint8Array(rgce)).u32(0);
    const sheet = new Wr().rec(T.BeginSheet).rec(T.BeginSheetData).rec(T.RowHdr, row).rec(T.FmlaNum, cell).rec(T.EndSheetData).rec(T.EndSheet).out();
    delete files["xl/worksheets/sheet2.bin"];
    files["xl/macrosheets/sheet1.bin"] = sheet;
    const swap = (p: string, from: string, to: string): void => { files[p] = strToU8(strFromU8(files[p]!).replace(from, to)); };
    swap("xl/_rels/workbook.bin.rels", 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.bin"',
      'Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="macrosheets/sheet1.bin"');
    swap("[Content_Types].xml", '<Override PartName="/xl/worksheets/sheet2.bin" ContentType="application/vnd.ms-excel.worksheet"/>',
      '<Override PartName="/xl/macrosheets/sheet1.bin" ContentType="application/vnd.ms-excel.macrosheet"/>');
    return zipSync(files);
  };

  it("shows a macro sheet's cells read-only and keeps its part byte for byte", () => {
    const src = withMacroSheet();
    const wb = open(src);
    const macro = wb.sheets[1]!;
    expect(macro.macroSheet).toBe(true);
    expect(getCell(macro, 1, 1)?.formula).toBe('ALERT("x")');
    expect(getCell(macro, 1, 1)?.value).toBe("7");
    setCellInput(wb.sheets[0]!, 12, 1, "edited");
    const out = unzipSync(writeWorkbook(wb));
    expect(out["xl/macrosheets/sheet1.bin"]).toEqual(unzipSync(src)["xl/macrosheets/sheet1.bin"]);
    expect(Object.keys(out).some((k) => k.startsWith("xl/xlsbKept/"))).toBe(false);
    const back = open(zipSync(out));
    expect(back.sheets[1]!.macroSheet).toBe(true);
    expect(at(back, 0, "A12")?.value).toBe("edited");
  });
});
