// .xls Excel 4.0 macro sheets and Excel 5/95 VB module sheets.
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { createSheetEditor } from "../../core/editor";
import { getCell } from "../../core/model";
import { recalc } from "../../core/recalc";
import { readWorkbook, setCellInput, writeWorkbook } from "../../core/workbook";
import { readCfbStreams, writeCfbStreams } from "./cfb";
import { decodeFormula, type FormulaContext } from "./formula-read";
import { compileFormula, type CompileEnv } from "./formula-write";
import { xlsSaveWarnings } from "./index";
import { writeXls } from "./write";

const ctx: FormulaContext = { biff: 8, row: 0, col: 0, xti: () => null, tabs: () => null, name: () => "#NAME?", nameX: () => "#NAME?" };
const env: CompileEnv = {
  sheet: 0, macro: true,
  sheetIndex: () => -1, xti: () => 0, nameIndex: () => 1, addinFunc: () => ({ ixti: 0, index: 1 }),
  funcName: () => 1, externName: () => ({ ixti: 0, index: 1 }), sheetName: () => ({ ixti: 0, index: 1 }),
};

describe("macro sheet formula tokens", () => {
  for (const f of ['ALERT("Hi",2)', 'FORMULA("x",A1)', 'GOTO(ABSREF("R[1]C",LAST.ERROR()))', "RETURN()", "HALT()", "ECHO(FALSE)", 'WORKBOOK.SELECT("Book")'])
    it(`compiles and decodes ${f}`, () => {
      const { rgce, rgcb } = compileFormula(f, env);
      expect(decodeFormula(rgce, rgcb, ctx)).toBe(f);
    });

  it("reads a command equivalent by its own table, not as a worksheet function", () => {
    // PtgFuncVar, 1 argument, tab 0x76 with fCeFunc: ALERT, where Ftab 0x76 is TRIM.
    const rgce = new Uint8Array([0x17, 1, 0, 0x78, 0x42, 1, 0x76, 0x80]);
    expect(decodeFormula(rgce, undefined, ctx)).toBe('ALERT("x")');
  });

  it("compiles a command name on a worksheet as a user function, never as a command", () => {
    const { rgce } = compileFormula('ALERT("x")', { ...env, macro: false });
    expect(rgce.some((b, i) => i > 0 && b === 0x80 && rgce[i - 1] === 0x76)).toBe(false);
  });
});

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELNS = "http://schemas.openxmlformats.org/package/2006/relationships";
const xlsm = (): Uint8Array => zipSync({
  "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`),
  "_rels/.rels": strToU8(`<Relationships xmlns="${RELNS}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
  "xl/workbook.xml": strToU8(`<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Macro1" sheetId="2" r:id="rId2"/><sheet name="Intl1" sheetId="3" r:id="rId3"/></sheets></workbook>`),
  "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="${RELNS}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="macrosheets/sheet1.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet" Target="macrosheets/intlsheet1.xml"/></Relationships>`),
  "xl/worksheets/sheet1.xml": strToU8(`<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>Macro1!A2</f><v>3</v></c></row></sheetData></worksheet>`),
  "xl/macrosheets/sheet1.xml": strToU8(`<xm:macrosheet xmlns="${MAIN}" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1" t="b"><f>ALERT("Hello",2)</f><v>1</v></c></row><row r="2"><c r="A2"><v>9</v></c></row><row r="3"><c r="A3" t="b"><f>RETURN()</f><v>0</v></c></row></sheetData></xm:macrosheet>`),
  "xl/macrosheets/intlsheet1.xml": strToU8(`<xm:macrosheet xmlns="${MAIN}" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1" t="b"><f>HALT()</f><v>0</v></c></row></sheetData></xm:macrosheet>`),
});

/** The (BOF dt, BOUNDSHEET dt) of each sheet, and whether an INTL record follows. */
function sheetKinds(bytes: Uint8Array): { bof: number[]; bound: number[]; intl: number } {
  const s = readCfbStreams(bytes).streams.get("Workbook")!;
  const out = { bof: [] as number[], bound: [] as number[], intl: 0 };
  for (let o = 0; o + 4 <= s.length;) {
    const t = s[o]! | (s[o + 1]! << 8), l = s[o + 2]! | (s[o + 3]! << 8);
    if (t === 0x0809) out.bof.push(s[o + 6]! | (s[o + 7]! << 8));
    if (t === 0x0085) out.bound.push(s[o + 9]!);
    if (t === 0x0061) out.intl++;
    o += 4 + l;
  }
  return out;
}

describe("xls macro sheets", () => {
  it("writes a macro sheet as one, and reads it back read-only with its commands", () => {
    const bytes = writeXls(readWorkbook(xlsm()));
    expect(sheetKinds(bytes)).toEqual({ bof: [0x05, 0x10, 0x40, 0x40], bound: [0, 1, 1], intl: 1 });
    const wb = readWorkbook(bytes);
    const [data, macro, intl] = wb.sheets;
    expect(macro!.macroSheet).toBe(true);
    expect(macro!.macroIntl).toBeFalsy();
    expect(intl!.macroSheet && intl!.macroIntl).toBe(true);
    expect(getCell(macro!, 1, 1)?.formula).toBe('ALERT("Hello",2)');
    expect(getCell(intl!, 1, 1)?.formula).toBe("HALT()");
    recalc(wb);
    expect(getCell(macro!, 1, 1)?.recomputed).toBeFalsy();
    expect(getCell(data!, 1, 2)?.value).toBe("3"); // =Macro1!A2 keeps its stored result
  });

  it("keeps the macro sheet through an edit of another sheet", () => {
    const wb = readWorkbook(writeXls(readWorkbook(xlsm())));
    setCellInput(wb.sheets[0]!, 4, 1, "edited");
    const back = readWorkbook(writeWorkbook(wb));
    expect(back.sheets.map((s) => !!s.macroSheet)).toEqual([false, true, true]);
    expect(getCell(back.sheets[1]!, 1, 1)?.formula).toBe('ALERT("Hello",2)');
    expect(getCell(back.sheets[1]!, 2, 1)?.value).toBe("9");
    expect(getCell(back.sheets[0]!, 4, 1)?.value).toBe("edited");
  });
});

const stubResizeObserver = (): void => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
};

describe("Excel 5/95 VB module sheets", () => {
  const rec = (type: number, data: number[]): number[] => [type & 255, type >> 8, data.length & 255, data.length >> 8, ...data];
  const f64 = (n: number): number[] => Array.from(new Uint8Array(new Float64Array([n]).buffer));
  // A BIFF5 book: a worksheet and a module sheet, its VBA project as Excel 5 stored it (p-code only).
  const book5 = (): Uint8Array => {
    const bof = (dt: number) => rec(0x0809, [0, 5, dt, 0, 0, 0, 0, 0]);
    const bound = (pos: number, type: number, name: string) => rec(0x0085, [pos & 255, pos >> 8, 0, 0, 0, type, name.length, ...[...name].map((c) => c.charCodeAt(0))]);
    const sheet = [...bof(0x10), ...rec(0x0203, [0, 0, 0, 0, 0, 0, ...f64(4)]), ...rec(0x000a, [])];
    const module = [...bof(0x06), ...rec(0x000a, [])];
    const globalsLen = bof(5).length + bound(0, 0, "Data").length + bound(0, 6, "Module1").length + 4;
    const globals = [...bof(5), ...bound(globalsLen, 0, "Data"), ...bound(globalsLen + sheet.length, 6, "Module1"), ...rec(0x000a, [])];
    return writeCfbStreams([
      { name: "Book", data: new Uint8Array([...globals, ...sheet, ...module]) },
      { name: "_VBA_PROJECT/dir", data: new Uint8Array([0xcc, 0x61, 4, 0]) },
    ]);
  };

  it("lists the modules in the macro viewer, with no grid tab, and warns they are left out on save", () => {
    const wb = readWorkbook(book5());
    expect(wb.sheets.map((s) => s.name)).toEqual(["Data"]);
    expect(wb.vba?.modules.map((m) => m.name)).toEqual(["Module1"]);
    expect(wb.vbaLegacy).toBe(true);
    expect(xlsSaveWarnings(wb)).toContainEqual({ key: "xlsDropsSheets", names: "Module1" });
    const back = readWorkbook(writeWorkbook(wb));
    expect(getCell(back.sheets[0]!, 1, 1)?.value).toBe("4");
  });

  it("shows the module in the macro viewer as read-only, saying why there is no source", async () => {
    stubResizeObserver();
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createSheetEditor(host, book5(), { fileName: "old.xls" });
    await new Promise((r) => setTimeout(r, 30));
    host.querySelector<HTMLButtonElement>('button[aria-label="Macros"]')!.click();
    const src = host.querySelector<HTMLTextAreaElement>(".sheetedit-vba-src")!;
    expect(src.readOnly).toBe(true);
    expect(host.querySelector(".sheetedit-vba-mod")?.textContent).toBe("Module1");
    expect(host.textContent).toContain("Excel 5/95 module sheets keep only compiled code");
    const save = [...host.querySelectorAll<HTMLButtonElement>(".sheetedit-vba-runs button")][0]!;
    expect(save.disabled).toBe(true);
    ed.destroy();
    host.remove();
  });
});
