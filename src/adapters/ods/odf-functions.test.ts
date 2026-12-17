import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, setCellInput, writeWorkbook } from "../../core/workbook";
import { getCell } from "../../core/model";
import { recalc } from "../../core/recalc";
import { excelNamesToOdf, odfNamesForCalc } from "../../core/odf-names";

const NS = `xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"`;

function ods(formulas: string[], cell?: string, extra = ""): Uint8Array {
  const rows = cell ?? formulas.map((f) => `<table:table-row><table:table-cell table:formula="${f.replace(/"/g, "&quot;")}" office:value-type="float" office:value="0"/></table:table-row>`).join("");
  const content = `<?xml version="1.0"?><office:document-content ${NS}><office:body><office:spreadsheet><table:table table:name="Sheet1">${rows}</table:table>${extra}</office:spreadsheet></office:body></office:document-content>`;
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }] as unknown as Uint8Array,
    "content.xml": strToU8(content),
    "META-INF/manifest.xml": strToU8(`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/></manifest:manifest>`),
  });
}

describe("ODF function names", () => {
  it("evaluates LibreOffice's spellings and its FLOOR/CEILING", () => {
    const fs = ["of:=FLOOR(-11;-2)", "of:=FLOOR(-11;-2;1)", "of:=CEILING(-11;-2)", "of:=CEILING(-11;-2;1)", "of:=FLOOR(7;2)",
      "of:=COM.MICROSOFT.CEILING.PRECISE(-11;-2)", "of:=COM.MICROSOFT.TEXTJOIN(\"-\";1;\"a\";\"b\")", "of:=LEGACY.NORMSDIST(0)", "of:=COM.MICROSOFT.FLOOR(-11;-2)"];
    const wb = readWorkbook(ods(fs));
    recalc(wb);
    const s = wb.sheets[0]!;
    expect(fs.map((_, i) => getCell(s, i + 1, 1)?.value)).toEqual(["-12", "-10", "-10", "-12", "6", "-10", "a-b", "0.5", "-10"]);
  });

  it("writes Excel-only functions with LibreOffice's prefixes", () => {
    expect(excelNamesToOdf('TEXTJOIN(",";1;A1)+NORMSDIST(0)+SUM(1)+COM.MICROSOFT.IFS(1;2)')).toBe('COM.MICROSOFT.TEXTJOIN(",";1;A1)+LEGACY.NORMSDIST(0)+SUM(1)+COM.MICROSOFT.IFS(1;2)');
    expect(odfNamesForCalc('FLOOR.MATH(1)+"FLOOR("')).toBe('FLOOR.MATH(1)+"FLOOR("');
    const wb = readWorkbook(ods(["of:=1"]));
    setCellInput(wb.sheets[0]!, 1, 1, '=TEXTJOIN("-",1,"a","b")');
    expect(strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]!)).toContain("of:=COM.MICROSOFT.TEXTJOIN(&quot;-&quot;;1;&quot;a&quot;;&quot;b&quot;)");
  });

  it("reads and writes error results as LibreOffice stores them", () => {
    const err = (f: string, shown: string): string => `<table:table-cell table:formula="${f}" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>${shown}</text:p></table:table-cell>`;
    const wb = readWorkbook(ods([], `<table:table-row>${err("of:=1/0", "#DIV/0!")}${err("of:=SQRT(-1)", "Chyba:502")}<table:table-cell office:value-type="float" office:value="2"/></table:table-row>`));
    const s = wb.sheets[0]!;
    expect([getCell(s, 1, 1)?.value, getCell(s, 1, 1)?.kind, getCell(s, 1, 2)?.value]).toEqual(["#DIV/0!", "e", "#NUM!"]);
    setCellInput(s, 1, 4, "=1/(C1-2)");
    recalc(wb);
    const xml = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]!);
    expect(xml).toMatch(/table:formula="of:=1\/\(\[\.C1\]-2\)" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#DIV\/0!/);
  });
});

describe("ODF relative names", () => {
  it("count relative parts from the name's base cell", () => {
    // Prev = the cell up and to the left of the one using it (base B3, target .A2).
    const row = (cells: string) => `<table:table-row>${cells}</table:table-row>`;
    const rows = row(`<table:table-cell office:value-type="float" office:value="5"/>`) +
      row(`<table:table-cell/><table:table-cell table:formula="of:=Prev*2" office:value-type="float" office:value="0"/>`);
    const names = `<table:named-expressions><table:named-range table:name="Prev" table:base-cell-address="$Sheet1.$B$3" table:cell-range-address="$Sheet1.A2"/><table:named-range table:name="Fix" table:base-cell-address="$Sheet1.$B$3" table:cell-range-address="$Sheet1.$A$1"/></table:named-expressions>`;
    const wb = readWorkbook(ods([], rows, names));
    expect(wb.definedNames?.get("Fix")).toBe("Sheet1!$A$1");
    recalc(wb);
    expect(getCell(wb.sheets[0]!, 2, 2)?.value).toBe("10");
  });
});
