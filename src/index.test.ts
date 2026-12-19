import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import {
  a1ToOdf,
  applyResult,
  createSheetEditor,
  getCell,
  odfToA1,
  readWorkbook,
  recalc,
  setCellInput,
  shiftFormula,
  setOdsCellNumFmt,
  setOdsCellStyle,
  setOdsColWidth,
  setOdsMerge,
  setOdsRowHeight,
  setXlsxCellStyle,
  setXlsxColWidth,
  setXlsxMerge,
  setXlsxRowHeight,
  writeWorkbook,
  writeWorkbookAsync,
} from "./index";

// ---------------------------------------------------------------------------
// Fixtures
// ---------------------------------------------------------------------------

const SHEET1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
 <sheetData>
  <row r="1"><c r="A1" s="2"><v>2</v></c><c r="B1" t="s"><v>0</v></c><c r="C1"><f>A1*3</f><v>6</v></c></row>
  <row r="2"><c r="A2"><v>5</v></c><c r="B2"><f>SUM(A1:A2)</f><v>7</v></c></row>
 </sheetData>
</worksheet>`;

function makeXlsx(): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "_rels/.rels": strToU8("<Relationships/>"),
    "xl/workbook.xml": strToU8(
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    ),
    "xl/worksheets/sheet1.xml": strToU8(SHEET1),
    "xl/sharedStrings.xml": strToU8(
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>hello</t></si></sst>`,
    ),
    "xl/styles.xml": strToU8("<<STYLES-MARKER>>"),
    "extra.bin": new Uint8Array([9, 8, 7]),
  });
}

const ODS_CONTENT = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
 <office:body><office:spreadsheet>
  <table:table table:name="Sheet1">
   <table:table-column table:number-columns-repeated="3"/>
   <table:table-row>
    <table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell>
    <table:table-cell office:value-type="string" office:string-value="hello"><text:p>hello</text:p></table:table-cell>
    <table:table-cell table:formula="of:=[.A1]*3" office:value-type="float" office:value="6"><text:p>6</text:p></table:table-cell>
   </table:table-row>
   <table:table-row>
    <table:table-cell office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell>
    <table:table-cell table:formula="of:=SUM([.A1:.A2])" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>
   </table:table-row>
  </table:table>
 </office:spreadsheet></office:body>
</office:document-content>`;

function makeOds(): Uint8Array {
  const repacked: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
    "content.xml": strToU8(ODS_CONTENT),
    "meta.xml": strToU8("<<META-MARKER>>"),
  };
  return zipSync(repacked as Record<string, Uint8Array>);
}

// ---------------------------------------------------------------------------
// Formula reference translation
// ---------------------------------------------------------------------------

describe("ODF <-> A1 formula refs", () => {
  it("reads ODF formulas to A1", () => {
    expect(odfToA1("of:=[.A1]*3")).toBe("A1*3");
    expect(odfToA1("of:=SUM([.A1:.A2])")).toBe("SUM(A1:A2)");
    expect(odfToA1("of:=[.A1]+[Sheet2.B2]")).toBe("A1+Sheet2!B2");
    expect(odfToA1('of:=IF([.A1]>0;"yes";"no")')).toBe('IF(A1>0,"yes","no")');
  });
  it("writes A1 formulas to ODF", () => {
    expect(a1ToOdf("A1*3")).toBe("of:=[.A1]*3");
    expect(a1ToOdf("SUM(A1:A2)")).toBe("of:=SUM([.A1:.A2])");
    expect(a1ToOdf('IF(A1>0,"yes","no")')).toBe('of:=IF([.A1]>0;"yes";"no")');
    expect(a1ToOdf("LOG10(A1)")).toBe("of:=LOG10([.A1])");
  });
  it("reads sheet references and 3D spans", () => {
    expect(odfToA1("of:=[$Sheet2.B2]+[$'My Sheet'.$A$1:.B3]")).toBe("Sheet2!B2+'My Sheet'!$A$1:B3");
    expect(odfToA1("of:=SUM([$Sheet1.A1:$Sheet3.A1])")).toBe("SUM(Sheet1:Sheet3!A1)");
    expect(odfToA1("of:=SUM([$'Jan 2026'.A1:$'Mar 2026'.C2];1)")).toBe("SUM('Jan 2026:Mar 2026'!A1:C2,1)");
    expect(odfToA1("of:=SUM([$Jan.A:$Mar.A]);SUM([$Jan.1:$Mar.2]);SUM([.A:.B])")).toBe("SUM(Jan:Mar!A:A),SUM(Jan:Mar!1:2),SUM(A:B)");
  });
  it("writes sheet references and 3D spans", () => {
    expect(a1ToOdf("Sheet2!B2+'My Sheet'!$A$1:B3")).toBe("of:=[$Sheet2.B2]+[$'My Sheet'.$A$1:.B3]");
    expect(a1ToOdf("SUM(Sheet1:Sheet3!A1)")).toBe("of:=SUM([$Sheet1.A1:$Sheet3.A1])");
    expect(a1ToOdf("SUM('Jan 2026:Mar 2026'!A1:C2,1)")).toBe("of:=SUM([$'Jan 2026'.A1:$'Mar 2026'.C2];1)");
    expect(a1ToOdf("SUM(Jan:Mar!A:A)+SUM(A:B)+SUM(2:3)")).toBe("of:=SUM([$Jan.A:$Mar.A])+SUM([.A:.B])+SUM([.2:.3])");
    expect(a1ToOdf('"Jan:Mar!A1"&A1')).toBe('of:="Jan:Mar!A1"&[.A1]');
    for (const f of ["SUM(Sheet1:Sheet3!A1)", "SUM('Jan 2026:Mar 2026'!A1:C2,1)", "SUM(Jan:Mar!A:A)+Sheet2!B2"])
      expect(odfToA1(a1ToOdf(f))).toBe(f);
  });
});

// ---------------------------------------------------------------------------
// xlsx
// ---------------------------------------------------------------------------

describe("xlsx", () => {
  it("reads literals, shared strings and formulas", () => {
    const wb = readWorkbook(makeXlsx());
    const s = wb.sheets[0]!;
    expect(s.name).toBe("Sheet1");
    expect(s.cells.get("1:1")).toMatchObject({ value: "2", kind: "n", style: "2" });
    expect(s.cells.get("1:2")).toMatchObject({ value: "hello", kind: "s" });
    expect(s.cells.get("1:3")?.formula).toBe("A1*3");
  });

  it("recalculates formulas in dependency order", () => {
    const wb = readWorkbook(makeXlsx());
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 1, "10"); // A1 = 10
    recalc(wb);
    expect(s.cells.get("1:3")?.value).toBe("30"); // C1 = A1*3
    expect(s.cells.get("2:2")?.value).toBe("15"); // B2 = SUM(A1:A2) = 10+5
  });

  it("writes edits in place, preserving styles, other parts and formulas", () => {
    const wb = readWorkbook(makeXlsx());
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 1, "10");
    const out = writeWorkbook(wb);
    const files = unzipSync(out);

    // untouched parts survive byte-for-byte
    expect(strFromU8(files["xl/styles.xml"])).toBe("<<STYLES-MARKER>>");
    expect(Array.from(files["extra.bin"])).toEqual([9, 8, 7]);
    const ws = strFromU8(files["xl/worksheets/sheet1.xml"]);
    expect(ws).toContain('s="2"'); // A1 kept its style index
    expect(ws).toContain("<f>A1*3</f>"); // C1 formula preserved

    const wb2 = readWorkbook(out);
    const s2 = wb2.sheets[0]!;
    expect(s2.cells.get("1:1")?.value).toBe("10");
    expect(s2.cells.get("1:3")?.value).toBe("30"); // cached recompute persisted
    expect(s2.cells.get("1:2")?.value).toBe("hello");
  });

  it("readWorkbook from a pre-inflated map matches reading from raw bytes", () => {
    const xlsx = makeXlsx();
    const a = readWorkbook(xlsx);
    const b = readWorkbook(xlsx, {}, unzipSync(xlsx));
    const cells = (wb: ReturnType<typeof readWorkbook>) => [...wb.sheets[0]!.cells.entries()].map(([k, c]) => `${k}=${c.value}`).sort();
    expect(cells(b)).toEqual(cells(a));
    expect(b.sheets.map((s) => s.name)).toEqual(a.sheets.map((s) => s.name));
  });

  it("writeWorkbookAsync (off-thread zip) matches the synchronous writer", async () => {
    const wb1 = readWorkbook(makeXlsx());
    setCellInput(wb1.sheets[0]!, 1, 1, "10");
    const wb2 = readWorkbook(makeXlsx());
    setCellInput(wb2.sheets[0]!, 1, 1, "10");
    const [sync, asyncOut] = [writeWorkbook(wb1), await writeWorkbookAsync(wb2)];
    const a = unzipSync(sync);
    const b = unzipSync(asyncOut);
    expect(Object.keys(b).sort()).toEqual(Object.keys(a).sort());
    for (const k of Object.keys(a)) expect(Array.from(b[k]!)).toEqual(Array.from(a[k]!));
  });

  it("adds a string into a previously empty cell as an inline string", () => {
    const wb = readWorkbook(makeXlsx());
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 5, "added"); // E1, new cell
    const out = writeWorkbook(wb);
    const ws = strFromU8(unzipSync(out)["xl/worksheets/sheet1.xml"]);
    expect(ws).toContain('r="E1"');
    expect(ws).toContain("added");
    expect(readWorkbook(out).sheets[0]!.cells.get("1:5")?.value).toBe("added");
  });

  it("reads frozen panes from the sheetView <pane> and preserves them on save", () => {
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="F" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
    });
    const wb = readWorkbook(bytes);
    expect(wb.sheets[0]!.freeze).toEqual({ rows: 1, cols: 2 }); // ySplit rows, xSplit cols
    // The <pane> lives in the untouched sheetView, so a round-trip keeps the freeze.
    setCellInput(wb.sheets[0]!, 1, 1, "y");
    expect(readWorkbook(writeWorkbook(wb)).sheets[0]!.freeze).toEqual({ rows: 1, cols: 2 });
  });

  it("leaves freeze undefined when there is no frozen pane", () => {
    expect(readWorkbook(makeXlsx()).sheets[0]!.freeze).toBeUndefined();
  });

  it("a formula that reads a date inherits a date format for display", () => {
    const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="1"><xf numFmtId="14"/></cellXfs></styleSheet>`;
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="0"><v>45658</v></c></row><row r="2"><c r="A2"><f>A1+1</f><v>0</v></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
      "xl/styles.xml": strToU8(styles),
    });
    const wb = readWorkbook(bytes);
    recalc(wb);
    const a2 = wb.sheets[0]!.cells.get("2:1")!;
    expect(a2.value).toBe("45659"); // the underlying serial is unchanged
    expect(a2.display).toBeTruthy(); // but it displays as a date, not the bare serial
    expect(a2.display).not.toBe("45659");
    expect(a2.display).toContain("/"); // numFmtId 14 is a slash-separated date
  });

  it("spills a legacy array formula across its ref range on recalc", () => {
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f t="array" ref="A1:B2">{5,6;7,8}</f><v>5</v></c><c r="B1"><v>99</v></c></row><row r="2"><c r="A2"><v>88</v></c><c r="B2"><v>77</v></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
    });
    const wb = readWorkbook(bytes);
    expect(getCell(wb.sheets[0]!, 1, 1)?.arrayRef).toBe("A1:B2");
    recalc(wb);
    const v = (r: number, c: number) => getCell(wb.sheets[0]!, r, c)?.value;
    expect([v(1, 1), v(1, 2), v(2, 1), v(2, 2)]).toEqual(["5", "6", "7", "8"]); // spilled, not stale 99/88/77
    expect(getCell(wb.sheets[0]!, 1, 2)?.spill).toBe(true);
  });

  it("orders a formula inside a summed range before its dependent (indexed dep build)", () => {
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>SUM(A1:A3)</f><v>0</v></c></row><row r="2"><c r="A2"><f>A1*2</f><v>0</v></c></row><row r="3"><c r="A3"><v>1</v></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
    });
    const wb = readWorkbook(bytes);
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("2:1")?.value).toBe("10"); // A2 = A1*2
    expect(wb.sheets[0]!.cells.get("1:2")?.value).toBe("16"); // B1 = SUM(5, 10, 1), needs A2 first
  });

  it("resolves defined names (named ranges) in recalc", () => {
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>3</v></c></row><row r="2"><c r="A2"><v>4</v></c></row><row r="3"><c r="A3"><f>SUM(Sales)</f><v>0</v></c></row><row r="4"><c r="A4"><f>Rate*10</f><v>0</v></c></row></sheetData></worksheet>`;
    const wbXml = `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Sales">Sheet1!$A$1:$A$2</definedName><definedName name="Rate">Sheet1!$A$1</definedName></definedNames></workbook>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(wbXml),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
    });
    const wb = readWorkbook(bytes);
    expect(wb.definedNames?.get("Sales")).toBe("Sheet1!$A$1:$A$2");
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("3:1")?.value).toBe("7"); // SUM(Sales) = 3 + 4
    expect(wb.sheets[0]!.cells.get("4:1")?.value).toBe("30"); // Rate*10 = 3 * 10
  });

  it("reads furigana (rPh) as phonetic runs, not concatenated into the value", () => {
    const sst = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si></sst>`;
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="J" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
      "xl/sharedStrings.xml": strToU8(sst),
    });
    const cell = readWorkbook(bytes).sheets[0]!.cells.get("1:1")!;
    expect(cell.value).toBe("東京"); // base text only, not "東京トウキョウ"
    expect(cell.phonetic).toEqual([{ sb: 0, eb: 2, reading: "トウキョウ" }]);
    // Editing another cell rewrites the file; the furigana cell's rPh must survive.
    const wb = readWorkbook(bytes);
    setCellInput(wb.sheets[0]!, 2, 1, "x");
    const s2 = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(s2.cells.get("1:1")?.value).toBe("東京");
    expect(s2.cells.get("1:1")?.phonetic).toEqual([{ sb: 0, eb: 2, reading: "トウキョウ" }]);
  });

  it("authors furigana on a cell and writes it back as rPh", () => {
    const wb = readWorkbook(makeXlsx()); // B1 = "hello" (shared string)
    const cell = wb.sheets[0]!.cells.get("1:2")!;
    expect(cell.value).toBe("hello");
    cell.phonetic = [{ sb: 0, eb: cell.value.length, reading: "ハロー" }];
    cell.edited = true; // authoring furigana marks the cell edited
    const out = writeWorkbook(wb);
    expect(strFromU8(unzipSync(out)["xl/worksheets/sheet1.xml"])).toContain("<rPh"); // emitted
    const c2 = readWorkbook(out).sheets[0]!.cells.get("1:2")!;
    expect(c2.value).toBe("hello");
    expect(c2.phonetic).toEqual([{ sb: 0, eb: 5, reading: "ハロー" }]);
    // Deleting furigana (clear phonetic) writes a plain string with no rPh.
    const wb2 = readWorkbook(out);
    const c3 = wb2.sheets[0]!.cells.get("1:2")!;
    c3.phonetic = undefined;
    c3.edited = true;
    const c4 = readWorkbook(writeWorkbook(wb2)).sheets[0]!.cells.get("1:2")!;
    expect(c4.value).toBe("hello");
    expect(c4.phonetic).toBeUndefined();
  });

  it("reads hidden rows/columns and preserves them on save", () => {
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="2" hidden="1"/></cols><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row><row r="2" hidden="1"><c r="A2" t="inlineStr"><is><t>b</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>c</t></is></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="H" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
    });
    const wb = readWorkbook(bytes);
    const s = wb.sheets[0]!;
    expect([...(s.hiddenRows ?? [])]).toEqual([2]);
    expect([...(s.hiddenCols ?? [])]).toEqual([2]);
    setCellInput(s, 1, 1, "z"); // an edit forces a re-serialize; the hidden flags must survive
    const s2 = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect([...(s2.hiddenRows ?? [])]).toEqual([2]);
    expect([...(s2.hiddenCols ?? [])]).toEqual([2]);
  });
});

// ---------------------------------------------------------------------------
// number format display layer
// ---------------------------------------------------------------------------

const STYLED_SHEET = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
 <sheetData>
  <row r="1"><c r="A1" s="1"><v>45000</v></c><c r="B1" s="2"><v>1234.5</v></c><c r="C1" s="2"><f>B1</f><v>1234.5</v></c><c r="D1"><v>1.5</v></c></row>
 </sheetData>
</worksheet>`;

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
 <numFmts count="1"><numFmt numFmtId="164" formatCode="$#,##0.00"/></numFmts>
 <cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/></cellXfs>
</styleSheet>`;

function makeStyledXlsx(): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "_rels/.rels": strToU8("<Relationships/>"),
    "xl/workbook.xml": strToU8(
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    ),
    "xl/worksheets/sheet1.xml": strToU8(STYLED_SHEET),
    "xl/styles.xml": strToU8(STYLES_XML),
  });
}

describe("number format display layer", () => {
  it("formats xlsx cells via their number format, keeping the raw value editable", () => {
    const wb = readWorkbook(makeStyledXlsx());
    const s = wb.sheets[0]!;
    const a1 = s.cells.get("1:1")!;
    expect(a1.value).toBe("45000"); // raw serial preserved for editing
    expect(a1.display).toBe("3/15/23"); // built-in date format (id 14)
    const b1 = s.cells.get("1:2")!;
    expect(b1.value).toBe("1234.5");
    expect(b1.display).toBe("$1,234.50"); // custom currency code
    const d1 = s.cells.get("1:4")!;
    expect(d1.display).toBeUndefined(); // General format -> no display, raw value shown
  });

  it("reformats a formula cell's display when it recomputes", () => {
    const wb = readWorkbook(makeStyledXlsx());
    const s = wb.sheets[0]!;
    expect(s.cells.get("1:3")!.display).toBe("$1,234.50"); // C1 = B1, currency
    setCellInput(s, 1, 2, "1000.5"); // B1
    recalc(wb);
    expect(s.cells.get("1:3")!.display).toBe("$1,000.50"); // C1 reformatted
    expect(s.cells.get("1:2")!.display).toBe("$1,000.50"); // typed value keeps the format
  });

  it("uses the ODF text:p as the display for formatted .ods cells", () => {
    const content = `<?xml version="1.0"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
 <office:body><office:spreadsheet><table:table table:name="S">
  <table:table-row><table:table-cell office:value-type="float" office:value="1234.5"><text:p>1,234.50</text:p></table:table-cell></table:table-row>
 </table:table></office:spreadsheet></office:body></office:document-content>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    } as Record<string, Uint8Array>);
    const cell = readWorkbook(bytes).sheets[0]!.cells.get("1:1")!;
    expect(cell.value).toBe("1234.5"); // raw, editable
    expect(cell.display).toBe("1,234.50"); // producer-formatted text
  });
});

// ---------------------------------------------------------------------------
// ods
// ---------------------------------------------------------------------------

describe("ods", () => {
  it("reads literals and formulas, expanding the table", () => {
    const wb = readWorkbook(makeOds());
    const s = wb.sheets[0]!;
    expect(s.name).toBe("Sheet1");
    expect(s.cells.get("1:1")).toMatchObject({ value: "2", kind: "n" });
    expect(s.cells.get("1:2")?.value).toBe("hello");
    expect(s.cells.get("1:3")?.formula).toBe("A1*3");
    expect(s.cells.get("2:2")?.formula).toBe("SUM(A1:A2)");
  });

  it("recalculates", () => {
    const wb = readWorkbook(makeOds());
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 1, "10");
    recalc(wb);
    expect(s.cells.get("1:3")?.value).toBe("30");
    expect(s.cells.get("2:2")?.value).toBe("15");
  });

  it("writes edits, keeping mimetype first/stored and other parts", () => {
    const wb = readWorkbook(makeOds());
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 1, "10");
    const out = writeWorkbook(wb);
    const files = unzipSync(out);
    expect(strFromU8(files["meta.xml"])).toBe("<<META-MARKER>>");
    expect(strFromU8(files["mimetype"])).toBe("application/vnd.oasis.opendocument.spreadsheet");

    const wb2 = readWorkbook(out);
    const s2 = wb2.sheets[0]!;
    expect(s2.cells.get("1:1")?.value).toBe("10");
    expect(s2.cells.get("1:3")?.value).toBe("30");
    expect(s2.cells.get("1:2")?.value).toBe("hello");
    expect(s2.cells.get("1:3")?.formula).toBe("A1*3");
  });

  it("reads frozen panes from ODF settings.xml (SplitMode 2 = frozen)", () => {
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="F"><table:table-row><table:table-cell office:value-type="string" office:string-value="x"><text:p>x</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
    const settings = `<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="F"><config:config-item config:name="HorizontalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="HorizontalSplitPosition" config:type="int">2</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">1</config:config-item></config:config-item-map-entry></config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
      "settings.xml": strToU8(settings),
    } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
    expect(readWorkbook(bytes).sheets[0]!.freeze).toEqual({ rows: 1, cols: 2 });
  });

  it("resolves ODF named ranges in recalc", () => {
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:named-expressions><table:named-range table:name="Sales" table:cell-range-address="$Sheet1.$A$1:.$A$2"/></table:named-expressions><table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell table:formula="of:=SUM(Sales)" office:value-type="float" office:value="0"><text:p>0</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
    const wb = readWorkbook(bytes);
    expect(wb.definedNames?.get("Sales")).toBe("Sheet1!$A$1:$A$2");
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("3:1")?.value).toBe("7"); // SUM(Sales) = 3 + 4
  });

  it("reads furigana from ODF text:ruby as phonetic runs, not the reading folded in", () => {
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="J"><table:table-row><table:table-cell office:value-type="string"><text:p><text:ruby><text:ruby-base>東京</text:ruby-base><text:ruby-text>トウキョウ</text:ruby-text></text:ruby>都</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
    const cell = readWorkbook(bytes).sheets[0]!.cells.get("1:1")!;
    expect(cell.value).toBe("東京都"); // base text (ruby-base + plain), reading not folded in
    expect(cell.phonetic).toEqual([{ sb: 0, eb: 2, reading: "トウキョウ" }]);
  });

  it("authors furigana on an ODF cell and writes it back as text:ruby", () => {
    const wb = readWorkbook(makeOds()); // B1 = "hello"
    const cell = wb.sheets[0]!.cells.get("1:2")!;
    expect(cell.value).toBe("hello");
    cell.phonetic = [{ sb: 0, eb: cell.value.length, reading: "ハロー" }];
    cell.edited = true;
    const out = writeWorkbook(wb);
    const xml = strFromU8(unzipSync(out)["content.xml"]);
    expect(xml).toContain("text:ruby-text"); // emitted the reading
    const c2 = readWorkbook(out).sheets[0]!.cells.get("1:2")!;
    expect(c2.value).toBe("hello");
    expect(c2.phonetic).toEqual([{ sb: 0, eb: 5, reading: "ハロー" }]);
  });

  it("reads hidden rows/columns from ODF table:visibility", () => {
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="S"><table:table-column/><table:table-column table:visibility="collapse"/><table:table-row><table:table-cell office:value-type="string" office:string-value="a"><text:p>a</text:p></table:table-cell></table:table-row><table:table-row table:visibility="collapse"><table:table-cell office:value-type="string" office:string-value="b"><text:p>b</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
    const s = readWorkbook(bytes).sheets[0]!;
    expect([...(s.hiddenCols ?? [])]).toEqual([2]);
    expect([...(s.hiddenRows ?? [])]).toEqual([2]);
  });
});

// ---------------------------------------------------------------------------
// xlsx style resolution (display)
// ---------------------------------------------------------------------------

const STYLES = `<?xml version="1.0"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
 <fonts count="3">
  <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
  <font><b/><color rgb="FFFF0000"/></font>
  <font><u/><strike/><sz val="16"/><name val="Georgia"/></font>
 </fonts>
 <fills count="3">
  <fill><patternFill patternType="none"/></fill>
  <fill><patternFill patternType="gray125"/></fill>
  <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>
 </fills>
 <borders count="2">
  <border><left/><right/><top/><bottom/></border>
  <border><left style="thin"><color rgb="FF000000"/></left><right/><top/><bottom style="thin"><color rgb="FF000000"/></bottom></border>
 </borders>
 <cellXfs count="4">
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  <xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"><alignment horizontal="center"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1"/>
  <xf numFmtId="0" fontId="2" fillId="0" borderId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
 </cellXfs>
</styleSheet>`;

const VSTYLE_SHEET = `<?xml version="1.0"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
 <cols><col min="2" max="2" width="20" customWidth="1"/></cols>
 <sheetData>
  <row r="1"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="2"><v>5</v></c><c r="C1" s="3"><v>7</v></c></row>
 </sheetData>
</worksheet>`;

function makeVisualXlsx(): Uint8Array {
  return zipSync({
    "xl/workbook.xml": strToU8(
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    ),
    "xl/worksheets/sheet1.xml": strToU8(VSTYLE_SHEET),
    "xl/sharedStrings.xml": strToU8(
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Title</t></si></sst>`,
    ),
    "xl/styles.xml": strToU8(STYLES),
  });
}

describe("xlsx cell styles", () => {
  it("resolves font, fill, alignment and column width", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    const a1 = sheet.cells.get("1:1")!.cellStyle!;
    expect(a1.bold).toBe(true);
    expect(a1.color).toBe("#ff0000");
    expect(a1.bg).toBe("#ffff00");
    expect(a1.align).toBe("center");
    // Column B is 20 character units. ECMA-376 converts that exactly:
    // trunc(((256*20 + trunc(128/7)) / 256) * 7) = 140px, which is what Excel lays out.
    expect(sheet.colWidths?.get(2)).toBe(140);
    expect(sheet.maxDigitWidth).toBe(7);
  });

  it("scales column widths by the normal style's font, not a fixed Calibri 11", () => {
    // A workbook whose Normal style is 14pt has a maximum digit width of 9px, so the same 20
    // character units are 180px, not 140. Hardcoding 7 renders such a workbook ~28% too narrow
    // and drags every anchored control out of place with it.
    const bytes = makeVisualXlsx();
    const files = unzipSync(bytes);
    files["xl/styles.xml"] = strToU8(STYLES.replace(`<sz val="11"/>`, `<sz val="14"/>`));
    const sheet = readWorkbook(zipSync(files)).sheets[0]!;
    expect(sheet.maxDigitWidth).toBe(9);
    expect(sheet.colWidths?.get(2)).toBe(180);
  });

  it("reads the sheet's own default row height and column width", () => {
    const files = unzipSync(makeVisualXlsx());
    files["xl/worksheets/sheet1.xml"] = strToU8(
      VSTYLE_SHEET.replace("<cols>", `<sheetFormatPr defaultRowHeight="15.75" defaultColWidth="12"/><cols>`),
    );
    const sheet = readWorkbook(zipSync(files)).sheets[0]!;
    expect(sheet.defaultRowHeight).toBe(21); // 15.75pt at 96dpi
    expect(sheet.defaultColWidth).toBe(84); // 12 character units at MDW 7
  });

  it("writes column widths back in the workbook's own character units", () => {
    const files = unzipSync(makeVisualXlsx());
    files["xl/styles.xml"] = strToU8(STYLES.replace(`<sz val="11"/>`, `<sz val="14"/>`));
    const wb = readWorkbook(zipSync(files));
    setXlsxColWidth(wb.sheets[0]!, 3, 216);
    expect(readWorkbook(writeWorkbook(wb)).sheets[0]!.colWidths?.get(3)).toBe(216);
  });

  it("resolves borders per side", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const b1 = wb.sheets[0]!.cells.get("1:2")!.cellStyle!;
    expect(b1.borders?.left).toBe("#000000");
    expect(b1.borders?.bottom).toBe("#000000");
    expect(b1.borders?.top).toBeUndefined();
  });

  it("writes a style change into the pools and round-trips", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    // A1 starts bold/red/yellow/centre; turn bold off and change the fill.
    setXlsxCellStyle(wb, sheet, sheet.cells.get("1:1")!, { bold: false, bg: "#00ff00" });
    const wb2 = readWorkbook(writeWorkbook(wb));
    const a1 = wb2.sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.bold).toBeFalsy();
    expect(a1.bg).toBe("#00ff00");
    expect(a1.color).toBe("#ff0000"); // unchanged attributes are preserved
    expect(a1.align).toBe("center");
  });

  it("adds an all-sides border via a style change", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxCellStyle(wb, sheet, sheet.cells.get("1:1")!, { border: true });
    const a1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.borders?.top).toBe("#000000");
    expect(a1.borders?.right).toBe("#000000");
  });

  it("sets a single border side via borderSides and round-trips", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxCellStyle(wb, sheet, sheet.cells.get("1:1")!, { borderSides: { left: true } });
    const a1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.borders?.left).toBe("#000000");
    expect(a1.borders?.top).toBeUndefined();
    expect(a1.borders?.right).toBeUndefined();
  });

  it("resolves underline, strike, font size/name, valign and wrap", () => {
    const c1 = readWorkbook(makeVisualXlsx()).sheets[0]!.cells.get("1:3")!.cellStyle!;
    expect(c1.underline).toBe(true);
    expect(c1.strike).toBe(true);
    expect(c1.fontSize).toBe(16);
    expect(c1.fontFamily).toBe("Georgia");
    expect(c1.valign).toBe("top");
    expect(c1.wrap).toBe(true);
  });

  it("suppresses font size/name equal to the workbook default", () => {
    // A1 uses font 1, which has no explicit sz/name (inherits Calibri 11 visuals).
    const a1 = readWorkbook(makeVisualXlsx()).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.fontSize).toBeUndefined();
    expect(a1.fontFamily).toBeUndefined();
  });

  it("writes underline/strike/size/family/valign/wrap and round-trips", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxCellStyle(wb, sheet, sheet.cells.get("1:1")!, {
      underline: true,
      strike: true,
      fontSize: 20,
      fontFamily: "Georgia",
      valign: "middle",
      wrap: true,
    });
    const a1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.underline).toBe(true);
    expect(a1.strike).toBe(true);
    expect(a1.fontSize).toBe(20);
    expect(a1.fontFamily).toBe("Georgia");
    expect(a1.valign).toBe("middle");
    expect(a1.wrap).toBe(true);
    expect(a1.bold).toBe(true); // pre-existing font traits survive
    expect(a1.align).toBe("center");
  });

  it("turns underline and strike back off", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxCellStyle(wb, sheet, sheet.cells.get("1:3")!, { underline: false, strike: false });
    const c1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:3")!.cellStyle!;
    expect(c1.underline).toBeFalsy();
    expect(c1.strike).toBeFalsy();
    expect(c1.fontSize).toBe(16); // untouched traits stay
  });

  it("mints styles.xml when the workbook has none", () => {
    // e.g. a workbook from the CSV converter: no xl/styles.xml at all.
    const bare = zipSync({
      "[Content_Types].xml": strToU8(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
      ),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(
        `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      ),
      "xl/_rels/workbook.xml.rels": strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      ),
      "xl/worksheets/sheet1.xml": strToU8(
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
      ),
    });
    const wb = readWorkbook(bare);
    const sheet = wb.sheets[0]!;
    setXlsxCellStyle(wb, sheet, sheet.cells.get("1:1")!, { bold: true, underline: true });
    const a1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.bold).toBe(true);
    expect(a1.underline).toBe(true);
  });

  it("writes a column width and round-trips", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxColWidth(sheet, 3, 215); // ~30 chars
    const out = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(out.colWidths?.get(3)).toBe(215);
    // The pre-existing width on column B is preserved.
    expect(out.colWidths?.get(2)).toBe(140);
  });

  it("writes a row height and round-trips", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxRowHeight(sheet, 1, 40);
    const out = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(out.rowHeights?.get(1)).toBe(40);
  });

  it("adds and removes a merged range, round-tripping", () => {
    const wb = readWorkbook(makeVisualXlsx());
    const sheet = wb.sheets[0]!;
    setXlsxMerge(sheet, 2, 1, 2, 3, true); // merge A2:C2
    const merged = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(merged.merges).toContainEqual({ r1: 2, c1: 1, r2: 2, c2: 3 });
    // Unmerge it again.
    setXlsxMerge(sheet, 2, 1, 2, 3, false);
    const back = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect((back.merges ?? []).some((m) => m.r1 === 2 && m.c1 === 1 && m.r2 === 2 && m.c2 === 3)).toBe(false);
  });
});

const ODS_STYLED = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
 <office:automatic-styles>
  <style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="3cm"/></style:style>
  <style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="1cm"/></style:style>
  <style:style style:name="ce1" style:family="table-cell">
   <style:table-cell-properties fo:background-color="#4472c4" fo:border="0.5pt solid #000000" fo:wrap-option="wrap" style:vertical-align="middle"/>
   <style:text-properties fo:color="#ffffff" fo:font-weight="bold" style:text-underline-style="solid" style:text-line-through-style="solid" fo:font-size="14pt" fo:font-family="Georgia"/>
   <style:paragraph-properties fo:text-align="center"/>
  </style:style>
 </office:automatic-styles>
 <office:body><office:spreadsheet>
  <table:table table:name="Sheet1">
   <table:table-column table:style-name="co1"/>
   <table:table-column table:number-columns-repeated="2"/>
   <table:table-row table:style-name="ro1">
    <table:table-cell table:style-name="ce1" table:number-columns-spanned="2" office:value-type="string" office:string-value="Title"><text:p>Title</text:p></table:table-cell>
    <table:covered-table-cell/>
    <table:table-cell office:value-type="float" office:value="9"><text:p>9</text:p></table:table-cell>
   </table:table-row>
  </table:table>
 </office:spreadsheet></office:body>
</office:document-content>`;

function makeStyledOds(): Uint8Array {
  const repacked: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
    "content.xml": strToU8(ODS_STYLED),
  };
  return zipSync(repacked as Record<string, Uint8Array>);
}

describe("ods cell styles", () => {
  it("resolves cell style, column width, row height and merges", () => {
    const sheet = readWorkbook(makeStyledOds()).sheets[0]!;
    const a1 = sheet.cells.get("1:1")!.cellStyle!;
    expect(a1.bold).toBe(true);
    expect(a1.color).toBe("#ffffff");
    expect(a1.bg).toBe("#4472c4");
    expect(a1.align).toBe("center");
    expect(a1.borders?.top).toBe("#000000");
    // 3cm ~ 113px.
    expect(sheet.colWidths?.get(1)).toBe(113);
    // 1cm ~ 38px.
    expect(sheet.rowHeights?.get(1)).toBe(38);
    expect(sheet.merges).toContainEqual({ r1: 1, c1: 1, r2: 1, c2: 2 });
  });

  it("writes a cell style and round-trips", () => {
    const wb = readWorkbook(makeStyledOds());
    const sheet = wb.sheets[0]!;
    setOdsCellStyle(wb, sheet, sheet.cells.get("1:3")!, { bold: true, bg: "#ff0000", align: "right" });
    const c1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:3")!.cellStyle!;
    expect(c1.bold).toBe(true);
    expect(c1.bg).toBe("#ff0000");
    expect(c1.align).toBe("right");
  });

  it("writes a per-side border and round-trips", () => {
    const wb = readWorkbook(makeStyledOds());
    const sheet = wb.sheets[0]!;
    setOdsCellStyle(wb, sheet, sheet.cells.get("1:3")!, { borderSides: { bottom: true } });
    const c1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:3")!.cellStyle!;
    expect(c1.borders?.bottom).toBe("#000000");
    expect(c1.borders?.top).toBeUndefined();
  });

  it("resolves underline, strike, font size/family, valign and wrap", () => {
    const a1 = readWorkbook(makeStyledOds()).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.underline).toBe(true);
    expect(a1.strike).toBe(true);
    expect(a1.fontSize).toBe(14);
    expect(a1.fontFamily).toBe("Georgia");
    expect(a1.valign).toBe("middle");
    expect(a1.wrap).toBe(true);
  });

  it("writes underline/strike/size/family/valign/wrap and round-trips", () => {
    const wb = readWorkbook(makeStyledOds());
    const sheet = wb.sheets[0]!;
    setOdsCellStyle(wb, sheet, sheet.cells.get("1:3")!, {
      underline: true,
      strike: true,
      fontSize: 18,
      fontFamily: "Verdana",
      valign: "bottom",
      wrap: true,
    });
    const c1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:3")!.cellStyle!;
    expect(c1.underline).toBe(true);
    expect(c1.strike).toBe(true);
    expect(c1.fontSize).toBe(18);
    expect(c1.fontFamily).toBe("Verdana");
    expect(c1.valign).toBe("bottom");
    expect(c1.wrap).toBe(true);
  });

  it("turns underline and strike back off, keeping the rest", () => {
    const wb = readWorkbook(makeStyledOds());
    const sheet = wb.sheets[0]!;
    setOdsCellStyle(wb, sheet, sheet.cells.get("1:1")!, { underline: false, strike: false });
    const a1 = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!.cellStyle!;
    expect(a1.underline).toBeFalsy();
    expect(a1.strike).toBeFalsy();
    expect(a1.fontSize).toBe(14);
    expect(a1.bold).toBe(true);
    expect(a1.wrap).toBe(true);
  });

  it("writes a column width and a row height, round-tripping", () => {
    const wb = readWorkbook(makeStyledOds());
    const sheet = wb.sheets[0]!;
    setOdsColWidth(wb, sheet, 3, 200);
    setOdsRowHeight(wb, sheet, 1, 50);
    const out = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(out.colWidths?.get(3)).toBe(200);
    expect(out.rowHeights?.get(1)).toBe(50);
    expect(out.autoRows?.has(1) ?? false).toBe(false);
    setOdsRowHeight(wb, sheet, 1, 42, true); // a height fitted to the text stays one
    expect(readWorkbook(writeWorkbook(wb)).sheets[0]!.autoRows?.has(1)).toBe(true);
    // Column 1's original 3cm width is preserved.
    expect(out.colWidths?.get(1)).toBe(113);
  });

  it("adds and removes a merge, round-tripping", () => {
    const wb = readWorkbook(makeOds());
    const sheet = wb.sheets[0]!;
    setOdsMerge(sheet, 1, 1, 1, 3, true);
    const merged = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(merged.merges).toContainEqual({ r1: 1, c1: 1, r2: 1, c2: 3 });
    expect(merged.cells.get("1:1")!.value).toBe("2"); // top-left value kept
    setOdsMerge(sheet, 1, 1, 1, 3, false);
    const back = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect((back.merges ?? []).length).toBe(0);
  });
});

// ---------------------------------------------------------------------------
// shared formulas (xlsx <f t="shared">)
// ---------------------------------------------------------------------------

const SHARED_SHEET = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
 <sheetData>
  <row r="1"><c r="A1"><v>2</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*10</f><v>20</v></c></row>
  <row r="2"><c r="A2"><v>3</v></c><c r="B2"><f t="shared" si="0"/><v>30</v></c></row>
  <row r="3"><c r="A3"><v>4</v></c><c r="B3"><f t="shared" si="0"/><v>40</v></c></row>
 </sheetData>
</worksheet>`;

function makeSharedXlsx(): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>`,
    ),
    "_rels/.rels": strToU8("<Relationships/>"),
    "xl/workbook.xml": strToU8(
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>`,
    ),
    "xl/worksheets/sheet1.xml": strToU8(SHARED_SHEET),
    "xl/calcChain.xml": strToU8(`<calcChain/>`),
  });
}

describe("shiftFormula", () => {
  it("shifts relative refs and keeps absolute parts", () => {
    expect(shiftFormula("A1*10", 1, 0)).toBe("A2*10");
    expect(shiftFormula("$A$1+B2", 2, 3)).toBe("$A$1+E4");
    expect(shiftFormula("A$1+$B2", 1, 1)).toBe("B$1+$B3");
    expect(shiftFormula("SUM(A1:B2)", 1, 1)).toBe("SUM(B2:C3)");
  });
  it("leaves strings, function names and defined names alone", () => {
    expect(shiftFormula('IF(A1>0,"A1 ok","no")', 1, 0)).toBe('IF(A2>0,"A1 ok","no")');
    expect(shiftFormula("LOG10(A1)", 1, 0)).toBe("LOG10(A2)");
    expect(shiftFormula("myname1+A1", 1, 0)).toBe("myname1+A2");
    expect(shiftFormula("ZZZ9999999+A1", 1, 0)).toBe("ZZZ9999999+A2");
  });
  it("shifts sheet-qualified refs", () => {
    expect(shiftFormula("Sheet2!A1+1", 1, 1)).toBe("Sheet2!B2+1");
    expect(shiftFormula("'My Sheet'!A1", 0, 1)).toBe("'My Sheet'!B1");
  });
  it("marks out-of-range results as #REF!", () => {
    expect(shiftFormula("A1", -1, 0)).toBe("#REF!");
  });
});

describe("xlsx shared formulas", () => {
  it("resolves child formulas from the master and recalcs them", () => {
    const wb = readWorkbook(makeSharedXlsx());
    const s = wb.sheets[0]!;
    expect(s.cells.get("2:2")?.formula).toBe("A2*10");
    expect(s.cells.get("3:2")?.formula).toBe("A3*10");
    setCellInput(s, 2, 1, "7"); // A2 = 7
    recalc(wb);
    expect(s.cells.get("2:2")?.value).toBe("70"); // child recalculated
  });

  it("keeps shared <f> attributes when only cached values change", () => {
    const wb = readWorkbook(makeSharedXlsx());
    setCellInput(wb.sheets[0]!, 2, 1, "7"); // value edit, not a formula edit
    const ws = strFromU8(unzipSync(writeWorkbook(wb))["xl/worksheets/sheet1.xml"]);
    expect(ws).toContain('t="shared" ref="B1:B3" si="0"');
    expect(ws).toContain("<v>70</v>");
  });

  it("de-shares the whole group when a member formula is edited", () => {
    const wb = readWorkbook(makeSharedXlsx());
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 2, "=A1*100"); // edit the master's formula
    const out = writeWorkbook(wb);
    const ws = strFromU8(unzipSync(out)["xl/worksheets/sheet1.xml"]);
    expect(ws).not.toContain('t="shared"');
    expect(ws).not.toContain("si=");
    // children keep working, as plain translated formulas
    const wb2 = readWorkbook(out);
    expect(wb2.sheets[0]!.cells.get("2:2")?.formula).toBe("A2*10");
    expect(wb2.sheets[0]!.cells.get("1:2")?.formula).toBe("A1*100");
  });

  it("drops calcChain.xml and sets fullCalcOnLoad when a formula changes", () => {
    const wb = readWorkbook(makeSharedXlsx());
    setCellInput(wb.sheets[0]!, 1, 4, "=A1+A2"); // new formula
    const files = unzipSync(writeWorkbook(wb));
    expect(files["xl/calcChain.xml"]).toBeUndefined();
    expect(strFromU8(files["[Content_Types].xml"])).not.toContain("calcChain");
    expect(strFromU8(files["xl/_rels/workbook.xml.rels"])).not.toContain("calcChain");
    expect(strFromU8(files["xl/workbook.xml"])).toContain('fullCalcOnLoad="1"');
  });

  it("keeps calcChain.xml when no formula changed", () => {
    const wb = readWorkbook(makeSharedXlsx());
    setCellInput(wb.sheets[0]!, 2, 1, "7"); // value edit only
    const files = unzipSync(writeWorkbook(wb));
    expect(files["xl/calcChain.xml"]).toBeDefined();
    expect(strFromU8(files["xl/workbook.xml"])).not.toContain("fullCalcOnLoad");
  });
});

// ---------------------------------------------------------------------------
// ods preservation (untouched sheets verbatim; touched sheets keep structure)
// ---------------------------------------------------------------------------

const ODS_PRESERVE = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
 <office:body><office:spreadsheet>
  <table:table table:name="Touched">
   <table:table-header-rows>
    <table:table-row><table:table-cell office:value-type="string" office:string-value="head"><text:p>head</text:p></table:table-cell></table:table-row>
   </table:table-header-rows>
   <table:table-row table:visibility="collapse" table:default-cell-style-name="Default"><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>
   <table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="1" office:value-type="string" office:string-value="merged"><text:p>merged</text:p></table:table-cell><table:covered-table-cell office:value-type="float" office:value="99"><text:p>99</text:p></table:covered-table-cell></table:table-row>
  </table:table>
  <table:table table:name="Untouched">
   <table:table-row table:number-rows-repeated="3"><table:table-cell office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell></table:table-row>
  </table:table>
 </office:spreadsheet></office:body>
</office:document-content>`;

function makePreserveOds(): Uint8Array {
  const repacked: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
    "content.xml": strToU8(ODS_PRESERVE),
  };
  return zipSync(repacked as Record<string, Uint8Array>);
}

describe("ods preservation", () => {
  it("keeps untouched sheets verbatim (repeats not expanded)", () => {
    const wb = readWorkbook(makePreserveOds());
    setCellInput(wb.sheets[0]!, 1, 1, "edited"); // touch only the first sheet
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    const untouched = content.slice(content.indexOf('table:name="Untouched"'));
    expect(untouched).toContain('table:number-rows-repeated="3"');
  });

  it("keeps row attributes on the touched sheet", () => {
    const wb = readWorkbook(makePreserveOds());
    setCellInput(wb.sheets[0]!, 1, 1, "edited");
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    const touched = content.slice(content.indexOf('table:name="Touched"'), content.indexOf('table:name="Untouched"'));
    expect(touched).toContain('table:visibility="collapse"');
    expect(touched).toContain('table:default-cell-style-name="Default"');
  });

  it("re-wraps header rows in table:table-header-rows on the touched sheet", () => {
    const wb = readWorkbook(makePreserveOds());
    setCellInput(wb.sheets[0]!, 2, 1, "edited");
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    const touched = content.slice(content.indexOf('table:name="Touched"'), content.indexOf('table:name="Untouched"'));
    expect(touched).toContain("<table:table-header-rows>");
    // the header row (with "head") sits inside the group
    const hdrStart = touched.indexOf("<table:table-header-rows>");
    const hdrEnd = touched.indexOf("</table:table-header-rows>");
    expect(touched.slice(hdrStart, hdrEnd)).toContain("head");
  });

  it("keeps covered-cell content on the touched sheet", () => {
    const wb = readWorkbook(makePreserveOds());
    setCellInput(wb.sheets[0]!, 1, 1, "edited");
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    const touched = content.slice(content.indexOf('table:name="Touched"'), content.indexOf('table:name="Untouched"'));
    expect(touched).toContain("covered-table-cell");
    expect(touched).toContain('office:value="99"'); // hidden merged-away value survives
  });

  it("preserves the tail of a content run repeated beyond the expansion cap", () => {
    const content = ODS_PRESERVE.replace(
      'table:number-rows-repeated="3"',
      'table:number-rows-repeated="1030"',
    );
    const repacked: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    };
    const wb = readWorkbook(zipSync(repacked as Record<string, Uint8Array>));
    setCellInput(wb.sheets[1]!, 1, 1, "edited"); // touch the repeated sheet itself
    const out = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    const sheet2 = out.slice(out.indexOf('table:name="Untouched"'));
    // The 1023 expanded copies left after the edit fold back into the 6-row tail.
    expect(sheet2).toContain('table:number-rows-repeated="1029"');
    expect(sheet2).toContain('office:value="7"');
  });
});

// ---------------------------------------------------------------------------
// error surface
// ---------------------------------------------------------------------------

describe("error surface", () => {
  it("rejects a damaged CFB container (legacy xls) with a clear message", () => {
    const cfb = new Uint8Array(16);
    cfb.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(() => readWorkbook(cfb)).toThrow(/damaged|not an Excel workbook/);
  });

  it("rejects a non-archive with a clear message", () => {
    expect(() => readWorkbook(new Uint8Array([1, 2, 3, 4, 5]))).toThrow(/not a valid workbook/);
  });

  it("rejects corrupt essential XML with a clear message", () => {
    const bad = zipSync({
      "xl/workbook.xml": strToU8("<workbook><unclosed"),
    });
    expect(() => readWorkbook(bad)).toThrow(/corrupt workbook XML/);
  });

  it("degrades gracefully when an optional part is corrupt", () => {
    // styles.xml is already the invalid "<<STYLES-MARKER>>" in the base fixture.
    const wb = readWorkbook(makeXlsx());
    expect(wb.sheets[0]!.cells.get("1:1")?.value).toBe("2");
  });
});

describe("editor API", () => {
  it("exposes markClean, isDirty and programmatic cell access", () => {
    // jsdom has no ResizeObserver (the toolbar's relayout uses it); stub it for the mount.
    (globalThis as { ResizeObserver?: unknown }).ResizeObserver ??= class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
    const container = document.createElement("div");
    document.body.appendChild(container);
    const ed = createSheetEditor(container, makeXlsx());
    expect(ed.isDirty()).toBe(false);
    expect(ed.getCellValue("A1")).toBe("2"); // makeXlsx A1 = 2
    ed.setCellValue("A1", "9");
    expect(ed.getCellValue("A1")).toBe("9");
    expect(ed.isDirty()).toBe(true);
    ed.markClean();
    expect(ed.isDirty()).toBe(false);
    expect(ed.getCellValue("Z99")).toBe(""); // empty/out of range
    ed.destroy();
    container.remove();
  });
});

describe("destroy", () => {
  it("removes every listener it added to the window, the document and its fonts", () => {
    (globalThis as { ResizeObserver?: unknown }).ResizeObserver ??= class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
    // A listener left on a global keeps the whole grid alive after the editor is gone.
    const fonts = new EventTarget();
    const hadFonts = Object.getOwnPropertyDescriptor(document, "fonts");
    Object.defineProperty(document, "fonts", { value: fonts, configurable: true });
    const live = new Map<EventTarget, Map<unknown, string>>();
    const spies: (() => void)[] = [];
    for (const target of [window, document, fonts] as EventTarget[]) {
      const own = Object.prototype.hasOwnProperty.call(target, "addEventListener");
      const [ownAdd, ownRemove] = [target.addEventListener, target.removeEventListener];
      const add = target.addEventListener.bind(target);
      const remove = target.removeEventListener.bind(target);
      const set = new Map<unknown, string>();
      live.set(target, set);
      target.addEventListener = (type: string, fn: EventListenerOrEventListenerObject | null, o?: AddEventListenerOptions | boolean) => {
        if (fn && !(typeof o === "object" && o.once)) {
          set.set(fn, type);
          if (typeof o === "object") o.signal?.addEventListener("abort", () => set.delete(fn));
        }
        add(type, fn, o);
      };
      target.removeEventListener = (type: string, fn: EventListenerOrEventListenerObject | null, o?: EventListenerOptions | boolean) => {
        set.delete(fn);
        remove(type, fn, o);
      };
      spies.push(() => {
        if (own) Object.assign(target, { addEventListener: ownAdd, removeEventListener: ownRemove });
        else {
          delete (target as { addEventListener?: unknown }).addEventListener;
          delete (target as { removeEventListener?: unknown }).removeEventListener;
        }
      });
    }
    try {
      const container = document.createElement("div");
      document.body.appendChild(container);
      const ed = createSheetEditor(container, makeXlsx());
      expect(live.get(fonts)!.size).toBeGreaterThan(0);
      ed.destroy();
      container.remove();
      expect([...live.get(fonts)!.values()]).toEqual([]);
      expect([...live.get(document)!.values()]).toEqual([]);
      expect([...live.get(window)!.values()]).toEqual([]);
    } finally {
      for (const undo of spies) undo();
      if (hadFonts) Object.defineProperty(document, "fonts", hadFonts);
      else delete (document as { fonts?: unknown }).fonts;
    }
  });
});

describe("bottom bar", () => {
  const mount = (opts = {}) => {
    (globalThis as { ResizeObserver?: unknown }).ResizeObserver ??= class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
    const container = document.createElement("div");
    document.body.appendChild(container);
    return { container, ed: createSheetEditor(container, makeXlsx(), opts) };
  };
  it("has find and a zoom slider, and a fullscreen button only when the host asks", () => {
    const a = mount();
    expect(a.container.querySelector(".sheetedit-bb-find")).not.toBeNull();
    expect(a.container.querySelector(".sheetedit-zoom-slider")).not.toBeNull();
    expect(a.container.querySelector(".sheetedit-fs-btn")).toBeNull();
    a.ed.destroy();
    let asked = 0;
    const b = mount({ onFullscreen: () => asked++ });
    b.container.querySelector<HTMLButtonElement>(".sheetedit-fs-btn")!.click();
    expect(asked).toBe(1);
    b.ed.destroy();
  });
  it("zooms the grid from the slider", () => {
    const { container, ed } = mount();
    const slider = container.querySelector<HTMLInputElement>(".sheetedit-zoom-slider")!;
    slider.value = "150";
    slider.dispatchEvent(new Event("input"));
    expect(container.querySelector<HTMLElement>(".sheetedit-grid")!.style.zoom).toBe("1.5");
    expect(container.querySelector(".sheetedit-zoom-label")!.textContent).toBe("150%");
    ed.destroy();
  });
  it("reading mode flags the editor and swaps the fullscreen button's label", () => {
    const { container, ed } = mount({ onFullscreen: () => undefined });
    const btn = container.querySelector<HTMLButtonElement>(".sheetedit-fs-btn")!;
    const enter = btn.title;
    ed.setReadingMode(true);
    expect(container.querySelector(".sheetedit-wrap")!.classList.contains("sheetedit-reading")).toBe(true);
    expect(btn.title).not.toBe(enter);
    ed.setReadingMode(false);
    expect(container.querySelector(".sheetedit-wrap")!.classList.contains("sheetedit-reading")).toBe(false);
    expect(btn.title).toBe(enter);
    ed.destroy();
  });
});

describe("formula engine coverage", () => {
  const xlsx2 = (s1: string, s2: string): Uint8Array =>
    zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(
        `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets></workbook>`,
      ),
      "xl/_rels/workbook.xml.rels": strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
      ),
      "xl/worksheets/sheet1.xml": strToU8(s1),
      "xl/worksheets/sheet2.xml": strToU8(s2),
    });
  const WS = (rows: string) => `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`;

  it("recalculates a cross-sheet reference", () => {
    const wb = readWorkbook(
      xlsx2(WS(`<row r="1"><c r="A1"><f>Sheet2!A1+3</f><v>0</v></c></row>`), WS(`<row r="1"><c r="A1"><v>10</v></c></row>`)),
    );
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("1:1")?.value).toBe("13"); // Sheet2!A1 (10) + 3
  });

  it("flags a circular reference on every cell in the cycle", () => {
    const wb = readWorkbook(xlsx2(WS(`<row r="1"><c r="A1"><f>B1+1</f><v>0</v></c><c r="B1"><f>A1+1</f><v>0</v></c></row>`), WS("")));
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("1:1")?.calcFailed).toBe("circular");
    expect(wb.sheets[0]!.cells.get("1:2")?.calcFailed).toBe("circular");
  });

  it("collapses an array-valued result to its top-left cell (no spill yet)", () => {
    const cell = { row: 1, col: 1, value: "", kind: "blank" } as Parameters<typeof applyResult>[0];
    applyResult(cell, [
      [7, 8],
      [9, 10],
    ]);
    expect(cell.value).toBe("7");
    expect(cell.kind).toBe("n");
  });

  it("caps a repeated ODS content row at REPEAT_CAP and preserves the tail as a run", () => {
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row table:number-rows-repeated="3000"><table:table-cell office:value-type="string" office:string-value="x"><text:p>x</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
    const s = readWorkbook(bytes).sheets[0]!;
    expect(s.maxRow).toBe(1024); // expanded rows are capped
    expect(s.odsRowRuns?.length).toBe(1); // the un-expanded remainder is kept verbatim
    expect(s.odsRowRuns?.[0]).toMatchObject({ from: 1025, to: 3000 });
  });
});

describe("underline flavours", () => {
  it("keeps the xlsx double-underline flavour through a re-style", () => {
    const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><u val="double"/></font></fonts><cellXfs count="1"><xf fontId="0" applyFont="1"/></cellXfs></styleSheet>`;
    const sheetXml = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="0" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>`;
    const bytes = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "_rels/.rels": strToU8("<Relationships/>"),
      "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
      "xl/worksheets/sheet1.xml": strToU8(sheetXml),
      "xl/styles.xml": strToU8(styles),
    });
    const wb = readWorkbook(bytes);
    expect(getCell(wb.sheets[0]!, 1, 1)?.cellStyle?.underlineStyle).toBe("double");
    setXlsxCellStyle(wb, wb.sheets[0]!, getCell(wb.sheets[0]!, 1, 1)!, { bold: true }); // re-style
    const s2 = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(getCell(s2, 1, 1)?.cellStyle?.bold).toBe(true);
    expect(getCell(s2, 1, 1)?.cellStyle?.underlineStyle).toBe("double"); // flavour survived
  });

  it("keeps an ODF dotted underline through a re-style", () => {
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:automatic-styles><style:style style:name="ce1" style:family="table-cell"><style:text-properties style:text-underline-style="dotted"/></style:style></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell table:style-name="ce1" office:value-type="string" office:string-value="x"><text:p>x</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`;
    const bytes = zipSync({
      mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
      "content.xml": strToU8(content),
    } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
    const wb = readWorkbook(bytes);
    expect(getCell(wb.sheets[0]!, 1, 1)?.cellStyle?.underlineStyle).toBe("dotted");
    setOdsCellStyle(wb, wb.sheets[0]!, getCell(wb.sheets[0]!, 1, 1)!, { bold: true }); // re-style
    const out = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    expect(out).toContain('style:text-underline-style="dotted"'); // not degraded to solid
  });
});

describe("ODS number data-styles", () => {
  it("emits a <number:number-style> data-style and references it when a number format is applied", () => {
    const wb = readWorkbook(makeOds()); // A1 = 2 (float)
    setOdsCellNumFmt(wb, wb.sheets[0]!, getCell(wb.sheets[0]!, 1, 1)!, "#,##0.00");
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    expect(content).toContain("number:number-style");
    expect(content).toContain('number:decimal-places="2"');
    expect(content).toContain('number:grouping="true"');
    expect(content).toContain("style:data-style-name");
  });

  it("emits a <number:date-style> with day/month/year for a date format", () => {
    const wb = readWorkbook(makeOds());
    setOdsCellNumFmt(wb, wb.sheets[0]!, getCell(wb.sheets[0]!, 1, 1)!, "dd/mm/yyyy");
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    expect(content).toContain("number:date-style");
    expect(content).toContain("number:day");
    expect(content).toContain("number:month");
    expect(content).toContain("number:year");
  });

  it("emits a percentage data-style with a trailing %", () => {
    const wb = readWorkbook(makeOds());
    setOdsCellNumFmt(wb, wb.sheets[0]!, getCell(wb.sheets[0]!, 1, 1)!, "0.00%");
    const content = strFromU8(unzipSync(writeWorkbook(wb))["content.xml"]);
    expect(content).toContain("number:percentage-style");
  });
});

// xml:space="preserve" is only meaningful where whitespace could otherwise be collapsed, and the
// ECMA schema allows no attribute on <t> at all, so writing it unconditionally added a schema
// violation to files that had none. Found by scripts/schema-check.mjs.
describe("xml:space on written strings", () => {
  const roundTrip = (text: string): { xml: string; readBack: string | undefined } => {
    const wb = readWorkbook(makeXlsx());
    setCellInput(wb.sheets[0], 1, 1, text);
    const bytes = writeWorkbook(wb);
    return {
      xml: strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]),
      readBack: getCell(readWorkbook(bytes).sheets[0], 1, 1)?.value,
    };
  };

  it("omits it where the text has no whitespace to protect", () => {
    const { xml, readBack } = roundTrip("plain");
    expect(xml).not.toContain("xml:space");
    expect(readBack).toBe("plain");
  });

  it("writes it where whitespace would otherwise be free to collapse", () => {
    for (const text of ["  leading", "trailing  ", "   ", " both "]) {
      const { xml, readBack } = roundTrip(text);
      expect(xml, text).toContain('xml:space="preserve"');
      expect(readBack, text).toBe(text); // and the spaces survive the round trip
    }
  });
});
