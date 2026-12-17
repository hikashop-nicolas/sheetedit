import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, setCellInput, writeWorkbook } from "../../core/workbook";
import { getCell } from "../../core/model";
import { recalc } from "../../core/recalc";

const NS = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"`;

function ods(body: string, manifestEntries = ""): Uint8Array {
  const content = `<?xml version="1.0"?><office:document-content ${NS}><office:body><office:spreadsheet>` +
    `<table:table table:name="Sheet1">${body}</table:table></office:spreadsheet></office:body></office:document-content>`;
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }] as unknown as Uint8Array,
    "content.xml": strToU8(content),
    "META-INF/manifest.xml": strToU8(`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>${manifestEntries}</manifest:manifest>`),
  });
}

// LibreOffice pads every row of a column-formatted sheet with one styled empty run to column 16384.
const tail = `<table:table-cell table:number-columns-repeated="16383" table:style-name="ce2"/>`;
const row = (t: string): string => `<table:table-row><table:table-cell office:value-type="string"><text:p>${t}</text:p></table:table-cell>${tail}</table:table-row>`;
const PADDED = row("a") + row("b") + `<table:table-row table:number-rows-repeated="1048574"><table:table-cell table:number-columns-repeated="16384" table:style-name="ce2"/></table:table-row>`;

describe("ods styled empty runs", () => {
  it("reads rows padded to column 16384 without expanding the padding", () => {
    const s = readWorkbook(ods(PADDED)).sheets[0]!;
    expect(s.cells.size).toBe(2);
    expect(s.maxCol).toBe(1);
    expect(getCell(s, 2, 1)?.value).toBe("b");
  });

  it("writes the padding back and keeps a value typed inside it", () => {
    const wb = readWorkbook(ods(PADDED));
    const s = wb.sheets[0]!;
    setCellInput(s, 10, 3, "typed");
    const out = writeWorkbook(wb);
    const xml = strFromU8(unzipSync(out)["content.xml"]!);
    expect(xml).toContain('table:number-columns-repeated="16383"');
    const back = readWorkbook(out).sheets[0]!;
    expect(getCell(back, 10, 3)?.value).toBe("typed");
    expect(getCell(back, 1, 1)?.value).toBe("a");
    expect(back.cells.size).toBe(3);
  });
});

describe("odd ods files", () => {
  it("caps a huge run of spaces instead of failing", () => {
    const s = readWorkbook(ods(`<table:table-row><table:table-cell office:value-type="string"><text:p>a<text:s text:c="999999999"/>b</text:p></table:table-cell></table:table-row>`)).sheets[0]!;
    expect(getCell(s, 1, 1)?.value.length).toBe(32769);
  });

  it("says an encrypted file needs its password", () => {
    const enc = `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"><manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="x"/></manifest:file-entry>`;
    expect(() => readWorkbook(ods("", enc))).toThrow(/password-protected/);
  });

  it("reads a matrix formula as an array over its range", () => {
    const num = (v: number): string => `<table:table-cell office:value-type="float" office:value="${v}"/>`;
    const wb = readWorkbook(ods(
      `<table:table-row>${num(1)}${num(2)}<table:table-cell/></table:table-row>` +
      `<table:table-row><table:table-cell table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="3" table:formula="of:=TRANSPOSE([.A1:.C1])" office:value-type="float" office:value="1"/>` +
      `<table:table-cell table:formula="of:=[.A1:.C1]" office:value-type="float" office:value="2"/></table:table-row>`));
    const s = wb.sheets[0]!;
    expect(getCell(s, 2, 1)?.arrayRef).toBe("A2:A4");
    recalc(wb);
    expect([2, 3, 4].map((r) => getCell(s, r, 1)?.value)).toEqual(["1", "2", "0"]); // an empty element is 0
    expect(getCell(s, 2, 2)?.value).toBe("2"); // outside a matrix: the range's own column
  });
});
