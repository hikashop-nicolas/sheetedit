import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, setCellInput, writeWorkbook } from "../../core/workbook";
import { recalc } from "../../core/recalc";
import { splitsArray } from "../../core/array-member";
import { splitsPivot } from "../../core/protection";
import { a1ToOdf, odfToA1 } from "./shared";
import { balanceXmlTags } from "./read";

// Cases found by saving and reopening every corpus .ods, then editing it.
const NS = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"`;
const content = (rows: string, extra = "") =>
  `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:body><office:spreadsheet>${extra}<table:table table:name="S">${rows}</table:table></office:spreadsheet></office:body></office:document-content>`;
const pack = (xml: string, files: Record<string, string> = {}): Uint8Array =>
  zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
    "content.xml": strToU8(xml),
    ...Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])),
  } as Record<string, Uint8Array | [Uint8Array, { level: 0 }]>);
const ods = (rows: string, extra = "") => pack(content(rows, extra));
const contentOf = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)["content.xml"]!);
const num = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;

describe("ods round trip and edit sweep", () => {
  it("keeps a circular formula's stored result across recalcs and a save", () => {
    const f = (formula: string, v: number) => `<table:table-cell table:formula="of:=${formula}" office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
    const wb = readWorkbook(ods(`<table:table-row>${f("[.B1]+1", 5)}${f("[.A1]+1", 4)}</table:table-row>`));
    recalc(wb);
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("1:1")?.calcFailed).toBe("circular");
    const back = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect([back.cells.get("1:1")?.value, back.cells.get("1:2")?.value]).toEqual(["5", "4"]);
  });

  it("writes an error result back as an error, not the stale empty string", () => {
    const wb = readWorkbook(ods(`<table:table-row><table:table-cell table:formula="of:=1/0" office:value-type="string" office:string-value=""><text:p>#DIV/0!</text:p></table:table-cell></table:table-row>`));
    recalc(wb);
    const c = readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!;
    expect([c.value, c.kind]).toEqual(["#DIV/0!", "e"]);
  });

  it("never folds identical formula rows into a repeated row", () => {
    const row = `<table:table-row><table:table-cell table:formula="of:=1+1" office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row>`;
    const wb = readWorkbook(ods(row + row + row));
    setCellInput(wb.sheets[0]!, 5, 1, "x");
    const xml = contentOf(writeWorkbook(wb));
    expect(xml).not.toMatch(/number-rows-repeated="[2-9]"[^>]*>\s*<table:table-cell[^>]*table:formula/);
    expect(xml.match(/table:formula="of:=1\+1"/g)?.length).toBe(3);
  });

  it("rewrites the value when a recalc changes it but not the text shown", () => {
    // A time cell shows the same clock time one day later.
    const wb = readWorkbook(ods(`<table:table-row><table:table-cell office:value-type="time" office:time-value="PT07H00M00S"><text:p>07:00</text:p></table:table-cell></table:table-row>`));
    const s = wb.sheets[0]!;
    setCellInput(s, 1, 1, String(Number(s.cells.get("1:1")!.value) + 1));
    s.cells.get("1:1")!.display = "07:00";
    expect(Number(readWorkbook(writeWorkbook(wb)).sheets[0]!.cells.get("1:1")!.value)).toBeCloseTo(1 + 7 / 24, 9);
  });

  it("reads ODF's ! intersection operator as A1's space, and writes it back", () => {
    expect(odfToA1("of:=SUM([.A1:.A2]![.C1:.C2])")).toBe("SUM(A1:A2 C1:C2)");
    expect(odfToA1("of:=SUM(#REF!)+[.A1]")).toBe("SUM(#REF!)+A1");
    expect(odfToA1('of:="a!b"&[.A1]')).toBe('"a!b"&A1');
    expect(a1ToOdf("SUM(A1:A2 C1:C2)")).toBe("of:=SUM([.A1:.A2]![.C1:.C2])");
    const wb = readWorkbook(ods(`<table:table-row>${num(1)}<table:table-cell table:formula="of:=SUM([.A1:.A2]![.C1:.C2])" office:value-type="error" office:string-value="#NULL!"><text:p>#NULL!</text:p></table:table-cell></table:table-row>`));
    recalc(wb);
    expect(wb.sheets[0]!.cells.get("1:2")?.value).toBe("#NULL!");
  });

  it("keeps a value typed into a row of a long repeated run, and keeps the run compact", () => {
    const run = `<table:table-row table:number-rows-repeated="5000"><table:table-cell table:content-validation-name="v"/><table:table-cell table:number-columns-repeated="3"/></table:table-row>`;
    const wb = readWorkbook(ods(`<table:table-row>${num(1)}</table:table-row>${run}`));
    const s = wb.sheets[0]!;
    setCellInput(s, 3000, 2, "typed");
    const out = writeWorkbook(wb);
    const back = readWorkbook(out).sheets[0]!;
    expect(back.cells.get("3000:2")?.value).toBe("typed");
    expect(back.cells.get("3000:1")?.odsValidationName).toBe("v");
    expect(contentOf(out).match(/<table:table-row/g)!.length).toBeLessThan(10);
  });

  it("writes a cell at the sheet's far corner quickly and compactly", () => {
    const wb = readWorkbook(ods(`<table:table-row>${num(1)}</table:table-row>`));
    setCellInput(wb.sheets[0]!, 1048576, 16384, "far");
    const t = Date.now();
    const out = writeWorkbook(wb);
    expect(Date.now() - t).toBeLessThan(5000);
    expect(contentOf(out).length).toBeLessThan(5000);
    expect(readWorkbook(out).sheets[0]!.cells.get("1048576:16384")?.value).toBe("far");
  });

  it("drops rows and columns past the sheet's limits", () => {
    const rows = `<table:table-row>${num(1)}<table:table-cell table:number-columns-repeated="16383"/>${num(2)}</table:table-row><table:table-row table:number-rows-repeated="16777212"><table:table-cell/></table:table-row><table:table-row>${num(3)}</table:table-row>`;
    const s = readWorkbook(ods(rows)).sheets[0]!;
    expect([...s.cells.keys()]).toEqual(["1:1"]);
    expect(s.maxRow).toBeLessThanOrEqual(1048576);
  });

  it("refuses a file whose repeats would build millions of cells", () => {
    const bomb = `<table:table-row table:number-rows-repeated="999999999"><table:table-cell table:number-columns-repeated="999999999" office:value-type="string"><text:p>X</text:p></table:table-cell></table:table-row>`;
    expect(() => readWorkbook(ods(bomb))).toThrow(/too many to open/);
  });

  it("opens a content.xml that leaves its table unclosed", () => {
    const xml = content(`<table:table-row>${num(7)}</table:table-row>`).replace("</table:table>", "");
    const wb = readWorkbook(pack(xml));
    expect(wb.sheets[0]!.cells.get("1:1")?.value).toBe("7");
    expect(balanceXmlTags("<a><b x=\"1>2\"><c/></a>")).toBe("<a><b x=\"1>2\"><c/></b></a>");
  });

  it("reports an encrypted OpenOffice 1 package as password-protected", () => {
    const manifest = `<manifest:manifest xmlns:manifest="http://openoffice.org/2001/manifest"><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>`;
    const bytes = zipSync({ mimetype: strToU8("application/vnd.sun.xml.calc"), "content.xml": new Uint8Array([1, 2, 3]), "META-INF/manifest.xml": strToU8(manifest) });
    expect(() => readWorkbook(bytes)).toThrow(/password-protected/);
  });

  it("tells when a change would split a legacy array formula's range", () => {
    const wb = readWorkbook(ods(`<table:table-row><table:table-cell table:formula="of:=[.C1:.C2]" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="2" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell>${num(1)}</table:table-row><table:table-row>${num(2)}${num(2)}</table:table-row>`));
    const s = wb.sheets[0]!;
    expect(splitsArray(s, { r1: 2, c1: 1, r2: 2, c2: 1 })).toBe(true); // a member
    expect(splitsArray(s, { r1: 1, c1: 1, r2: 1, c2: 1 })).toBe(true); // the anchor, with a value
    expect(splitsArray(s, { r1: 1, c1: 1, r2: 1, c2: 1 }, true)).toBe(false); // the anchor, with a formula
    expect(splitsArray(s, { r1: 1, c1: 1, r2: 2, c2: 2 })).toBe(false); // the whole range
    expect(splitsArray(s, { r1: 1, c1: 2, r2: 2, c2: 2 })).toBe(false); // beside it
  });

  it("tells when a change would split a pivot table's output", () => {
    const s = { name: "P", cells: new Map(), maxRow: 0, maxCol: 0, pivotTables: [{ name: "p", rowFields: [], colFields: [], pageFields: [], dataFields: [], targetRange: { r1: 2, c1: 2, r2: 5, c2: 4 } }] };
    expect(splitsPivot(s, { r1: 3, c1: 3, r2: 3, c2: 3 })).toBe(true);
    expect(splitsPivot(s, { r1: 1, c1: 1, r2: 9, c2: 9 })).toBe(false);
    expect(splitsPivot(s, { r1: 1, c1: 1, r2: 1, c2: 9 })).toBe(false);
  });
});
