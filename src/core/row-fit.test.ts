import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createSheetEditor } from "./editor";
import { fittedRows } from "./row-fit";
import { readWorkbook, setXlsxCellStyle, setXlsxRowHeight, writeWorkbook } from "../index";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = (type: string, target: string): Uint8Array => strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/${type}" Target="${target}"/></Relationships>`);
const cell = (r: number): string => `<c r="A${r}" t="inlineStr"><is><t>word</t></is></c>`;
// Row 1 has no height, row 2 one Excel fitted, row 3 one set by hand.
const book = (): Uint8Array => zipSync({
  "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`),
  "_rels/.rels": rels("officeDocument", "xl/workbook.xml"),
  "xl/workbook.xml": strToU8(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
  "xl/_rels/workbook.xml.rels": rels("worksheet", "worksheets/sheet1.xml"),
  "xl/worksheets/sheet1.xml": strToU8(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">${cell(1)}</row><row r="2" ht="15">${cell(2)}</row><row r="3" ht="15" customHeight="1">${cell(3)}</row></sheetData></worksheet>`),
});

beforeAll(() => {
  (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
});

describe("rows and large text", () => {
  it("grows the rows nobody sized, and only those", () => {
    const wb = readWorkbook(book());
    const sheet = wb.sheets[0]!;
    expect([...sheet.autoRows!]).toEqual([2]);
    expect(fittedRows(sheet, 24).size).toBe(0);
    for (const r of [1, 2, 3]) setXlsxCellStyle(wb, sheet, sheet.cells.get(`${r}:1`)!, { fontSize: 24 });
    expect([...fittedRows(sheet, 24)]).toEqual([[1, 41], [2, 41]]);
  });

  it("tells a fitted height from one set by hand in the saved file", () => {
    const wb = readWorkbook(book());
    setXlsxRowHeight(wb.sheets[0]!, 2, 41, true);
    const out = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(out.rowHeights!.get(2)).toBe(41);
    expect(out.autoRows!.has(2)).toBe(true);
    setXlsxRowHeight(wb.sheets[0]!, 2, 60);
    expect(readWorkbook(writeWorkbook(wb)).sheets[0]!.autoRows?.has(2) ?? false).toBe(false);
  });

  it("refits the row when a size is picked, and back on undo", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createSheetEditor(host, book(), {});
    const click = (title: string): void => [...host.querySelectorAll<HTMLElement>("button")].find((b) => b.title.startsWith(title))!.click();
    const cellInput = host.querySelector<HTMLInputElement>('input[aria-label="A2"]')!;
    cellInput.focus();
    click("Font size");
    [...host.querySelectorAll<HTMLElement>(".sheetedit-tb-listmenu button")].find((b) => b.textContent === "24")!.click();
    const saved = async (): Promise<number | undefined> => readWorkbook(await ed.getBytes()).sheets[0]!.rowHeights!.get(2);
    expect(await saved()).toBe(41);
    click("Undo");
    expect(await saved()).toBe(20);
    host.remove();
  });
});
