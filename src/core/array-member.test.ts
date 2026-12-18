import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createSheetEditor } from "./editor";
import { isArrayMember, splitsArray } from "./array-member";
import type { Sheet } from "./model";

beforeAll(() => {
  const g = globalThis as unknown as { ResizeObserver?: unknown };
  g.ResizeObserver ??= class { observe() {} unobserve() {} disconnect() {} };
});

const sheet = (): Sheet => {
  const s: Sheet = { name: "S", cells: new Map(), maxRow: 3, maxCol: 2 };
  s.cells.set("1:2", { row: 1, col: 2, value: "1", kind: "n", formula: "A1:A3*2", arrayRef: "B1:B3" });
  s.cells.set("2:2", { row: 2, col: 2, value: "2", kind: "n" });
  return s;
};

describe("array formula ranges", () => {
  it("finds the cells an array formula fills, its anchor excepted", () => {
    const s = sheet();
    expect(isArrayMember(s, 1, 2)).toBe(false);
    expect(isArrayMember(s, 2, 2)).toBe(true);
    expect(isArrayMember(s, 3, 2)).toBe(true);
    expect(isArrayMember(s, 4, 2)).toBe(false);
    expect(isArrayMember(s, 2, 1)).toBe(false);
  });
  it("lets a range edit cover a whole array but not split it", () => {
    const s = sheet();
    expect(splitsArray(s, { r1: 2, c1: 1, r2: 3, c2: 2 })).toBe(true);
    expect(splitsArray(s, { r1: 1, c1: 1, r2: 5, c2: 2 })).toBe(false);
    expect(splitsArray(s, { r1: 1, c1: 1, r2: 3, c2: 1 })).toBe(false);
  });
});

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELNS = "http://schemas.openxmlformats.org/package/2006/relationships";
function arrayBook(): Uint8Array {
  const data = `<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:A2">{1;2}</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>`;
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${RELNS}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(`<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="${RELNS}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
    "xl/worksheets/sheet1.xml": strToU8(`<worksheet xmlns="${MAIN}">${data}</worksheet>`),
  });
}

describe("editor refusal", () => {
  it("refuses to change one cell of an array and says why", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createSheetEditor(host, arrayBook(), { fileName: "a.xlsx" });
    await new Promise((r) => setTimeout(r, 30));
    ed.setCellValue("A2", "9");
    await new Promise((r) => setTimeout(r, 30));
    expect(ed.getCellValue("A2")).toBe("2");
    const notice = host.querySelector<HTMLElement>(".sheetedit-notice")!;
    expect(notice.hidden).toBe(false);
    expect(notice.textContent).toMatch(/array/i);
    ed.destroy();
    host.remove();
  });
});
