import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, writeWorkbook } from "../../core/workbook";
import { ensureCell } from "../../core/model";
import { recalc } from "../../core/recalc";
import { decodeXstring } from "./read";
import { encodeXstring } from "./write";

// Packages Excel opens that real tools write: a prefixed namespace (the Open XML SDK), the workbook
// at the package root or renamed, backslash part names, rows without r, and _xHHHH_ escapes.

const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PR = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`;

function pkg(parts: Record<string, string>): Uint8Array {
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])));
}
const cellsOf = (bytes: Uint8Array) => readWorkbook(bytes).sheets.map((s) => [...s.cells.values()].map((c) => `${c.row}:${c.col}=${c.value}`).sort().join(" "));

function edited(bytes: Uint8Array): Uint8Array {
  const wb = readWorkbook(bytes);
  const c = ensureCell(wb.sheets[0]!, 3, 2);
  c.value = "new";
  c.kind = "s";
  c.edited = true;
  return writeWorkbook(wb);
}

describe("packages written by other tools", () => {
  it("reads and saves a workbook whose parts use a namespace prefix", () => {
    const bytes = pkg({
      "[Content_Types].xml": CT,
      "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      "xl/workbook.xml": `<x:workbook xmlns:x="${SS}" xmlns:r="${R}"><x:sheets><x:sheet name="Data" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>`,
      "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      "xl/worksheets/sheet1.xml": `<x:worksheet xmlns:x="${SS}"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>hello</x:t></x:is></x:c><x:c r="B1"><x:v>42</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
    });
    expect(cellsOf(bytes)).toEqual(["1:1=hello 1:2=42"]);
    expect(cellsOf(edited(bytes))).toEqual(["1:1=hello 1:2=42 3:2=new"]);
  });

  it("finds a workbook stored at the package root, under another name, with backslash part names", () => {
    const sheet = `<worksheet xmlns="${SS}"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>`;
    const root = pkg({
      "[Content_Types].xml": CT,
      "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="workbook.xml"/></Relationships>`,
      "workbook.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "_rels/workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="sheet1.xml"/></Relationships>`,
      "sheet1.xml": sheet,
    });
    expect(cellsOf(root)).toEqual(["1:1=7"]);
    expect(cellsOf(edited(root))).toEqual(["1:1=7 3:2=new"]);
    const renamed = pkg({
      "[Content_Types].xml": CT,
      "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook2.xml"/></Relationships>`,
      "xl/workbook2.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook2.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="sheet1.xml"/></Relationships>`,
      "xl/sheet1.xml": sheet,
    });
    expect(cellsOf(renamed)).toEqual(["1:1=7"]);
    const slashes = pkg({
      "[content_types].xml": CT,
      "_rels\\.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      "xl\\workbook.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl\\_rels\\workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
      "xl\\worksheets\\sheet1.xml": `<worksheet xmlns="${SS}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>`,
      "xl\\sharedstrings.xml": `<sst xmlns="${SS}"><si><t>shared</t></si></sst>`,
    });
    expect(cellsOf(slashes)).toEqual(["1:1=shared"]);
    const names = Object.keys(unzipSync(edited(slashes)));
    expect(names.some((n) => n.includes("\\"))).toBe(false);
  });

  it("places rows and cells that have no r one after the other, and saves an edit beside them", () => {
    const bytes = pkg({
      "[Content_Types].xml": CT,
      "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      "xl/workbook.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      "xl/worksheets/sheet1.xml": `<worksheet xmlns="${SS}"><sheetData><row><c t="inlineStr"><is><t>a</t></is></c><c><v>1</v></c></row><row><c><v>2</v></c></row></sheetData></worksheet>`,
    });
    expect(cellsOf(bytes)).toEqual(["1:1=a 1:2=1 2:1=2"]);
    const out = edited(bytes);
    expect(cellsOf(out)).toEqual(["1:1=a 1:2=1 2:1=2 3:2=new"]);
    expect(strFromU8(unzipSync(out)["xl/worksheets/sheet1.xml"]!).match(/<row /g)?.length).toBe(3);
  });

  it("decodes Excel's _xHHHH_ escapes and writes them back", () => {
    expect(decodeXstring("ABC_x000D_\nDEF")).toBe("ABC\r\nDEF");
    expect(decodeXstring("_x005F_x0041_")).toBe("_x0041_");
    expect(encodeXstring("ABC\r\nDEF")).toBe("ABC_x000D_\nDEF");
    for (const t of ["a\r\nb", "_x0041_ literal", "bell\u0007", "plain_x"]) expect(decodeXstring(encodeXstring(t))).toBe(t);
  });
});

describe("formulas from Excel before dynamic arrays", () => {
  const book = (cm: string) => pkg({
    "[Content_Types].xml": CT,
    "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${SS}"><sheetData>` +
      `<row r="1"><c r="A1"><v>10</v></c><c r="B1"${cm}><f>A1:A3</f></c></row>` +
      `<row r="2"><c r="A2"><v>20</v></c><c r="B2"><f>$A$1:$A$3</f></c></row>` +
      `<row r="3"><c r="A3"><v>30</v></c></row><row r="5"><c r="B5"><f>A1:A3</f></c></row></sheetData></worksheet>`,
  });
  it("reads a range by the formula's own row, as Excel does, unless the formula is a dynamic array", () => {
    const wb = readWorkbook(book(""));
    recalc(wb);
    const v = (r: number, c: number) => wb.sheets[0]!.cells.get(`${r}:${c}`)?.value;
    expect([v(1, 2), v(2, 2), v(5, 2)]).toEqual(["10", "20", "#VALUE!"]);
    const dyn = readWorkbook(book(' cm="1"'));
    recalc(dyn);
    expect(dyn.sheets[0]!.cells.get("1:2")?.value).toBe("#SPILL!"); // B1 spills, and B2 is in the way
  });
});
