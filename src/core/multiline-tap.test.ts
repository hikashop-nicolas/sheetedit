import { beforeAll, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createSheetEditor } from "./editor";

// A cell is edited in a one-line text box, which drops line breaks. Selecting a multi-line cell
// and leaving it used to save that flattened text, changing the file without any typing.

beforeAll(() => {
  (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver ??= class {
    observe() {}
    unobserve() {}
    disconnect() {}
  };
});

const frame = () => new Promise<void>((res) => setTimeout(res, 40));
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

function book(): Uint8Array {
  const body =
    `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve">first line\nsecond line</t></is></c></row>` +
    `<row r="2"><c r="A2"><f>SUM(\n1,2\n)</f><v>3</v></c></row></sheetData>`;
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(`<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
    "xl/worksheets/sheet1.xml": strToU8(`<worksheet xmlns="${SS}" xmlns:r="${R}">${body}</worksheet>`),
  });
}

it("leaves a multi-line cell and a multi-line formula untouched when they are only selected", async () => {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const editor = createSheetEditor(host, book(), { filename: "s.xlsx" });
  await frame();
  for (const rc of ["1:1", "2:1"]) {
    const input = host.querySelector(`td[data-rc="${rc}"] input`) as HTMLInputElement;
    input.focus();
    input.blur();
    await frame();
  }
  expect(editor.isDirty()).toBe(false);
  const inputs = new Map(editor.cellInputs().map((i) => [`${i.r}:${i.c}`, i.input]));
  expect(inputs.get("1:1")).toBe("first line\nsecond line");
  expect(inputs.get("2:1")).toBe("=SUM(\n1,2\n)");
  host.remove();
});

it("still saves a real edit of a multi-line cell", async () => {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const editor = createSheetEditor(host, book(), { filename: "s.xlsx" });
  await frame();
  const input = host.querySelector(`td[data-rc="1:1"] input`) as HTMLInputElement;
  input.focus();
  input.value = "replaced";
  input.dispatchEvent(new Event("input"));
  input.blur();
  await frame();
  expect(editor.isDirty()).toBe(true);
  expect(editor.getCellValue("A1")).toBe("replaced");
  host.remove();
});
