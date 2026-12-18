import { beforeAll, describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { createSheetEditor } from "./editor";

// Leaving a cell commits it, and some commits re-render the whole grid (a cell with validation,
// conditional formats, wrapping...). That re-render detached the cell being clicked, tapped or
// tabbed into, so focus landed nowhere and what was typed next went nowhere either.

beforeAll(() => {
  if (!(globalThis as unknown as { ResizeObserver?: unknown }).ResizeObserver) {
    (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver = class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
  }
});

const frame = () => new Promise<void>((res) => setTimeout(res, 40));
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

// Column A is validated (whole numbers), so committing a cell there re-renders the grid.
function book(): Uint8Array {
  const sheet = `<worksheet xmlns="${SS}" xmlns:r="${R}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>`
    + `<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="A1:A20"><formula1>0</formula1></dataValidation></dataValidations></worksheet>`;
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(`<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
    "xl/worksheets/sheet1.xml": strToU8(sheet),
  });
}

const inputAt = (host: HTMLElement, rc: string) => host.querySelector(`td[data-rc="${rc}"] > input`) as HTMLInputElement;

describe("moving to another cell", () => {
  it("lands on that cell even when the commit re-renders the grid", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const ed = createSheetEditor(host, book());
    await frame();
    const a2 = inputAt(host, "2:1");
    a2.focus();
    a2.value = "7";
    a2.dispatchEvent(new Event("input", { bubbles: true }));
    const b2 = inputAt(host, "2:2");
    // The browser's focus change, with the blur's relatedTarget, as a click or Tab makes it.
    a2.dispatchEvent(new FocusEvent("blur", { relatedTarget: b2 }));
    expect(ed.getCellValue("A2")).toBe("7");
    expect(b2.isConnected, "the commit re-rendered the grid").toBe(false);
    await frame();
    expect(document.activeElement).toBe(inputAt(host, "2:2"));
  });
});
