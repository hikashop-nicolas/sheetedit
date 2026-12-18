import { describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { readWorkbook, setCellInput, writeWorkbook } from "./core/workbook";
import { getCell } from "./core/model";
import { recalc } from "./core/recalc";
import { writeXls } from "./adapters/xls";
import v8 from "node:v8";
import { runInNewContext } from "node:vm";

// Guards memory and time on a large generated workbook: 40,000 rows x 5 columns, a formula per row.
// Bounds are loose (a DOM-backed read used several times the heap bound); SHEETEDIT_SKIP_PERF=1 skips.
const ROWS = 40_000;
const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PR = "http://schemas.openxmlformats.org/package/2006/relationships";

function bigXlsx(): Uint8Array {
  const words = ["alpha", "beta", "gamma", "delta", "epsilon"];
  let rows = "";
  for (let r = 1; r <= ROWS; r++)
    rows += `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${(r * 1.5).toFixed(1)}</v></c><c r="C${r}" t="s"><v>${r % 5}</v></c>` +
      `<c r="D${r}"><f>A${r}*2</f><v>${r * 2}</v></c><c r="E${r}" t="str"><v>row ${r}</v></c></row>`;
  const parts: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="Big" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    "xl/sharedStrings.xml": `<sst xmlns="${SS}">${words.map((w) => `<si><t>${w}</t></si>`).join("")}</sst>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${SS}"><sheetData>${rows}</sheetData></worksheet>`,
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])), { level: 1 });
}

// A real gc() so the heap reading is what the workbook retains, not garbage awaiting collection.
v8.setFlagsFromString("--expose-gc");
const gc = runInNewContext("gc") as () => void;
const heapMb = (): number => { gc(); return process.memoryUsage().heapUsed / 1e6; };

describe.skipIf(!!process.env.SHEETEDIT_SKIP_PERF)("large workbook", () => {
  it("opens, recalculates and saves 200,000 cells within loose memory and time bounds", () => {
    const bytes = bigXlsx();
    const h0 = heapMb();
    let t = performance.now();
    const wb = readWorkbook(bytes);
    const openMs = performance.now() - t;
    const s = wb.sheets[0]!;
    expect(s.cells.size).toBe(ROWS * 5);
    expect(s.sheetData!.children.length).toBe(0); // rows are not built as DOM on open
    if (process.env.SHEETEDIT_PERF_LOG) process.stderr.write(`open ${Math.round(openMs)} ms, ${Math.round(heapMb() - h0)} MB\n`);
    expect(heapMb() - h0).toBeLessThan(250);
    expect(openMs).toBeLessThan(30_000);

    setCellInput(s, 7, 1, "100");
    t = performance.now();
    recalc(wb);
    expect(performance.now() - t).toBeLessThan(30_000);
    expect(getCell(s, 7, 4)?.value).toBe("200");

    t = performance.now();
    const out = writeWorkbook(wb);
    expect(performance.now() - t).toBeLessThan(30_000);
    expect(s.sheetData!.children.length).toBe(1); // only the edited row became DOM
    const again = readWorkbook(out).sheets[0]!;
    expect(getCell(again, 7, 4)?.value).toBe("200");
    expect(getCell(again, ROWS, 5)?.value).toBe(`row ${ROWS}`);
    expect(getCell(again, ROWS, 3)?.value).toBe(["alpha", "beta", "gamma", "delta", "epsilon"][ROWS % 5]);
  }, 120_000);

  it("opens the same cells from a .xls within loose bounds", () => {
    const xls = writeXls(readWorkbook(bigXlsx()));
    const h0 = heapMb();
    const t = performance.now();
    const wb = readWorkbook(xls);
    expect(performance.now() - t).toBeLessThan(30_000);
    expect(heapMb() - h0).toBeLessThan(250);
    expect(wb.sheets[0]!.cells.size).toBe(ROWS * 5);
    expect(getCell(wb.sheets[0]!, ROWS, 4)?.formula).toBe(`A${ROWS}*2`);
  }, 120_000);
});
