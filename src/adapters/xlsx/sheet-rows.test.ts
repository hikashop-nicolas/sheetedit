import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, setCellInput, writeWorkbook, writeWorkbookAsync } from "../../core/workbook";
import { getCell } from "../../core/model";
import { applyLineOp } from "../../core/structure";

// Worksheet rows are read from the part's bytes and only become DOM when an edit needs them; a
// save copies the rows nobody touched straight from the original part.

const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PR = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`;
const X14AC = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

function book(sheetData: string, sst?: string): Uint8Array {
  const parts: Record<string, string> = {
    ...(sst ? { "xl/sharedStrings.xml": `<?xml version="1.0" encoding="UTF-8"?>\n<sst xmlns="${SS}" count="4">${sst}</sst>` } : {}),
    "[Content_Types].xml": CT,
    "_rels/.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${SS}" xmlns:r="${R}" xmlns:mc="${MC}" mc:Ignorable="x14ac" xmlns:x14ac="${X14AC}"><dimension ref="A1:B3"/><sheetData>${sheetData}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`,
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])));
}
const sheetXml = (bytes: Uint8Array): string => strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]!);

const ROW2 = `<row r="2" spans="1:2" x14ac:dyDescent="0.25"><c r="A2"  s="0"><v>2</v></c><c r="B2" t="str"><v>a&amp;b&#10;c&#x41;</v></c><c r="C2"><f>IF(A2&lt;3,1,0)</f><v>1</v></c></row>`;
const ROWS = `<row r="1" spans="1:2"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>\n  ${ROW2}<row r="3" ht="30" customHeight="1"><c r="A3" t="inlineStr"><is><t xml:space="preserve"> pad </t></is></c></row>`;

describe("worksheet rows read without a DOM", () => {
  it("reads values, formulas, entities and row heights from the bytes", () => {
    const s = readWorkbook(book(ROWS)).sheets[0]!;
    expect(s.sheetData!.children.length).toBe(0); // nothing parsed into the DOM on open
    expect(getCell(s, 1, 2)?.formula).toBe("A1*2");
    expect(getCell(s, 2, 2)?.value).toBe("a&b\ncA");
    expect(getCell(s, 2, 3)?.formula).toBe("IF(A2<3,1,0)");
    expect(getCell(s, 3, 1)?.value).toBe(" pad ");
    expect(s.rowHeights?.get(3)).toBe(40);
    expect(s.maxRow).toBe(3);
  });

  it("saves an edit and copies the untouched rows byte for byte", () => {
    const wb = readWorkbook(book(ROWS));
    setCellInput(wb.sheets[0]!, 1, 1, "5");
    const xml = sheetXml(writeWorkbook(wb));
    expect(xml).toContain(ROW2);
    expect(xml).toContain('<row r="3" ht="30" customHeight="1"><c r="A3" t="inlineStr"><is><t xml:space="preserve"> pad </t></is></c></row>');
    expect(xml).toMatch(/<c r="A1"><v>5<\/v><\/c>/);
    expect(xml).toMatch(/<c r="B1"><f>A1\*2<\/f><v>10<\/v><\/c>/);
    expect(xml).toContain('<pageMargins left="0.7"');
  });

  it("leaves an unedited sheet's part as it was", () => {
    const bytes = book(ROWS);
    const out = writeWorkbook(readWorkbook(bytes));
    expect(sheetXml(out)).toBe(sheetXml(bytes));
  });

  it("adds a new row between deferred ones in row order", () => {
    const wb = readWorkbook(book(`<row r="1"><c r="A1"><v>1</v></c></row><row r="5"><c r="A5"><v>5</v></c></row>`));
    setCellInput(wb.sheets[0]!, 3, 2, "x");
    const xml = sheetXml(writeWorkbook(wb));
    expect(xml.indexOf('<row r="1">')).toBeLessThan(xml.indexOf('<row r="3"'));
    expect(xml.indexOf('<row r="3"')).toBeLessThan(xml.indexOf('<row r="5">'));
    const s = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect([...s.cells.values()].map((c) => `${c.row}:${c.col}=${c.value}`).sort()).toEqual(["1:1=1", "3:2=x", "5:1=5"]);
  });

  it("falls back to a DOM for rows with markup the scanner does not follow", () => {
    const s = readWorkbook(book(`<row r="1"><!-- note --><c r="A1"><v><![CDATA[7]]></v></c></row>`)).sheets[0]!;
    expect(getCell(s, 1, 1)?.value).toBe("7");
    expect(s.sheetData!.children.length).toBe(1);
  });

  it("shifts deferred rows on a row insert", () => {
    const wb = readWorkbook(book(ROWS));
    applyLineOp(wb, 0, { axis: "row", kind: "insert", at: 2, count: 1 });
    const s = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(getCell(s, 3, 1)?.value).toBe("2");
    expect(getCell(s, 4, 1)?.value).toBe(" pad ");
    expect(getCell(s, 1, 2)?.formula).toBe("A1*2");
  });

  it("reads plain and rich shared strings without parsing the whole part", () => {
    const sst = `<si><t>a&amp;b</t></si><si><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> plain</t></r></si><si><t xml:space="preserve"> x_x000D_ </t></si><si/>`;
    const cells = [0, 1, 2, 3].map((i) => `<c r="${"ABCD"[i]}1" t="s"><v>${i}</v></c>`).join("");
    const s = readWorkbook(book(`<row r="1">${cells}</row>`, sst)).sheets[0]!;
    expect([1, 2, 3, 4].map((c) => getCell(s, 1, c)?.value)).toEqual(["a&b", "Bold plain", " x\r ", ""]);
    expect(getCell(s, 1, 2)?.richRuns?.map((r) => [r.text, !!r.bold])).toEqual([["Bold", true], [" plain", false]]);
  });

  it("keeps the indentation between rows when one is edited", () => {
    const rows = [1, 2, 3].map((r) => `\n    <row r="${r}">\n      <c r="A${r}"><v>${r}</v></c>\n    </row>`).join("") + "\n  ";
    const wb = readWorkbook(book(rows));
    setCellInput(wb.sheets[0]!, 2, 1, "7");
    const xml = sheetXml(writeWorkbook(wb));
    expect(xml).toContain(`<sheetData>${rows.replace("<v>2</v>", "<v>7</v>")}</sheetData>`);
  });

  it("keeps a byte order mark that starts a value", () => {
    const s = readWorkbook(book(`<row r="1"><c r="A1" t="str"><v>\ufeffabc</v></c><c r="B1" t="s"><v>0</v></c></row>`, `<si><t>\ufeffdef</t></si>`)).sheets[0]!;
    expect([getCell(s, 1, 1)?.value, getCell(s, 1, 2)?.value]).toEqual(["\ufeffabc", "\ufeffdef"]);
  });
});

// Parts the Open XML SDK writes: every SpreadsheetML name carries the x: prefix.
function prefixedBook(worksheet: string, sst?: string): Uint8Array {
  const b = unzipSync(book("", sst));
  b["xl/worksheets/sheet1.xml"] = strToU8(worksheet);
  return zipSync(b);
}
const XROWS = `<x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1"><x:v>1</x:v></x:c></x:row><x:row r="2" x14ac:dyDescent="0.25"><x:c r="A2" t="str"><x:v>in</x:v></x:c><x:c r="B2"><x:f>B1+1</x:f><x:v>2</x:v></x:c></x:row>`;
const cellsOf = (bytes: Uint8Array): string[] =>
  [...readWorkbook(bytes).sheets[0]!.cells.values()].map((c) => `${c.row}:${c.col}=${c.formula ? "=" + c.formula : c.value}`).sort();

describe("worksheet parts with a prefixed root", () => {
  it("keeps every untouched row after an edit (x:worksheet)", () => {
    const ws = `\ufeff<?xml version="1.0" encoding="utf-8"?><x:worksheet xmlns:x="${SS}" xmlns:mc="${MC}" mc:Ignorable="x14ac" xmlns:x14ac="${X14AC}"><x:sheetPr><x:outlinePr summaryBelow="1"/></x:sheetPr><x:sheetData>${XROWS}</x:sheetData><x:pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></x:worksheet>`;
    const wb = readWorkbook(prefixedBook(ws, `<si><t>head</t></si>`));
    setCellInput(wb.sheets[0]!, 4, 1, "new");
    const out = writeWorkbook(wb);
    expect(cellsOf(out)).toEqual(["1:1=head", "1:2=1", "2:1=in", "2:2==B1+1", "4:1=new"]);
    // One spelling throughout: the copied rows lose the prefix along with the rest of the part.
    expect(sheetXml(out)).not.toMatch(/<\/?x:/);
  });

  it("keeps the rows when the edit lands inside them", () => {
    const ws = `<x:worksheet xmlns:x="${SS}" xmlns:x14ac="${X14AC}"><x:sheetData>${XROWS}</x:sheetData></x:worksheet>`;
    const wb = readWorkbook(prefixedBook(ws, `<si><t>head</t></si>`));
    setCellInput(wb.sheets[0]!, 1, 2, "5");
    expect(cellsOf(writeWorkbook(wb))).toEqual(["1:1=head", "1:2=5", "2:1=in", "2:2==B1+1"]);
  });

  it("reads a part that spells the same namespace both with and without the prefix", () => {
    // What an earlier save produced: an unprefixed sheetData holding x:row rows.
    const ws = `<x:worksheet xmlns="${SS}" xmlns:x="${SS}" xmlns:x14ac="${X14AC}"><sheetData>${XROWS}<x:row r="3"><x:c r="A3" t="inlineStr"><x:is><x:t>is</x:t></x:is></x:c></x:row><row r="4"><c r="A4" t="inlineStr"><is><t>new</t></is></c></row></sheetData></x:worksheet>`;
    expect(cellsOf(prefixedBook(ws, `<si><t>head</t></si>`))).toEqual(["1:1=head", "1:2=1", "2:1=in", "2:2==B1+1", "3:1=is", "4:1=new"]);
  });
});

describe("deferred formula results", () => {
  it("writes missing, empty and stale caches across edited rows and repeated saves", async () => {
    const row = (n: number, cache: string) =>
      `<row r="${n}"><c r="A${n}"><f ca="1">B2*2</f>${cache}</c><c r="B${n}"><f>B2+1</f><v/></c></row>`;
    const wb = readWorkbook(book(row(1, "") + '<row r="2"><c r="B2"><v>1</v></c></row>' + row(3, "<v>0</v>")));
    const s = wb.sheets[0]!;
    for (const n of [10, 4]) {
      setCellInput(s, 2, 2, String(n));
      const out = await writeWorkbookAsync(wb);
      expect(s.sheetData!.children).toHaveLength(1);
      const xml = sheetXml(out);
      expect(xml.match(/<f ca="1">B2\*2<\/f>/g)).toHaveLength(2);
      const again = readWorkbook(out).sheets[0]!;
      for (const r of [1, 3]) {
        expect(getCell(again, r, 1)?.value).toBe(String(n * 2));
        expect(getCell(again, r, 2)?.value).toBe(String(n + 1));
      }
    }
    setCellInput(s, 1, 2, "edited");
    const again = readWorkbook(writeWorkbook(wb)).sheets[0]!;
    expect(getCell(again, 1, 1)?.value).toBe("8");
    expect(getCell(again, 1, 2)?.value).toBe("edited");
  });

  it("uses the DOM writer for mixed results, implicit cells and unusual children", () => {
    const wb = readWorkbook(book(
      '<row r="1"><c r="A1"><f>1+2</f></c><c r="B1"><f>"text"</f></c></row>' +
      '<row r="2"><c><f>2+3</f></c></row>' +
      '<row r="3"><c r="A3"><f>3+4</f><extLst/></c></row>' +
      '<row r="4"><c r="A4" t="str"><f>4+5</f><v>stale</v></c></row>'
    ));
    const out = writeWorkbook(wb);
    expect(wb.sheets[0]!.sheetData!.children).toHaveLength(4);
    const s = readWorkbook(out).sheets[0]!;
    expect([1, 2, 3, 4].map(r => getCell(s, r, 1)?.value)).toEqual(["3", "5", "7", "9"]);
    expect(getCell(s, 1, 2)?.value).toBe("text");
    expect(sheetXml(out)).toContain("extLst");
  });
});
