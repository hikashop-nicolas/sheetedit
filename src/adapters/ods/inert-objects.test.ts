import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, writeWorkbook } from "../../core/workbook";
import { getCell } from "../../core/model";
import { setOdsComments } from "./write";

// ODS content sheetedit used to keep without showing: embedded objects, a cell's second and later
// annotations, and validation conditions outside the shapes the model has.

const NS =
  `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
  `xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ` +
  `xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ` +
  `xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" ` +
  `xmlns:xlink="http://www.w3.org/1999/xlink" ` +
  `xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" ` +
  `xmlns:dc="http://purl.org/dc/elements/1.1/"`;
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));

function ods(rows: string, extra = "", parts: Record<string, Uint8Array> = {}): Uint8Array {
  const content = `<?xml version="1.0"?><office:document-content ${NS}><office:body><office:spreadsheet>` +
    `${extra}<table:table table:name="Sheet1">${rows}</table:table></office:spreadsheet></office:body></office:document-content>`;
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }] as unknown as Uint8Array,
    "content.xml": strToU8(content),
    "META-INF/manifest.xml": strToU8(`<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="Object 1/" manifest:media-type="application/vnd.oasis.opendocument.formula"/></manifest:manifest>`),
    ...parts,
  });
}
const contentOf = (bytes: Uint8Array): string => strFromU8(unzipSync(bytes)["content.xml"]!);

describe("embedded objects", () => {
  const frame = (obj: string, img: string) =>
    `<table:table-row><table:table-cell><draw:frame draw:name="Formula 1" svg:x="0.5cm" svg:y="0.2cm" svg:width="4cm" svg:height="2cm">${obj}${img}</draw:frame></table:table-cell></table:table-row>`;

  it("shows a non-chart object as its replacement picture, and not as a picture of its own", () => {
    const wb = readWorkbook(ods(frame(`<draw:object xlink:href="./Object 1"/>`, `<draw:image xlink:href="./ObjectReplacements/Object 1"/>`), "", {
      "Object 1/content.xml": strToU8(`<office:document-content ${NS}><office:body><office:formula/></office:body></office:document-content>`),
      "ObjectReplacements/Object 1": PNG,
    }));
    const s = wb.sheets[0]!;
    expect(s.images ?? []).toHaveLength(0);
    expect(s.oleObjects).toHaveLength(1);
    expect(s.oleObjects![0]).toMatchObject({ name: "Formula 1", progId: "formula" });
    expect(s.oleObjects![0]!.dataUri).toMatch(/^data:image\/png/);
    expect(s.oleObjects![0]!.odsFrameEl).toBeDefined();
  });

  it("an object whose preview a page cannot draw is still listed, as a frame", () => {
    const svm = strToU8("VCLMTF fake StarView metafile");
    const wb = readWorkbook(ods(frame(`<draw:object-ole draw:class-id="12345678-0000-0000-0000-000000000000" xlink:href="./Object 1"/>`, `<draw:image xlink:href="./ObjectReplacements/Object 1"/>`), "", {
      "Object 1": strToU8("ole"),
      "ObjectReplacements/Object 1": svm,
    }));
    const [o] = wb.sheets[0]!.oleObjects ?? [];
    expect(o?.dataUri).toBeUndefined();
    expect(o?.progId).toBe("12345678-0000-0000-0000-000000000000");
  });

  it("charts stay with the chart reader", () => {
    const wb = readWorkbook(ods(frame(`<draw:object xlink:href="./Object 1"/>`, `<draw:image xlink:href="./ObjectReplacements/Object 1"/>`), "", {
      "Object 1/content.xml": strToU8(`<office:document-content ${NS}><office:body><office:chart/></office:body></office:document-content>`),
      "ObjectReplacements/Object 1": PNG,
    }));
    expect(wb.sheets[0]!.oleObjects ?? []).toHaveLength(0);
  });

  it("a move rewrites the frame's position and size", () => {
    const wb = readWorkbook(ods(frame(`<draw:object xlink:href="./Object 1"/>`, `<draw:image xlink:href="./ObjectReplacements/Object 1"/>`), "", {
      "Object 1/content.xml": strToU8(`<office:document-content ${NS}><office:body><office:formula/></office:body></office:document-content>`),
      "ObjectReplacements/Object 1": PNG,
    }));
    const o = wb.sheets[0]!.oleObjects![0]!;
    o.odsFrame = { x: 96, y: 48, w: 192, h: 96 };
    o.dirty = true;
    const xml = contentOf(writeWorkbook(wb));
    expect(xml).toMatch(/svg:x="2\.540cm"/);
    expect(xml).toMatch(/svg:width="5\.080cm"/);
    expect(xml).toContain('xlink:href="./Object 1"');
    // An edit elsewhere on the sheet keeps the frame too.
    const wb2 = readWorkbook(writeWorkbook(wb));
    const c = wb2.sheets[0]!.cells.get("1:1") ?? { row: 1, col: 1, value: "", kind: "blank" as const };
    Object.assign(c, { value: "7", kind: "number", edited: true });
    wb2.sheets[0]!.cells.set("1:1", c);
    expect(contentOf(writeWorkbook(wb2))).toContain('xlink:href="./Object 1"');
  });
});

describe("several annotations on one cell", () => {
  const cell = (anns: string) => `<table:table-row><table:table-cell office:value-type="string">${anns}<text:p>x</text:p></table:table-cell></table:table-row>`;
  const three =
    `<office:annotation svg:x="1cm"><dc:creator>Ada</dc:creator><dc:date>2020-01-01T00:00:00</dc:date><text:p>first</text:p></office:annotation>` +
    `<office:annotation svg:x="2cm"><dc:creator>Grace</dc:creator><dc:date>2021-02-02T00:00:00</dc:date><text:p>second</text:p></office:annotation>` +
    `<office:annotation svg:x="3cm"><dc:creator>Linus</dc:creator><text:p>third</text:p></office:annotation>`;

  it("reads every one, each knowing where it came from", () => {
    const c = getCell(readWorkbook(ods(cell(three))).sheets[0]!, 1, 1);
    expect(c?.value).toBe("x"); // the notes' paragraphs are not the cell's text
    const cms = c?.comments;
    expect(cms?.map((c) => [c.author, c.text, c.src])).toEqual([["Ada", "first", 0], ["Grace", "second", 1], ["Linus", "third", 2]]);
  });

  it("edits the second, removes the first, adds a fourth; the third is untouched", () => {
    const wb = readWorkbook(ods(cell(three)));
    setOdsComments(wb.sheets[0]!, 1, 1, ["", "second, edited", "third", "fourth"], "Me");
    const xml = contentOf(writeWorkbook(wb));
    expect(xml).not.toContain("first");
    // The edited one keeps its own element: position, creator, date.
    expect(xml).toMatch(/<office:annotation svg:x="2cm"><dc:creator>Grace<\/dc:creator><dc:date>2021-02-02T00:00:00<\/dc:date><text:p>second, edited<\/text:p><\/office:annotation>/);
    // The untouched one is byte for byte what the file had.
    expect(xml).toContain(`<office:annotation svg:x="3cm"><dc:creator>Linus</dc:creator><text:p>third</text:p></office:annotation>`);
    expect(xml).toMatch(/<office:annotation><dc:creator>Me<\/dc:creator><dc:date>[^<]+<\/dc:date><text:p>fourth<\/text:p><\/office:annotation><text:p>x<\/text:p>/);
    const back = getCell(readWorkbook(writeWorkbook(wb)).sheets[0]!, 1, 1)?.comments;
    expect(back?.map((c) => c.text)).toEqual(["second, edited", "third", "fourth"]);
  });
});

describe("validation conditions", () => {
  const dv = (name: string, cond: string) => `<table:content-validation table:name="${name}" table:condition="${cond}" table:allow-empty-cell="true"/>`;
  const rows = ["v1", "v2", "v3", "v4", "v5", "v6"].map((n) =>
    `<table:table-row><table:table-cell table:content-validation-name="${n}" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell></table:table-row>`).join("");
  const defs = `<table:content-validations>` +
    dv("v1", "of:cell-content-is-in-list(Fruits)") +
    dv("v2", "of:cell-content-is-in-list(OFFSET([.$A$1];0;0;COUNTA([.$A$1:.$A$9])))") +
    dv("v3", "of:cell-content-is-decimal-number() and of:cell-content()&gt;=[.B1]") +
    dv("v4", "of:cell-content-is-date() and of:cell-content-is-between(DATE(2020;1;1);DATE(2020;12;31))") +
    dv("v5", "of:cell-content-text-length-is-not-between(2;5)") +
    dv("v6", "of:is-true-formula(AND([.A1]&gt;0;[.A1]&lt;10))") +
    `</table:content-validations>`;

  it("reads named-range lists, formula operands, and keeps the rest as written", () => {
    const v = readWorkbook(ods(rows, defs)).sheets[0]!.validations!;
    const at = (r: number) => v.find((x) => x.ranges.some((g) => g.r1 === r))!;
    expect(at(1)).toMatchObject({ type: "list", rangeRef: "Fruits" });
    expect(at(2).raw).toBe("of:cell-content-is-in-list(OFFSET([.$A$1];0;0;COUNTA([.$A$1:.$A$9])))");
    expect(at(2).type).toBeUndefined();
    expect(at(3)).toMatchObject({ type: "decimal", operator: "greaterThanOrEqual", formula1: "B1" });
    expect(at(4)).toMatchObject({ type: "date", operator: "between", formula1: "DATE(2020,1,1)", formula2: "DATE(2020,12,31)" });
    expect(at(5)).toMatchObject({ type: "textLength", operator: "notBetween", formula1: "2", formula2: "5" });
    expect(at(6)).toMatchObject({ type: "custom", formula1: "AND(A1>0,A1<10)" });
  });

  it("an unmodelled condition survives a save byte for byte", () => {
    const wb = readWorkbook(ods(rows, defs));
    wb.sheets[0]!.cells.get("1:1")!.value = "6";
    wb.sheets[0]!.cells.get("1:1")!.edited = true;
    const xml = contentOf(writeWorkbook(wb));
    expect(xml).toContain('table:condition="of:cell-content-is-in-list(OFFSET([.$A$1];0;0;COUNTA([.$A$1:.$A$9])))"');
    expect((xml.match(/table:content-validation-name="v2"/g) ?? []).length).toBe(1);
  });
});
