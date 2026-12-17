import { describe, expect, it } from "vitest";
import { getCell, type Cell, type Sheet, type Workbook } from "./model";
import { recalc } from "./recalc";

// INDEX+MATCH into a lookup sheet is the single most common cross-sheet idiom in a real workbook.
// fast-formula-parser builds INDEX's result reference from the source range's row and column and
// drops the sheet, so the value came back off whichever sheet the formula lived on: a grade table
// answered with whatever happened to sit at the same coordinates next door, with no error to show
// for it. reference-fns puts the sheet back.

function sheet(name: string, cells: Record<string, string | number>): Sheet {
  const s: Sheet = { name, cells: new Map<string, Cell>(), maxRow: 0, maxCol: 0 };
  for (const [ref, v] of Object.entries(cells)) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
    const col = [...m[1]!].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
    const row = Number(m[2]);
    s.cells.set(`${row}:${col}`, { row, col, value: String(v), kind: typeof v === "number" ? "n" : "s" });
    s.maxRow = Math.max(s.maxRow, row);
    s.maxCol = Math.max(s.maxCol, col);
  }
  return s;
}

/** Put `formula` at A1 of the first sheet and return what it computes to. */
function ev(formula: string, sheets: Sheet[]): string {
  const wb: Workbook = { kind: "xlsx", sheets, files: {} };
  const s = sheets[0]!;
  s.cells.set("1:1", { row: 1, col: 1, value: "", kind: "blank", formula });
  s.maxRow = Math.max(s.maxRow, 1);
  s.maxCol = Math.max(s.maxCol, 1);
  recalc(wb);
  return getCell(s, 1, 1)?.value ?? "";
}

// Both sheets carry data at B5:B7 and D5:D7, so reading the right cell off the wrong sheet
// returns a plausible wrong answer rather than an error. That is exactly how the bug hid.
const pair = (): Sheet[] => [
  sheet("Main", { B5: 1900, B6: 1901, B7: 1902, D5: 1910, D6: 1911, D7: 1912 }),
  sheet("Grid", { B5: 0, B6: 1, B7: 2, D5: "A", D6: "B", D7: "C" }),
];

describe("INDEX into another sheet", () => {
  it("reads the named sheet, not the one the formula sits on", () => {
    expect(ev("INDEX(Grid!$D$5:$D$7,2)", pair())).toBe("B");
  });

  it("carries the sheet through the INDEX+MATCH idiom", () => {
    expect(ev("INDEX(Grid!$D$5:$D$7,MATCH(2,Grid!$B$5:$B$7,0))", pair())).toBe("C");
  });

  it("works for a sheet whose name is not ASCII", () => {
    const sheets = [sheet("0", { D6: 1911 }), sheet("グリル", { D5: "A", D6: "B", D7: "C" })];
    expect(ev("INDEX(グリル!$D$5:$D$7,2)", sheets)).toBe("B");
  });

  // A whole-column INDEX returns the range itself (which kept its sheet); check the fix did not
  // disturb that form, and that a plain same-sheet INDEX still reads its own sheet.
  it("leaves the same-sheet and whole-column forms alone", () => {
    expect(ev("INDEX($D$5:$D$7,2)", pair())).toBe("1911");
    expect(ev("SUM(INDEX(Grid!$B$5:$B$7,0,1))", pair())).toBe("3"); // 0+1+2 off Grid
  });
});

describe("a name without a sheet", () => {
  // LibreOffice writes ".$A$3": the cell of whichever sheet the formula is on.
  it("reads the sheet of the formula using it", () => {
    const sheets = [sheet("Grid", { A3: 10 }), sheet("Main", { A3: 1 })];
    const wb: Workbook = { kind: "ods", sheets, files: {}, definedNames: new Map([["here", "$A$3"]]) };
    sheets[0]!.cells.set("1:2", { row: 1, col: 2, value: "", kind: "blank", formula: "here" });
    sheets[1]!.cells.set("1:2", { row: 1, col: 2, value: "", kind: "blank", formula: "here" });
    recalc(wb);
    expect(getCell(sheets[0]!, 1, 2)?.value).toBe("10");
    expect(getCell(sheets[1]!, 1, 2)?.value).toBe("1");
  });
});

describe("a name ending in a spelled-out whole column", () => {
  // LibreOffice's "dynamic range" idiom: A2:INDEX(A1:A1048576, last row). $B$1:$B$1048576 became
  // an anchored $B:$B, which the engine read as hundreds of columns wide.
  it("stays one column and reads only its rows", () => {
    const sheets = pair();
    const wb: Workbook = { kind: "ods", sheets, files: {}, definedNames: new Map([["IDS", "Grid!$B$5:INDEX(Grid!$B$1:$B$1048576,7)"]]) };
    const s = sheets[0]!;
    s.cells.set("1:1", { row: 1, col: 1, value: "", kind: "blank", formula: "COLUMNS(IDS)" });
    s.cells.set("1:2", { row: 1, col: 2, value: "", kind: "blank", formula: "SUM(IDS)" });
    s.cells.set("1:3", { row: 1, col: 3, value: "", kind: "blank", formula: "SUMPRODUCT(COUNTIFS(IDS,IDS))" });
    recalc(wb);
    expect([1, 2, 3].map((c) => getCell(s, 1, c)?.value)).toEqual(["1", "3", "3"]);
  });
});

describe("a relative name", () => {
  // Rec = Main!$I1 means "column I of the formula's own row", its target written as seen from A1.
  const build = (kind: Workbook["kind"], names: [string, string][]) => {
    const s = sheet("Main", { I1: 5, I3: 7, A1: 1, B1: 2, C3: 30 });
    return { s, wb: { kind, sheets: [s], files: {}, definedNames: new Map(names) } as Workbook };
  };
  it("reads the cell placed as the name says, from where the formula is", () => {
    const { s, wb } = build("xlsx", [["Rec", "Main!$I1"], ["Top", "Main!A$1"], ["Fixed", "Main!$C$3"]]);
    s.cells.set("3:2", { row: 3, col: 2, value: "", kind: "blank", formula: "Rec+Top+Fixed" }); // B3
    recalc(wb);
    expect(getCell(s, 3, 2)?.value).toBe("39"); // I3 7 + B1 2 + C3 30
  });
  it("wraps past the sheet's edge in Excel, and is #REF! in LibreOffice", () => {
    // A1048576 seen from A1 is the row above.
    const x = build("xlsx", [["Above", "Main!A1048576"]]);
    x.s.cells.set("2:4", { row: 2, col: 4, value: "", kind: "blank", formula: "Above" }); // D2 -> D1
    x.s.cells.set("1:4", { row: 1, col: 4, value: "", kind: "number", formula: "4" });
    recalc(x.wb);
    expect(getCell(x.s, 2, 4)?.value).toBe("4");
    const o = build("ods", [["Above", "Main!A1048576"]]);
    o.s.cells.set("1:5", { row: 1, col: 5, value: "", kind: "blank", formula: "Above" }); // E1 -> row 0
    recalc(o.wb);
    expect(getCell(o.s, 1, 5)?.value).toBe("#REF!");
  });
});
