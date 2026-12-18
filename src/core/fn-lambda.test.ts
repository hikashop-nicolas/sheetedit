import { describe, expect, it } from "vitest";
import { readCsv } from "../adapters/csv/read";
import { getCell } from "./model";
import { recalc } from "./recalc";

// A1:A5 = 3,1,4,1,5 ; B1:B5 = a,b,c,b,a ; C1:C5 = 10..50
const DATA = "3,a,10\n1,b,20\n4,c,30\n1,b,40\n5,a,50\n";

function grid(formula: string, data = DATA, names?: Record<string, string>): string[][] {
  const wb = readCsv(data);
  const s = wb.sheets[0]!;
  if (names) wb.definedNames = new Map(Object.entries(names));
  s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula } as never);
  s.maxRow = Math.max(s.maxRow, 9); s.maxCol = Math.max(s.maxCol, 9);
  recalc(wb);
  const out: string[][] = [];
  let w = 0;
  for (let r = 9; r < 20; r++) {
    const row: string[] = [];
    for (let c = 9; c < 16; c++) row.push(getCell(s, r, c)?.value ?? "");
    if (row.some((v) => v !== "")) { out.push(row); w = Math.max(w, row.findLastIndex((v) => v !== "") + 1); }
  }
  return out.map((r) => r.slice(0, w));
}
const ev = (f: string, data?: string, names?: Record<string, string>): string => grid(f, data, names)[0]?.[0] ?? "";

describe("LAMBDA", () => {
  it("calls a LAMBDA directly and through LET", () => {
    expect(ev("LAMBDA(x,x+1)(2)")).toBe("3");
    expect(ev("LAMBDA(x,y,x*y)(3,4)")).toBe("12");
    expect(ev("LET(f,LAMBDA(x,x*2),f(5))")).toBe("10");
    expect(ev("_xlfn.LAMBDA(_xlpm.x,_xlpm.x^2)(3)")).toBe("9");
    expect(ev("LAMBDA(x,x)")).toBe("#CALC!");
    expect(ev("LAMBDA(x,x+1)(1,2)")).toBe("#VALUE!");
  });
  it("calls a named LAMBDA", () => {
    expect(ev("Hyp(3,4)", DATA, { Hyp: "LAMBDA(a,b,SQRT(a^2+b^2))" })).toBe("5");
  });
  it("tells omitted parameters", () => {
    expect(ev('LAMBDA(a,b,IF(ISOMITTED(b),"none",b))(1)')).toBe("none");
    expect(ev('LAMBDA(a,b,IF(ISOMITTED(b),"none",b))(1,2)')).toBe("2");
  });
  it("maps, reduces and scans", () => {
    expect(grid("MAP(A1:A3,LAMBDA(x,x*10))")).toEqual([["30"], ["10"], ["40"]]);
    expect(grid("MAP(SEQUENCE(2),LAMBDA(x,x+0.5))")).toEqual([["1.5"], ["2.5"]]);
    expect(grid("MAP(A1:A2,C1:C2,LAMBDA(a,b,a+b))")).toEqual([["13"], ["21"]]);
    expect(ev("REDUCE(0,A1:A5,LAMBDA(acc,v,acc+v))")).toBe("14");
    expect(ev("REDUCE(1,A1:A3,LAMBDA(a,v,a*v))")).toBe("12");
    expect(grid("SCAN(0,A1:A3,LAMBDA(a,v,a+v))")).toEqual([["3"], ["4"], ["8"]]);
    expect(grid('SCAN("",B1:B3,LAMBDA(t,i,t&i))')).toEqual([["a"], ["ab"], ["abc"]]);
  });
  it("works by row and by column, with eta-reduced functions", () => {
    expect(grid("BYROW(A1:C2,LAMBDA(r,COUNTA(r)))")).toEqual([["3"], ["3"]]);
    expect(grid("BYROW(A1:A3,LAMBDA(r,SUM(r)*2))")).toEqual([["6"], ["2"], ["8"]]);
    expect(grid("BYCOL(C1:C5,MAX)")).toEqual([["50"]]);
    expect(grid("BYCOL(A1:A5,_xleta.SUM)")).toEqual([["14"]]);
    expect(grid("BYROW(A1:C1,LAMBDA(r,r))")).toEqual([["#CALC!"]]);
  });
  it("makes arrays and nests LAMBDAs over outer parameters", () => {
    expect(grid("MAKEARRAY(2,3,LAMBDA(r,c,r*c))")).toEqual([["1", "2", "3"], ["2", "4", "6"]]);
    expect(grid("MAP(A1:A2,LAMBDA(x,REDUCE(0,C1:C2,LAMBDA(a,y,a+x*y))))")).toEqual([["90"], ["30"]]);
    expect(ev("MAKEARRAY(0,1,LAMBDA(r,c,1))")).toBe("#VALUE!");
  });
  it("binds a range parameter as a reference", () => {
    expect(ev("LAMBDA(r,ROWS(r)*COLUMNS(r))(A1:C5)")).toBe("15");
    expect(ev("LAMBDA(r,INDEX(r,2,3))(A1:C5)")).toBe("20");
  });
});

describe("GROUPBY / PIVOTBY / PERCENTOF", () => {
  it("groups and totals", () => {
    expect(grid("GROUPBY(B1:B5,C1:C5,SUM)")).toEqual([["a", "60"], ["b", "60"], ["c", "30"], ["Total", "150"]]);
    expect(grid("GROUPBY(B1:B5,C1:C5,SUM,,0)")).toEqual([["a", "60"], ["b", "60"], ["c", "30"]]);
    expect(grid("GROUPBY(B1:B5,C1:C5,COUNT,,0,-2)")).toEqual([["a", "2"], ["b", "2"], ["c", "1"]]);
    expect(grid("GROUPBY(B1:B5,C1:C5,SUM,,0,-1)")).toEqual([["c", "30"], ["b", "60"], ["a", "60"]]);
    expect(grid("GROUPBY(B1:B5,C1:C5,LAMBDA(v,MAX(v)-MIN(v)),,0)")).toEqual([["a", "40"], ["b", "20"], ["c", "0"]]);
  });
  it("pivots", () => {
    expect(grid("PIVOTBY(B1:B5,A1:A5,C1:C5,SUM,,0,,0)")).toEqual([["", "1", "3", "4", "5"], ["a", "", "10", "", "50"], ["b", "60", "", "", ""], ["c", "", "", "30", ""]]);
    expect(grid("PIVOTBY(B1:B5,A1:A5,C1:C5,SUM)")[0]).toEqual(["", "1", "3", "4", "5", "Total"]);
  });
  it("takes a share of the total", () => {
    expect(Number(ev("PERCENTOF(C1:C2,C1:C5)"))).toBeCloseTo(0.2, 12);
    expect(ev("PERCENTOF(C1,0)")).toBe("#DIV/0!");
  });
});

describe("workbook functions", () => {
  it("reads formulas and sheets", () => {
    expect(ev("ISFORMULA(I9)")).toBe("TRUE");
    expect(ev("ISFORMULA(A1)")).toBe("FALSE");
    expect(ev("FORMULATEXT(I9)")).toBe("=FORMULATEXT(I9)");
    expect(ev("FORMULATEXT(A1)")).toBe("#N/A");
    expect(ev("SHEET()")).toBe("1");
    expect(ev("SHEETS()")).toBe("1");
    expect(ev('SHEET("nope")')).toBe("#N/A");
    expect(ev("ISODD(3)")).toBe("TRUE");
    expect(ev("ISODD(-2.5)")).toBe("FALSE");
  });
  it("answers CELL and INFO", () => {
    expect(ev('CELL("address",B2)')).toBe("$B$2");
    expect(ev('CELL("row",C4)')).toBe("4");
    expect(ev('CELL("col",C4)')).toBe("3");
    expect(ev('CELL("contents",B2)')).toBe("b");
    expect(ev('CELL("type",B2)')).toBe("l");
    expect(ev('CELL("type",A1)')).toBe("v");
    expect(ev('CELL("type",Z99)')).toBe("b");
    expect(ev('CELL("format",A1)')).toBe("G");
    expect(ev('CELL("bogus",A1)')).toBe("#VALUE!");
    expect(ev('INFO("numfile")')).toBe("1");
    expect(ev('INFO("recalc")')).toBe("Automatic");
  });
  it("intersects with @ and reads a spill with #", () => {
    expect(ev("SUM(_xlfn.SINGLE(A1:A20))")).toBe("0");
    expect(ev("_xlfn.SINGLE(A1:I1)")).toBe("0");
  });
  it("trims blank edges off a range", () => {
    expect(ev("ROWS(TRIMRANGE(A1:C20))")).toBe("5");
    expect(ev("ROWS(_xlfn._TRO_TRAILING(A1:A20))")).toBe("5");
    expect(ev("SUM(TRIMRANGE(A1:A20))")).toBe("14");
  });
});

describe("file spelling", () => {
  it("prefixes future functions and LET/LAMBDA parameters for xlsx", async () => {
    const { toFileFormula } = await import("./xlfn");
    expect(toFileFormula('XLOOKUP(A1,B:B,C:C)+SUM(1)&"FILTER("')).toBe('_xlfn.XLOOKUP(A1,B:B,C:C)+SUM(1)&"FILTER("');
    expect(toFileFormula("FILTER(A1:A3,B1:B3)")).toBe("_xlfn._xlws.FILTER(A1:A3,B1:B3)");
    expect(toFileFormula("_xlfn.XLOOKUP(1,A:A,B:B)")).toBe("_xlfn.XLOOKUP(1,A:A,B:B)");
    expect(toFileFormula("LET(x,1,y,x+1,x*y)")).toBe("_xlfn.LET(_xlpm.x,1,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)");
    expect(toFileFormula("MAP(A1:A2,LAMBDA(v,v*2))")).toBe("_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))");
  });
  it("names ODF and LibreOffice functions as .ods stores them", async () => {
    const { excelNamesToOdf, odfNamesForCalc } = await import("./odf-names");
    expect(excelNamesToOdf("FORMULATEXT(A1)&SKEW.P(A1:A3)+F.DIST(1,2,3,TRUE)+DAYSINMONTH(A1)+ROUNDSIG(A1,2)+MAP(A1,LAMBDA(x,x))"))
      .toBe("FORMULA(A1)&SKEWP(A1:A3)+FDIST(1,2,3,TRUE)+ORG.OPENOFFICE.DAYSINMONTH(A1)+ORG.LIBREOFFICE.ROUNDSIG(A1,2)+COM.MICROSOFT.MAP(A1,COM.MICROSOFT.LAMBDA(x,x))");
    expect(odfNamesForCalc("ORG.OPENOFFICE.CONVERT(1;\"DEM\";\"EUR\")+ORG.LIBREOFFICE.REGEX(A1;\"a\")")).toBe("CONVERT.OOO(1;\"DEM\";\"EUR\")+REGEX(A1;\"a\")");
  });
});

describe("spill references", () => {
  it("reads A1# as the anchor's spill range", () => {
    const wb = readCsv(DATA);
    const s = wb.sheets[0]!;
    s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula: "SEQUENCE(4)" } as never);
    s.cells.set("9:11", { row: 9, col: 11, value: "", kind: "blank", formula: "SUM(I9#)" } as never);
    s.cells.set("10:11", { row: 10, col: 11, value: "", kind: "blank", formula: "ROWS(_xlfn.ANCHORARRAY(I9))" } as never);
    s.maxRow = 12; s.maxCol = 11;
    recalc(wb);
    expect(getCell(s, 9, 11)?.value).toBe("10");
    expect(getCell(s, 10, 11)?.value).toBe("4");
  });
});

describe("GETPIVOTDATA", () => {
  it("aggregates the pivot's source rows for the named items", () => {
    const wb = readCsv("Region,Item,Sales\nEast,a,10\nWest,b,20\nEast,b,30\n");
    const s = wb.sheets[0]!;
    s.pivotTables = [{ name: "P", sourceSheet: s.name, sourceRange: { r1: 1, c1: 1, r2: 4, c2: 3 }, targetRange: { r1: 10, c1: 1, r2: 14, c2: 3 },
      rowFields: ["Region"], colFields: [], pageFields: [], dataFields: [{ name: "Sum of Sales", func: "sum" }] }];
    const put = (r: number, formula: string) => s.cells.set(`${r}:6`, { row: r, col: 6, value: "", kind: "blank", formula } as never);
    put(1, 'GETPIVOTDATA("Sales",A10)');
    put(2, 'GETPIVOTDATA("Sum of Sales",A10,"Region","East")');
    put(3, 'GETPIVOTDATA("Sales",A10,"Region","East","Item","b")');
    put(4, 'GETPIVOTDATA("Sales",A10,"Region","North")');
    put(5, 'GETPIVOTDATA("Sales",Z99)');
    s.maxCol = 6;
    recalc(wb);
    expect([1, 2, 3, 4, 5].map((r) => getCell(s, r, 6)?.value)).toEqual(["60", "40", "30", "#REF!", "#REF!"]);
  });
});
