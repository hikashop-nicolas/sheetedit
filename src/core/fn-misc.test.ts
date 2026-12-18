import { describe, expect, it } from "vitest";
import { readCsv } from "../adapters/csv/read";
import { getCell } from "./model";
import { recalc } from "./recalc";

/** Evaluate one formula against a CSV sheet and return the anchor cell's value. */
function ev(formula: string, data = "1\n"): string {
  const wb = readCsv(data);
  const s = wb.sheets[0]!;
  s.cells.set("20:20", { row: 20, col: 20, value: "", kind: "blank", formula } as never);
  s.maxRow = Math.max(s.maxRow, 20); s.maxCol = Math.max(s.maxCol, 20);
  recalc(wb);
  return getCell(s, 20, 20)?.value ?? "";
}
/** The spilled values right of / below the anchor, row by row. */
function spill(formula: string, rows: number, cols: number, data = "1\n"): string[][] {
  const wb = readCsv(data);
  const s = wb.sheets[0]!;
  s.cells.set("20:20", { row: 20, col: 20, value: "", kind: "blank", formula } as never);
  s.maxRow = Math.max(s.maxRow, 20); s.maxCol = Math.max(s.maxCol, 20);
  recalc(wb);
  return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => getCell(s, 20 + i, 20 + j)?.value ?? ""));
}
const num = (f: string, data?: string): number => Number(ev(f, data));

describe("CONVERT", () => {
  it("follows Microsoft's examples", () => {
    expect(num('CONVERT(1,"lbm","kg")')).toBeCloseTo(0.4535924, 7);
    expect(num('CONVERT(68,"F","C")')).toBeCloseTo(20, 9);
    expect(num('CONVERT(2.5,"ft","sec")')).toBeNaN();
    expect(ev('CONVERT(2.5,"ft","sec")')).toBe("#N/A");
    expect(num('CONVERT(CONVERT(100,"ft","m"),"ft","m")')).toBeCloseTo(9.290304, 9);
  });
  it("handles prefixes, squared and cubed units, bytes and temperatures", () => {
    expect(num('CONVERT(1,"km","m")')).toBe(1000);
    expect(num('CONVERT(1,"km2","m2")')).toBe(1e6);
    expect(num('CONVERT(1,"m3","l")')).toBeCloseTo(1000, 9);
    expect(num('CONVERT(1,"kibyte","bit")')).toBe(8192);
    expect(num('CONVERT(1,"kbyte","byte")')).toBe(1000);
    expect(num('CONVERT(1,"mi","ft")')).toBeCloseTo(5280, 9);
    expect(num('CONVERT(1,"gal","l")')).toBeCloseTo(3.785411784, 9);
    expect(num('CONVERT(100,"C","K")')).toBeCloseTo(373.15, 9);
    expect(num('CONVERT(0,"K","Rank")')).toBe(0);
    expect(num('CONVERT(1,"hr","mn")')).toBe(60);
    expect(num('CONVERT(1,"atm","Pa")')).toBe(101325);
    expect(ev('CONVERT(1,"LBM","kg")')).toBe("#N/A"); // unit names are case-sensitive
    expect(ev('CONVERT(1,"kibit","m")')).toBe("#N/A");
    expect(ev('CONVERT("x","m","ft")')).toBe("#VALUE!");
  });
});

describe("ARRAYTOTEXT / VALUETOTEXT", () => {
  it("writes values concisely or strictly", () => {
    expect(ev('ARRAYTOTEXT({1,"a";TRUE,2.5})')).toBe("1, a, TRUE, 2.5");
    expect(ev('ARRAYTOTEXT({1,"a";TRUE,2.5},1)')).toBe('{1,"a";TRUE,2.5}');
    expect(ev('ARRAYTOTEXT({1},2)')).toBe("#VALUE!");
    expect(ev('VALUETOTEXT("Hello")')).toBe("Hello");
    expect(ev('VALUETOTEXT("Hello",1)')).toBe('"Hello"');
    expect(ev("VALUETOTEXT(1234.01234,1)")).toBe("1234.01234");
    expect(ev("VALUETOTEXT(TRUE)")).toBe("TRUE");
    expect(ev("VALUETOTEXT(NA())")).toBe("#N/A");
  });
});

describe("regular expressions", () => {
  it("REGEXTEST", () => {
    expect(ev('REGEXTEST("alpha","[a-z]+")')).toBe("TRUE");
    expect(ev('REGEXTEST("ALPHA","^[a-z]+$")')).toBe("FALSE");
    expect(ev('REGEXTEST("ALPHA","^[a-z]+$",1)')).toBe("TRUE");
    expect(ev('REGEXTEST("a","(")')).toBe("#VALUE!");
    expect(ev('REGEXTEST("ABC","(?i)abc")')).toBe("TRUE");
  });
  it("REGEXEXTRACT returns the first match, all matches or the groups", () => {
    expect(ev('REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+")')).toBe("Dylan");
    expect(ev('INDEX(REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+",1),1,2)')).toBe("Williams");
    expect(spill('TRANSPOSE(TRANSPOSE(REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+",1)))', 1, 2)).toEqual([["Dylan", "Williams"]]);
    expect(spill('TRANSPOSE(TRANSPOSE(REGEXEXTRACT("John Smith","([A-Z][a-z]+) ([A-Z][a-z]+)",2)))', 1, 2)).toEqual([["John", "Smith"]]);
    expect(ev('REGEXEXTRACT("abc","[0-9]+")')).toBe("#N/A");
  });
  it("REGEXREPLACE replaces every or one occurrence, with group references", () => {
    expect(ev('REGEXREPLACE("Sonia Rees","([A-Z][a-z]+) ([A-Z][a-z]+)","$2, $1")')).toBe("Rees, Sonia");
    expect(ev('REGEXREPLACE("a1b22c333","[0-9]+","#")')).toBe("a#b#c#");
    expect(ev('REGEXREPLACE("a1b22c333","[0-9]+","#",2)')).toBe("a1b#c333");
    expect(ev('REGEXREPLACE("a1b22c333","[0-9]+","#",-1)')).toBe("a1b22c#");
    expect(ev('REGEXREPLACE("abc","B","x",0,1)')).toBe("axc");
    expect(ev('REGEXREPLACE("abc","(?P<x>b)","[${x}]")')).toBe("a[b]c");
  });
});

describe("width conversion", () => {
  it("ASC narrows and JIS / DBCS widen, voiced katakana included", () => {
    expect(ev('ASC("ＥＸＣＥＬ")')).toBe("EXCEL");
    expect(ev('ASC("ガパア")')).toBe("ｶﾞﾊﾟｱ");
    expect(ev('JIS("EXCEL")')).toBe("ＥＸＣＥＬ");
    expect(ev('JIS("ｶﾞﾊﾟｱ 1")')).toBe("ガパア　１");
    expect(ev('DBCS("ab")')).toBe("ａｂ");
  });
});

describe("PHONETIC / HYPERLINK / IMAGE", () => {
  it("returns the text, the friendly name or #VALUE!", () => {
    expect(ev("PHONETIC(A1)", "東京\n")).toBe("東京");
    expect(ev('HYPERLINK("http://example.com/","Click")')).toBe("Click");
    expect(ev('HYPERLINK("http://example.com/")')).toBe("http://example.com/");
    expect(ev('HYPERLINK("http://example.com/",5)')).toBe("5");
    expect(ev('IMAGE("https://example.com/a.png")')).toBe("#VALUE!");
  });
});

describe("FILTERXML", () => {
  it("returns one value, a column of matches or #VALUE!", () => {
    const x = '"<r><a>1</a><a>2</a><b>x</b></r>"';
    expect(ev(`FILTERXML(${x},"//b")`)).toBe("x");
    expect(spill(`TRANSPOSE(TRANSPOSE(FILTERXML(${x},"//a")))`, 2, 1)).toEqual([["1"], ["2"]]);
    expect(ev(`FILTERXML(${x},"//a")+1`)).toBe("2");
    expect(ev(`FILTERXML(${x},"count(//a)")`)).toBe("2");
    expect(ev(`FILTERXML(${x},"//c")`)).toBe("#VALUE!");
    expect(ev('FILTERXML("<r>","//r")')).toBe("#VALUE!");
  });
});

describe("database functions", () => {
  // Microsoft's DAVERAGE / DSUM sample: an orchard table and a criteria range.
  const DB = [
    "Tree,Height,Age,Yield,Profit,Height",
    "Apple,>10,,,,<16",
    "Pear,,,,,",
    "Tree,Height,Age,Yield,Profit,",
    "Apple,18,20,14,105,",
    "Pear,12,12,10,96,",
    "Cherry,13,14,9,105,",
    "Apple,14,15,10,75,",
    "Pear,9,8,8,76.8,",
    "Apple,8,9,6,45,",
  ].join("\n") + "\n";
  const D = "A4:E10", C = "A1:F3";
  it("follows Microsoft's examples", () => {
    expect(ev(`DCOUNT(${D},"Age",A1:F2)`, DB)).toBe("1");
    expect(ev(`DCOUNTA(${D},"Profit",A1:F2)`, DB)).toBe("1");
    expect(ev(`DMAX(${D},"Profit",${C})`, DB)).toBe("96");
    expect(ev(`DMIN(${D},"Profit",A1:F2)`, DB)).toBe("75");
    expect(ev(`DSUM(${D},"Profit",A1:A2)`, DB)).toBe("225");
    expect(ev(`DSUM(${D},"Profit",${C})`, DB)).toBe("247.8");
    expect(ev(`DPRODUCT(${D},"Yield",A1:F2)`, DB)).toBe("10");
    expect(num(`DAVERAGE(${D},"Yield",A1:B2)`, DB)).toBeCloseTo(12, 9);
    expect(num(`DAVERAGE(${D},3,${D})`, DB)).toBeCloseTo(13, 9);
    expect(num(`DSTDEV(${D},"Yield",A1:A3)`, DB)).toBeCloseTo(2.96647939483827, 9);
    expect(num(`DSTDEVP(${D},"Yield",A1:A3)`, DB)).toBeCloseTo(2.65329983228432, 9);
    expect(num(`DVAR(${D},"Yield",A1:A3)`, DB)).toBeCloseTo(8.8, 9);
    expect(num(`DVARP(${D},"Yield",A1:A3)`, DB)).toBeCloseTo(7.04, 9);
    expect(ev(`DGET(${D},"Yield",${C})`, DB)).toBe("#NUM!");
    expect(ev(`DGET(${D},"Yield",A1:F2)`, DB)).toBe("10");
    expect(ev(`DSUM(${D},"Nope",${C})`, DB)).toBe("#VALUE!");
  });
});

describe("DGET and TREND on Apache POI's Excel answers", () => {
  const DB = "Index,Value\na,x\nb,\nc,\" \"\nIndex,Value\nb,\" \"\nIndex,Value\nb,\n";
  it("selects nothing with a space criterion or an empty result", () => {
    expect(ev('DGET(A1:B4,"Index",A5:B6)', DB)).toBe("#VALUE!");
    expect(ev('DGET(A1:B4,"Value",A7:A8)', DB)).toBe("#VALUE!");
    expect(ev('DGET(A1:B4,"Index",A7:A8)', DB)).toBe("b");
  });
  it("answers TREND with no known y values with #VALUE!", () => {
    expect(ev("TREND(,A1:A3)", "1\n2\n3\n")).toBe("#VALUE!");
  });
  it("shows the first value of a computed array in a legacy cell, not the one on its row", () => {
    const wb = readCsv("1,2\n2,4\n3,6\n4,8\n");
    const s = wb.sheets[0]!;
    s.cells.set("3:5", { row: 3, col: 5, value: "", kind: "blank", formula: "TREND(B1:B4,A1:A4,A1:A4)", implicit: true } as never);
    s.maxCol = Math.max(s.maxCol, 5);
    recalc(wb);
    expect(Number(getCell(s, 3, 5)?.value)).toBeCloseTo(2, 9);
  });
});

describe("service functions", () => {
  it("return the error Excel shows without their server", () => {
    expect(ev('WEBSERVICE("http://example.com")')).toBe("#VALUE!");
    expect(ev('RTD("x","","y")')).toBe("#N/A");
    expect(ev('STOCKHISTORY("MSFT",1)')).toBe("#N/A");
  });
});
