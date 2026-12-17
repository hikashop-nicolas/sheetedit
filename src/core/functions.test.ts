import { describe, expect, it } from "vitest";
import { readCsv } from "../adapters/csv/read";
import { getCell } from "./model";
import { recalc } from "./recalc";

// A1:A5 = 3,1,4,1,5 ; B1:B5 = a,b,c,b,a ; C1:C5 = 44000..44004
const DATA = "3,a,44000\n1,b,44001\n4,c,44002\n1,b,44003\n5,a,44004\n";

/** Evaluate one formula against DATA and return the anchor cell's value. */
function ev(formula: string, data = DATA): string {
  const wb = readCsv(data);
  const s = wb.sheets[0]!;
  s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula } as never);
  s.maxRow = Math.max(s.maxRow, 9); s.maxCol = Math.max(s.maxCol, 9);
  recalc(wb);
  return getCell(s, 9, 9)?.value ?? "";
}
const num = (f: string): number => Number(ev(f));

describe("statistics", () => {
  it("computes the A statistics: text in a reference counts as 0", () => {
    expect(ev("MAXA(B1:B5)")).toBe("0");
    expect(ev("MINA(A1:B5)")).toBe("0");
    expect(num("AVERAGEA(A1:B2)")).toBeCloseTo(1, 9); // (3+0+1+0)/4
    expect(num("VARA(A1:A5)")).toBeCloseTo(3.2, 9);
    expect(num("VARPA(A1:A5)")).toBeCloseTo(2.56, 9);
    expect(num("STDEVA(A1:A5)")).toBeCloseTo(1.7888543819998, 9);
    expect(num("STDEVPA(A1:A5)")).toBeCloseTo(1.6, 9);
    expect(ev('MAXA(2,TRUE,"3")')).toBe("3");
    expect(ev('MAXA(1,"x")')).toBe("#VALUE!");
    expect(ev("COUNT(A1,B1,A2)")).toBe("2");
  });

  it("computes the spread functions Excel-compatibly", () => {
    expect(ev("MEDIAN(A1:A5)")).toBe("3");
    expect(ev("MODE(A1:A5)")).toBe("1");
    expect(num("STDEV(A1:A5)")).toBeCloseTo(1.7888543819998, 9); // sample (n-1)
    expect(num("STDEV.P(A1:A5)")).toBeCloseTo(1.6, 9);
    expect(num("VAR(A1:A5)")).toBeCloseTo(3.2, 9);
    expect(num("VAR.P(A1:A5)")).toBeCloseTo(2.56, 9);
  });

  it("orders values for LARGE / SMALL / PERCENTILE / QUARTILE / RANK", () => {
    expect(ev("LARGE(A1:A5,1)")).toBe("5");
    expect(ev("LARGE(A1:A5,2)")).toBe("4");
    expect(ev("SMALL(A1:A5,1)")).toBe("1");
    expect(ev("PERCENTILE(A1:A5,0.5)")).toBe("3"); // = the median
    expect(ev("QUARTILE(A1:A5,1)")).toBe("1");
    expect(ev("RANK(4,A1:A5)")).toBe("2"); // only 5 is larger
    expect(ev("RANK(4,A1:A5,1)")).toBe("4"); // ascending
    expect(ev("COUNTBLANK(A1:A5)")).toBe("0");
  });

  it("SUBTOTAL and AGGREGATE select the aggregate by function number", () => {
    expect(ev("SUBTOTAL(9,A1:A5)")).toBe("14");  // SUM
    expect(ev("SUBTOTAL(1,A1:A5)")).toBe("2.8"); // AVERAGE
    expect(ev("SUBTOTAL(4,A1:A5)")).toBe("5");   // MAX
    expect(ev("SUBTOTAL(109,A1:A5)")).toBe("14"); // the 10x form
    expect(ev("AGGREGATE(9,0,A1:A5)")).toBe("14");
    expect(ev("AGGREGATE(14,0,A1:A5,1)")).toBe("5"); // LARGE
  });

  it("SUBTOTAL leaves out the subtotals inside its range, so a grand total does not count twice", () => {
    const wb = readCsv("1\n2\n\n4\n");
    const s = wb.sheets[0]!;
    s.cells.set("3:1", { row: 3, col: 1, value: "", kind: "blank", formula: "SUBTOTAL(9,A1:A2)" } as never);
    s.cells.set("5:1", { row: 5, col: 1, value: "", kind: "blank", formula: "SUBTOTAL(9,A1:A4)" } as never);
    s.maxRow = 5;
    recalc(wb);
    expect(getCell(s, 3, 1)?.value).toBe("3");
    expect(getCell(s, 5, 1)?.value).toBe("7");
  });

  it("COUNTIFS and SUMIFS run once per item of an array criterion", () => {
    expect(ev('SUM(COUNTIFS(B1:B5,{"a","b"}))')).toBe("4");
    expect(ev('SUM(SUMIFS(A1:A5,B1:B5,{"a","c"}))')).toBe("12");
  });
});

describe("multi-criteria aggregates", () => {
  it("sums / counts / averages over one and several criteria", () => {
    expect(ev('SUMIFS(A1:A5,A1:A5,">1")')).toBe("12");
    expect(ev('COUNTIFS(A1:A5,">1")')).toBe("3");
    expect(ev('AVERAGEIFS(A1:A5,A1:A5,">1")')).toBe("4");
    expect(ev('MAXIFS(A1:A5,A1:A5,">1")')).toBe("5");
    expect(ev('MINIFS(A1:A5,A1:A5,">1")')).toBe("3");
    // two criteria: rows where B is "b" AND A < 4  -> the two 1s
    expect(ev('SUMIFS(A1:A5,B1:B5,"b",A1:A5,"<4")')).toBe("2");
    expect(ev('COUNTIFS(B1:B5,"a")')).toBe("2");
  });

  it("supports wildcards and <> in criteria", () => {
    expect(ev('COUNTIFS(B1:B5,"<>a")')).toBe("3");
    expect(ev('COUNTIFS(B1:B5,"?")')).toBe("5"); // every value is one char
  });
});

describe("lookup", () => {
  it("MATCH exact / approximate, and the INDEX+MATCH idiom", () => {
    expect(ev("MATCH(4,A1:A5,0)")).toBe("3");
    expect(ev("INDEX(B1:B5,MATCH(4,A1:A5,0))")).toBe("c");
    expect(ev("MATCH(99,A1:A5,0)")).toBe("#N/A");
    expect(ev("MATCH(3,{1,2,3,4},1)")).toBe("3"); // ascending, largest <= 3
  });

  it("XLOOKUP / XMATCH, with the not-found fallback", () => {
    expect(ev("XLOOKUP(4,A1:A5,B1:B5)")).toBe("c");
    expect(ev('XLOOKUP(99,A1:A5,B1:B5,"none")')).toBe("none");
    expect(ev("XMATCH(4,A1:A5)")).toBe("3");
  });

  it("CHOOSE picks the nth argument (its args arrive context-shifted)", () => {
    expect(ev('CHOOSE(2,"a","b","c")')).toBe("b");
    expect(ev("CHOOSE(1,10,20)")).toBe("10");
    expect(ev('CHOOSE(9,"a")')).toBe("#VALUE!");
  });

  it("LOOKUP finds the last value <= the key", () => {
    expect(ev("LOOKUP(3,{1,2,3,4},{10,20,30,40})")).toBe("30");
    expect(ev("LOOKUP(2.5,{1,2,3,4},{10,20,30,40})")).toBe("20");
  });
});

describe("text", () => {
  it("UPPER / SUBSTITUTE / TEXTJOIN / VALUE", () => {
    expect(ev('UPPER("abc")')).toBe("ABC");
    expect(ev('SUBSTITUTE("a-a-a","a","b")')).toBe("b-b-b");
    expect(ev('SUBSTITUTE("a-a-a","a","b",2)')).toBe("a-b-a"); // only the 2nd instance
    expect(ev('TEXTJOIN(",",TRUE,B1:B5)')).toBe("a,b,c,b,a");
    expect(ev('VALUE("1.5")')).toBe("1.5");
    expect(ev('VALUE("50%")')).toBe("0.5");
  });

  it("SEARCH is case-insensitive (unlike FIND) and honours wildcards", () => {
    expect(ev('SEARCH("B","abc")')).toBe("2");
    expect(ev('FIND("B","abc")')).toBe("#VALUE!"); // case-sensitive: not found
    expect(ev('SEARCH("b?","abc")')).toBe("2");
    expect(ev('SEARCH("z","abc")')).toBe("#VALUE!");
  });

  it("TEXTBEFORE / TEXTAFTER split around a delimiter", () => {
    expect(ev('TEXTBEFORE("a-b-c","-")')).toBe("a");
    expect(ev('TEXTAFTER("a-b-c","-")')).toBe("b-c");
    expect(ev('TEXTBEFORE("a-b-c","-",2)')).toBe("a-b");
    expect(ev('TEXTAFTER("a-b-c","-",-1)')).toBe("c"); // last instance
  });
});

describe("logical", () => {
  it("SWITCH matches a value or falls back to the default", () => {
    expect(ev('SWITCH(2,1,"one",2,"two","other")')).toBe("two");
    expect(ev('SWITCH(9,1,"one",2,"two","other")')).toBe("other");
    expect(ev('SWITCH(9,1,"one")')).toBe("#N/A");
  });
});

describe("financial", () => {
  it("annuities match Excel to 6 decimals", () => {
    expect(num("PMT(0.01,12,1000)")).toBeCloseTo(-88.848789, 6);
    expect(num("FV(0.01,12,-100)")).toBeCloseTo(1268.250301, 6);
    expect(num("PV(0.01,12,-100)")).toBeCloseTo(1125.507747, 6);
    expect(num("NPER(0.01,-100,1000)")).toBeCloseTo(10.588644, 5);
    expect(num("RATE(12,-100,1000)")).toBeCloseTo(0.029229, 5);
    expect(num("IPMT(0.01,1,12,1000)")).toBeCloseTo(-10, 9);
    expect(num("PPMT(0.01,1,12,1000)")).toBeCloseTo(-78.848789, 6);
    expect(num("PMT(0,12,1200)")).toBeCloseTo(-100, 9); // zero-rate branch
  });

  it("cash flows: NPV / IRR / XNPV", () => {
    expect(num("NPV(0.1,A1:A5)")).toBeCloseTo(10.346598, 6);
    // -100 then three inflows of 40: NPV(r)=0 at r ~ 9.701%
    expect(num("IRR({-100,40,40,40})")).toBeCloseTo(0.09701, 5);
    expect(ev("IRR(A1:A5)")).toBe("#NUM!"); // no sign change -> no solution
    expect(num("XNPV(0.1,A1:A5,C1:C5)")).toBeCloseTo(13.991648, 5);
  });

  it("depreciation: SLN / SYD / DDB / DB", () => {
    expect(ev("SLN(1000,100,5)")).toBe("180");
    expect(ev("SYD(1000,100,5,1)")).toBe("300");
    expect(ev("DDB(1000,100,5,1)")).toBe("400");
    expect(num("DB(1000,100,5,1)")).toBeCloseTo(369, 6);
  });
});

describe("modern array functions spill", () => {
  it("TAKE / DROP slice from either end", () => {
    const wb = readCsv(DATA);
    const s = wb.sheets[0]!;
    s.cells.set("1:5", { row: 1, col: 5, value: "", kind: "blank", formula: "TAKE(A1:A5,2)" } as never);
    s.maxRow = 5; s.maxCol = 5;
    recalc(wb);
    expect(getCell(s, 1, 5)?.value).toBe("3");
    expect(getCell(s, 2, 5)?.value).toBe("1");
    expect(getCell(s, 3, 5)?.value ?? "").toBe(""); // only 2 rows spilled
  });

  it("VSTACK stacks vertically and HSTACK horizontally", () => {
    const wb = readCsv("1,2\n3,4\n");
    const s = wb.sheets[0]!;
    s.cells.set("1:5", { row: 1, col: 5, value: "", kind: "blank", formula: "VSTACK(A1:B1,A2:B2)" } as never);
    s.maxRow = 5; s.maxCol = 6;
    recalc(wb);
    expect(getCell(s, 1, 5)?.value).toBe("1");
    expect(getCell(s, 1, 6)?.value).toBe("2");
    expect(getCell(s, 2, 5)?.value).toBe("3");
    expect(getCell(s, 2, 6)?.value).toBe("4");
  });

  it("SORTBY orders rows by a key column", () => {
    const wb = readCsv(DATA);
    const s = wb.sheets[0]!;
    s.cells.set("1:5", { row: 1, col: 5, value: "", kind: "blank", formula: "SORTBY(A1:A5,B1:B5)" } as never);
    s.maxRow = 5; s.maxCol = 5;
    recalc(wb);
    // keys a,b,c,b,a -> rows for a (3,5), then b (1,1), then c (4)
    expect([1, 2, 3, 4, 5].map((r) => getCell(s, r, 5)?.value)).toEqual(["3", "5", "1", "1", "4"]);
  });

  it("TOCOL flattens and WRAPROWS reshapes", () => {
    const wb = readCsv("1,2\n3,4\n");
    const s = wb.sheets[0]!;
    s.cells.set("1:5", { row: 1, col: 5, value: "", kind: "blank", formula: "TOCOL(A1:B2)" } as never);
    s.maxRow = 6; s.maxCol = 6;
    recalc(wb);
    expect([1, 2, 3, 4].map((r) => getCell(s, r, 5)?.value)).toEqual(["1", "2", "3", "4"]);
  });
});

describe("text and dates as Excel reads them", () => {
  it("takes a two-digit year from 30 as 19xx and below as 20xx", () => {
    expect(ev('DATEVALUE("1/1/30")')).toBe("10959");
    expect(ev('DATEVALUE("1/1/29")')).toBe("47119");
  });
  it("formats booleans and text with TEXT as they are", () => {
    expect(ev('TEXT(TRUE,"0.00")')).toBe("TRUE");
    expect(ev('TEXT("jello","-@-@-")')).toBe("-jello-jello-");
    expect(ev('TEXT("hi",";;;@")')).toBe("hi");
    expect(ev('TEXT("12","0.00")')).toBe("12.00");
    expect(ev('TEXT(1/0,"0")')).toBe("#DIV/0!");
  });
  it("counts ISO weeks from Monday", () => {
    expect(ev("ISOWEEKNUM(45298)")).toBe("1"); // Sunday 2024-01-07
    expect(ev("ISOWEEKNUM(45299)")).toBe("2"); // Monday 2024-01-08
    expect(ev("ISOWEEKNUM(45657)")).toBe("1"); // Tuesday 2024-12-31
    expect(ev("ISOWEEKNUM(44197)")).toBe("53"); // Friday 2021-01-01
    expect(ev("ISOWEEKNUM(1)")).toBe("52");
  });
  it("rounds up and down the 15-digit value", () => {
    expect(ev("ROUNDUP(4158000*1.0000000000000001,-1)")).toBe("4158000");
    expect(ev("ROUNDUP(0.1+0.2,1)")).toBe("0.3");
    expect(ev("ROUNDUP(-2.31,1)")).toBe("-2.4");
    expect(ev("ROUNDDOWN(-2.39,1)")).toBe("-2.3");
    expect(ev("ROUNDUP(1234,-2)")).toBe("1300");
    expect(ev('ROUNDUP("a",1)')).toBe("#VALUE!");
  });
  it("truncates, trims and divides as Excel does", () => {
    expect(ev("TRUNC(1.239,2)")).toBe("1.23");
    expect(ev("TRUNC(-1.239,1)")).toBe("-1.2");
    expect(ev("TRUNC(1234,-2)")).toBe("1200");
    expect(ev('TRIM("  hello    world  ")')).toBe("hello world");
    expect(ev("GCD(A1:A3)")).toBe("1");
    expect(ev("GCD(12,8)")).toBe("4");
    expect(ev("LCM(4,6)")).toBe("12");
    expect(ev("QUOTIENT(3,0)")).toBe("#DIV/0!");
    expect(ev("FLOOR(1,0)")).toBe("#DIV/0!");
    expect(ev("FLOOR(-2.5,2)")).toBe("-4");
    expect(ev("FLOOR(-11,-2)")).toBe("-10");
    expect(ev("DEC2HEX(549755813888)")).toBe("#NUM!");
    expect(ev('REPT("*",9.99)')).toBe("*********");
    expect(ev('REPT("ab",-1)')).toBe("#VALUE!");
  });
  it("counts blanks with an empty COUNTIF criterion", () => {
    expect(ev('COUNTIF(A1:A8,"")')).toBe("3");
    expect(ev('COUNTIF(A1:A8,"<>")')).toBe("5");
    expect(ev("COUNTIF(A1:A5,1)")).toBe("2");
  });
  it("reads dates in Excel's 1900 calendar", () => {
    expect(ev("DAY(0)")).toBe("0");
    expect(ev("MONTH(0)")).toBe("1");
    expect(ev("YEAR(0)")).toBe("1900");
    expect(ev("DAY(60)")).toBe("29");
    expect(ev("DAY(61)")).toBe("1");
    expect(ev("DATE(1900,1,22222)")).toBe("22222");
    expect(ev("DATE(2024,14,1)")).toBe("45689"); // 2025-02-01
    expect(ev("WEEKNUM(DATE(2009,11,2),1)")).toBe("45");
    expect(ev("WEEKNUM(DATE(1995,1,1),2)")).toBe("1");
    expect(ev("WEEKNUM(DATE(2024,1,7))")).toBe("2");
    expect(ev("WEEKNUM(DATE(2024,1,6))")).toBe("1");
    expect(ev("WEEKNUM(DATE(2021,1,1),21)")).toBe("53");
  });
  it("resolves names spelled like column letters", () => {
    const named = (formula: string, names: [string, string][]): string => {
      const wb = readCsv("3,4\n5,6\n");
      const s = wb.sheets[0]!;
      wb.definedNames = new Map(names);
      s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula } as never);
      s.maxRow = 9; s.maxCol = 9;
      recalc(wb);
      return getCell(s, 9, 9)?.value ?? "";
    };
    expect(named("ATT/10", [["ATT", "Sheet1!$A$1"]])).toBe("0.3");
    expect(named("SUM(A)", [["A", "Sheet1!$A$1:$B$1"]])).toBe("7");
    expect(named("COUNT(b)+SUM(A:A)", [["B", "Sheet1!$A$2:$B$2"]])).toBe("10");
    expect(named('IF("ATT"="ATT",$A$1,0)', [["ATT", "Sheet1!$B$2"]])).toBe("3");
  });
  it("matches SUMIF and COUNTIF criteria as Excel does", () => {
    const d = "x,1,2\ny,3,4\nPollan,5,6\npollan,7,8\n";
    expect(ev('SUMIF(A1:A4,"pollan",B1:B4)', d)).toBe("12"); // case-insensitive
    expect(ev('SUMIF(A1:B4,"x",B1)', d)).toBe("1"); // the sum range takes the criteria shape
    expect(ev('AVERAGEIF(A1:A4,"z",C1:C4)', d)).toBe("#DIV/0!");
    expect(ev('COUNTIF(A1:C4,"<3")', d)).toBe("2"); // numbers only
    expect(ev('COUNTIF(A1:C4,"<y")', d)).toBe("3"); // text only
    expect(ev('COUNTIF(A1:C6,"<>x")', d)).toBe("17");
  });
  it("looks up as Excel does", () => {
    const d = "x,1,2\ny,3,4\nx,5,6\n";
    expect(ev("VLOOKUP(10,B1:C3,2,1)", d)).toBe("6"); // past the last key: the last row
    expect(ev('VLOOKUP("Y",A1:C3,3,FALSE)', d)).toBe("4"); // any case
    expect(ev("VLOOKUP(0,B1:C3,2)", d)).toBe("#N/A");
    expect(ev("VLOOKUP(1,B1:C3,5,0)", d)).toBe("#REF!");
    expect(ev("VLOOKUP(3,A1:C3,2)", d)).toBe("#N/A"); // numbers are not looked up among text
    expect(ev("HLOOKUP(10,B1:C1,1,TRUE)", d)).toBe("2");
    expect(ev("MATCH(4,{5,3,1},-1)", d)).toBe("1");
  });
  it("knows Excel's pre-2010 statistics names", () => {
    const close = (f: string, v: number): void => expect(num(f)).toBeCloseTo(v, 5);
    close("NORMSDIST(0)", 0.5); close("NORMSINV(0.975)", 1.959964); close("NORMDIST(1,0,1,TRUE)", 0.841345);
    close("CHIDIST(3.84,1)", 0.050043); close("CHIINV(0.05,1)", 3.841459); close("TDIST(2,10,2)", 0.073388);
    close("TDIST(2,10,1)", 0.036694); close("TINV(0.05,10)", 2.228139); close("FDIST(3,2,10)", 0.095367);
    close("BINOMDIST(3,10,0.5,FALSE)", 0.117188); close("CRITBINOM(10,0.5,0.5)", 5); close("POISSON(2,3,TRUE)", 0.423190);
    close("EXPONDIST(1,1,TRUE)", 0.632121); close("HYPGEOMDIST(1,4,8,20)", 0.363261); close("LOGNORMDIST(4,3.5,1.2)", 0.039084);
    close("NEGBINOMDIST(10,5,0.25)", 0.055049); close("BETADIST(2,8,10,1,3)", 0.685470); close("WEIBULL(105,20,100,TRUE)", 0.929581);
    close("CONFIDENCE(0.05,2.5,50)", 0.692952); close("COVAR(A1:A5,C1:C5)", 0.8); close("PERCENTRANK(A1:A5,3)", 0.5);
    expect(ev("TDIST(-1,10,2)")).toBe("#NUM!");
    close("PERCENTRANK.INC(A1:A5,2)", 0.25); close("PERCENTRANK.EXC(A1:A5,4)", 0.666); close("PERCENTRANK(A1:A5,5,2)", 1);
    expect(ev("PERCENTRANK(A1:A5,9)")).toBe("#N/A");
  });

  it("applies operators and IF element by element", () => {
    const d = "x,1,2\ny,3,4\nx,5,6\n";
    expect(ev("SUMPRODUCT(--(B1:B3>2))", d)).toBe("2");
    expect(ev("SUMPRODUCT((B1:B3>2)*C1:C3)", d)).toBe("10");
    expect(ev('SUM((A1:A3="x")*B1:B3)', d)).toBe("6");
    expect(ev("SUMPRODUCT(--({1,3,5}=3))", d)).toBe("1");
    expect(ev("SUM(B1:B3*{1;2;3})", d)).toBe("22");
    expect(ev("OR(B2=B1:B3)", d)).toBe("TRUE");
    expect(ev('SUM(IF(A1:A3="x",B1:B3))', d)).toBe("6");
    expect(ev("MIN(IF(B1:B3>1,B1:B3))", d)).toBe("3");
    expect(ev('INDEX($B$1:$B$3,SMALL(IF($A$1:$A$3="x",ROW($A$1:$A$3)),2))', d)).toBe("5");
    expect(ev("SUM(ROW(A1:A3))", d)).toBe("6");
    expect(ev("SUMPRODUCT(CEILING.MATH(B1:B3,2))", d)).toBe("12"); // 2+4+6
  });
  it("refuses text arguments that are not numbers", () => {
    expect(ev('AVERAGE("a","b")')).toBe("#VALUE!");
    expect(ev('SUM("a",1)')).toBe("#VALUE!");
    expect(ev('SUM("3",1)')).toBe("4");
    expect(ev("SUM(B1:B5)")).toBe("0");
    expect(ev('COUNT("a",1)')).toBe("1");
    expect(ev('VALUE("")')).toBe("#VALUE!");
  });
  it("answers edge cases as Excel does", () => {
    expect(ev('ISBLANK("")')).toBe("FALSE");
    expect(num("TIME(27,0,0)")).toBeCloseTo(0.125, 12);
    expect(ev("TIME(-1,0,0)")).toBe("#NUM!");
    expect(ev("LN(-1)")).toBe("#NUM!");
    expect(ev("LOG(8,1)")).toBe("#DIV/0!");
    expect(ev('REPLACE("abc",0,1,"x")')).toBe("#VALUE!");
    expect(ev("PRODUCT(B1:B5)")).toBe("0");
    expect(ev("ADDRESS(2,3)")).toBe("$C$2");
    expect(num("CUMIPMT(0.055/12,24,5000,4,6,1)")).toBeCloseTo(-57.5412415342, 8);
    expect(num("T.INV.2T(0.05,10)")).toBeCloseTo(2.228138852, 8);
    expect(num("BETA.INV(0.5,8,8)")).toBeCloseTo(0.5, 9);
  });
  it("reads a blank cell argument as 0, empty text or FALSE", () => {
    // H1 is empty. The engine passed it on as an object: LEN(H1) was 15, "[object Object]".
    expect(ev('CONCATENATE("a",H1,"b")')).toBe("ab");
    expect(ev("LEN(H1)")).toBe("0");
    expect(ev('EXACT(H1,"")')).toBe("TRUE");
    expect(ev("ROUND(H1,0)")).toBe("0");
    expect(ev("ROUND(2.5,H1)")).toBe("3");
    expect(ev("NOT(H1)")).toBe("TRUE");
    expect(ev("FACT(H1)")).toBe("1");
  });
  it("reads time parts to the nearest second", () => {
    expect(ev("MINUTE(39066.7763888878)")).toBe("38"); // 18:37:59.9999
    expect(ev("HOUR(0.99999999)")).toBe("0");
    expect(ev("SECOND(TIME(1,2,3))")).toBe("3");
    expect(ev('MINUTE("12:45")')).toBe("45");
    expect(ev("HOUR(-1)")).toBe("#NUM!");
  });
  it("formats with FIXED", () => {
    expect(ev("FIXED(12,0)")).toBe("12");
    expect(ev("FIXED(12)")).toBe("12.00");
    expect(ev("FIXED(1234.567,1)")).toBe("1,234.6");
    expect(ev("FIXED(1234.567,-2)")).toBe("1,200");
    expect(ev("FIXED(-1234.5,0,TRUE)")).toBe("-1235");
    expect(ev('FIXED("x")')).toBe("#VALUE!");
  });
  it("indexes one row by column and refuses negative positions", () => {
    expect(ev("INDEX(A1:C1,2)")).toBe("a");
    expect(ev("INDEX({1,2,3},3)")).toBe("3");
    expect(ev("INDEX(A1:C1,,2)")).toBe("a");
    expect(ev("INDEX(A1:C5,-1,1)")).toBe("#VALUE!");
    expect(ev("INDEX(A1:A5,3)")).toBe("4");
  });
  it("shows numbers to Excel's 15 significant digits", () => {
    expect(ev('TEXT(0.123456789012345678,"0.000000000000000000")')).toBe("0.123456789012346000");
    expect(ev('TEXT(2^53+1,"0")')).toBe("9007199254740990");
    expect(ev('TEXT(5,"[<=10]0.0;0")')).toBe("5.0");
    expect(ev('TEXT(50,"[<=10]0.0;0")')).toBe("50");
  });
});

describe("error cells", () => {
  /** H1 holds an error (a formula's or a typed one); evaluate a formula that reads it. */
  function withErr(formula: string, err: { formula?: string; value?: string }): string {
    const wb = readCsv(DATA);
    const s = wb.sheets[0]!;
    s.cells.set("1:8", { row: 1, col: 8, value: err.value ?? "", kind: err.value ? "e" : "blank", formula: err.formula } as never);
    s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula } as never);
    s.maxRow = 9; s.maxCol = 9;
    recalc(wb);
    return getCell(s, 9, 9)?.value ?? "";
  }
  it("pass the error itself to the formulas that read them", () => {
    for (const e of [{ formula: "1/0" }, { value: "#DIV/0!" }]) {
      expect(withErr("ISERROR(H1)", e)).toBe("TRUE");
      expect(withErr("IFERROR(H1,5)", e)).toBe("5");
      expect(withErr("H1+1", e)).toBe("#DIV/0!");
      expect(withErr("SUM(H1:H2)", e)).toBe("#DIV/0!");
      expect(withErr("ISNA(H1)", e)).toBe("FALSE");
    }
    expect(withErr("IFNA(H1,7)", { value: "#N/A" })).toBe("7");
    expect(withErr('VALUE("")', {})).toBe("#VALUE!");
  });
  it("count around errors and pass the rest on", () => {
    expect(withErr("COUNT(H1:H2,A1:A5)", { value: "#DIV/0!" })).toBe("5");
    expect(withErr("COUNTA(H1:H2)", { value: "#DIV/0!" })).toBe("1");
    expect(withErr("PRODUCT(H1,2)", { value: "#N/A" })).toBe("#N/A");
    expect(withErr("MEDIAN(H1,2)", { value: "#NUM!" })).toBe("#NUM!");
    expect(withErr('COUNTIF(#REF!,"a")', {})).toBe("#REF!");
    expect(withErr('SUMIFS(#N/A,A1:A5,">1")', {})).toBe("#N/A");
    expect(withErr('COUNTIF(A1:A5,">1")', {})).toBe("3");
  });
});

describe("legacy (implicit intersection) formulas", () => {
  /** A formula at I3 typed in pre-dynamic-array Excel: a range in a one-value place is its row 3 cell. */
  function legacy(formula: string): string {
    const wb = readCsv(DATA);
    const s = wb.sheets[0]!;
    s.cells.set("3:9", { row: 3, col: 9, value: "", kind: "blank", formula, implicit: true } as never);
    s.maxRow = 9; s.maxCol = 9;
    recalc(wb);
    return getCell(s, 3, 9)?.value ?? "";
  }
  it("read the cell on their own row and never spill", () => {
    expect(legacy("A1:A5*2")).toBe("8");
    expect(legacy('IF(B1:B5="c",C1:C5,0)')).toBe("44002");
    expect(legacy("A:A+1")).toBe("5");
    expect(legacy("SUM(A1:A5)")).toBe("14");
    expect(legacy("SUMPRODUCT((A1:A5>2)*1)")).toBe("3");
    expect(legacy("A6:A9")).toBe("#VALUE!");
  });
});

describe("Excel's finer points", () => {
  it("turns signs into numbers and unknown names into #NAME?", () => {
    expect(ev("--TRUE")).toBe("1");
    expect(ev("+TRUE")).toBe("TRUE");
    expect(ev('ISNUMBER(--"3")')).toBe("TRUE");
    expect(ev('--"x"')).toBe("#VALUE!");
    expect(ev("SUM(--(A1:A5>2))")).toBe("3");
    expect(ev("foo")).toBe("#NAME?");
    expect(ev("SUM(a)")).toBe("#NAME?");
    expect(ev("IFNA(#N/A,1)")).toBe("1");
  });
  it("reads an empty first argument of AND, OR and IF as FALSE", () => {
    expect(ev("AND(,TRUE)")).toBe("FALSE");
    expect(ev("OR(,TRUE)")).toBe("TRUE");
    expect(ev("AND(TRUE,)")).toBe("FALSE");
    expect(ev("IF(,1,2)")).toBe("2");
  });
  it("shows General when no format condition holds", () => {
    expect(ev('TEXT(10,"[<10]#"" Wow""")')).toBe("10");
    expect(ev('TEXT(5,"[<10]#"" Wow""")')).toBe("5 Wow");
    expect(ev('TEXT(3,"[>5]0;[<0]-0")')).toBe("3");
  });
  it("refuses one index into a reference several rows and columns wide", () => {
    expect(ev("INDEX(A1:C5,2)")).toBe("#REF!");
    expect(ev("INDEX(A1:C5,2,1)")).toBe("1");
  });
  it("matches COUNTIF criteria by type, as Excel does", () => {
    const wb = readCsv("x\n");
    const s = wb.sheets[0]!;
    const put = (row: number, col: number, value: string, kind: string) => s.cells.set(`${row}:${col}`, { row, col, value, kind } as never);
    const count = (crit: string, value: string, kind: string): string => {
      put(1, 2, value, kind);
      s.cells.set("1:3", { row: 1, col: 3, value: "", kind: "blank", formula: `COUNTIF(B1,${crit})` } as never);
      s.maxRow = 1; s.maxCol = 3;
      recalc(wb);
      return getCell(s, 1, 3)?.value ?? "";
    };
    expect(count("1", "1", "s")).toBe("1"); // a number matches text spelling it
    expect(count('"="', "", "s")).toBe("0"); // "=" is blank cells only
    expect(count('"<>"', "", "s")).toBe("1"); // empty text is not blank
    expect(count('""', "", "s")).toBe("1");
    expect(count('"A~?B"', "A?B", "s")).toBe("1"); // ~ escapes a wildcard
    expect(count('"A~?B"', "AxB", "s")).toBe("0");
    expect(count('"1*2"', "12342", "n")).toBe("0"); // wildcards match text only
    expect(count('"*"', "5", "n")).toBe("0");
    expect(count('"TRUE"', "TRUE", "s")).toBe("0"); // TRUE means the boolean
    expect(count('"TRUE"', "TRUE", "b")).toBe("1");
  });
});

describe("approximate lookups", () => {
  it("search as Excel does, which shows on unsorted data", () => {
    const keys = [33, 33, 33, 33, 33, 33, 5, 33, 100, 33];
    const d = keys.map((k, i) => `${k},r${i}`).join("\n") + "\n";
    expect(ev("VLOOKUP(33,A1:B10,2,TRUE)", d)).toBe("r5");
    expect(ev("VLOOKUP(40,A1:B10,2)", d)).toBe("r7");
    expect(ev("MATCH(33,A1:A10,1)", d)).toBe("6");
  });
  it("read MATCH wildcards and VLOOKUP's odd arguments as Excel does", () => {
    const d = "Albert,1\nCharles,2\nEd,3\nGreg,4\nIan,5\nCedric,6\n";
    expect(ev('MATCH("G?eg",A1:A6,1)', d)).toBe("4");
    expect(ev('MATCH("*Ian*",A1:A6,-1)', d)).toBe("5");
    expect(ev('VLOOKUP("Ed",A1:B6,"x",FALSE)', d)).toBe("#REF!");
    expect(ev('VLOOKUP("Ed",A1:B6,2,"TRUE")', d)).toBe("#VALUE!");
    expect(ev('VLOOKUP("Ed",A1:B6,"x",NA())', d)).toBe("#N/A");
    expect(ev('VLOOKUP("Ed",A1:B6,2,)', d)).toBe("3");
    expect(ev("VLOOKUP(H1,A1:B6,2,FALSE)", d)).toBe("#N/A"); // a blank lookup value
  });
});

describe("Excel's errors and odd arguments", () => {
  const d = "3,a\n1,b\n";
  it("give real error values that ISERROR sees", () => {
    expect(ev("(-1)^0.5", d)).toBe("#NUM!");
    expect(ev("0^-1", d)).toBe("#DIV/0!");
    expect(ev("POWER(-1,0.5)", d)).toBe("#NUM!");
    expect(ev('ISERROR(--"x")', d)).toBe("TRUE");
    expect(ev('ISERROR(ABS("x"))', d)).toBe("TRUE");
    expect(ev('ISERROR(IF("x",1,2))', d)).toBe("TRUE");
    expect(ev("ISNA(SUM({1,2}+{1,2,3}))", d)).toBe("TRUE");
  });
  it("truncate digit and length counts", () => {
    expect(ev("ROUND(1.00001,1.1)", d)).toBe("1");
    expect(ev("ROUNDUP(1.21,1.9)", d)).toBe("1.3");
    expect(ev('RIGHT("abcde","2.99")', d)).toBe("de");
    expect(ev('MID("abcdef",2.9,2.9)', d)).toBe("bc");
  });
  it("read blanks, text and booleans as Excel does", () => {
    expect(ev("LN(H1)", d)).toBe("#NUM!");
    expect(ev('DATE("x",1,1)', d)).toBe("#VALUE!");
    expect(ev('DATEVALUE("01Janeiro")', d)).toBe("#VALUE!"); // English month names only
    expect(ev('DATEVALUE("1-Jan-2001")', d)).toBe("36892");
    expect(ev('DATEVALUE("January 1, 2001")', d)).toBe("36892");
    expect(ev('DATEVALUE("31 Feb 2001")', d)).toBe("#VALUE!");
    expect(ev('YEAR(DATEVALUE("1 Jan"))', d)).toBe(String(new Date().getFullYear()));
    expect(ev('COUNTA(2,"A","",#REF!,#DIV/0!)', d)).toBe("5");
    expect(ev('MODE(1,"1",2,3)', d)).toBe("#N/A");
    expect(ev('CONCAT({TRUE,FALSE},"x")', d)).toBe("TRUEFALSEx");
    expect(ev('PERCENTILE(A1:A2,"AA")', d)).toBe("#VALUE!");
    expect(ev('RANK("x",A1:A2,0)', d)).toBe("#VALUE!");
    expect(ev("AVEDEV(B1:B2)", d)).toBe("#NUM!");
    expect(ev("SUMXMY2(B1:B2,A1:A2)", d)).toBe("#DIV/0!");
    expect(ev("SUMXMY2({1,2},{3,4})", d)).toBe("8");
    expect(ev('ADDRESS(2,3,3,TRUE,"[Book1]Sheet1")', d)).toBe("[Book1]Sheet1!$C2");
  });
});
