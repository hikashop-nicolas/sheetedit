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
  });
  it("refuses text arguments that are not numbers", () => {
    expect(ev('AVERAGE("a","b")')).toBe("#VALUE!");
    expect(ev('SUM("a",1)')).toBe("#VALUE!");
    expect(ev('SUM("3",1)')).toBe("4");
    expect(ev("SUM(B1:B5)")).toBe("0");
    expect(ev('COUNT("a",1)')).toBe("1");
    expect(ev('VALUE("")')).toBe("#VALUE!");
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
});
