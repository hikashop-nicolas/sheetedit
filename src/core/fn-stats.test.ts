import { describe, expect, it } from "vitest";
import { readCsv } from "../adapters/csv/read";
import { getCell } from "./model";
import { recalc } from "./recalc";

/** Evaluate a formula at J20 over CSV data; returns the spilled grid of values. */
function grid(formula: string, data: string): string[][] {
  const wb = readCsv(data);
  const s = wb.sheets[0]!;
  s.cells.set("20:10", { row: 20, col: 10, value: "", kind: "blank", formula } as never);
  s.maxRow = Math.max(s.maxRow, 20); s.maxCol = Math.max(s.maxCol, 10);
  recalc(wb);
  const out: string[][] = [];
  for (let r = 20; getCell(s, r, 10)?.value !== undefined && (r === 20 || getCell(s, r, 10)?.spill); r++) {
    const row: string[] = [];
    for (let c = 10; getCell(s, r, c) && (c === 10 || getCell(s, r, c)?.spill); c++) row.push(getCell(s, r, c)!.value);
    out.push(row);
  }
  return out;
}
const ev = (f: string, data = "1\n"): string => grid(f, data)[0]![0]!;
const num = (f: string, data?: string): number => Number(ev(f, data));
const col = (...v: (number | string)[]) => v.join("\n") + "\n";
const cols = (...c: (number | string)[][]) => c[0]!.map((_, i) => c.map((x) => x[i] ?? "").join(",")).join("\n") + "\n";

describe("paired statistics", () => {
  const d = cols([2, 3, 9, 1, 8, 7, 5], [6, 5, 11, 7, 5, 4, 4]); // Microsoft's PEARSON/SLOPE/RSQ data
  it("matches the documented examples", () => {
    expect(num("PEARSON(A1:A7,B1:B7)", cols([9, 7, 5, 3, 1], [10, 6, 1, 5, 3]))).toBeCloseTo(0.699379, 6);
    expect(num("RSQ(A1:A7,B1:B7)", d)).toBeCloseTo(0.05795, 5);
    expect(num("SLOPE(A1:A7,B1:B7)", d)).toBeCloseTo(0.305556, 6);
    expect(num("INTERCEPT(A1:A5,B1:B5)", cols([2, 3, 9, 1, 8], [6, 5, 11, 7, 5]))).toBeCloseTo(0.0483871, 6);
    expect(num("STEYX(A1:A7,B1:B7)", d)).toBeCloseTo(3.305719, 6);
    expect(num("FORECAST(30,A1:A5,B1:B5)", cols([6, 7, 9, 15, 21], [20, 28, 31, 38, 40]))).toBeCloseTo(10.607253, 6);
    expect(num("CORREL(A1:A5,B1:B5)", cols([3, 2, 4, 5, 6], [9, 7, 12, 15, 17]))).toBeCloseTo(0.997054, 6);
  });
  it("skips text pairs, needs equal sizes and enough points", () => {
    expect(num("SLOPE(A1:A4,B1:B4)", cols([1, "x", 3, 5], [1, 2, 3, 5]))).toBeCloseTo(1, 12);
    expect(ev("SLOPE(A1:A3,B1:B2)", cols([1, 2, 3], [1, 2]))).toBe("#N/A");
    expect(ev("STEYX(A1:A2,B1:B2)", cols([1, 2], [1, 3]))).toBe("#DIV/0!");
    expect(ev("PEARSON(A1:A3,B1:B3)", cols([1, 1, 1], [1, 2, 3]))).toBe("#DIV/0!");
  });
});

describe("shape and order statistics", () => {
  it("SKEW, SKEW.P, TRIMMEAN", () => {
    const d = col(3, 4, 5, 2, 3, 4, 5, 6, 4, 7);
    expect(num("SKEW(A1:A10)", d)).toBeCloseTo(0.359543, 6);
    expect(num("SKEW.P(A1:A10)", d)).toBeCloseTo(0.303193, 6);
    expect(ev("SKEW(1,2)")).toBe("#DIV/0!");
    expect(num("TRIMMEAN(A1:A11,0.2)", col(4, 5, 6, 7, 2, 3, 4, 5, 1, 2, 3))).toBeCloseTo(3.777778, 6);
    expect(ev("TRIMMEAN(A1:A3,1)", col(1, 2, 3))).toBe("#NUM!");
  });
  it("PERCENTILE.EXC and QUARTILE.EXC", () => {
    const d = col(1, 2, 3, 6, 6, 6, 7, 8, 9);
    expect(num("PERCENTILE.EXC(A1:A9,0.25)", d)).toBe(2.5);
    expect(ev("PERCENTILE.EXC(A1:A9,0)", d)).toBe("#NUM!");
    expect(ev("PERCENTILE.EXC(A1:A9,0.01)", d)).toBe("#NUM!");
    expect(ev("PERCENTILE.EXC(A1:A9,2)", d)).toBe("#NUM!");
    const q = col(6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49);
    expect(num("QUARTILE.EXC(A1:A11,1)", q)).toBe(15);
    expect(num("QUARTILE.EXC(A1:A11,3)", q)).toBe(43);
    expect(ev("QUARTILE.EXC(A1:A11,4)", q)).toBe("#NUM!");
  });
  it("RANK.AVG and MODE.MULT", () => {
    expect(num("RANK.AVG(94,A1:A7)", col(89, 88, 92, 101, 94, 97, 95))).toBe(4);
    expect(num("RANK.AVG(2,A1:A4)", col(1, 2, 2, 3))).toBe(2.5);
    expect(num("RANK.AVG(2,A1:A4,1)", col(1, 2, 2, 3))).toBe(2.5);
    expect(ev("RANK.AVG(5,A1:A4)", col(1, 2, 2, 3))).toBe("#N/A");
    expect(grid("MODE.MULT(A1:A12)", col(1, 2, 3, 4, 3, 2, 1, 2, 3, 5, 6, 1))).toEqual([["1"], ["2"], ["3"]]);
    expect(ev("MODE.MULT(1,2,3)")).toBe("#N/A");
  });
  it("PERMUT, PERMUTATIONA, PROB", () => {
    expect(num("PERMUT(100,3)")).toBe(970200);
    expect(num("PERMUT(3,2)")).toBe(6);
    expect(ev("PERMUT(2,3)")).toBe("#NUM!");
    expect(num("PERMUTATIONA(3,2)")).toBe(9);
    expect(num("PERMUTATIONA(2,2)")).toBe(4);
    const d = cols([0, 1, 2, 3], [0.2, 0.3, 0.1, 0.4]);
    expect(num("PROB(A1:A4,B1:B4,2)", d)).toBeCloseTo(0.1, 12);
    expect(num("PROB(A1:A4,B1:B4,1,3)", d)).toBeCloseTo(0.8, 12);
    expect(ev("PROB(A1:A4,B1:B4,1,3)", cols([0, 1, 2, 3], [0.2, 0.3, 0.1, 0.3]))).toBe("#NUM!");
  });
});

describe("tests and error function", () => {
  it("T.TEST and Z.TEST", () => {
    const d = cols([3, 4, 5, 8, 9, 1, 2, 4, 5], [6, 19, 3, 2, 14, 4, 5, 17, 1]);
    expect(num("T.TEST(A1:A9,B1:B9,2,1)", d)).toBeCloseTo(0.196016, 6);
    expect(num("TTEST(A1:A9,B1:B9,2,1)", d)).toBeCloseTo(0.196016, 6);
    expect(num("T.TEST(A1:A9,B1:B9,2,2)", d)).toBeCloseTo(0.191995886760397, 12); // LibreOffice
    expect(num("T.TEST(A1:A9,B1:B9,1,3)", d)).toBeCloseTo(0.101146961684339, 12);
    expect(ev("T.TEST(A1:A9,B1:B9,3,1)", d)).toBe("#NUM!");
    const z = col(3, 6, 7, 8, 6, 5, 4, 2, 1, 9);
    expect(num("Z.TEST(A1:A10,4)", z)).toBeCloseTo(0.090574, 6);
    expect(num("ZTEST(A1:A10,6)", z)).toBeCloseTo(0.863043, 6);
  });
  it("ERF.PRECISE and ERFC.PRECISE", () => {
    expect(num("ERF.PRECISE(0.745)")).toBeCloseTo(0.70792892, 8);
    expect(num("ERF.PRECISE(1)")).toBeCloseTo(0.84270079, 8);
    expect(num("ERF.PRECISE(-1)")).toBeCloseTo(-0.84270079, 8);
    expect(num("ERFC.PRECISE(1)")).toBeCloseTo(0.15729921, 8);
    expect(num("ERFC.PRECISE(4)") / 1.541725790028e-8).toBeCloseTo(1, 10);
  });
});

describe("regression", () => {
  it("LINEST of one variable", () => {
    expect(grid("LINEST(A1:A4,B1:B4)", cols([1, 9, 5, 7], [0, 4, 2, 3])).map((r) => r.map(Number))).toEqual([[2, 1]]);
    const two = grid("LINEST(A1:A2,B1:B2,TRUE,TRUE)", cols([2, 5], [1, 3]));
    expect([two[1]![0], two[2]![1], two[3]![0], two[3]![1]]).toEqual(["0", "0", "#NUM!", "0"]);
    expect(grid("LINEST(A1:A4,B1:B4,FALSE)", cols([1, 9, 5, 7], [0, 4, 2, 3]))[0]![1]).toBe("0");
  });
  it("LINEST multiple regression with statistics (Microsoft's office building example)", () => {
    const d = cols(
      [2310, 2333, 2356, 2379, 2402, 2425, 2448, 2471, 2494, 2517, 2540],
      [2, 2, 3, 3, 2, 4, 2, 2, 3, 4, 2],
      [2, 2, 1.5, 2, 3, 2, 1.5, 2, 3, 4, 3],
      [20, 12, 33, 43, 53, 23, 99, 34, 23, 55, 22],
      [142000, 144000, 151000, 150000, 139000, 169000, 126000, 142900, 163000, 169000, 149000],
    );
    const g = grid("LINEST(E1:E11,A1:D11,TRUE,TRUE)", d);
    const want = [
      [-234.2371645, 2553.21066, 12529.76817, 27.64138737, 52317.83051],
      [13.26801148, 530.6691519, 400.0668382, 5.429374042, 12237.3616],
      [0.996747993, 970.5784629], [459.7536742, 6], [1732393319, 5652135.316],
    ];
    want.forEach((r, i) => r.forEach((v, j) => expect(Number(g[i]![j]) / v).toBeCloseTo(1, 7)));
    expect(g[2]![2]).toBe("#N/A");
  });
  it("drops a collinear column with zero coefficient and error", () => {
    const g = grid("LINEST(C1:C5,A1:B5,TRUE,TRUE)", cols([1, 2, 3, 4, 5], [2, 4, 6, 8, 10], [3, 5, 8, 9, 12]));
    expect(g[0]![0]).toBe("0");
    expect(g[1]![0]).toBe("0");
    expect(Number(g[0]![1])).toBeCloseTo(2.2, 9);
    expect(Number(g[3]![1])).toBe(3);
  });
  it("LOGEST, TREND and GROWTH", () => {
    const d = cols([11, 12, 13, 14, 15, 16], [33100, 47300, 69000, 102000, 150000, 220000], [17, 18]);
    const g = grid("LOGEST(B1:B6,A1:A6,TRUE,TRUE)", d);
    const want = [[1.463275628, 495.3047702], [0.002633403, 0.035834282], [0.99980862, 0.011016315], [20896.8023, 4], [2.53601883, 0.000485437]];
    want.forEach((r, i) => r.forEach((v, j) => expect(Number(g[i]![j]) / v).toBeCloseTo(1, 5)));
    expect(grid("GROWTH(B1:B6,A1:A6)", d).map((r) => Number(r[0]))[0]).toBeCloseTo(32618.20377, 4);
    expect(grid("GROWTH(B1:B6,A1:A6,C1:C2)", d).map((r) => Number(r[0]))).toEqual([expect.closeTo(320196.7184, 3), expect.closeTo(468536.0542, 3)]);
    const t = cols([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], [133890, 135000, 135790, 137300, 138130, 139100, 139900, 141120, 141890, 143230, 144000, 145290], [13, 14, 15, 16, 17]);
    expect(grid("TREND(B1:B12,A1:A12,C1:C5)", t).map((r) => Math.round(Number(r[0])))).toEqual([146172, 147190, 148208, 149226, 150244]);
  });
  it("FREQUENCY counts in the bins' own order, numerically", () => {
    const d = cols([1, 5, 15, 25, 12, 100], [20, 10, 100]);
    expect(grid("FREQUENCY(A1:A6,B1:B3)", d).map((r) => r[0])).toEqual(["2", "2", "2", "0"]);
  });
  it("MINVERSE", () => {
    expect(grid("MINVERSE({4,-1;2,0})", "1\n").map((r) => r.map(Number))).toEqual([[0, 0.5], [-1, 2]]);
    const g = grid("MINVERSE({1,2,1;3,4,-1;0,2,0})", "1\n").map((r) => r.map(Number));
    [[0.25, 0.25, -0.75], [0, 0, 0.5], [0.75, -0.25, -0.25]].forEach((r, i) => r.forEach((v, j) => expect(g[i]![j]).toBeCloseTo(v, 12)));
    expect(ev("MINVERSE({1,2;2,4})")).toBe("#NUM!");
    expect(ev("MINVERSE({1,2,3;4,5,6})")).toBe("#VALUE!");
  });
});

describe("exponential smoothing forecasts", () => {
  // Three seasons of a period-4 pattern on a rising trend.
  const ys = [10, 14, 8, 12, 12, 16, 10, 14, 14, 18, 12, 16];
  const d = cols(ys.map((_, i) => i + 1), ys);
  it("detects the season and extends the pattern", () => {
    expect(num("FORECAST.ETS.SEASONALITY(B1:B12,A1:A12)", d)).toBe(4);
    expect(num("FORECAST.ETS(13,B1:B12,A1:A12)", d)).toBeCloseTo(16, 0);
    expect(num("FORECAST.ETS(14,B1:B12,A1:A12)", d)).toBeCloseTo(20, 0);
    expect(num("FORECAST.ETS.STAT(B1:B12,A1:A12,8)", d)).toBe(1);
    expect(num("FORECAST.ETS.CONFINT(13,B1:B12,A1:A12)", d)).toBeGreaterThanOrEqual(0);
  });
  it("continues a straight line without a season", () => {
    const l = cols([1, 2, 3, 4, 5, 6, 7, 8, 9, 10], [3, 5, 7, 9, 11, 13, 15, 17, 19, 21]);
    expect(num("FORECAST.ETS(12,B1:B10,A1:A10)", l)).toBeCloseTo(25, 9);
    expect(num("FORECAST.ETS(11.5,B1:B10,A1:A10,0)", l)).toBeCloseTo(24, 9);
    expect(num("FORECAST.ETS.SEASONALITY(B1:B10,A1:A10)", l)).toBe(1);
  });
  it("rejects a target before the end of the timeline and mismatched sizes", () => {
    expect(ev("FORECAST.ETS(5,B1:B12,A1:A12)", d)).toBe("#NUM!");
    expect(ev("FORECAST.ETS(13,B1:B12,A1:A11)", d)).toBe("#N/A");
  });
});

describe("FREQUENCY", () => {
  it("compares bins as numbers and keeps their order", () => {
    // Bins 10, 100, 20: a text sort would put 100 before 20.
    const data = cols([5, 15, 25, 150, 10, 99], [10, 100, 20]);
    expect(grid("FREQUENCY(A1:A6,B1:B3)", data).map((r) => r[0])).toEqual(["2", "2", "1", "1"]);
  });
});
