import { describe, expect, it } from "vitest";
import { readCsv } from "../adapters/csv/read";
import { getCell } from "./model";
import { recalc } from "./recalc";

// Expected values from a headless LibreOffice run of the same formulas in an .ods.
function odsEv(formula: string): string {
  const wb = readCsv("1,2\n3,4\n");
  (wb as { kind: string }).kind = "ods";
  const s = wb.sheets[0]!;
  s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula } as never);
  s.maxRow = 9; s.maxCol = 9;
  recalc(wb);
  return getCell(s, 9, 9)?.value ?? "";
}

describe("LibreOffice date functions", () => {
  it("counts days, weeks, months and years", () => {
    expect(odsEv("ORG.OPENOFFICE.DAYSINMONTH(DATE(2024,2,10))")).toBe("29");
    expect(odsEv("ORG.OPENOFFICE.DAYSINYEAR(DATE(2023,5,1))")).toBe("365");
    expect(odsEv("ORG.OPENOFFICE.ISLEAPYEAR(DATE(1900,5,1))")).toBe("0");
    expect(odsEv("ORG.OPENOFFICE.WEEKSINYEAR(DATE(2020,5,1))")).toBe("53");
    expect(odsEv("ORG.OPENOFFICE.WEEKSINYEAR(DATE(2021,5,1))")).toBe("52");
    expect(odsEv("ORG.OPENOFFICE.EASTERSUNDAY(2024)")).toBe("45382");
    expect(odsEv("ORG.OPENOFFICE.EASTERSUNDAY(19)")).toBe("43576");
    expect(odsEv("ORG.OPENOFFICE.MONTHS(DATE(2024,1,31),DATE(2024,2,29),0)")).toBe("0");
    expect(odsEv("ORG.OPENOFFICE.MONTHS(DATE(2024,1,15),DATE(2024,3,14),1)")).toBe("2");
    expect(odsEv("ORG.OPENOFFICE.MONTHS(DATE(2024,3,14),DATE(2024,1,15),0)")).toBe("-1");
    expect(odsEv("ORG.OPENOFFICE.YEARS(DATE(2020,2,29),DATE(2024,2,28),0)")).toBe("3");
    expect(odsEv("ORG.OPENOFFICE.YEARS(DATE(2020,2,29),DATE(2024,2,28),1)")).toBe("4");
    expect(odsEv("ORG.OPENOFFICE.WEEKS(DATE(2024,1,20),DATE(2024,1,1),0)")).toBe("-2");
    expect(odsEv("ORG.OPENOFFICE.WEEKS(DATE(2024,1,6),DATE(2024,1,8),1)")).toBe("1");
    expect(odsEv("ORG.LIBREOFFICE.WEEKNUM_OOO(DATE(2021,1,1),2)")).toBe("53");
    expect(odsEv("ORG.LIBREOFFICE.WEEKNUM_OOO(DATE(2024,1,1),1)")).toBe("1");
  });
});

describe("LibreOffice text, math and information functions", () => {
  it("matches LibreOffice", () => {
    expect(odsEv('ORG.OPENOFFICE.ROT13("Hello, World")')).toBe("Uryyb, Jbeyq");
    expect(odsEv("ORG.OPENOFFICE.ERRORTYPE(1/0)")).toBe("532");
    expect(odsEv("ORG.OPENOFFICE.ERRORTYPE(NA())")).toBe("32767");
    expect(odsEv("ORG.OPENOFFICE.ERRORTYPE(SQRT(-1))")).toBe("502");
    expect(odsEv("B(10,0.5,3)")).toBe("0.1171875");
    expect(odsEv("B(10,0.5,3,6)")).toBe("0.7734375");
    expect(Number(odsEv("SKEWP({1;2;3;10})"))).toBeCloseTo(1.01823376490863, 12);
    expect(odsEv("ORG.LIBREOFFICE.ROUNDSIG(123456,2)")).toBe("120000");
    expect(odsEv('ORG.LIBREOFFICE.REGEX("abcabc","b","X",2)')).toBe("abcaXc");
    expect(odsEv('ORG.LIBREOFFICE.REGEX("abcabc","b","X","g")')).toBe("aXcaXc");
    expect(odsEv('ORG.LIBREOFFICE.REGEX("abc","(b)(c)","$2$1")')).toBe("acb");
    expect(odsEv('ORG.LIBREOFFICE.REGEX("abc","z")')).toBe("#N/A");
    expect(odsEv("ORG.LIBREOFFICE.COLOR(1,2,3,4)")).toBe("67174915");
    expect(Number(odsEv('ORG.OPENOFFICE.CONVERT(100,"DEM","EUR")'))).toBeCloseTo(51.1291881196219, 10);
    expect(odsEv('ORG.OPENOFFICE.STYLE("Default")')).toBe("0");
    expect(odsEv("FORMULA(I9)")).toBe("=FORMULA(I9)");
    expect(odsEv("ISODD(-3)")).toBe("TRUE");
  });
  it("transforms a series with FOURIER", () => {
    const wb = readCsv("1\n2\n3\n4\n");
    const s = wb.sheets[0]!;
    s.cells.set("1:3", { row: 1, col: 3, value: "", kind: "blank", formula: "FOURIER(A1:A4,1)" } as never);
    s.maxCol = 4;
    recalc(wb);
    const at = (r: number, c: number) => Number(getCell(s, r, c)?.value);
    expect([at(1, 3), at(1, 4), at(2, 3), at(2, 4), at(3, 3)]).toEqual([10, 0, -2, 2, -2]);
  });
});
