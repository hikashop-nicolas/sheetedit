import { describe, expect, it } from "vitest";
import { readCsv } from "../adapters/csv/read";
import { getCell } from "./model";
import { recalc } from "./recalc";

function ev(formula: string): string {
  const wb = readCsv("1\n");
  const s = wb.sheets[0]!;
  s.cells.set("9:9", { row: 9, col: 9, value: "", kind: "blank", formula } as never);
  s.maxRow = 9; s.maxCol = 9;
  recalc(wb);
  return getCell(s, 9, 9)?.value ?? "";
}
const num = (f: string): number => Number(ev(f));

// Expected values are the examples in Microsoft's function reference.
describe("coupon functions", () => {
  const args = "DATE(2011,1,25),DATE(2011,11,15),2,1";
  it("finds the coupon period around settlement", () => {
    expect(ev(`COUPDAYBS(${args})`)).toBe("71");
    expect(ev(`COUPDAYS(${args})`)).toBe("181");
    expect(ev(`COUPDAYSNC(${args})`)).toBe("110");
    expect(ev(`COUPNCD(${args})`)).toBe("40678");
    expect(ev(`COUPPCD(${args})`)).toBe("40497");
    expect(ev(`COUPNUM(${args})`)).toBe("2");
    expect(ev("COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,0)")).toBe("180");
  });
  it("rejects bad frequency, basis and order", () => {
    expect(ev("COUPNUM(DATE(2011,1,25),DATE(2011,11,15),3,1)")).toBe("#NUM!");
    expect(ev("COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,5)")).toBe("#NUM!");
    expect(ev("COUPNUM(DATE(2012,1,25),DATE(2011,11,15),2,1)")).toBe("#NUM!");
    expect(ev('COUPNUM("x",DATE(2011,11,15),2,1)')).toBe("#VALUE!");
    expect(ev('COUPNUM("2011-01-25",DATE(2011,11,15),2,1)')).toBe("2");
    expect(ev("COUPNUM(1/0,DATE(2011,11,15),2,1)")).toBe("#DIV/0!");
    expect(ev("PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,NA(),100,2)")).toBe("#N/A");
    expect(ev("COUPNUM(DATE(2011,1,25.9),DATE(2011,11,15),2.7)")).toBe("2");
  });
});

describe("bond prices and yields", () => {
  it("prices and yields a regular bond", () => {
    expect(num("PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)")).toBeCloseTo(94.63436, 5);
    expect(num("YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)")).toBeCloseTo(0.065, 6);
    expect(num("DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)")).toBeCloseTo(10.9191453, 6);
    expect(num("MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)")).toBeCloseTo(5.73567, 5);
  });
  it("handles discounted and at-maturity securities", () => {
    expect(num("DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,1)")).toBeCloseTo(0.052420213, 8);
    expect(num("PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)")).toBeCloseTo(99.79583333, 7);
    expect(num("YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)")).toBeCloseTo(0.052823, 6);
    expect(num("INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)")).toBeCloseTo(0.05768, 5);
    expect(num("RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)")).toBeCloseTo(1014584.654, 2);
    expect(num("PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)")).toBeCloseTo(99.98449888, 7);
    expect(num("YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)")).toBeCloseTo(0.060954, 6);
  });
  it("accrues interest", () => {
    expect(num("ACCRINT(39508,39691,39569,0.1,1000,2,0)")).toBeCloseTo(16.66666667, 7);
    expect(num("ACCRINT(DATE(2008,3,5),39691,39569,0.1,1000,2,0,FALSE)")).toBeCloseTo(15.55555556, 7);
    expect(num("ACCRINT(DATE(2008,4,5),39691,39569,0.1,1000,2,0,TRUE)")).toBeCloseTo(7.2222222, 6);
    expect(num("ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)")).toBeCloseTo(20.54794521, 7);
  });
  it("prices odd first and last periods", () => {
    expect(num("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)")).toBeCloseTo(113.597717, 5);
    expect(num("ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)")).toBeCloseTo(0.0772, 4);
    expect(num("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)")).toBeCloseTo(99.87829, 5);
    expect(num("ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)")).toBeCloseTo(0.045192, 6);
  });
  it("computes Treasury bill figures", () => {
    expect(num("TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)")).toBeCloseTo(0.094151, 6);
    expect(num("TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)")).toBeCloseTo(98.45, 9);
    expect(num("TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)")).toBeCloseTo(0.0914, 4);
    expect(ev("TBILLPRICE(DATE(2008,3,31),DATE(2009,6,1),0.09)")).toBe("#NUM!");
  });
});

describe("depreciation and other financial functions", () => {
  it("depreciates the French way", () => {
    expect(ev("AMORDEGRC(2400,39679,39813,300,1,0.15,1)")).toBe("776");
    expect(ev("AMORLINC(2400,39679,39813,300,1,0.15,1)")).toBe("360");
  });
  it("computes VDB", () => {
    expect(num("VDB(2400,300,10*365,0,1)")).toBeCloseTo(1.32, 2);
    expect(num("VDB(2400,300,10*12,0,1)")).toBeCloseTo(40, 9);
    expect(num("VDB(2400,300,10,0,1)")).toBeCloseTo(480, 9);
    expect(num("VDB(2400,300,10*12,6,18)")).toBeCloseTo(396.31, 2);
    expect(num("VDB(2400,300,10*12,6,18,1.5)")).toBeCloseTo(311.81, 2);
    expect(num("VDB(2400,300,10,0,0.875,1.5)")).toBeCloseTo(315, 9);
  });
  it("covers the small helpers", () => {
    expect(num("DOLLARDE(1.02,16)")).toBeCloseTo(1.125, 12);
    expect(num("DOLLARDE(1.1,32)")).toBeCloseTo(1.3125, 12);
    expect(num("DOLLARFR(1.125,16)")).toBeCloseTo(1.02, 12);
    expect(num("DOLLARFR(1.125,32)")).toBeCloseTo(1.04, 12);
    expect(ev("DOLLARDE(1.02,0)")).toBe("#DIV/0!");
    expect(num("FVSCHEDULE(1,{0.09,0.11,0.1})")).toBeCloseTo(1.33089, 9);
    expect(num("ISPMT(0.1/12,1,3*12,8000000)")).toBeCloseTo(-64814.8148, 3);
    expect(num("ISPMT(0.1,1,3,8000000)")).toBeCloseTo(-533333.333, 2);
    expect(num("PDURATION(0.025,2000,2200)")).toBeCloseTo(3.86, 2);
    expect(num("PDURATION(0.025/12,1000,1200)")).toBeCloseTo(87.6, 1);
    expect(num("RRI(96,10000,11000)")).toBeCloseTo(0.0009933, 7);
  });
  it("converts euro currencies", () => {
    expect(ev('EUROCONVERT(1.2,"DEM","EUR")')).toBe("0.61");
    expect(num('EUROCONVERT(1,"FRF","DEM",TRUE,3)')).toBeCloseTo(0.29728616, 8);
    expect(ev('EUROCONVERT(1,"FRF","EUR",FALSE)')).toBe("0.15");
    expect(num('EUROCONVERT(1,"FRF","EUR",TRUE)')).toBeCloseTo(0.152449017, 9);
    expect(ev('EUROCONVERT(1,"XXX","EUR")')).toBe("#VALUE!");
    expect(ev('EUROCONVERT(1,"FRF","DEM",TRUE,2)')).toBe("#VALUE!");
  });
});
