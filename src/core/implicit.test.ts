import { describe, expect, it } from "vitest";
import { intersectScalarRanges as ix } from "./implicit";

describe("implicit intersection on the formula text", () => {
  it("takes the formula's row or column where one value is expected", () => {
    expect(ix("A1:A9*2", 3, 5)).toBe("A3*2");
    expect(ix("IF(B:B=\"P\",D:D-1,0)", 7, 9)).toBe("IF(B7=\"P\",D7-1,0)");
    expect(ix("ISNUMBER(G7:J7)", 7, 8)).toBe("ISNUMBER(H7)");
    expect(ix("Data!B2:B20", 5, 1)).toBe("Data!B5");
    expect(ix("'My data'!$C$1:$C$9+1", 4, 1)).toBe("'My data'!C4+1");
    expect(ix("SUM(A1:A9*2)", 3, 2)).toBe("SUM(A3*2)"); // legacy SUM without Ctrl+Shift+Enter
  });

  it("leaves ranges passed whole, and fails outside the range", () => {
    expect(ix("SUM(A1:A9)+COUNTIF(B:B,\"x\")", 3, 1)).toBe("SUM(A1:A9)+COUNTIF(B:B,\"x\")");
    expect(ix("SUMPRODUCT((A1:A9>2)*B1:B9)", 3, 1)).toBe("SUMPRODUCT((A1:A9>2)*B1:B9)");
    expect(ix("INDEX(A1:C9,2,2)&\"A1:A9\"", 3, 1)).toBe("INDEX(A1:C9,2,2)&\"A1:A9\"");
    expect(ix("A1:A9*2", 12, 1)).toBe("#VALUE!*2");
    expect(ix("{1,2}", 3, 1)).toBe("{1,2}");
  });
});
