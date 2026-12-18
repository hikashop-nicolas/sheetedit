import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { getCell } from "../../core/model";
import { readWorkbook } from "../../core/workbook";
import { md5, passwordHash16, Rc4, sha1, xorKeyAndArray } from "./crypto";
import { readXlsBook, xlsPasswordState, XlsPasswordError } from "./read";
import { readXls } from "./index";
import { writeXls } from "./write";
import { writeCfbStreams } from "./cfb";

const fixture = (): Uint8Array => new Uint8Array(readFileSync(join(__dirname, "../../fixtures/compound.xls")));
const hex = (b: Uint8Array): string => Array.from(b, (x) => x.toString(16).padStart(2, "0")).join("");

describe("crypto primitives", () => {
  it("md5 / sha1 / rc4 match their reference vectors", () => {
    const abc = new TextEncoder().encode("abc");
    expect(hex(md5(abc))).toBe("900150983cd24fb0d6963f7d28e17f72");
    expect(hex(sha1(abc))).toBe("a9993e364706816aba3e25717850c26c9cd0d89d");
    const data = new TextEncoder().encode("Plaintext");
    new Rc4(new TextEncoder().encode("Key")).apply(data);
    expect(hex(data)).toBe("bbf316e8d940af0ad3");
  });

  it("hashes protection passwords the way Excel does", () => {
    expect(passwordHash16("password").toString(16).toUpperCase()).toBe("83AF");
    expect(xorKeyAndArray("abc").verifier).toBe(passwordHash16("abc"));
  });
});

describe("xls read", () => {
  it("reads a LibreOffice-written .xls into the xlsx model", () => {
    const wb = readWorkbook(fixture());
    expect(wb.kind).toBe("xlsx");
    expect(wb.xls?.biff).toBe(8);
    const s = wb.sheets[0]!;
    expect(s.name).toBe("Data");
    expect(getCell(s, 1, 1)?.value).toBe("Region / item");
    expect(getCell(s, 6, 2)?.formula).toBe("SUM(B3:B5)");
    expect(getCell(s, 6, 2)?.value).toBe("1650");
    expect(s.rowOutline?.size).toBeGreaterThan(0);
  });

  it("says when no password is needed", () => {
    expect(xlsPasswordState(fixture())).toBe("none");
  });

  it("fails with a clear error on a stream that is not BIFF", () => {
    const junk = writeCfbStreams([{ name: "Workbook", data: new Uint8Array(600).fill(7) }]);
    expect(() => readXlsBook(junk)).toThrow(/damaged/);
  });
});

describe("password-protected .xls", () => {
  const locked = (): Uint8Array => new Uint8Array(readFileSync(join(__dirname, "../../fixtures/locked.xls")));
  const names = (wb: ReturnType<typeof readWorkbook>) => [...wb.sheets[0]!.cells.values()].map((c) => String(c.value));

  it("opens with its password and saves locked with it again", () => {
    expect(() => readXls(locked())).toThrow(XlsPasswordError);
    const wb = readXls(locked(), { password: "open sesame" });
    expect(wb.xls?.openPassword).toBe("open sesame");
    const saved = writeXls(wb);
    expect(xlsPasswordState(saved)).toBe("required");
    expect(xlsPasswordState(saved, "nope")).toBe("wrong");
    const back = readXls(saved, { password: "open sesame" });
    expect(names(back).sort()).toEqual(names(wb).sort());
  });

  it("saves an unlocked workbook without a password", () => {
    expect(xlsPasswordState(writeXls(readWorkbook(fixture())))).toBe("none");
  });
});

describe("odd BIFF streams", () => {
  const rec = (type: number, data: number[]): number[] => [type & 255, type >> 8, data.length & 255, data.length >> 8, ...data];
  const f64 = (n: number): number[] => Array.from(new Uint8Array(new Float64Array([n]).buffer));

  it("reads a bare stream whose BOF has its type bytes swapped", () => {
    const bytes = new Uint8Array([
      ...rec(0x0809, [0, 0, 0, 0x10, 0, 0, 0, 0]),
      ...rec(0x0203, [1, 0, 2, 0, 0, 0, ...f64(42)]), // NUMBER at C2
      ...rec(0x000a, []),
    ]);
    const s = readWorkbook(bytes).sheets[0]!;
    expect(getCell(s, 2, 3)?.value).toBe("42");
  });

  it("takes any 0x05xx BOF version as BIFF5", () => {
    const bytes = new Uint8Array([...rec(0x0809, [0x80, 5, 0x10, 0, 0, 0, 0, 0]), ...rec(0x000a, [])]);
    expect(readXlsBook(bytes).biff).toBe(5);
  });

  // A BIFF8 workbook stream from its globals and sheet substreams, BOUNDSHEET offsets filled in.
  const book8 = (sheets: { name: string; type?: number; body: number[]; shift?: number }[], vers = 0x0600): Uint8Array => {
    const bof = (dt: number) => rec(0x0809, [vers & 255, vers >> 8, dt & 255, dt >> 8, 0, 0, 0, 0, ...(vers >= 0x600 ? [0, 0, 0, 0, 6, 0, 0, 0] : [])]);
    const name = (n: string) => (vers >= 0x600 ? [n.length, 0] : [n.length]).concat([...n].map((ch) => ch.charCodeAt(0)));
    const bound = (pos: number, sh: { name: string; type?: number }) => rec(0x0085, [pos & 255, (pos >> 8) & 255, 0, 0, 0, sh.type ?? 0, ...name(sh.name)]);
    let pos = bof(5).length + sheets.reduce((n, sh) => n + bound(0, sh).length, 0) + 4;
    const globals = [...bof(5)];
    for (const sh of sheets) { globals.push(...bound(pos + (sh.shift ?? 0), sh)); pos += sh.body.length; }
    globals.push(...rec(0x000a, []));
    return writeCfbStreams([{ name: vers >= 0x600 ? "Workbook" : "Book", data: new Uint8Array([...globals, ...sheets.flatMap((sh) => sh.body)]) }]);
  };
  const num = (r: number, c: number, v: number) => rec(0x0203, [r, 0, c, 0, 0, 0, ...f64(v)]);
  const sheetBody = (cells: number[], withBof = true) => [...(withBof ? rec(0x0809, [0, 6, 0x10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 6, 0, 0, 0]) : []), ...cells, ...rec(0x000a, [])];

  it("opens a sheet whose BOF is lost or whose BOUNDSHEET points a little off it", () => {
    const wb = readWorkbook(book8([
      { name: "Off", body: sheetBody(num(0, 0, 1)), shift: 2 },
      { name: "NoBof", body: sheetBody(num(1, 1, 2), false) },
    ]));
    expect(wb.sheets.map((s) => s.name)).toEqual(["Off", "NoBof"]);
    expect(getCell(wb.sheets[0]!, 1, 1)?.value).toBe("1");
    expect(getCell(wb.sheets[1]!, 2, 2)?.value).toBe("2");
  });

  it("leaves out a sheet with nothing readable and opens the others", () => {
    const wb = readWorkbook(book8([
      { name: "Good", body: sheetBody(num(0, 0, 1)) },
      { name: "Lost", body: rec(0x000a, []) },
    ]));
    expect(wb.sheets.map((s) => s.name)).toEqual(["Good"]);
    expect(wb.xls?.skippedSheets).toEqual(["Lost"]);
  });

  it("shows a BIFF5 chart-only book from MS Graph with its data sheet as the series", () => {
    const begin = rec(0x1033, []), end = rec(0x1034, []);
    const label = (r: number, c: number, t: string) => rec(0x0004, [r, 0, c, 0, 0, 0, 0, t.length, ...[...t].map((ch) => ch.charCodeAt(0))]);
    const n2 = (r: number, c: number, v: number) => rec(0x0003, [r, 0, c, 0, 0, 0, 0, ...f64(v)]);
    const chart = [
      ...rec(0x0809, [0, 5, 0x20, 0, 0, 0, 0, 0]),
      ...rec(0x1052, [1, 2, 0x10, 0]), ...begin,
      ...label(0, 1, "Dawn"), ...label(0, 2, "Dusk"), ...label(1, 0, "Percent"), ...n2(1, 1, 0.5), ...n2(1, 2, 2.5),
      ...end,
      ...rec(0x1002, new Array(16).fill(0)), ...begin,
      ...rec(0x1003, [3, 0, 1, 0, 2, 0, 2, 0]), ...begin, ...rec(0x1051, [1, 1, 0, 0, 0, 0, 0, 0]), ...end,
      ...rec(0x1041, [0, 0, ...new Array(16).fill(0)]), ...begin,
      ...rec(0x1014, new Array(20).fill(0)), ...begin, ...rec(0x1019, [0, 0, 0, 0]), ...end,
      ...end,
      ...end,
      ...rec(0x000a, []),
    ];
    const wb = readWorkbook(book8([{ name: "", type: 2, body: chart }], 0x0500));
    expect(wb.sheets.map((s) => s.name)).toEqual(["Chart1"]);
    const ch = wb.sheets[0]!.charts![0]!;
    expect(ch.kind).toBe("pie");
    expect(ch.series[0]!.values.cache).toEqual([0.5, 2.5]);
    expect(ch.categories?.cache).toEqual(["Dawn", "Dusk"]);
  });
});
