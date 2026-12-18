import { existsSync, readdirSync, readFileSync, writeFileSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { readWorkbook, writeWorkbook } from "../../core/workbook";
import { loadSheet } from "../../core/lazy-sheet";
import type { Workbook } from "../../core/model";

// A local corpus of real .xlsb files (test/corpus/local/xlsb, never committed). Each file either
// opens or fails with a clean error; every one that opens goes through read -> write -> read with
// every sheet rebuilt by the BIFF12 writer, and must keep every cell value and formula.
// XLSB_OUT names a folder to keep the written files in (for an outside reader to check).
const dir = join(__dirname, "../../../test/corpus/local/xlsb");
const files = existsSync(dir) ? readdirSync(dir).filter((f) => /\.xlsb$/i.test(f)).sort() : [];
const outDir = process.env.XLSB_OUT;

const open = (bytes: Uint8Array): Workbook => {
  const wb = readWorkbook(bytes);
  for (const s of wb.sheets) loadSheet(s);
  return wb;
};
// Numbers compare at 12 significant digits: the save recalculates, which rounds the last ones.
const val = (v: string): string => (v !== "" && Number.isFinite(Number(v)) ? String(Number(Number(v).toPrecision(12))) : v);
const sig = (wb: Workbook): string =>
  wb.sheets.map((s) => `${s.name}:` + [...s.cells.values()].filter((c) => c.value !== "" || c.formula)
    .map((c) => `${c.row},${c.col}=${val(c.value)}${c.formula ? "|" + c.formula : ""}`).sort().join(",")).join(";;");

describe.skipIf(!files.length)("xlsb corpus", () => {
  for (const name of files) {
    it(`opens or fails cleanly, and round-trips: ${name}`, () => {
      const bytes = new Uint8Array(readFileSync(join(dir, name)));
      let wb: Workbook;
      try {
        wb = open(bytes);
      } catch (e) {
        expect(e).toBeInstanceOf(Error);
        return;
      }
      const before = sig(wb);
      // Touch every cell, so each sheet is rebuilt rather than copied.
      for (const s of wb.sheets) for (const c of s.cells.values()) c.edited = true;
      const out = writeWorkbook(wb);
      if (outDir) { mkdirSync(outDir, { recursive: true }); writeFileSync(join(outDir, name), out); }
      expect(sig(open(out))).toBe(before);
    });
  }
});
