import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { readWorkbook } from "../../core/workbook";
import { readPictOle } from "./control";
import { xlsSaveWarnings } from ".";

// A BIFF8 OBJ record: ftCmo (ot = 8, a picture) then the given subrecords and ftEnd.
const obj = (...subs: number[][]): Uint8Array => {
  const cmo = [0x15, 0, 18, 0, 8, 0, 1, 0, 0x11, 0x60, ...new Array(12).fill(0)];
  return Uint8Array.from([...cmo, ...subs.flat(), 0, 0, 0, 0]);
};

describe("xls embedded objects", () => {
  it("a plain picture and an ActiveX picture are not embedded objects", () => {
    expect(readPictOle(obj())).toBeUndefined();
    expect(readPictOle(obj([0x08, 0, 2, 0, 0x10, 0], [0x09, 0, 2, 0, 0, 0]))).toBeUndefined();
  });

  const file = join(__dirname, "../../../test/corpus/local/xls/poi__WithEmbeddedObjects.xls");
  it.skipIf(!existsSync(file))("shows the previews and warns that a save keeps only them", () => {
    const wb = readWorkbook(new Uint8Array(readFileSync(file)));
    expect(wb.sheets[0]!.images?.length).toBe(2);
    expect(xlsSaveWarnings(wb)).toContainEqual({ key: "xlsKeepsOlePictures", n: 2 });
  });
});
