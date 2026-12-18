import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { buildChart } from "../../core/chart-build";
import type { ChartKind, ChartModel } from "../../core/chart-model";
import type { Sheet, SheetShape, Workbook } from "../../core/model";
import { readWorkbook, setCellInput } from "../../core/workbook";
import { xlsSaveWarnings } from ".";
import { xlsCanWrite } from "./drawing";
import { writeXls } from "./write";
import { Bytes } from "./bytes";
import { readCfbStreams } from "./cfb";
import { records } from "./biff";
import type { XlsChartObjects } from "./types";

const fixture = (): Workbook => readWorkbook(new Uint8Array(readFileSync(join(__dirname, "../../fixtures/compound.xls"))));
const reread = (wb: Workbook): Workbook => readWorkbook(writeXls(wb));
const anchor = (c: number, r: number) => ({ fromCol: c, fromRow: r, fromColOff: 0, fromRowOff: 0, toCol: c + 5, toRow: r + 12, toColOff: 0, toRowOff: 0 });

/** A sheet with a small table at J30:M34 (labels in J, series A..C). */
function withData(): { wb: Workbook; s: Sheet } {
  const wb = fixture();
  const s = wb.sheets[0]!;
  const rows = [["", "A", "B", "C"], ["Jan", "3", "5", "2"], ["Feb", "4", "2", "6"], ["Mar", "6", "3", "4"], ["Apr", "2", "7", "5"]];
  rows.forEach((row, r) => row.forEach((v, c) => setCellInput(s, 30 + r, 10 + c, v)));
  return { wb, s };
}
const chart = (s: Sheet, kind: ChartKind, i = 0): ChartModel =>
  buildChart(s.name, kind, { r1: 30, c1: 10, r2: 34, c2: 13 }, { firstRowHeader: true, firstColLabels: true }, `c${i}`, anchor(2 + i * 6, 40));

/** A chart's OBJECTS block: a drawing with a text box (and a picture), as Excel lays it out. */
function chartObjects(withPicture: boolean): XlsChartObjects {
  const rec = (vi: number, type: number, data: Uint8Array | Bytes): Bytes => { const d = data instanceof Bytes ? data.out() : data; return new Bytes().u16(vi).u16(type).u32(d.length).bytes(d); };
  const cat = (...parts: Bytes[]): Bytes => parts.reduce((a, b) => a.bytes(b.out()), new Bytes());
  const anchorChart = new Bytes().u16(0).u32(100).u32(100).u32(1500).u32(900);
  const shape = (spid: number, spt: number, opt: Bytes, nOpt: number): Bytes => cat(rec(0x2 | (spt << 4), 0xf00a, new Bytes().u32(spid).u32(0xa00)), rec(0x3 | (nOpt << 4), 0xf00b, opt), rec(0, 0xf010, anchorChart), rec(0, 0xf011, new Uint8Array(0)));
  const box = shape(0x1401, 202, new Bytes().u16(0x80).u32(0x10000).u16(0xbf).u32(0x00080008), 2);
  const pic = withPicture ? shape(0x1402, 75, new Bytes().u16(0x4104).u32(7), 1) : undefined;
  const patriarch = rec(0xf, 0xf004, cat(rec(1, 0xf009, new Uint8Array(16)), rec(2, 0xf00a, new Bytes().u32(0x1400).u32(5))));
  // The text box's container also holds the ClientTextbox, which sits in its own record.
  const boxC = new Bytes().u16(0xf).u16(0xf004).u32(box.len + 8).bytes(box.out());
  const picC = pic ? rec(0xf, 0xf004, pic) : undefined;
  const spgrLen = patriarch.len + boxC.len + 8 + (picC?.len ?? 0);
  const fdg = rec(0x10 * 9, 0xf008, new Bytes().u32(withPicture ? 3 : 2).u32(0x1402));
  const head = cat(new Bytes().u16(0xf).u16(0xf002).u32(fdg.len + 8 + spgrLen), fdg, new Bytes().u16(0xf).u16(0xf003).u32(spgrLen), patriarch, boxC).out().slice();
  const obj = (ot: number, id: number): Uint8Array => new Bytes().u16(0x15).u16(0x12).u16(ot).u16(id).u16(0x6011).zeros(12).u32(0).out().slice();
  // The text box runs a macro: a placeholder ftMacro the writer compiles from the name.
  const withMacro = new Bytes().bytes(obj(6, 1).subarray(0, 22)).u16(4).u16(12).u16(5).u32(0).u8(0x23).u32(1).u8(0).u32(0).out().slice();
  const recs: XlsChartObjects["recs"] = [{ type: 0xec, data: head, conts: [] }, { type: 0x5d, data: withMacro, conts: [], macro: "DoIt" }, { type: 0xec, data: rec(0, 0xf00d, new Uint8Array(0)).out().slice(), conts: [] }];
  const out: XlsChartObjects = { recs, blips: new Map() };
  if (picC) { out.recs.push({ type: 0xec, data: picC.out().slice(), conts: [] }, { type: 0x5d, data: obj(8, 2), conts: [] }); }
  return out;
}

/** The drawing ids the sheet and chart drawings use, and those the drawing group lists. */
function drawingIds(bytes: Uint8Array): { used: number[]; listed: number[] } {
  const ws = readCfbStreams(bytes).streams.get("Workbook")!;
  const used: number[] = [], listed: number[] = [];
  for (const r of records(ws, 0)) {
    const d = r.data;
    const u16 = (o: number): number => d[o]! | (d[o + 1]! << 8);
    if (r.type === 0xec && u16(2) === 0xf002 && u16(10) === 0xf008) used.push(u16(8) >> 4);
    if (r.type === 0xeb) { const n = u16(8 + 12); for (let i = 0; i < n - 1; i++) listed.push(u16(8 + 24 + i * 8)); }
  }
  return { used: used.sort(), listed };
}

describe("xls charts", () => {
  it("writes every chart kind and reads it back", () => {
    const { wb, s } = withData();
    const kinds: ChartKind[] = ["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble", "radar", "stock"];
    s.charts = kinds.map((k, i) => ({ ...chart(s, k, i), title: `${k} chart` }));
    const back = reread(wb).sheets[0]!.charts!;
    expect(back.map((c) => c.kind)).toEqual(kinds);
    back.forEach((c, i) => {
      expect(c.title).toBe(`${kinds[i]} chart`);
      expect(c.series.map((x) => x.values.ref)).toEqual(s.charts![i]!.series.map((x) => x.values.ref));
    });
    expect(back[0]!.categories?.ref).toBe(s.charts[0]!.categories?.ref);
    expect(back[6]!.series[0]!.xValues?.ref).toBe(s.charts[6]!.series[0]!.xValues?.ref);
    expect(back[0]!.anchor).toEqual(s.charts[0]!.anchor);
  });

  it("keeps grouping, colours, axes, legend, labels, combos and trendlines", () => {
    const { wb, s } = withData();
    const col = { ...chart(s, "column"), stacked: true, percent: true, gapWidth: 80, overlap: 100, legend: { show: true, pos: "bottom" as const } };
    col.series[0]!.color = "#ff0000";
    col.series[1]!.trendline = { type: "poly", order: 3, dispEq: true };
    col.axes = { x: { title: "Month" }, y: { title: "Value", min: 0, max: 20, numFmt: "0.0" } };
    const pie = { ...chart(s, "doughnut", 1), holeSize: 60, rotation: 90, dataLabels: true };
    pie.series[0]!.pointColors = ["#ff0000", "#00ff00", "#0000ff", "#ffff00"];
    const line = chart(s, "line", 2);
    line.series[1]!.secondaryAxis = true;
    line.series[2]!.type = "column";
    line.series[0]!.smooth = true;
    line.series[0]!.marker = { symbol: "diamond", size: 7 };
    s.charts = [col, pie, line];
    const [c, p, l] = reread(wb).sheets[0]!.charts!;
    expect([c!.stacked, c!.percent, c!.gapWidth, c!.overlap, c!.legend?.pos]).toEqual([true, true, 80, 100, "bottom"]);
    expect(c!.series[0]!.color).toBe("#ff0000");
    expect(c!.series[1]!.trendline).toMatchObject({ type: "poly", order: 3, dispEq: true });
    expect(c!.axes?.x?.title).toBe("Month");
    expect(c!.axes?.y).toMatchObject({ title: "Value", min: 0, max: 20, numFmt: "0.0" });
    expect([p!.holeSize, p!.rotation, p!.dataLabels]).toEqual([60, 90, true]);
    expect(p!.series[0]!.pointColors).toEqual(["#ff0000", "#00ff00", "#0000ff", "#ffff00"]);
    expect(l!.series[1]!.secondaryAxis).toBe(true);
    expect(l!.series[2]!.type).toBe("column");
    expect(l!.series[0]!.smooth).toBe(true);
    expect(l!.series[0]!.marker).toEqual({ symbol: "diamond", size: 7 });
  });

  it("keeps custom error bar values, from a range or a literal list", () => {
    const { wb, s } = withData();
    const c = chart(s, "column");
    c.series[0]!.errorBars = { valueType: "cust", direction: "both", plus: [1, 2, 3, 4], minus: [0.5, null, 1.5, 2] };
    c.series[1]!.errorBars = { valueType: "cust", direction: "plus", plus: [3, 4, 6, 2], plusRef: c.series[0]!.values.ref!, noEndCap: true };
    s.charts = [c];
    expect(xlsSaveWarnings(wb).map((w) => w.key)).toEqual([]);
    const [a, b] = reread(wb).sheets[0]!.charts![0]!.series;
    expect(a!.errorBars).toEqual({ valueType: "cust", direction: "both", plus: [1, 2, 3, 4], minus: [0.5, null, 1.5, 2] });
    expect(b!.errorBars).toEqual({ valueType: "cust", direction: "plus", plus: [3, 4, 6, 2], plusRef: c.series[0]!.values.ref, noEndCap: true });
  });

  it("keeps the shapes, text boxes and pictures drawn on a chart", () => {
    const { wb, s } = withData();
    const png = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=="), (ch) => ch.charCodeAt(0));
    const font = { height: 200, italic: true, strike: false, weight: 700, underline: 0, escapement: 0, color: "#ff0000", name: "Arial" };
    const c1 = { ...chart(s, "column"), xls: { objects: chartObjects(true) } };
    c1.xls.objects.recs.push({ type: 0x1b6, txo: { text: "Peak", runs: [{ ich: 0, font }], grbit: 0x0212, rot: 0 }, extra: [] });
    c1.xls.objects.blips.set(7, { ext: "png", bytes: png });
    const c2 = { ...chart(s, "line", 1), xls: { objects: chartObjects(false) } };
    c2.xls.objects.recs.push({ type: 0x1b6, txo: { text: "Low", runs: [{ ich: 0, font }], grbit: 0x0212, rot: 0 }, extra: [] });
    s.charts = [c1, c2];
    s.shapes = [{ id: "x", geom: "rect", anchor: anchor(1, 1), text: "On the sheet" } as SheetShape];
    const bytes = writeXls(wb);
    const back = readWorkbook(bytes);
    expect(xlsSaveWarnings(back).map((w) => w.key)).toEqual([]);
    const [b1, b2] = back.sheets[0]!.charts!;
    const txo = (c: ChartModel) => c.xls!.objects!.recs.flatMap((r) => ("txo" in r ? [r.txo] : []));
    expect(txo(b1!)).toEqual([{ text: "Peak", runs: [{ ich: 0, font }], grbit: 0x0212, rot: 0 }]);
    expect(txo(b2!).map((x) => x.text)).toEqual(["Low"]);
    expect(b1!.xls!.objects!.recs.flatMap((r) => ("macro" in r && r.macro ? [r.macro] : []))).toEqual(["DoIt"]);
    expect([...b1!.xls!.objects!.blips.values()].map((b) => b.bytes)).toEqual([png]);
    // Every drawing (the sheet's, then each chart's) has its own id, listed in the drawing group.
    const dgs = drawingIds(bytes);
    expect(dgs.used).toEqual([1, 2, 3]);
    expect(dgs.listed).toEqual([1, 2, 3]);
    expect(back.sheets[0]!.shapes!.map((x) => x.text)).toEqual(["On the sheet"]);
  });

  it("takes a chart out of its drawing group, where the group placed it", () => {
    const wb = readWorkbook(new Uint8Array(readFileSync(join(__dirname, "../../fixtures/grouped-chart.xls"))));
    expect(xlsSaveWarnings(wb)).toEqual([]);
    const s = wb.sheets[0]!;
    expect(s.charts!.map((c) => [c.kind, c.series.length, c.anchor.fromCol, c.anchor.fromRow, c.anchor.toRow])).toEqual([["column", 2, 5, 2, 16]]);
    expect(s.shapes!.map((x) => x.text)).toEqual(["Caption"]);
    const back = reread(wb).sheets[0]!;
    expect(back.charts!.map((c) => [c.kind, c.series.map((x) => x.values.ref), c.anchor.fromCol, c.anchor.fromRow])).toEqual(s.charts!.map((c) => [c.kind, c.series.map((x) => x.values.ref), 5, 2]));
    // The far corner within a few pixels: cell fractions round on the way out.
    const far = (a: ChartModel["anchor"]): number[] => [a.toCol * 64 + a.toColOff, a.toRow * 17 + a.toRowOff];
    far(back.charts![0]!.anchor).forEach((v, i) => expect(Math.abs(v - far(s.charts![0]!.anchor)[i]!)).toBeLessThan(5));
    expect(back.shapes!.map((x) => x.text)).toEqual(["Caption"]);
  });

  it("writes a chart sheet as its own substream", () => {
    const { wb, s } = withData();
    const cs: Sheet = { name: "Chart1", cells: new Map(), maxRow: 0, maxCol: 0, chartSheet: true };
    cs.charts = [{ ...chart(s, "pie"), anchor: { fromCol: 1, fromRow: 1, fromColOff: 8, fromRowOff: 8, toCol: 1, toRow: 1, toColOff: 600, toRowOff: 400 } }];
    wb.sheets.push(cs);
    const back = reread(wb);
    const sheet = back.sheets.find((x) => x.name === "Chart1")!;
    expect(sheet.chartSheet).toBe(true);
    expect(sheet.charts?.[0]?.kind).toBe("pie");
    expect(sheet.charts?.[0]?.series[0]?.values.ref).toBe(s.charts?.[0]?.series[0]?.values.ref ?? cs.charts[0]!.series[0]!.values.ref);
  });

  it("keeps a series given only as cached values", () => {
    const { wb, s } = withData();
    const m = chart(s, "column");
    m.series = [{ name: "Lit", values: { cache: [1, 2, 3] } }];
    m.categories = { cache: ["x", "y", "z"] };
    s.charts = [m];
    const back = reread(wb).sheets[0]!.charts![0]!;
    expect(back.series[0]!.values.cache).toEqual([1, 2, 3]);
    expect(back.series[0]!.name).toBe("Lit");
    expect(back.categories?.cache).toEqual(["x", "y", "z"]);
  });
});

describe("xls shapes", () => {
  const shape = (geom: SheetShape["geom"], extra: Partial<SheetShape> = {}): SheetShape => ({ geom, anchor: anchor(2, 2), created: true, dirty: true, ...extra });

  it("writes shapes from the model and reads them back", () => {
    const wb = fixture();
    const s = wb.sheets[0]!;
    s.shapes = [
      shape("roundRect", { fill: "#ff0000", stroke: "#00ff00", strokeWidth: 3, text: "Hi\nthere", textAlign: "center", textValign: "middle", textSize: 14, textColor: "#0000ff" }),
      shape("ellipse", { fill: "#123456", rotation: 30, flipH: true, fillOpacity: 0.5 }),
      shape("line", { stroke: "#000000", dash: "dash", tailEnd: "triangle", headEnd: "oval", flipV: true }),
      shape("rightArrow", { fillGradient: { angle: 90, stops: [{ pos: 0, color: "#ffffff" }, { pos: 1, color: "#000000" }] }, fill: "#ffffff" }),
    ];
    const back = reread(wb).sheets[0]!.shapes!;
    expect(back.map((x) => x.geom)).toEqual(["roundRect", "ellipse", "line", "rightArrow"]);
    expect(back[0]).toMatchObject({ fill: "#ff0000", stroke: "#00ff00", strokeWidth: 3, text: "Hi\nthere", textAlign: "center", textValign: "middle", textSize: 14, textColor: "#0000ff" });
    expect(back[1]).toMatchObject({ fill: "#123456", rotation: 30, flipH: true, fillOpacity: 0.5 });
    expect(back[1]!.stroke).toBeUndefined();
    expect(back[2]).toMatchObject({ stroke: "#000000", dash: "dash", tailEnd: "triangle", headEnd: "oval", flipV: true });
    expect(back[3]!.fillGradient?.stops.map((x) => x.color)).toEqual(["#ffffff", "#000000"]);
    expect(back[0]!.anchor).toEqual(s.shapes[0]!.anchor);
  });

  it("writes an untouched shape back byte for byte, and a moved one with its new anchor", () => {
    const wb = fixture();
    wb.sheets[0]!.shapes = [shape("diamond", { fill: "#ff00ff", text: "x" }), shape("hexagon", { fill: "#00ffff" })];
    const once = reread(wb);
    const [a, b] = once.sheets[0]!.shapes!;
    b!.anchor = { ...b!.anchor, fromRow: 10, toRow: 20 };
    b!.dirty = true;
    const twice = reread(once).sheets[0]!.shapes!;
    expect(twice[0]!.xls!.raw.slice(16)).toEqual(a!.xls!.raw.slice(16)); // past the shape id
    expect(twice[1]!.anchor.fromRow).toBe(10);
    expect(twice[1]!.fill).toBe("#00ffff");
  });

  it("offers only the shapes OfficeArt has, and says when one is saved as a stand-in", () => {
    expect(xlsCanWrite("rect") && xlsCanWrite("rightArrow") && xlsCanWrite("flowDocument")).toBe(true);
    expect(xlsCanWrite("heptagon") || xlsCanWrite("gear6")).toBe(false);
    const wb = fixture();
    wb.sheets[0]!.shapes = [shape("heptagon"), shape("rect")];
    expect(xlsSaveWarnings(wb)).toContainEqual({ key: "xlsShapeStandIn", n: 1 });
    expect(reread(wb).sheets[0]!.shapes!.map((x) => x.geom)).toEqual(["rect", "rect"]);
  });
});
