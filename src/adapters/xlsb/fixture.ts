// Small .xlsb packages built record by record from [MS-XLSB], for the tests: no Excel file needed.
import { strToU8, zipSync } from "fflate";
import { T, Wr } from "./records";

const u = (s: string): Uint8Array => strToU8(s);
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** A cell record header: column, style. */
const cell = (col: number, xf = 0): Wr => new Wr().u32(col).u32(xf);
const fmla = (w: Wr, rgce: number[], rgcb: number[] = []): Wr => w.u16(0).u32(rgce.length).bytes(new Uint8Array(rgce)).u32(rgcb.length).bytes(new Uint8Array(rgcb));
const le32 = (v: number): number[] => [v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255];
const le16 = (v: number): number[] => [v & 255, (v >> 8) & 255];
/** PtgRef / PtgArea operands. */
const ref = (row: number, col: number, rowRel = true, colRel = true): number[] => [...le32(row), ...le16(col | (colRel ? 0x4000 : 0) | (rowRel ? 0x8000 : 0))];
const area = (r1: number, r2: number, c1: number, c2: number, rel = false): number[] => [...le32(r1), ...le32(r2), ...le16(c1 | (rel ? 0xc000 : 0)), ...le16(c2 | (rel ? 0xc000 : 0))];
const color = (w: Wr, rgb: number): Wr => w.u8(5).u8(0).u16(0).u8((rgb >> 16) & 255).u8((rgb >> 8) & 255).u8(rgb & 255).u8(255);
const autoColor = (w: Wr): Wr => w.u8(0).u8(0).u16(0).u32(0xff000000);
const rowHdr = (r: number, opts: { ht?: number; flags?: number; c1?: number; c2?: number } = {}): Wr =>
  new Wr().u32(r).u32(0).u16(opts.ht ?? 300).u8(0).u8(opts.flags ?? 0).u8(0).u32(1).u32(opts.c1 ?? 0).u32(opts.c2 ?? 5);

export interface FixtureOptions {
  date1904?: boolean;
  /** An unknown record after the sheet data, to check it survives a rewrite. */
  foreign?: boolean;
}

/** A two-sheet workbook: "Data" (values, formulas, styles, layout) and "Other". */
export function buildXlsb(opts: FixtureOptions = {}): Uint8Array {
  // Workbook: two sheets, one ExternSheet entry per sheet, one defined name.
  const wb = new Wr().rec(T.BeginBook);
  wb.rec(T.WbProp, new Wr().u32(opts.date1904 ? 1 : 0).u32(0).wstr(""));
  wb.rec(T.BeginBookViews).rec(T.BookView, new Wr().u32(0).u32(0).u32(20000).u32(10000).u32(600).u32(0).u32(0).u8(0x78)).rec(T.EndBookViews);
  wb.rec(T.BeginBundleShs);
  wb.rec(T.BundleSh, new Wr().u32(0).u32(1).wstr("rId1").wstr("Data"));
  wb.rec(T.BundleSh, new Wr().u32(0).u32(2).wstr("rId2").wstr("Other"));
  wb.rec(T.EndBundleShs);
  wb.rec(T.BeginExternals).rec(T.SupSelf).rec(T.ExternSheet, new Wr().u32(2).u32(0).u32(0).u32(0).u32(0).u32(1).u32(1)).rec(T.EndExternals);
  // MyRange = Data!$B$1:$C$1
  const nameF = [0x3b, ...le16(0), ...area(0, 0, 1, 2)];
  wb.rec(T.Name, new Wr().u32(0).u8(0).u32(0xffffffff).wstr("MyRange").u32(nameF.length).bytes(new Uint8Array(nameF)).u32(0).u32(0xffffffff));
  wb.rec(T.CalcProp, new Wr().u32(191029).u32(1).u32(100).f64(0.001).u32(0xffffffff).u16(0xca));
  wb.rec(T.EndBook);

  // Shared strings: "Hello", and "Bold tail" whose first four characters use font 1.
  const sst = new Wr().rec(T.BeginSst, new Wr().u32(2).u32(2));
  sst.rec(T.SSTItem, new Wr().u8(0).wstr("Hello"));
  sst.rec(T.SSTItem, new Wr().u8(1).wstr("Bold tail").u32(2).u16(0).u16(1).u16(4).u16(0));
  sst.rec(T.EndSst);

  // Styles: fonts 0 (Calibri 11) and 1 (bold), fills none / gray125 / solid red, borders none / thin,
  // cell formats 0 (default), 1 (bold, red, thin border), 2 (date, format 14).
  const st = new Wr().rec(T.BeginStyleSheet);
  st.rec(T.BeginFmts, new Wr().u32(1)).rec(T.Fmt, new Wr().u16(164).wstr("0.000")).rec(T.EndFmts);
  const font = (bold: boolean): Wr => autoColor(new Wr().u16(220).u16(0).u16(bold ? 700 : 400).u16(0).u8(0).u8(2).u8(0).u8(0)).u8(2).wstr("Calibri");
  st.rec(T.BeginFonts, new Wr().u32(2)).rec(T.Font, font(false)).rec(T.Font, font(true)).rec(T.EndFonts);
  const fill = (fls: number, rgb?: number): Wr => {
    const w = new Wr().u32(fls);
    if (rgb != null) color(w, rgb); else autoColor(w);
    return autoColor(w).u32(0).f64(0).f64(0).f64(0).f64(0).f64(0).u32(0);
  };
  st.rec(T.BeginFills, new Wr().u32(3)).rec(T.Fill, fill(0)).rec(T.Fill, fill(17)).rec(T.Fill, fill(1, 0xff0000)).rec(T.EndFills);
  const border = (style: number): Wr => {
    const w = new Wr().u8(0);
    for (let i = 0; i < 5; i++) autoColor(w.u8(i < 4 ? style : 0).u8(0));
    return w;
  };
  st.rec(T.BeginBorders, new Wr().u32(2)).rec(T.Border, border(0)).rec(T.Border, border(1)).rec(T.EndBorders);
  const xf = (parent: number, fmt: number, fnt: number, fl: number, bd: number, flags = 0x1010): Wr => new Wr().u16(parent).u16(fmt).u16(fnt).u16(fl).u16(bd).u8(0).u8(0).u16(flags).u8(0).u8(0);
  st.rec(T.BeginCellStyleXFs, new Wr().u32(1)).rec(T.XF, xf(0xffff, 0, 0, 0, 0)).rec(T.EndCellStyleXFs);
  st.rec(T.BeginCellXFs, new Wr().u32(4)).rec(T.XF, xf(0, 0, 0, 0, 0)).rec(T.XF, xf(0, 0, 1, 2, 1, 0x1012)).rec(T.XF, xf(0, 14, 0, 0, 0)).rec(T.XF, xf(0, 164, 0, 0, 0)).rec(T.EndCellXFs);
  st.rec(T.BeginStyles, new Wr().u32(1)).rec(T.Style, new Wr().u32(0).u16(1).u8(0).u8(0xff).wstr("Normal")).rec(T.EndStyles);
  st.rec(T.EndStyleSheet);

  // Sheet "Data".
  const s1 = new Wr().rec(T.BeginSheet);
  s1.rec(T.WsProp, new Wr().u8(0xc9).u8(0x04).u8(0x02).u8(0x40).u8(0).u16(0).u32(0xff000000).u32(0xffffffff).u32(0xffffffff).wstr(""));
  s1.rec(T.WsDim, new Wr().u32(0).u32(9).u32(0).u32(5));
  s1.rec(T.BeginWsViews);
  s1.rec(T.BeginWsView, new Wr().u16(0x3dc).u32(0).u32(0).u32(0).u8(64).u8(0).u16(0).u16(100).u16(0).u16(0).u16(0).u32(0));
  s1.rec(T.Pane, new Wr().f64(1).f64(1).u32(1).u32(1).u32(0).u8(1));
  s1.rec(T.Sel, new Wr().u32(0).u32(1).u32(1).u32(0).u32(1).u32(1).u32(1).u32(1).u32(1));
  s1.rec(T.EndWsView).rec(T.EndWsViews);
  s1.rec(T.WsFmtInfo, new Wr().u32(0xffffffff).u16(8).u16(300).u16(0).u8(0).u8(0));
  s1.rec(T.BeginColInfos).rec(T.ColInfo, new Wr().u32(1).u32(1).u32(20 * 256).u32(0).u16(2)).rec(T.EndColInfos);
  s1.rec(T.BeginSheetData);
  // Row 1: values of every kind.
  s1.rec(T.RowHdr, rowHdr(0));
  s1.rec(T.CellIsst, cell(0, 1).u32(0));
  s1.rec(T.CellRk, cell(1).u32((42 << 2) | 2));
  s1.rec(T.CellReal, cell(2, 3).f64(3.5));
  s1.rec(T.CellBool, cell(3).u8(1));
  s1.rec(T.CellError, cell(4).u8(0x07));
  s1.rec(T.CellSt, cell(5).wstr("inline"));
  // Row 2: formulas.
  s1.rec(T.RowHdr, rowHdr(1));
  s1.rec(T.FmlaNum, fmla(cell(0).f64(84), [0x44, ...ref(0, 1), 0x1e, ...le16(2), 0x05])); // =B1*2
  s1.rec(T.FmlaNum, fmla(cell(1).f64(45.5), [0x25, ...area(0, 0, 1, 2, true), 0x42, 1, ...le16(4)])); // =SUM(B1:C1)
  s1.rec(T.FmlaString, fmla(cell(2).wstr("xHello"), [0x17, ...le16(1), 0x78, 0, 0x44, ...ref(0, 0), 0x08])); // ="x"&A1
  s1.rec(T.FmlaNum, fmla(cell(3).f64(7), [0x5a, ...le16(1), ...ref(0, 0, false, false)])); // =Other!$A$1
  s1.rec(T.FmlaNum, fmla(cell(4).f64(45.5), [0x23, ...le32(1), 0x42, 1, ...le16(4)])); // =SUM(MyRange)
  // Row 3: rich text, custom height.
  s1.rec(T.RowHdr, rowHdr(2, { ht: 600, flags: 0x20 }));
  s1.rec(T.CellIsst, cell(0).u32(1));
  // Row 4: hidden.
  s1.rec(T.RowHdr, rowHdr(3, { flags: 0x10 }));
  s1.rec(T.CellRk, cell(0).u32((1 << 2) | 2));
  // Rows 5-7: a shared formula A5:A7 = B5*2, values in B, and an array formula D5:D6 = B5:B6*10.
  for (let r = 4; r <= 6; r++) {
    s1.rec(T.RowHdr, rowHdr(r));
    s1.rec(T.FmlaNum, fmla(cell(0).f64((r - 3) * 2), [0x01, ...le32(4)], le32(0)));
    if (r === 4) s1.rec(T.ShrFmla, new Wr().u32(4).u32(6).u32(0).u32(0).u32(11).bytes(new Uint8Array([0x4c, ...le32(0), ...le16(1 | 0xc000), 0x1e, ...le16(2), 0x05])).u32(0));
    s1.rec(T.CellRk, cell(1).u32(((r - 3) << 2) | 2));
    if (r <= 5) {
      s1.rec(T.FmlaNum, fmla(cell(3).f64((r - 3) * 10), [0x01, ...le32(4)], le32(3)));
      if (r === 4) s1.rec(T.ArrFmla, new Wr().u32(4).u32(5).u32(3).u32(3).u8(0).u32(17).bytes(new Uint8Array([0x65, ...area(4, 5, 1, 1, true), 0x1e, ...le16(10), 0x05])).u32(0));
    }
  }
  // Row 10: a hyperlink target, row 9 a merge.
  s1.rec(T.RowHdr, rowHdr(8)).rec(T.CellSt, cell(0).wstr("merged"));
  s1.rec(T.RowHdr, rowHdr(9)).rec(T.CellSt, cell(0).wstr("link"));
  s1.rec(T.EndSheetData);
  if (opts.foreign) s1.rec(663, new Uint8Array([1])); // BrtSheetCalcProp, not modelled
  s1.rec(T.BeginMergeCells, new Wr().u32(1)).rec(T.MergeCell, new Wr().u32(8).u32(8).u32(0).u32(1)).rec(T.EndMergeCells);
  s1.rec(T.HLink, new Wr().u32(9).u32(9).u32(0).u32(0).wstr("rId1").wstr("").wstr("tip").wstr(""));
  s1.rec(T.Margins, new Wr().f64(0.7).f64(0.7).f64(0.75).f64(0.75).f64(0.3).f64(0.3));
  s1.rec(T.LegacyDrawing, new Wr().wstr("rId2"));
  s1.rec(T.EndSheet);

  // Sheet "Other": a number and a date (serial 1 in the file's date system).
  const s2 = new Wr().rec(T.BeginSheet).rec(T.WsDim, new Wr().u32(0).u32(1).u32(0).u32(0)).rec(T.BeginSheetData);
  s2.rec(T.RowHdr, rowHdr(0, { c2: 0 })).rec(T.CellRk, cell(0).u32((7 << 2) | 2));
  s2.rec(T.RowHdr, rowHdr(1, { c2: 0 })).rec(T.CellRk, cell(0, 2).u32((1 << 2) | 2));
  s2.rec(T.EndSheetData).rec(T.EndSheet);

  // A note on Data!A1.
  const cm = new Wr().rec(T.BeginComments).rec(T.BeginCommentAuthors).rec(T.CommentAuthor, new Wr().wstr("Ann")).rec(T.EndCommentAuthors);
  cm.rec(T.BeginCommentList).rec(T.BeginComment, new Wr().u32(0).u32(0).u32(0).u32(0).u32(0).u32(0).u32(0).u32(0).u32(0));
  cm.rec(T.CommentText, new Wr().u8(0).wstr("Note")).rec(T.EndComment).rec(T.EndCommentList).rec(T.EndComments);

  const vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<v:shape type="#_x0000_t202" style="position:absolute;visibility:hidden"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>';
  const rels = (items: [string, string, string, string?][]): Uint8Array =>
    u(HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + items.map(([id, t, target, mode]) => `<Relationship Id="${id}" Type="${t}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ""}/>`).join("") + "</Relationships>");
  const files: Record<string, Uint8Array> = {
    "[Content_Types].xml": u(HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' +
      '<Override PartName="/xl/worksheets/sheet1.bin" ContentType="application/vnd.ms-excel.worksheet"/><Override PartName="/xl/worksheets/sheet2.bin" ContentType="application/vnd.ms-excel.worksheet"/><Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/><Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/><Override PartName="/xl/comments1.bin" ContentType="application/vnd.ms-excel.comments"/></Types>'),
    "_rels/.rels": rels([["rId1", `${REL}/officeDocument`, "xl/workbook.bin"]]),
    "xl/workbook.bin": wb.out(),
    "xl/_rels/workbook.bin.rels": rels([["rId1", `${REL}/worksheet`, "worksheets/sheet1.bin"], ["rId2", `${REL}/worksheet`, "worksheets/sheet2.bin"], ["rId3", `${REL}/styles`, "styles.bin"], ["rId4", `${REL}/sharedStrings`, "sharedStrings.bin"]]),
    "xl/worksheets/sheet1.bin": s1.out(),
    "xl/worksheets/_rels/sheet1.bin.rels": rels([["rId1", `${REL}/hyperlink`, "https://example.com/", "External"], ["rId2", `${REL}/vmlDrawing`, "../drawings/vmlDrawing1.vml"], ["rId3", `${REL}/comments`, "../comments1.bin"]]),
    "xl/worksheets/sheet2.bin": s2.out(),
    "xl/styles.bin": st.out(),
    "xl/sharedStrings.bin": sst.out(),
    "xl/comments1.bin": cm.out(),
    "xl/drawings/vmlDrawing1.vml": u(vml),
  };
  return zipSync(files);
}
