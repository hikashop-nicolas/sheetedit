// BIFF12 record streams ([MS-XLSB] 2.1.4): a 1-2 byte record type and a 1-4 byte size, both
// 7 bits per byte with the high bit continuing, then the record's payload.

export interface Rec {
  type: number;
  data: Uint8Array;
  /** Byte range of the whole record (header included) in its stream. */
  start: number;
  end: number;
}

export class XlsbError extends Error {}

/** Every record of a part. A truncated last record ends the stream instead of throwing. */
export function readRecords(b: Uint8Array): Rec[] {
  const out: Rec[] = [];
  let i = 0;
  while (i < b.length) {
    const start = i;
    let t = b[i++]!;
    if (t & 0x80) {
      if (i >= b.length) break;
      t = (t & 0x7f) | ((b[i++]! & 0x7f) << 7);
    }
    let n = 0, ok = false;
    for (let k = 0; k < 4 && i < b.length; k++) {
      const x = b[i++]!;
      n += (x & 0x7f) * 2 ** (7 * k);
      if (!(x & 0x80)) { ok = true; break; }
    }
    if (!ok || i + n > b.length) break;
    out.push({ type: t, data: b.subarray(i, i + n), start, end: i + n });
    i += n;
  }
  return out;
}

/** Little-endian reader over one record's payload; reading past the end throws XlsbError. */
export class Rd {
  p = 0;
  private dv: DataView;
  constructor(public b: Uint8Array, start = 0) {
    this.p = start;
    this.dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  }
  get left(): number { return this.b.length - this.p; }
  need(n: number): void { if (n < 0 || this.p + n > this.b.length) throw new XlsbError("record too short"); }
  u8(): number { this.need(1); return this.b[this.p++]!; }
  u16(): number { this.need(2); const v = this.dv.getUint16(this.p, true); this.p += 2; return v; }
  i16(): number { this.need(2); const v = this.dv.getInt16(this.p, true); this.p += 2; return v; }
  u32(): number { this.need(4); const v = this.dv.getUint32(this.p, true); this.p += 4; return v; }
  i32(): number { this.need(4); const v = this.dv.getInt32(this.p, true); this.p += 4; return v; }
  f64(): number { this.need(8); const v = this.dv.getFloat64(this.p, true); this.p += 8; return v; }
  bytes(n: number): Uint8Array { this.need(n); const v = this.b.subarray(this.p, this.p + n); this.p += n; return v; }
  skip(n: number): void { this.need(n); this.p += n; }
  chars(n: number): string {
    this.need(n * 2);
    let s = "";
    for (let i = 0; i < n; i++) s += String.fromCharCode(this.b[this.p + 2 * i]! | (this.b[this.p + 2 * i + 1]! << 8));
    this.p += n * 2;
    return s;
  }
  /** XLWideString: a 4-byte count of UTF-16 units, then the units. */
  wstr(): string { return this.chars(this.u32()); }
  /** XLNullableWideString: 0xFFFFFFFF is null. */
  nwstr(): string | null { const n = this.u32(); return n === 0xffffffff ? null : this.chars(n); }
  /** RkNumber ([MS-XLSB] 2.5.122). */
  rk(): number {
    const v = this.u32();
    let n: number;
    if (v & 2) n = (v | 0) >> 2;
    else { const d = new DataView(new ArrayBuffer(8)); d.setUint32(4, v & 0xfffffffc, true); n = d.getFloat64(0, true); }
    return v & 1 ? n / 100 : n;
  }
}

/** Growable little-endian writer for one record payload or a whole part. */
export class Wr {
  b: Uint8Array = new Uint8Array(256);
  n = 0;
  private grow(k: number): void {
    if (this.n + k <= this.b.length) return;
    let size = this.b.length * 2;
    while (size < this.n + k) size *= 2;
    const nb = new Uint8Array(size);
    nb.set(this.b.subarray(0, this.n));
    this.b = nb;
  }
  u8(v: number): this { this.grow(1); this.b[this.n++] = v & 255; return this; }
  u16(v: number): this { this.grow(2); this.b[this.n++] = v & 255; this.b[this.n++] = (v >> 8) & 255; return this; }
  u32(v: number): this { this.grow(4); for (let i = 0; i < 4; i++) this.b[this.n++] = (v >>> (8 * i)) & 255; return this; }
  f64(v: number): this { this.grow(8); new DataView(this.b.buffer).setFloat64(this.n, v, true); this.n += 8; return this; }
  bytes(d: Uint8Array): this { this.grow(d.length); this.b.set(d, this.n); this.n += d.length; return this; }
  chars(s: string): this { this.grow(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); this.b[this.n++] = c & 255; this.b[this.n++] = c >> 8; } return this; }
  wstr(s: string): this { return this.u32(s.length).chars(s); }
  nwstr(s: string | null | undefined): this { return s == null ? this.u32(0xffffffff) : this.wstr(s); }
  /** One record: header then payload. */
  rec(type: number, payload?: Wr | Uint8Array): this {
    const data = payload instanceof Wr ? payload.out() : payload ?? new Uint8Array(0);
    if (type < 0x80) this.u8(type);
    else this.u8((type & 0x7f) | 0x80).u8(type >> 7);
    let n = data.length;
    do { let x = n & 0x7f; n >>>= 7; if (n) x |= 0x80; this.u8(x); } while (n);
    return this.bytes(data);
  }
  out(): Uint8Array { return this.b.slice(0, this.n); }
}

export const utf16 = (b: Uint8Array): string => {
  let s = "";
  for (let i = 0; i + 1 < b.length; i += 2) s += String.fromCharCode(b[i]! | (b[i + 1]! << 8));
  return s;
};

// Record types used here ([MS-XLSB] 2.3.2).
export const T = {
  RowHdr: 0, CellBlank: 1, CellRk: 2, CellError: 3, CellBool: 4, CellReal: 5, CellSt: 6, CellIsst: 7,
  FmlaString: 8, FmlaNum: 9, FmlaBool: 10, FmlaError: 11,
  ShortBlank: 12, ShortRk: 13, ShortError: 14, ShortBool: 15, ShortReal: 16, ShortSt: 17, ShortIsst: 18,
  SSTItem: 19, FRTBegin: 35, FRTEnd: 36, ACBegin: 37, ACEnd: 38, Name: 39,
  Font: 43, Fmt: 44, Fill: 45, Border: 46, XF: 47, Style: 48, ColInfo: 60, CellRString: 62,
  FileVersion: 128, BeginSheet: 129, EndSheet: 130, BeginBook: 131, EndBook: 132,
  BeginWsViews: 133, EndWsViews: 134, BeginBookViews: 135, EndBookViews: 136, BeginWsView: 137, EndWsView: 138,
  BeginBundleShs: 143, EndBundleShs: 144, BeginSheetData: 145, EndSheetData: 146, WsProp: 147, WsDim: 148,
  Pane: 151, Sel: 152, WbProp: 153, BundleSh: 156, CalcProp: 157, BookView: 158, BeginSst: 159, EndSst: 160,
  MergeCell: 176, BeginMergeCells: 177, EndMergeCells: 178, BeginStyleSheet: 278, EndStyleSheet: 279,
  BeginExternals: 353, EndExternals: 354, SupBookSrc: 355, SupSelf: 357, SupSame: 358, ExternSheet: 362,
  BeginColInfos: 390, EndColInfos: 391, ArrFmla: 426, ShrFmla: 427,
  Margins: 476, PrintOptions: 477, PageSetup: 478, BeginHeaderFooter: 479, EndHeaderFooter: 480,
  WsFmtInfo: 485, HLink: 494, BookProtection: 534, SheetProtection: 535, Drawing: 550, LegacyDrawing: 551,
  BeginFills: 603, EndFills: 604, BeginFonts: 611, EndFonts: 612, BeginBorders: 613, EndBorders: 614,
  BeginFmts: 615, EndFmts: 616, BeginCellXFs: 617, EndCellXFs: 618, BeginStyles: 619, EndStyles: 620,
  BeginCellStyleXFs: 626, EndCellStyleXFs: 627,
  BeginComments: 628, EndComments: 629, BeginCommentAuthors: 630, EndCommentAuthors: 631, CommentAuthor: 632,
  BeginCommentList: 633, EndCommentList: 634, BeginComment: 635, EndComment: 636, CommentText: 637,
  SupAddin: 667,
} as const;
