import { parseXmlOpt, serializeXml, type Sheet, type SheetOleObject, type Workbook } from "../../core/model";
import { pxToEmu, type ChartAnchor } from "../../core/chart-model";

// Write a moved or resized OLE object's placement back. Excel keeps it in up to three places, all
// of which must agree: the worksheet's objectPr anchor, the legacy VML x:Anchor, and the hidden
// twin shape in the DrawingML part. Nothing else in any of them is touched.

const kid = (p: Element, local: string): Element | undefined => Array.from(p.children).find((c) => c.localName === local);

/** Rewrite an xdr-style <from>/<to> pair in place (EMU offsets). */
function patchFromTo(anchorEl: Element, a: ChartAnchor): void {
  const corner = (tag: "from" | "to", col: number, colOff: number, row: number, rowOff: number): void => {
    const c = kid(anchorEl, tag);
    if (!c) return;
    const put = (local: string, v: number): void => { const e = kid(c, local); if (e) e.textContent = String(v); };
    put("col", col - 1); put("colOff", pxToEmu(colOff)); put("row", row - 1); put("rowOff", pxToEmu(rowOff));
  };
  corner("from", a.fromCol, a.fromColOff, a.fromRow, a.fromRowOff);
  corner("to", a.toCol, a.toColOff, a.toRow, a.toRowOff);
}

function patchWorksheet(sheet: Sheet, ole: SheetOleObject): void {
  if (!sheet.doc || !ole.shapeId) return;
  for (const el of Array.from(sheet.doc.getElementsByTagName("*"))) {
    if (el.localName !== "oleObject" || el.getAttribute("shapeId") !== ole.shapeId) continue;
    const pr = kid(el, "objectPr");
    const anchorEl = pr && kid(pr, "anchor");
    if (anchorEl) { patchFromTo(anchorEl, ole.anchor); sheet.layoutDirty = true; }
  }
}

function patchVml(wb: Workbook, ole: SheetOleObject): void {
  if (!ole.vmlPath || !ole.shapeId || !wb.files[ole.vmlPath]) return;
  const doc = parseXmlOpt(wb.files[ole.vmlPath]);
  if (!doc) return;
  const a = ole.anchor;
  const r = Math.round;
  for (const shape of Array.from(doc.getElementsByTagName("*"))) {
    if (shape.localName !== "shape" || (/(\d+)$/.exec(shape.getAttribute("id") ?? "") ?? [])[1] !== ole.shapeId) continue;
    const client = kid(shape, "ClientData");
    const at = client && kid(client, "Anchor");
    if (!at) return;
    at.textContent = `${a.fromCol - 1}, ${r(a.fromColOff)}, ${a.fromRow - 1}, ${r(a.fromRowOff)}, ${a.toCol - 1}, ${r(a.toColOff)}, ${a.toRow - 1}, ${r(a.toRowOff)}`;
    wb.files[ole.vmlPath] = serializeXml(doc);
    return;
  }
}

function patchDrawingTwin(wb: Workbook, ole: SheetOleObject): void {
  if (!ole.drawingPath || !ole.shapeId || !wb.files[ole.drawingPath]) return;
  const doc = parseXmlOpt(wb.files[ole.drawingPath]);
  if (!doc) return;
  const spid = `_x0000_s${ole.shapeId}`;
  for (const ext of Array.from(doc.getElementsByTagName("*"))) {
    if (ext.localName !== "compatExt" || ext.getAttribute("spid") !== spid) continue;
    let anchorEl: Element | null = ext;
    while (anchorEl && !/Anchor$/.test(anchorEl.localName)) anchorEl = anchorEl.parentElement;
    if (!anchorEl) return;
    patchFromTo(anchorEl, ole.anchor);
    wb.files[ole.drawingPath] = serializeXml(doc);
    return;
  }
}

/** Persist every moved / resized OLE object. */
export function writeXlsxOleObjects(wb: Workbook): void {
  for (const sheet of wb.sheets) {
    for (const ole of sheet.oleObjects ?? []) {
      if (!ole.dirty) continue;
      patchWorksheet(sheet, ole);
      patchVml(wb, ole);
      patchDrawingTwin(wb, ole);
      ole.dirty = false;
    }
  }
}
