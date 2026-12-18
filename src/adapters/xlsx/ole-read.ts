import { parseXmlOpt, type Sheet, type SheetOleObject } from "../../core/model";
import type { ChartAnchor } from "../../core/chart-model";
import { previewDataUri } from "../../core/preview";
import { anchorOf, relMap, resolvePart } from "./chart-read";

// Embedded OLE objects on a worksheet (ECMA-376 Part 1, 18.3.1.59 oleObject). The worksheet lists
// them in <oleObjects>; Excel 2010+ wraps each in mc:AlternateContent whose x14 choice carries an
// <objectPr> with the anchor and the preview image. Older files place the object through its
// legacy VML shape (x:Anchor) and point the preview from v:imagedata. Both are read; nothing here
// touches the object part itself.

const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const kids = (el: Element, local: string): Element[] => Array.from(el.children).filter((c) => c.localName === local);
const rid = (el: Element | undefined): string | undefined =>
  el ? (el.getAttributeNS(R_NS, "id") ?? Array.from(el.attributes).find((a) => a.localName === "id" && a.prefix)?.value ?? undefined) || undefined : undefined;

/** The VML shapes by numeric shape id: anchor (from x:Anchor) and the preview's relationship id. */
function vmlShapes(files: Record<string, Uint8Array>, vmlPath: string | undefined): Map<string, { anchor?: ChartAnchor; relid?: string }> {
  const out = new Map<string, { anchor?: ChartAnchor; relid?: string }>();
  const doc = vmlPath && files[vmlPath] ? parseXmlOpt(files[vmlPath]) : undefined;
  if (!doc) return out;
  for (const shape of Array.from(doc.getElementsByTagName("*"))) {
    if (shape.localName !== "shape") continue;
    const id = (/_s(\d+)$/.exec(shape.getAttribute("id") ?? "") ?? /(\d+)$/.exec(shape.getAttribute("id") ?? ""))?.[1];
    if (!id) continue;
    const img = Array.from(shape.children).find((c) => c.localName === "imagedata");
    const relid = img ? Array.from(img.attributes).find((a) => a.localName === "relid")?.value : undefined;
    const client = Array.from(shape.children).find((c) => c.localName === "ClientData");
    const raw = client ? Array.from(client.children).find((c) => c.localName === "Anchor")?.textContent ?? "" : "";
    // LeftColumn, LeftOffset, TopRow, TopOffset, RightColumn, RightOffset, BottomRow, BottomOffset (px).
    const p = raw.split(",").map((s) => Number(s.trim()));
    const anchor = p.length >= 8 && p.every(Number.isFinite)
      ? { fromCol: p[0]! + 1, fromColOff: p[1]!, fromRow: p[2]! + 1, fromRowOff: p[3]!, toCol: p[4]! + 1, toColOff: p[5]!, toRow: p[6]! + 1, toRowOff: p[7]! }
      : undefined;
    out.set(id, { anchor, relid });
  }
  return out;
}

/** The drawing part holding the hidden twin shape Excel 2010+ writes for each object, if any. */
function compatDrawing(files: Record<string, Uint8Array>, drawings: string[], shapeId: string): string | undefined {
  for (const path of drawings) {
    const text = files[path] ? new TextDecoder().decode(files[path]) : "";
    if (text.includes(`spid="_x0000_s${shapeId}"`)) return path;
  }
  return undefined;
}

/** Populate sheet.oleObjects from the worksheet's <oleObjects>. */
export function readOleObjects(sheet: Sheet, files: Record<string, Uint8Array>): void {
  if (!sheet.path || !sheet.doc) return;
  const blocks = Array.from(sheet.doc.documentElement.children).filter((c) => c.localName === "oleObjects");
  if (!blocks.length) return;
  const relsPath = sheet.path.replace(/worksheets\/(sheet[^/]+\.xml)$/i, "worksheets/_rels/$1.rels");
  const rels = relMap(files, relsPath);
  const vmlRel = rels.byType.find((r) => /vmlDrawing/i.test(r.type));
  const vmlPath = vmlRel ? resolvePart("xl/worksheets", vmlRel.target) : undefined;
  const vml = vmlShapes(files, vmlPath);
  const vmlRels = vmlPath ? relMap(files, vmlPath.replace(/([^/]+)$/, "_rels/$1.rels")).byId : new Map<string, string>();
  const drawings = rels.byType.filter((r) => /\/drawing$/i.test(r.type)).map((r) => resolvePart("xl/worksheets", r.target));

  const out: SheetOleObject[] = [];
  const seen = new Set<string>();
  // The mc:Choice copy comes first in document order and is the one carrying objectPr.
  const els = blocks.flatMap((b) => Array.from(b.getElementsByTagName("*")).filter((e) => e.localName === "oleObject"));
  for (const el of els) {
    const shapeId = el.getAttribute("shapeId") ?? undefined;
    const key = shapeId ?? rid(el) ?? String(out.length);
    if (seen.has(key)) continue;
    seen.add(key);
    const pr = kids(el, "objectPr")[0];
    const prAnchor = pr ? kids(pr, "anchor")[0] : undefined;
    const shape = shapeId ? vml.get(shapeId) : undefined;
    const anchor = (prAnchor ? anchorOf(prAnchor) : null) ?? shape?.anchor;
    if (!anchor) continue;
    // Preview: objectPr's image relationship (sheet rels), else the VML shape's imagedata.
    const prImg = rid(pr);
    let media: string | undefined;
    if (prImg && rels.byId.has(prImg)) media = resolvePart("xl/worksheets", rels.byId.get(prImg)!);
    else if (shape?.relid && vmlRels.has(shape.relid)) media = resolvePart(vmlPath!.replace(/\/[^/]+$/, ""), vmlRels.get(shape.relid)!);
    const progId = el.getAttribute("progId") ?? undefined;
    const name = pr?.getAttribute("altText") ?? undefined;
    out.push({
      anchor,
      ...(progId ? { progId } : {}),
      ...(name ? { name } : {}),
      ...(media ? { dataUri: previewDataUri(files[media]) } : {}),
      ...(el.getAttribute("dvAspect") === "DVASPECT_ICON" ? { asIcon: true } : {}),
      ...(shapeId ? { shapeId } : {}),
      ...(vmlPath && shapeId && vml.has(shapeId) ? { vmlPath } : {}),
    });
    const twin = shapeId ? compatDrawing(files, drawings, shapeId) : undefined;
    if (twin) out[out.length - 1]!.drawingPath = twin;
  }
  if (out.length) sheet.oleObjects = out;
}
