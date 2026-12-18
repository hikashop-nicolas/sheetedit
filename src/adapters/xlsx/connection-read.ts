import { parseA1Ref, parseXmlOpt, type Sheet, type SheetDataConnection } from "../../core/model";
import { relMap, resolvePart } from "./chart-read";

// External data ranges (ECMA-376 Part 1, 18.12 Query Table, 18.13 Connections) other than Power
// Query, which has its own panel. A query table is reached from a table part (tableType="queryTable")
// or straight from the worksheet, names its connection by id, and covers the table's range or the
// defined name it shares its name with. sheetedit does not refresh these; it shows where they are.

const kids = (el: Element, local: string): Element[] => Array.from(el.children).filter((c) => c.localName === local);

interface ConnInfo { name: string; kind?: string; description?: string; mashup: boolean }

// What @type names, as the technology's own acronym; the file-based kinds show their source instead.
const KIND: Record<string, string> = { "1": "ODBC", "2": "DAO", "5": "OLE DB", "7": "ADO", "8": "DSP" };

function readConnections(files: Record<string, Uint8Array>): Map<string, ConnInfo> {
  const out = new Map<string, ConnInfo>();
  const doc = files["xl/connections.xml"] ? parseXmlOpt(files["xl/connections.xml"]) : undefined;
  if (!doc) return out;
  for (const c of kids(doc.documentElement, "connection")) {
    const id = c.getAttribute("id");
    if (!id) continue;
    const db = kids(c, "dbPr")[0];
    const web = kids(c, "webPr")[0];
    const text = kids(c, "textPr")[0];
    const mashup = /Microsoft\.Mashup/i.test(db?.getAttribute("connection") ?? "");
    const type = c.getAttribute("type") ?? "";
    const kind = KIND[type] ?? web?.getAttribute("url") ?? text?.getAttribute("sourceFile") ?? c.getAttribute("sourceFile") ?? undefined;
    out.set(id, {
      name: c.getAttribute("name") ?? `Connection ${id}`,
      ...(kind ? { kind } : {}),
      ...(c.getAttribute("description") ? { description: c.getAttribute("description")! } : {}),
      mashup,
    });
  }
  return out;
}

function rangeOf(ref: string | null | undefined): SheetDataConnection["range"] | undefined {
  const [a, b] = (ref ?? "").replace(/\$/g, "").replace(/^.*!/, "").split(":");
  const p = a ? parseA1Ref(a) : null;
  const q = b ? parseA1Ref(b) : p;
  return p && q ? { r1: p.row, c1: p.col, r2: q.row, c2: q.col } : undefined;
}

/** The workbook's defined names, by name, with their sheet scope when they have one. */
function definedNames(files: Record<string, Uint8Array>): { name: string; local?: number; ref: string }[] {
  const doc = files["xl/workbook.xml"] ? parseXmlOpt(files["xl/workbook.xml"]) : undefined;
  if (!doc) return [];
  return Array.from(doc.getElementsByTagName("*"))
    .filter((e) => e.localName === "definedName")
    .map((e) => ({ name: e.getAttribute("name") ?? "", ...(e.getAttribute("localSheetId") != null ? { local: Number(e.getAttribute("localSheetId")) } : {}), ref: e.textContent ?? "" }));
}

/** Populate sheet.dataConnections for one sheet (sheetIndex is its position, for local names). */
export function readSheetConnections(sheet: Sheet, sheetIndex: number, files: Record<string, Uint8Array>): void {
  if (!sheet.path || !files["xl/connections.xml"]) return;
  const conns = readConnections(files);
  if (![...conns.values()].some((c) => !c.mashup)) return;
  const relsPath = sheet.path.replace(/worksheets\/(sheet[^/]+\.xml)$/i, "worksheets/_rels/$1.rels");
  const rels = relMap(files, relsPath).byType;
  const out: SheetDataConnection[] = [];
  const add = (qtPath: string, range: SheetDataConnection["range"] | undefined): void => {
    const qt = files[qtPath] ? parseXmlOpt(files[qtPath])?.documentElement : undefined;
    const conn = qt ? conns.get(qt.getAttribute("connectionId") ?? "") : undefined;
    if (!qt || !conn || conn.mashup || !range) return;
    out.push({ name: conn.name, range, ...(conn.kind ? { kind: conn.kind } : {}), ...(conn.description ? { description: conn.description } : {}) });
  };
  for (const r of rels) {
    if (/\/table$/i.test(r.type)) {
      const tPath = resolvePart("xl/worksheets", r.target);
      const tDoc = files[tPath] ? parseXmlOpt(files[tPath]) : undefined;
      if (!tDoc || tDoc.documentElement.getAttribute("tableType") !== "queryTable") continue;
      const qt = relMap(files, tPath.replace(/([^/]+)$/, "_rels/$1.rels")).byType.find((x) => /queryTable$/i.test(x.type));
      if (qt) add(resolvePart(tPath.replace(/\/[^/]+$/, ""), qt.target), rangeOf(tDoc.documentElement.getAttribute("ref")));
    } else if (/queryTable$/i.test(r.type)) {
      // A query table with no table part covers the defined name it is named after.
      const qtPath = resolvePart("xl/worksheets", r.target);
      const qtName = files[qtPath] ? parseXmlOpt(files[qtPath])?.documentElement.getAttribute("name") : undefined;
      const names = definedNames(files).filter((n) => n.name === qtName);
      const hit = names.find((n) => n.local === sheetIndex) ?? names.find((n) => n.local == null);
      add(qtPath, rangeOf(hit?.ref));
    }
  }
  if (out.length) sheet.dataConnections = out;
}
