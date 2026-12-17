// Package layouts Excel opens but the readers did not: part names with backslashes or other
// capitals than their references, and a workbook part stored somewhere else than xl/workbook.xml.
// They are brought to the usual layout once, on open, so every reader finds its parts.
import { strFromU8, strToU8 } from "fflate";

const OFFICE_DOC = /\/officeDocument$/;

/** "xl/" + "../a.xml" -> "a.xml": a relationship target resolved against its source folder. */
export function resolvePartPath(baseDir: string, target: string): string {
  const raw = target.startsWith("/") ? target.slice(1) : baseDir + target;
  const out: string[] = [];
  for (const seg of raw.replace(/\\/g, "/").split("/")) {
    if (seg === "..") out.pop();
    else if (seg !== "." && seg !== "") out.push(seg);
  }
  return out.join("/");
}

const relTargets = (xml: string): { id: string; type: string; target: string; mode: string }[] =>
  [...xml.matchAll(/<(?:\w+:)?Relationship\b([^>]*)\/?>/g)].map((m) => {
    const a = (n: string): string => new RegExp(`\\b${n}\\s*=\\s*"([^"]*)"`).exec(m[1]!)?.[1] ?? "";
    return { id: a("Id"), type: a("Type"), target: a("Target"), mode: a("TargetMode") };
  });

/** The files of an OOXML package in the layout the readers expect; the same object when nothing needs moving. */
export function normalizeXlsxPackage(input: Record<string, Uint8Array>): Record<string, Uint8Array> {
  let files = input;
  // Backslash part names, as some Windows tools write them.
  if (Object.keys(files).some((k) => k.includes("\\"))) {
    files = {};
    for (const [k, v] of Object.entries(input)) files[k.replace(/\\/g, "/")] = v;
  }
  const byLower = new Map(Object.keys(files).map((k) => [k.toLowerCase(), k]));
  const rename = (from: string, to: string): void => {
    if (from === to || files[to]) return;
    if (files === input) files = { ...input };
    files[to] = files[from]!;
    delete files[from];
    byLower.delete(from.toLowerCase());
    byLower.set(to.toLowerCase(), to);
  };
  // A part referenced with other capitals than it is stored under.
  const exact = (path: string): string | undefined => (files[path] ? path : byLower.get(path.toLowerCase()));
  for (const want of ["[Content_Types].xml", "_rels/.rels"]) {
    const have = exact(want);
    if (have) rename(have, want);
  }
  for (const relsPath of Object.keys(files).filter((k) => /(^|\/)_rels\/[^/]*\.rels$/i.test(k))) {
    const dir = relsPath.replace(/_rels\/[^/]*$/i, "");
    for (const rel of relTargets(strFromU8(files[relsPath]!))) {
      if (rel.mode.toLowerCase() === "external" || !rel.target) continue;
      const path = resolvePartPath(dir, rel.target);
      const have = exact(path);
      if (have) rename(have, path);
    }
  }
  // The workbook where the root relationships put it, moved to xl/workbook.xml with its own
  // relationships made absolute, so the parts it points at stay where they are.
  const rootRels = files["_rels/.rels"] ? strFromU8(files["_rels/.rels"]) : "";
  const doc = relTargets(rootRels).find((r) => OFFICE_DOC.test(r.type));
  const wbPath = doc ? resolvePartPath("", doc.target) : undefined;
  if (wbPath && wbPath !== "xl/workbook.xml" && files[wbPath] && !files["xl/workbook.xml"]) {
    if (files === input) files = { ...input };
    const dir = wbPath.includes("/") ? wbPath.slice(0, wbPath.lastIndexOf("/") + 1) : "";
    const oldRels = `${dir}_rels/${wbPath.slice(dir.length)}.rels`;
    files["xl/workbook.xml"] = files[wbPath]!;
    delete files[wbPath];
    if (files[oldRels]) {
      const xml = strFromU8(files[oldRels]!).replace(/(<(?:\w+:)?Relationship\b[^>]*?\bTarget\s*=\s*")([^"]*)(")([^>]*>)/g, (all, a: string, t: string, q: string, rest: string) =>
        /TargetMode\s*=\s*"External"/i.test(all) ? all : `${a}/${resolvePartPath(dir, t)}${q}${rest}`);
      files["xl/_rels/workbook.xml.rels"] = strToU8(xml);
      delete files[oldRels];
    }
    files["_rels/.rels"] = strToU8(rootRels.replace(/(\bTarget\s*=\s*")[^"]*(")/g, (m, a: string, b: string) => (m.includes(doc!.target) ? `${a}xl/workbook.xml${b}` : m)));
    if (files["[Content_Types].xml"]) {
      const ct = strFromU8(files["[Content_Types].xml"]!);
      files["[Content_Types].xml"] = strToU8(ct.replace(new RegExp(`PartName\\s*=\\s*"/${wbPath.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"`, "i"), 'PartName="/xl/workbook.xml"'));
    }
  }
  return files;
}
