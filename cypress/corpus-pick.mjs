// Picks a varied, deterministic sample of the local corpus (test/corpus/local) for the UI e2e
// sweep: big, styled, formula-heavy, merged, frozen and non-Latin files. Absent folder: [].
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";
import { unzipSync, strFromU8 } from "fflate";

const MAX_BYTES = 6 * 1024 * 1024; // keeps one file's open, save and reopen under a few seconds

const hash = (s) => {
  let h = 2166136261;
  for (let i = 0; i < s.length; i++) h = Math.imul(h ^ s.charCodeAt(i), 16777619) >>> 0;
  return h;
};

/** Feature tags of a zip workbook, read from its first sheet, strings and styles. */
function zipTags(path, kind) {
  let files;
  try {
    const wanted = kind === "xlsx"
      ? (n) => /^xl\/(worksheets\/sheet1\.xml|sharedStrings\.xml|styles\.xml)$/.test(n)
      : (n) => n === "content.xml" || n === "settings.xml";
    files = unzipSync(readFileSync(path), { filter: (f) => wanted(f.name) && f.originalSize < 40e6 });
  } catch {
    return null; // not a zip (encrypted, broken): leave it to the corpus sweeps
  }
  const text = Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strFromU8(v)]));
  const tags = new Set();
  if (kind === "xlsx") {
    const sh = text["xl/worksheets/sheet1.xml"] ?? "";
    const ss = text["xl/sharedStrings.xml"] ?? "";
    if (!sh) return null;
    if (/<mergeCell /.test(sh)) tags.add("merged");
    if (/state="frozen"/.test(sh)) tags.add("frozen");
    if (/<f[ >]/.test(sh)) tags.add("formulas");
    if (/t="shared"/.test(sh)) tags.add("shared");
    if (/t="array"/.test(sh)) tags.add("array");
    if ((text["xl/styles.xml"] ?? "").length > 20000) tags.add("styled");
    if (/[Ѐ-ӿ]/.test(ss + sh)) tags.add("cyrillic");
    else if (/[぀-鿿가-힯֐-ۿ]/.test(ss + sh)) tags.add("nonlatin");
  } else {
    const c = text["content.xml"] ?? "";
    if (!c) return null;
    if (/number-columns-spanned="[2-9]|number-rows-spanned="[2-9]/.test(c)) tags.add("merged");
    if (/HorizontalSplitMode" config:type="short">2|VerticalSplitMode" config:type="short">2/.test(text["settings.xml"] ?? "")) tags.add("frozen");
    if (/table:formula=/.test(c)) tags.add("formulas");
    if (/table:number-matrix-columns-spanned/.test(c)) tags.add("array");
    if ((c.match(/<style:style /g) ?? []).length > 60) tags.add("styled");
    if (/[Ѐ-ӿ]/.test(c)) tags.add("cyrillic");
    else if (/[぀-鿿가-힯֐-ۿ]/.test(c)) tags.add("nonlatin");
  }
  return tags;
}

/** Up to `count` files of one kind, round-robin over the feature tags, then the biggest and the rest. */
function pickKind(dir, kind, count) {
  if (!existsSync(dir) || count <= 0) return [];
  const all = readdirSync(dir)
    .filter((n) => n.toLowerCase().endsWith("." + kind))
    .map((n) => ({ name: n, path: join(dir, n), size: statSync(join(dir, n)).size }))
    .filter((f) => f.size > 0 && f.size <= MAX_BYTES)
    .sort((a, b) => hash(a.name) - hash(b.name));
  const picked = new Map();
  const take = (f, why) => { if (picked.size < count && !picked.has(f.path)) picked.set(f.path, { path: f.path, kind, why }); };
  if (kind === "xls") {
    // Binary: spread over the size range, so big and small workbooks both come up.
    const bySize = [...all].sort((a, b) => a.size - b.size);
    for (let i = 0; i < count && bySize.length; i++) take(bySize[Math.floor(((i + 0.5) * bySize.length) / count)], "size");
    return [...picked.values()];
  }
  const buckets = new Map();
  for (const f of all.slice(0, 600)) {
    const tags = zipTags(f.path, kind);
    if (!tags) continue;
    f.tags = tags;
    for (const t of tags) (buckets.get(t) ?? buckets.set(t, []).get(t)).push(f);
  }
  for (const f of [...all].filter((f) => f.tags).sort((a, b) => b.size - a.size).slice(0, 3)) take(f, "big");
  const order = ["cyrillic", "nonlatin", "merged", "frozen", "shared", "array", "styled", "formulas"];
  for (let round = 0; picked.size < count && round < 40; round++)
    for (const t of order) { const f = buckets.get(t)?.[round]; if (f) take(f, t); }
  for (const f of all) if (f.tags) take(f, "any");
  return [...picked.values()];
}

/** The sample: [{ path, kind, why }]. Counts default to 40 xlsx, 15 xls, 15 ods. */
export function pickCorpus(root, counts = { xlsx: 40, xls: 15, ods: 15 }) {
  if (!existsSync(root)) return [];
  return ["xlsx", "xls", "ods"].flatMap((k) => pickKind(join(root, k), k, counts[k] ?? 0));
}
