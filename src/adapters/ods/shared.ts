// Shared ODS (ODF spreadsheet) namespaces, formula syntax conversion and
// length/colour parsing, used by the read, write and style modules.
import { excelNamesToOdf } from "../../core/odf-names";
import type { Cell, Phonetic } from "../../core/model";
import { quoteSheetName } from "../../core/names";
import { scanSheetPrefixes, spanPrefix, type SheetPrefix } from "../../core/sheet-span";

export const ODS = {
  office: "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  table: "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  text: "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  style: "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  fo: "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
  number: "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
  xlink: "http://www.w3.org/1999/xlink",
  draw: "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
  svg: "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
  dc: "http://purl.org/dc/elements/1.1/",
  calcext: "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
  loext: "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
};
export const REPEAT_CAP = 1024;

/** Replace text outside single-quoted string literals. */
export function replaceOutsideStrings(s: string, fn: (chunk: string) => string): string {
  let out = "";
  let i = 0;
  while (i < s.length) {
    const q = s.indexOf('"', i);
    const qq = s.indexOf("'", i);
    let next = -1;
    let quote = '"';
    if (q === -1 && qq === -1) next = -1;
    else if (q === -1) {
      next = qq;
      quote = "'";
    } else if (qq === -1) {
      next = q;
      quote = '"';
    } else if (q < qq) {
      next = q;
      quote = '"';
    } else {
      next = qq;
      quote = "'";
    }
    if (next === -1) {
      out += fn(s.slice(i));
      break;
    }
    out += fn(s.slice(i, next));
    const end = s.indexOf(quote, next + 1);
    if (end === -1) {
      out += s.slice(next);
      break;
    }
    out += s.slice(next, end + 1);
    i = end + 1;
  }
  return out;
}

/** Split on ":" outside single-quoted sheet names. */
function splitRangeParts(inner: string): string[] {
  const parts: string[] = [];
  let cur = "";
  let quoted = false;
  for (const ch of inner) {
    if (ch === "'") quoted = !quoted;
    if (ch === ":" && !quoted) {
      parts.push(cur);
      cur = "";
    } else cur += ch;
  }
  parts.push(cur);
  return parts;
}

/** One ODF reference body ($Sheet1.A1:$Sheet3.B2) in A1 form; two sheets make a 3D span. */
function odfRefToA1(inner: string): string {
  if (!inner || inner.includes("#")) return inner.replace(/\./g, ""); // #REF! etc.
  const parts = splitRangeParts(inner).map((part) => {
    const dot = part.lastIndexOf(".");
    const raw = dot >= 0 ? part.slice(0, dot).replace(/^\$/, "") : "";
    const sheet = raw.startsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
    return { sheet, ref: dot >= 0 ? part.slice(dot + 1) : part };
  });
  const a = parts[0]!;
  const b = parts[1];
  if (!b) return (a.sheet ? quoteSheetName(a.sheet) + "!" : "") + a.ref;
  if (a.sheet && b.sheet && a.sheet.toLowerCase() !== b.sheet.toLowerCase()) {
    const cell = a.ref === b.ref && /^\$?[A-Za-z]+\$?\d+$/.test(a.ref); // A:A must stay a column
    return `${spanPrefix(a.sheet, b.sheet)}!${cell ? a.ref : `${a.ref}:${b.ref}`}`;
  }
  return (a.sheet ? quoteSheetName(a.sheet) + "!" : "") + `${a.ref}:${b.ref}`;
}

/** ODF formula (`of:=[.A1]+[.B1]`) -> A1 (`A1+B1`). */
export function odfToA1(odf: string): string {
  let core = odf.replace(/^of:=/, "").replace(/^=/, "");
  // "!" between references is ODF's intersection operator; A1 writes it as a space.
  core = replaceOutsideStrings(core, (chunk) => chunk.replace(/\[[^\]]*\]|#[^\s!?;()[\]"',]*[!?]?|!/g, (m) => (m === "!" ? " " : m)));
  core = core.replace(/\[([^\]]*)\]/g, (_, inner: string) => odfRefToA1(inner));
  return replaceOutsideStrings(core, (chunk) => chunk.replace(/;/g, ","));
}

const odfSheet = (name: string): string => "$" + quoteSheetName(name);

/** A sheet-prefixed A1 reference (plain or a 3D span) as an ODF bracket reference. */
function prefixedToOdf(p: SheetPrefix): string {
  const [r1, r2] = p.ref.replace(/\s+/g, "").split(":") as [string, string | undefined];
  const first = odfSheet(p.first);
  if (p.last != null) return `[${first}.${r1}:${odfSheet(p.last)}.${r2 ?? r1}]`;
  return r2 ? `[${first}.${r1}:.${r2}]` : `[${first}.${r1}]`;
}

/** A1 (`A1+B1`) -> ODF formula (`of:=[.A1]+[.B1]`). Used only for user-typed formulas. */
export function a1ToOdf(a1: string): string {
  const refRe = /(?<![A-Za-z0-9_.$:])(\$?[A-Z]{1,3}\$?[0-9]+)(?::(\$?[A-Z]{1,3}\$?[0-9]+))?(?![A-Za-z0-9_(!])/g;
  const colRe = /(?<![A-Za-z0-9_.$:])(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})(?![A-Za-z0-9_(:!])/g;
  const rowRe = /(?<![A-Za-z0-9_.$:])(\$?[0-9]{1,7}):(\$?[0-9]{1,7})(?![A-Za-z0-9_.(:!])/g;
  const plain = (text: string): string =>
    replaceOutsideStrings(text, (chunk) =>
      chunk
        .replace(/,/g, ";")
        .replace(refRe, (_m, c1: string, c2?: string) => `[.${c2 ? `${c1}:.${c2}` : c1}]`)
        .replace(colRe, (_m, c1: string, c2: string) => `[.${c1}:.${c2}]`)
        .replace(rowRe, (_m, r1: string, r2: string) => `[.${r1}:.${r2}]`),
    );
  let out = "";
  let at = 0;
  for (const p of scanSheetPrefixes(a1)) {
    if (!p.ref || p.ref === "#REF!") continue; // a sheet-scoped name or an error stays as text
    out += plain(a1.slice(at, p.start)) + prefixedToOdf(p);
    at = p.end;
  }
  // A space between two references is the intersection, which ODF spells "!".
  return "of:=" + replaceOutsideStrings(excelNamesToOdf(out + plain(a1.slice(at))), (chunk) => chunk.replace(/\]\s+\[/g, "]!["));
}

/** A cell's own paragraphs: not those of its notes or of a frame (text box, object) it anchors. */
export function odsCellParas(cell: Element): Element[] {
  return Array.from(cell.getElementsByTagName("text:p")).filter((p) => {
    for (let n = p.parentElement; n && n !== cell; n = n.parentElement)
      if (n.localName === "annotation" || n.namespaceURI === "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0") return false;
    return true;
  });
}

export function odsCellText(cell: Element): string {
  return odsCellParas(cell)
    .map((p) => p.textContent ?? "")
    .join("\n");
}

/** An internal ODF link target ("#$'My sheet'.$B$2") in the editor's "'My sheet'!$B$2" form. */
export function odfLinkToA1(target: string): string {
  const t = target.replace(/^#/, "");
  const dot = t.lastIndexOf(".");
  if (dot < 0) return t; // a named range
  return `${t.slice(0, dot).replace(/^\$/, "")}!${t.slice(dot + 1)}`;
}

/** The editor's internal link ("Sheet2!B2") as an ODF target ("#Sheet2.B2"). */
export function a1LinkToOdf(href: string): string {
  const bang = href.lastIndexOf("!");
  return "#" + (bang < 0 ? href : `${href.slice(0, bang)}.${href.slice(bang + 1)}`);
}

// A cell hyperlink from an ODF <text:a xlink:href>. Internal targets are "#Sheet1.A1"
// (converted to the "Sheet1!A1" form the editor follows); everything else is external.
export function odsCellLink(cell: Element): Cell["link"] {
  const a = cell.getElementsByTagName("text:a")[0];
  if (!a) return undefined;
  const href = a.getAttribute("xlink:href") ?? "";
  if (!href) return undefined;
  if (href.startsWith("#")) return { href: odfLinkToA1(href), internal: true };
  return { href };
}

/**
 * Whether the cell's links cover its whole text: one anchor, spanning everything.
 *
 * ODF can anchor a link to PART of a cell's text, or carry several in one cell; xlsx cannot, and
 * the grid shows one link per cell. That is fine for display, but it must not be mistaken for the
 * file's own shape when writing: rebuilding such a cell around its first link turns text that was
 * never a link into one.
 */
export function odsLinkIsWholeCell(cell: Element): boolean {
  const anchors = Array.from(cell.getElementsByTagName("text:a"));
  if (anchors.length !== 1) return false;
  const anchored = anchors[0]!.textContent ?? "";
  const whole = odsCellParas(cell).map((p) => p.textContent ?? "").join("\n");
  return anchored.length > 0 && anchored === whole;
}

// Cell notes from ODF <office:annotation> (dc:creator + text:p lines), newest last.
export function odsCellComments(cell: Element): Cell["comments"] {
  const out: NonNullable<Cell["comments"]> = [];
  // Counted the way the writer walks them: the cell's own annotation children, in order.
  Array.from(cell.children).filter((c) => c.localName === "annotation").forEach((an, src) => {
    const author = an.getElementsByTagName("dc:creator")[0]?.textContent?.trim() || undefined;
    const text = Array.from(an.getElementsByTagName("text:p")).map((p) => p.textContent ?? "").join("\n").trim();
    if (text) out.push({ author, text, src });
  });
  return out.length ? out : undefined;
}

// Ruby-aware cell text: the base text (plain text + <text:ruby-base>) plus the phonetic
// (furigana) runs from <text:ruby-text>. Without this, textContent folds the reading into
// the value (東京 + トウキョウ run together), the ODF analogue of the xlsx rPh bug.
export function odsCellRich(cell: Element): { text: string; phonetic?: Phonetic[] } {
  const out = { text: "", phonetic: [] as Phonetic[] };
  const walk = (node: Node): void => {
    for (const ch of Array.from(node.childNodes)) {
      if (ch.nodeType === 3) {
        out.text += ch.textContent ?? "";
        continue;
      }
      if (ch.nodeType !== 1) continue;
      const el = ch as Element;
      switch (el.localName) {
        case "ruby": {
          const base = el.getElementsByTagName("text:ruby-base")[0]?.textContent ?? "";
          const reading = el.getElementsByTagName("text:ruby-text")[0]?.textContent ?? "";
          const sb = out.text.length;
          out.text += base;
          if (reading) out.phonetic.push({ sb, eb: out.text.length, reading });
          break;
        }
        case "s":
          out.text += " ".repeat(Math.min(32767, Math.max(1, Number(el.getAttribute("text:c")) || 1)));
          break;
        case "tab":
          out.text += "\t";
          break;
        case "line-break":
          out.text += "\n";
          break;
        default:
          walk(el); // spans and other inline wrappers: descend
      }
    }
  };
  odsCellParas(cell).forEach((p, i) => {
    if (i > 0) out.text += "\n";
    walk(p);
  });
  return out.phonetic.length ? { text: out.text, phonetic: out.phonetic } : { text: out.text };
}

// Convert an ODF length ("2.5cm", "96pt", "1in", "0.45mm", "12px") to CSS px.
export function odsLenToPx(len: string | null | undefined): number | undefined {
  if (!len) return undefined;
  const m = /^([\d.]+)\s*(cm|mm|in|pt|pc|px)?$/.exec(len.trim());
  if (!m) return undefined;
  const v = parseFloat(m[1]!);
  switch (m[2]) {
    case "cm":
      return Math.round((v * 96) / 2.54);
    case "mm":
      return Math.round((v * 96) / 25.4);
    case "in":
      return Math.round(v * 96);
    case "pt":
      return Math.round((v * 96) / 72);
    case "pc":
      return Math.round(v * 16);
    default:
      return Math.round(v); // px or unitless
  }
}

export const odsColorOf = (v: string | null): string | undefined =>
  v && v !== "transparent" && v !== "none" ? (/^#[0-9a-fA-F]{6}$/.test(v) ? v.toLowerCase() : v) : undefined;

// A border value is like "0.5pt solid #000000" or "none"; keep the colour if it draws.
export function odsBorderColor(v: string | null): string | undefined {
  if (!v || v === "none" || /(^|\s)0(\.0+)?(pt|cm|mm|in|px)?\s/.test(" " + v + " ")) return undefined;
  const m = /#[0-9a-fA-F]{6}/.exec(v);
  return m ? m[0].toLowerCase() : "#000000";
}
