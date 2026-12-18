import type { Cell, Phonetic, Sheet, Workbook } from "../../core/model";
import { ensureCell, getCell, key, lettersToCol, parseXmlOpt, serializeXml } from "../../core/model";
import { isDateFmt, isTimeOnlyFmt, serialToDuration, serialToIso } from "../../core/dates";
import { ODS, a1LinkToOdf, a1ToOdf } from "./shared";
import { CALCEXT_DATE_PERIODS } from "./read";
import { ensureOdsAutoStyles, findOdsStyleByName, internOdsStyle, odsColStyle } from "./styles";
import { writeOdsFreezes } from "./freeze-write";
import { writeOdsProtections } from "./protection-write";
import { writeOdsPrintSetups } from "./print-write";
import { writeOdsDefinedNames } from "./names-write";
// ---------------------------------------------------------------------------
// ods write: cell/row emission and the save pass
// ---------------------------------------------------------------------------

/** Any pending write for a cell (value edit, recalc, or authored link/note/validation). */
/** A row element's closing styled-empty run and the column it starts at, if it has one. */
function styledTail(rowEl: Element): { startCol: number; el: Element } | undefined {
  let col = 1;
  let last: Element | null = null;
  for (let c = rowEl.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName !== "table-cell" && c.localName !== "covered-table-cell") continue;
    const rep = Math.max(1, Number(c.getAttribute("table:number-columns-repeated") || "1"));
    if (!c.nextElementSibling) last = c; else col += rep;
  }
  if (!last || last.localName !== "table-cell" || last.children.length || last.hasAttribute("office:value-type") || last.hasAttribute("table:formula")) return undefined;
  return Number(last.getAttribute("table:number-columns-repeated") || "1") > 64 ? { startCol: col, el: last } : undefined;
}

export function odsCellDirty(cell: Cell): boolean {
  return !!(cell.edited || cell.recomputed || cell.linkDirty || cell.commentsDirty || cell.dvDirty);
}

export function makeOdsCell(doc: Document, cell: Cell, edited: boolean): Element {
  // Untouched cell: clone the original verbatim (preserves dates, formats, rich text, notes).
  if (cell.el && !odsCellDirty(cell)) {
    const clone = cell.el.cloneNode(true) as Element;
    clone.removeAttribute("table:number-columns-repeated");
    clone.removeAttribute("table:number-rows-repeated");
    return clone;
  }
  // Touched cell that has an original element: patch a clone so everything we did not explicitly
  // change (note position/formatting, extra links, unmodelled structure) is preserved.
  if (cell.el) return patchOdsCell(doc, cell);
  // Brand-new cell: build from the model.
  return buildOdsCellFresh(doc, cell, edited);
}

// Remove the value <text:p> children (leaving <office:annotation> etc.) then re-emit the value
// attributes and text, wrapping in a hyperlink and applying furigana as needed.
function applyOdsValue(doc: Document, c: Element, cell: Cell): void {
  for (const ch of Array.from(c.children)) if (ch.localName === "p") c.removeChild(ch);
  for (const a of ["value", "value-type", "date-value", "time-value", "boolean-value", "string-value", "currency"]) c.removeAttributeNS(ODS.office, a);
  c.removeAttributeNS(ODS.calcext, "value-type"); // a stale "error" would outlive the value it described
  const addText = (text: string) => {
    if (text === "") return;
    const p = doc.createElementNS(ODS.text, "text:p");
    // A link that only anchored PART of the old text cannot be re-anchored to new text, and
    // wrapping the whole cell in it would make text a link that never was one. The anchors go
    // with the text they belonged to; the value stays.
    if (cell.link && !cell.linkPartial) {
      const a = doc.createElementNS(ODS.text, "text:a");
      // Carry the original anchor's other attributes (target-frame-name, show, style-name,
      // visited-style-name) across an edit: only the href is ours to decide, and rebuilding the
      // element from scratch silently dropped how the link was meant to open and look.
      const prev = cell.el?.getElementsByTagName("text:a")[0];
      if (prev) for (const at of Array.from(prev.attributes)) {
        if (at.localName === "href" || at.localName === "type") continue;
        a.setAttributeNS(at.namespaceURI, at.name, at.value);
      }
      a.setAttributeNS(ODS.xlink, "xlink:href", cell.link.internal ? a1LinkToOdf(cell.link.href) : cell.link.href);
      a.setAttributeNS(ODS.xlink, "xlink:type", "simple");
      a.textContent = text;
      p.appendChild(a);
    } else {
      p.textContent = text;
    }
    c.appendChild(p);
  };
  if (cell.kind === "n") {
    // Keep the cell's original ODF type (date/time/percentage/currency), or the type a typed date
    // adopted, so an edit does not degrade the cell to a float.
    const vt = cell.odsValueType ?? (isDateFmt(cell.numFmt) ? (isTimeOnlyFmt(cell.numFmt) ? "time" : "date") : undefined);
    const serial = Number(cell.value);
    if (vt === "date" && Number.isFinite(serial) && serialToIso(serial) != null) {
      c.setAttributeNS(ODS.office, "office:value-type", "date");
      c.setAttributeNS(ODS.office, "office:date-value", serialToIso(serial)!);
    } else if (vt === "time" && Number.isFinite(serial)) {
      c.setAttributeNS(ODS.office, "office:value-type", "time");
      c.setAttributeNS(ODS.office, "office:time-value", serialToDuration(serial));
    } else if (vt === "percentage" || vt === "currency") {
      c.setAttributeNS(ODS.office, "office:value-type", vt);
      if (vt === "currency" && cell.odsCurrency) c.setAttributeNS(ODS.office, "office:currency", cell.odsCurrency);
      c.setAttributeNS(ODS.office, "office:value", cell.value);
    } else {
      c.setAttributeNS(ODS.office, "office:value-type", "float");
      c.setAttributeNS(ODS.office, "office:value", cell.value);
    }
    addText(cell.display ?? cell.value);
  } else if (cell.kind === "b") {
    c.setAttributeNS(ODS.office, "office:value-type", "boolean");
    c.setAttributeNS(ODS.office, "office:boolean-value", cell.value === "TRUE" ? "true" : "false");
    addText(cell.value);
  } else if (cell.kind === "e" && cell.formula != null) {
    // An error result, as LibreOffice writes and reads one back.
    c.setAttributeNS(ODS.office, "office:value-type", "string");
    c.setAttributeNS(ODS.office, "office:string-value", "");
    c.setAttributeNS(ODS.calcext, "calcext:value-type", "error");
    addText(cell.value);
  } else if (cell.kind === "s" || cell.kind === "e") {
    c.setAttributeNS(ODS.office, "office:value-type", "string");
    // A linked cell must NOT carry office:string-value: LibreOffice treats it as authoritative and
    // discards the rich <text:a>, so the value lives only in the text:p (the anchor text).
    // Runs win over the cell's link when any of them carries its own, because that cell's links
    // belong to its pieces and flattening them into one anchor is what used to lose them. A link
    // the USER just set is the exception: they asked for a whole-cell link, so they get one.
    if (cell.richRuns?.length && (!cell.link || (!cell.linkDirty && cell.richRuns.some((r) => r.link)))) {
      // Rich text: one <text:span> per formatted run, plain text for unformatted runs.
      c.removeAttributeNS(ODS.office, "string-value"); // spans are authoritative; a string-value would flatten them
      c.appendChild(makeRunsP(doc, cell.richRuns));
    } else {
      if (!cell.link) c.setAttributeNS(ODS.office, "office:string-value", cell.value);
      if (cell.phonetic?.length) c.appendChild(makeRubyP(doc, cell.value, cell.phonetic));
      else addText(cell.value);
    }
  }
}

// Write the cell's notes back. Each note read from the file carries the position of its
// <office:annotation> (src): an unchanged one keeps its element byte for byte, an edited one keeps
// its element (position, creator, date) with new paragraphs, a new one gets a fresh element, and an
// annotation no note points at any more is removed.
function patchOdsAnnotations(doc: Document, c: Element, cell: Cell): void {
  const anns = Array.from(c.children).filter((x) => x.localName === "annotation");
  const textOf = (an: Element): string => Array.from(an.getElementsByTagName("text:p")).map((p) => p.textContent ?? "").join("\n").trim();
  const ordered: Element[] = [];
  for (const cm of cell.comments ?? []) {
    let ann = cm.src != null ? anns[cm.src] : undefined;
    if (ann && textOf(ann) === cm.text) { ordered.push(ann); continue; }
    if (!ann) {
      ann = doc.createElementNS(ODS.office, "office:annotation");
      if (cm.author) { const cr = doc.createElementNS(ODS.dc, "dc:creator"); cr.textContent = cm.author; ann.appendChild(cr); }
    }
    for (const p of Array.from(ann.children).filter((x) => x.localName === "p")) ann.removeChild(p);
    if (!ann.getElementsByTagName("dc:date").length) { const dt = doc.createElementNS(ODS.dc, "dc:date"); dt.textContent = new Date().toISOString().slice(0, 19); ann.appendChild(dt); }
    // One paragraph per line, which is how the reader joins them back.
    for (const line of cm.text.split("\n")) { const ap = doc.createElementNS(ODS.text, "text:p"); ap.textContent = line; ann.appendChild(ap); }
    ordered.push(ann);
  }
  // Re-seat them where the annotation block was (annotations precede the cell's text).
  let ref: Node | null = anns.length ? anns[anns.length - 1]!.nextSibling : c.firstChild;
  while (ref && anns.includes(ref as Element)) ref = ref.nextSibling;
  for (const a of anns) if (!ordered.includes(a)) c.removeChild(a);
  for (const a of ordered) c.insertBefore(a, ref);
}

/** The text a cell element currently shows, joined the way the reader joins it. */
const odsTextOf = (c: Element): string =>
  Array.from(c.children).filter((e) => e.localName === "p").map((p) => p.textContent ?? "").join("\n");

/** Whether the element's value attributes already state the cell's value, not just its text. */
function odsValueMatches(c: Element, cell: Cell): boolean {
  const vt = c.getAttribute("office:value-type");
  const err = c.getAttribute("calcext:value-type") === "error";
  if (cell.kind === "e") return (vt === "string" && err) || vt === "error";
  if (err) return false;
  if (cell.kind === "n") {
    const n = Number(cell.value);
    if (vt === "date") return c.getAttribute("office:date-value") === serialToIso(n);
    if (vt === "time") return c.getAttribute("office:time-value") === serialToDuration(n);
    return (vt === "float" || vt === "percentage" || vt === "currency") && Number(c.getAttribute("office:value")) === n;
  }
  if (cell.kind === "b") return vt === "boolean" && (c.getAttribute("office:boolean-value") === "true") === (cell.value === "TRUE");
  if (vt == null) return cell.value === "";
  return vt === "string" && (c.getAttribute("office:string-value") ?? odsTextOf(c)) === cell.value;
}

function patchOdsCell(doc: Document, cell: Cell): Element {
  const c = cell.el!.cloneNode(true) as Element;
  c.removeAttribute("table:number-columns-repeated");
  c.removeAttribute("table:number-rows-repeated");
  if (cell.style) c.setAttributeNS(ODS.table, "table:style-name", cell.style);
  else c.removeAttributeNS(ODS.table, "style-name");
  if (cell.dvDirty) {
    if (cell.odsValidationName) c.setAttributeNS(ODS.table, "table:content-validation-name", cell.odsValidationName);
    else c.removeAttributeNS(ODS.table, "content-validation-name");
  }
  if (cell.commentsDirty) patchOdsAnnotations(doc, c, cell);
  if (cell.edited || cell.recomputed || cell.linkDirty) {
    if (cell.edited) {
      if (cell.formula != null) c.setAttributeNS(ODS.table, "table:formula", a1ToOdf(cell.formula));
      else c.removeAttributeNS(ODS.table, "formula");
      const m = cell.formula != null && cell.arrayRef ? /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(cell.arrayRef) : null;
      if (m) {
        const w = lettersToCol(m[3]!) - lettersToCol(m[1]!) + 1, h = Number(m[4]) - Number(m[2]) + 1;
        c.setAttributeNS(ODS.table, "table:number-matrix-columns-spanned", String(w));
        c.setAttributeNS(ODS.table, "table:number-matrix-rows-spanned", String(h));
      } else {
        c.removeAttributeNS(ODS.table, "number-matrix-columns-spanned");
        c.removeAttributeNS(ODS.table, "number-matrix-rows-spanned");
      }
    }
    // Rebuilding the text loses whatever it was made of: part-of-cell links, several links, spans.
    // A recalc that lands on the same text, or a re-entry of the value already there, has no
    // reason to pay that, so leave the paragraphs exactly as they are. Only when there is no
    // structure of our own to write: furigana and rich runs ARE that structure, and authoring
    // either leaves the text identical while still having to be emitted.
    if (!cell.linkDirty && !cell.phonetic?.length && !cell.richRuns?.length && odsTextOf(c) === (cell.display ?? cell.value) && odsValueMatches(c, cell)) return c;
    applyOdsValue(doc, c, cell);
  }
  return c;
}

function buildOdsCellFresh(doc: Document, cell: Cell, edited: boolean): Element {
  const c = doc.createElementNS(ODS.table, "table:table-cell");
  if (cell.style) c.setAttributeNS(ODS.table, "table:style-name", cell.style);
  if (cell.odsValidationName) c.setAttributeNS(ODS.table, "table:content-validation-name", cell.odsValidationName);
  const formulaToWrite = edited && cell.formula != null ? a1ToOdf(cell.formula) : cell.odfFormula;
  if (formulaToWrite) c.setAttributeNS(ODS.table, "table:formula", formulaToWrite);
  // A note is an <office:annotation> child, emitted before the value text.
  for (const cm of cell.comments ?? []) {
    const an = doc.createElementNS(ODS.office, "office:annotation");
    if (cm.author) { const cr = doc.createElementNS(ODS.dc, "dc:creator"); cr.textContent = cm.author; an.appendChild(cr); }
    const dt = doc.createElementNS(ODS.dc, "dc:date"); dt.textContent = new Date().toISOString().slice(0, 19); an.appendChild(dt);
    const ap = doc.createElementNS(ODS.text, "text:p"); ap.textContent = cm.text; an.appendChild(ap);
    c.appendChild(an);
  }
  applyOdsValue(doc, c, cell);
  return c;
}

// A <text:p> that renders base text with furigana as <text:ruby> over base[sb..eb).
function makeRubyP(doc: Document, base: string, runs: Phonetic[]): Element {
  const p = doc.createElementNS(ODS.text, "text:p");
  let pos = 0;
  for (const ph of [...runs].filter((x) => x.reading).sort((a, b) => a.sb - b.sb)) {
    const sb = Math.max(pos, Math.min(base.length, ph.sb));
    const eb = Math.max(sb, Math.min(base.length, ph.eb || base.length));
    if (sb > pos) p.appendChild(doc.createTextNode(base.slice(pos, sb)));
    const ruby = doc.createElementNS(ODS.text, "text:ruby");
    const rb = doc.createElementNS(ODS.text, "text:ruby-base");
    rb.textContent = base.slice(sb, eb);
    const rt = doc.createElementNS(ODS.text, "text:ruby-text");
    rt.textContent = ph.reading;
    ruby.appendChild(rb);
    ruby.appendChild(rt);
    p.appendChild(ruby);
    pos = eb;
  }
  if (pos < base.length) p.appendChild(doc.createTextNode(base.slice(pos)));
  return p;
}

// A <text:p> for rich text: each formatted run becomes a <text:span> with an interned text-family
// automatic style; unformatted runs stay as bare text nodes.
function makeRunsP(doc: Document, runs: import("../../core/model").TextRun[]): Element {
  const p = doc.createElementNS(ODS.text, "text:p");
  const autoStyles = ensureOdsAutoStyles(doc);
  // A run that carries a link is wrapped in its own anchor, which is how ODF puts a hyperlink on
  // part of a cell's text. Everything else in the paragraph stays where it was, so a cell with two
  // links keeps both.
  const anchor = (run: import("../../core/model").TextRun, inner: Node): Element => {
    const a = doc.createElementNS(ODS.text, "text:a");
    a.setAttributeNS(ODS.xlink, "xlink:href", run.link!.internal ? a1LinkToOdf(run.link!.href) : run.link!.href);
    a.setAttributeNS(ODS.xlink, "xlink:type", "simple");
    a.appendChild(inner);
    return a;
  };
  for (const run of runs) {
    if (run.text === "") continue;
    const hasStyle = run.bold || run.italic || run.underline || run.strike || run.size || run.color || run.font;
    if (!hasStyle) {
      const text = doc.createTextNode(run.text);
      p.appendChild(run.link ? anchor(run, text) : text);
      continue;
    }
    const st = doc.createElementNS(ODS.style, "style:style");
    const tp = doc.createElementNS(ODS.style, "style:text-properties");
    if (run.bold) tp.setAttributeNS(ODS.fo, "fo:font-weight", "bold");
    if (run.italic) tp.setAttributeNS(ODS.fo, "fo:font-style", "italic");
    if (run.underline) { tp.setAttributeNS(ODS.style, "style:text-underline-style", "solid"); tp.setAttributeNS(ODS.style, "style:text-underline-width", "auto"); tp.setAttributeNS(ODS.style, "style:text-underline-color", "font-color"); }
    if (run.strike) tp.setAttributeNS(ODS.style, "style:text-line-through-style", "solid");
    if (run.size) tp.setAttributeNS(ODS.fo, "fo:font-size", `${run.size}pt`);
    if (run.color) tp.setAttributeNS(ODS.fo, "fo:color", run.color);
    if (run.font) tp.setAttributeNS(ODS.style, "style:font-name", run.font);
    st.appendChild(tp);
    const name = internOdsStyle(doc, autoStyles, "text", "T", st);
    const span = doc.createElementNS(ODS.text, "text:span");
    span.setAttributeNS(ODS.text, "text:style-name", name);
    span.textContent = run.text;
    p.appendChild(run.link ? anchor(run, span) : span);
  }
  return p;
}

// --- ods cell-content authoring (hyperlinks, notes) -----------------------
// These set a per-aspect dirty flag (not `edited`), so makeOdsCell patches the original cell
// element in place: only the link / note / validation is changed, everything else (value, other
// notes' position + formatting, unmodelled structure) is preserved.

/** Set or (link === null) remove a cell hyperlink. */
export function setOdsHyperlink(sheet: Sheet, r: number, c: number, link: Cell["link"] | null): void {
  const cell = ensureCell(sheet, r, c);
  cell.link = link ?? undefined;
  // A link the user sets covers the whole cell by definition, whatever the file had before.
  cell.linkPartial = undefined;
  cell.linkDirty = true;
}

/** Add/replace or (text === null) remove the cell's note. The grid shows one note per cell, so
    this acts on the FIRST; any further annotation the file carries is left alone rather than
    thrown away with it. */
export function setOdsComment(sheet: Sheet, r: number, c: number, text: string | null, author = "sheetedit"): void {
  const cell = ensureCell(sheet, r, c);
  const [first, ...rest] = cell.comments ?? [];
  const next = text ? [first ? { ...first, text } : { author, text }, ...rest] : rest;
  cell.comments = next.length ? next : undefined;
  cell.commentsDirty = true;
}

/** Set every note on a cell at once: `texts[i]` replaces note i (empty or null removes it) and
    texts past the existing notes add new ones. An ODF cell may carry any number of annotations. */
export function setOdsComments(sheet: Sheet, r: number, c: number, texts: (string | null)[], author = "sheetedit"): void {
  const cell = ensureCell(sheet, r, c);
  const cur = cell.comments ?? [];
  const next: NonNullable<Cell["comments"]> = [];
  texts.forEach((raw, i) => {
    const text = raw?.trim();
    if (!text) return;
    const old = cur[i];
    next.push(old ? { ...old, text } : { author, text });
  });
  cell.comments = next.length ? next : undefined;
  cell.commentsDirty = true;
}

// An A1 range ("Sheet2!A1:A9" / "A1:A9") -> an ODF list address "[Sheet2.A1:.A9]" / "[.A1:.A9]".
function a1RangeToOdfAddr(ref: string): string {
  const m = /^(?:'([^']+)'|([^!]+))!(.+)$/.exec(ref);
  const sheetName = m ? (m[1] ?? m[2]) : "";
  const body = (m ? m[3]! : ref).replace(/\$/g, "");
  const [a, b] = body.split(":");
  const first = sheetName ? `${sheetName}.${a}` : `.${a}`;
  return b ? `[${first}:.${b}]` : `[${first}]`;
}

/** Add or (spec === null) remove a list data validation over the given ranges (1-based inclusive). */
/** An ODF content-validation condition for a non-list rule. The syntax LibreOffice accepts (verified
    by round-trip): between/not-between use `is-(not-)between(a,b)` with a COMMA; the other operators
    use `fn()OP a` with NO spaces and `<>` for not-equal; the whole condition carries one `of:` prefix. */
function odsDvCondition(spec: import("../../core/model").DvSpec): string {
  // Operands are held in A1 form; one already written in ODF brackets is kept as given.
  const odf = (s: string): string => (s.includes("[") ? s : a1ToOdf(s).replace(/^of:=/, ""));
  const a = odf(spec.formula1 ?? ""), b = odf(spec.formula2 ?? ""), op = spec.operator ?? "between";
  if (spec.type === "custom") return `of:is-true-formula(${a})`;
  const opExpr = (fn: string): string => {
    switch (op) {
      case "between": return `${fn}-is-between(${a},${b})`;
      case "notBetween": return `${fn}-is-not-between(${a},${b})`;
      case "notEqual": return `${fn}()<>${a}`;
      case "greaterThan": return `${fn}()>${a}`;
      case "lessThan": return `${fn}()<${a}`;
      case "greaterThanOrEqual": return `${fn}()>=${a}`;
      case "lessThanOrEqual": return `${fn}()<=${a}`;
      default: return `${fn}()=${a}`;
    }
  };
  if (spec.type === "textLength") return `of:${opExpr("cell-content-text-length")}`;
  const typeFn: Record<string, string> = { whole: "cell-content-is-whole-number", decimal: "cell-content-is-decimal-number", date: "cell-content-is-date", time: "cell-content-is-time" };
  const fn = spec.type ? typeFn[spec.type] : undefined;
  return fn ? `of:${fn}() and ${opExpr("cell-content")}` : `of:${opExpr("cell-content")}`;
}

export function setOdsDataValidation(
  wb: Workbook,
  sheet: Sheet,
  ranges: { r1: number; c1: number; r2: number; c2: number }[],
  spec: import("../../core/model").DvSpec | null,
): void {
  const doc = wb.contentDoc;
  const inRange = (r: number, c: number): boolean => ranges.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2);
  const sameRanges = (v: NonNullable<Sheet["validations"]>[number]): boolean =>
    JSON.stringify(v.ranges) === JSON.stringify(ranges);
  sheet.validations = (sheet.validations ?? []).filter((v) => !sameRanges(v));

  if (!spec) {
    for (const cell of sheet.cells.values())
      if (cell.odsValidationName && inRange(cell.row, cell.col)) { cell.odsValidationName = undefined; cell.dvDirty = true; }
    if (!sheet.validations.length) sheet.validations = undefined;
    return;
  }

  const type = spec.type ?? "list";
  const msgs = { errorTitle: spec.errorTitle, errorMessage: spec.errorMessage, errorStyle: spec.errorStyle, promptTitle: spec.promptTitle, promptMessage: spec.promptMessage };
  sheet.validations.push(type === "list"
    ? { ranges, values: spec.values, rangeRef: spec.rangeRef, allowBlank: spec.allowBlank, type: "list", ...msgs }
    : { ranges, allowBlank: spec.allowBlank, type, operator: spec.operator, formula1: spec.formula1, formula2: spec.formula2, ...msgs });
  if (!doc) return;
  const spreadsheet = doc.getElementsByTagName("office:spreadsheet")[0];
  if (!spreadsheet) return;
  // Unique name across existing definitions.
  const used = new Set(Array.from(doc.getElementsByTagName("table:content-validation")).map((e) => e.getAttribute("table:name")));
  let n = 1;
  while (used.has(`val${n}`)) n++;
  const name = `val${n}`;
  // Condition: a list (inline quoted values or a cell range), or a typed constraint.
  const cond = type === "list"
    ? (spec.rangeRef
      ? `of:cell-content-is-in-list(${a1RangeToOdfAddr(spec.rangeRef)})`
      : `of:cell-content-is-in-list(${(spec.values ?? []).map((v) => `"${v.replace(/"/g, '""')}"`).join(";")})`)
    : odsDvCondition(spec);
  let container = spreadsheet.getElementsByTagName("table:content-validations")[0];
  if (!container) {
    container = doc.createElementNS(ODS.table, "table:content-validations");
    const firstTable = spreadsheet.getElementsByTagName("table:table")[0];
    spreadsheet.insertBefore(container, firstTable ?? spreadsheet.firstChild);
  }
  const cv = doc.createElementNS(ODS.table, "table:content-validation");
  cv.setAttributeNS(ODS.table, "table:name", name);
  cv.setAttributeNS(ODS.table, "table:condition", cond);
  cv.setAttributeNS(ODS.table, "table:allow-empty-cell", spec.allowBlank ? "true" : "false");
  cv.setAttributeNS(ODS.table, "table:display-list", "unsorted");
  // The messages, in the order LibreOffice writes them: help first, then error. A rule that can
  // explain itself is the difference between a refusal and an instruction.
  if (spec.promptMessage || spec.promptTitle) {
    const help = doc.createElementNS(ODS.table, "table:help-message");
    if (spec.promptTitle) help.setAttributeNS(ODS.table, "table:title", spec.promptTitle);
    help.setAttributeNS(ODS.table, "table:display", "true");
    for (const line of (spec.promptMessage ?? "").split("\n")) {
      const p = doc.createElementNS(ODS.text, "text:p"); p.textContent = line; help.appendChild(p);
    }
    cv.appendChild(help);
  }
  if (spec.errorMessage || spec.errorTitle) {
    const err = doc.createElementNS(ODS.table, "table:error-message");
    err.setAttributeNS(ODS.table, "table:message-type", spec.errorStyle || "stop");
    if (spec.errorTitle) err.setAttributeNS(ODS.table, "table:title", spec.errorTitle);
    err.setAttributeNS(ODS.table, "table:display", "true");
    for (const line of (spec.errorMessage ?? "").split("\n")) {
      const p = doc.createElementNS(ODS.text, "text:p"); p.textContent = line; err.appendChild(p);
    }
    cv.appendChild(err);
  }
  container.appendChild(cv);
  // Tag every cell in the range so makeOdsCell re-emits the reference.
  for (const g of ranges)
    for (let r = g.r1; r <= g.r2; r++)
      for (let c = g.c1; c <= g.c2; c++) { const cell = ensureCell(sheet, r, c); cell.odsValidationName = name; cell.dvDirty = true; }
}

/** Add (range) or remove (null) an autofilter as an ODF <table:database-range> with filter buttons. */
export function setOdsAutoFilter(wb: Workbook, sheet: Sheet, range: { r1: number; c1: number; r2: number; c2: number } | null): void {
  const doc = wb.contentDoc;
  if (!doc) return;
  const spreadsheet = doc.getElementsByTagName("office:spreadsheet")[0];
  if (!spreadsheet) return;
  // Remove any existing "unnamed" filter database-range for this sheet (LibreOffice names the
  // autofilter range "__Anonymous_Sheet_DB__...").
  let container = Array.from(spreadsheet.children).find((e) => e.localName === "database-ranges");
  if (container)
    for (const dr of Array.from(container.children))
      if (dr.localName === "database-range" && dr.getAttribute("table:display-filter-buttons") === "true" && (dr.getAttribute("table:target-range-address") ?? "").startsWith(`${sheet.name}.`))
        container.removeChild(dr);
  if (range) {
    if (!container) { container = doc.createElementNS(ODS.table, "table:database-ranges"); const firstTable = spreadsheet.getElementsByTagName("table:table")[0]; spreadsheet.insertBefore(container, firstTable ?? spreadsheet.firstChild); }
    const dr = doc.createElementNS(ODS.table, "table:database-range");
    dr.setAttributeNS(ODS.table, "table:name", "__Anonymous_Sheet_DB__0");
    dr.setAttributeNS(ODS.table, "table:display-filter-buttons", "true");
    dr.setAttributeNS(ODS.table, "table:target-range-address", a1RangeToOdfTarget(sheet.name, range));
    container.appendChild(dr);
  } else if (container && !container.children.length) {
    container.parentNode?.removeChild(container);
  }
  sheet.odsDirty = true;
}

const ODF_FUNC: Record<string, string> = { sum: "sum", count: "count", countNums: "countnums", average: "average", min: "min", max: "max" };

// Emit a <table:data-pilot-table> (source + one field per orientation with its function) into the
// spreadsheet's <table:data-pilot-tables>. LibreOffice recomputes the pilot from the source on
// refresh; the materialised output cells (written by the caller) are what it shows until then.
export function writeOdsPivotDef(
  wb: Workbook,
  destSheetName: string,
  sourceSheetName: string,
  spec: import("../../core/pivot").PivotSpec,
  computed: import("../../core/pivot").PivotComputed,
): void {
  const doc = wb.contentDoc;
  if (!doc) return;
  const spreadsheet = doc.getElementsByTagName("office:spreadsheet")[0];
  if (!spreadsheet) return;
  let container = Array.from(spreadsheet.children).find((e) => e.localName === "data-pilot-tables");
  if (!container) { container = doc.createElementNS(ODS.table, "table:data-pilot-tables"); spreadsheet.appendChild(container); }
  const pt = doc.createElementNS(ODS.table, "table:data-pilot-table");
  pt.setAttributeNS(ODS.table, "table:name", `DataPilot_${container.children.length + 1}`);
  pt.setAttributeNS(ODS.table, "table:application-data", "");
  pt.setAttributeNS(ODS.table, "table:target-range-address", a1RangeToOdfTarget(destSheetName, { r1: 1, c1: 1, r2: computed.height, c2: computed.width }));
  pt.setAttributeNS(ODS.table, "table:show-filter-button", "false");
  pt.setAttributeNS(ODS.table, "table:drill-down-on-double-click", "true");
  const src = doc.createElementNS(ODS.table, "table:source-cell-range");
  src.setAttributeNS(ODS.table, "table:cell-range-address", a1RangeToOdfTarget(sourceSheetName, spec.source));
  pt.appendChild(src);
  const emit = (fieldIdx: number, orientation: string, func: string, opts?: { subtotal?: boolean; pageItem?: number | null }): void => {
    const f = doc.createElementNS(ODS.table, "table:data-pilot-field");
    f.setAttributeNS(ODS.table, "table:source-field-name", computed.fields[fieldIdx]!.name);
    f.setAttributeNS(ODS.table, "table:orientation", orientation);
    f.setAttributeNS(ODS.table, "table:used-hierarchy", "-1");
    f.setAttributeNS(ODS.table, "table:function", func);
    const level = doc.createElementNS(ODS.table, "table:data-pilot-level");
    level.setAttributeNS(ODS.table, "table:show-empty", "false");
    if (opts?.subtotal) {
      const subs = doc.createElementNS(ODS.table, "table:data-pilot-subtotals");
      const one = doc.createElementNS(ODS.table, "table:data-pilot-subtotal");
      one.setAttributeNS(ODS.table, "table:function", "auto");
      subs.appendChild(one); level.appendChild(subs);
    }
    // Page filter: list members with only the selected one displayed.
    if (orientation === "page" && opts?.pageItem != null) {
      const members = doc.createElementNS(ODS.table, "table:data-pilot-members");
      computed.fields[fieldIdx]!.items.forEach((it, i) => {
        const mem = doc.createElementNS(ODS.table, "table:data-pilot-member");
        mem.setAttributeNS(ODS.table, "table:name", String(it.value));
        mem.setAttributeNS(ODS.table, "table:display", i === opts.pageItem ? "true" : "false");
        members.appendChild(mem);
      });
      level.appendChild(members);
    }
    f.appendChild(level);
    pt.appendChild(f);
  };
  for (const c of spec.rows) emit(c, "row", "auto", { subtotal: !!spec.subtotals });
  for (const c of spec.cols) emit(c, "column", "auto", { subtotal: !!spec.subtotals });
  for (const p of spec.pages ?? []) emit(p.field, "page", "auto", { pageItem: p.item });
  // Only source-backed value fields map to ODF data-pilot fields; calculated fields have no ODF
  // equivalent (their result is in the materialised output; a LibreOffice refresh would drop them).
  for (const v of spec.values) if (v.calc == null && v.field != null) emit(v.field, "data", ODF_FUNC[v.func ?? "sum"] ?? "sum");
  container.appendChild(pt);
}

/** Remove the data-pilot-table(s) whose output lands on the named sheet (used when editing/deleting
    an authored pilot). The output cells are cleared by the caller. */
export function deleteOdsPivotDef(wb: Workbook, hostSheetName: string): void {
  const doc = wb.contentDoc;
  if (!doc) return;
  for (const pt of Array.from(doc.getElementsByTagName("*")).filter((e) => e.localName === "data-pilot-table")) {
    const target = pt.getAttribute("table:target-range-address") ?? "";
    if (target.startsWith(`${hostSheetName}.`)) {
      const parent = pt.parentNode as Element | null;
      pt.parentNode?.removeChild(pt);
      if (parent && parent.localName === "data-pilot-tables" && !parent.children.length) parent.parentNode?.removeChild(parent);
    }
  }
}

// An A1 range -> an ODF conditional-format target address "Sheet1.A1:Sheet1.A5".
function a1RangeToOdfTarget(sheetName: string, g: { r1: number; c1: number; r2: number; c2: number }): string {
  const a1 = (r: number, c: number): string => {
    let s = "", n = c;
    while (n > 0) { s = String.fromCharCode(65 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); }
    return `${s}${r}`;
  };
  return `${sheetName}.${a1(g.r1, g.c1)}:${sheetName}.${a1(g.r2, g.c2)}`;
}

// A cellIs operator + operand(s) -> a standard ODF style:condition ("cell-content()>5",
// "cell-content-is-between(1,5)").
function styleMapCondition(operator: string, value: string, value2?: string): string {
  const op: Record<string, string> = { greaterThan: ">", lessThan: "<", equal: "=", notEqual: "!=", greaterThanOrEqual: ">=", lessThanOrEqual: "<=" };
  if (operator === "between") return `cell-content-is-between(${value},${value2 ?? value})`;
  if (operator === "notBetween") return `cell-content-is-not-between(${value},${value2 ?? value})`;
  return `cell-content()${op[operator] ?? "="}${value}`;
}

/** Add or (spec === null) remove a conditional format over the given ranges. ODS authors cellIs
    (standard style:map, incl. between) + colour scale / data bar (LibreOffice calcext); other rule
    kinds are xlsx-only (the dialog does not offer them for ODS). */
/**
 * The calcext container for a sheet, which MUST be the last child of its <table:table>.
 *
 * Not a detail: LibreOffice ignores a conditional-formats block placed anywhere else, so writing
 * it under <office:spreadsheet> (which this did) produced rules our own reader found - it scans by
 * tag name - and LibreOffice silently dropped. That is what made calcext authoring look
 * impossible; it is not, it was in the wrong place.
 */
function ensureOdsCfContainer(doc: Document, sheet: Sheet): Element | undefined {
  const table = sheet.tableEl;
  if (!table) return undefined;
  let container = Array.from(table.children).find((e) => e.localName === "conditional-formats");
  if (!container) {
    container = doc.createElementNS(ODS.calcext, "calcext:conditional-formats");
    table.appendChild(container);
  }
  return container;
}

/**
 * Intern the fill a calcext rule applies, as a NAMED style in styles.xml, and return the DISPLAY
 * name calcext refers to it by.
 *
 * Also not a detail: as an automatic style in content.xml the rule still imports but arrives with
 * no formatting at all (LibreOffice's xlsx export of such a file carries no dxf), so the highlight
 * silently loses its colour.
 */
function internOdsCondStyle(wb: Workbook, fill: string): string | undefined {
  const file = wb.files["styles.xml"];
  const doc = file ? parseXmlOpt(file) : undefined;
  const styles = doc?.getElementsByTagName("office:styles")[0];
  if (!doc || !styles) return undefined;
  const used = new Set(Array.from(doc.getElementsByTagName("style:style")).map((s) => s.getAttribute("style:display-name")));
  let n = 1;
  while (used.has(`ConditionalStyle_${n}`)) n++;
  const display = `ConditionalStyle_${n}`;
  const st = doc.createElementNS(ODS.style, "style:style");
  // ODF escapes an underscore in a style:name as _5f_, which is how LibreOffice names these.
  st.setAttributeNS(ODS.style, "style:name", display.replace(/_/g, "_5f_"));
  st.setAttributeNS(ODS.style, "style:display-name", display);
  st.setAttributeNS(ODS.style, "style:family", "table-cell");
  st.setAttributeNS(ODS.style, "style:parent-style-name", "Default");
  const cp = doc.createElementNS(ODS.style, "style:table-cell-properties");
  cp.setAttributeNS(ODS.fo, "fo:background-color", fill);
  st.appendChild(cp);
  styles.appendChild(st);
  wb.files["styles.xml"] = serializeXml(doc);
  return display;
}

/** The calcext condition text for a rule kind, in LibreOffice's own spelling. */
function calcextCondition(spec: import("../xlsx/write").CfSpec): string | undefined {
  const q = (s: string): string => `"${s.replace(/"/g, '""')}"`;
  switch (spec.kind) {
    case "text": {
      const FN = { containsText: "contains-text", notContainsText: "not-contains-text", beginsWith: "begins-with", endsWith: "ends-with" };
      return `${FN[spec.operator]}(${q(spec.text)})`;
    }
    case "expression":
      return `formula-is(${a1ToOdf(spec.formula).replace(/^of:=/, "")})`;
    case "dupUnique":
      return spec.unique ? "unique" : "duplicate";
    case "top":
      return `${spec.bottom ? "bottom" : "top"}-${spec.percent ? "percent" : "elements"}(${spec.rank})`;
    case "average":
      return `${spec.below ? "below" : "above"}${spec.equal ? "-equal" : ""}-average`;
    default:
      return undefined;
  }
}

export function setOdsCondFormat(
  wb: Workbook,
  sheet: Sheet,
  ranges: { r1: number; c1: number; r2: number; c2: number }[],
  spec: import("../xlsx/write").CfSpec | null,
): void {

  const doc = wb.contentDoc;
  const inRange = (r: number, c: number): boolean => ranges.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2);
  const target = ranges.map((g) => a1RangeToOdfTarget(sheet.name, g)).join(" ");
  const sameRanges = (cf: NonNullable<Sheet["condFormats"]>[number]): boolean => JSON.stringify(cf.ranges) === JSON.stringify(ranges);
  sheet.condFormats = (sheet.condFormats ?? []).filter((cf) => !sameRanges(cf));
  const spreadsheet = doc?.getElementsByTagName("office:spreadsheet")[0];
  // Remove any calcext target we previously wrote for these ranges.
  if (doc) for (const cf of Array.from(doc.getElementsByTagName("*")).filter((e) => e.localName === "conditional-format"))
    if ((cf.getAttribute("calcext:target-range-address") ?? cf.getAttribute("target-range-address")) === target) cf.parentNode?.removeChild(cf);
  // Revert any style:map-derived cell styles we previously applied over these ranges.
  if (doc) for (const cell of sheet.cells.values())
    if (inRange(cell.row, cell.col) && cell.style?.startsWith("ceCond")) {
      const parent = findOdsStyleByName(doc, cell.style)?.getAttribute("style:parent-style-name");
      cell.style = parent && parent !== "Default" ? parent : undefined;
      cell.edited = true;
    }

  if (spec && doc && spreadsheet) {
    const priority = 1 + Math.max(0, ...sheet.condFormats.flatMap((cf) => cf.rules.map((r) => r.priority)));
    const rule: import("../../core/model").CfRule = { type: spec.kind, priority };
    if (spec.kind === "cellIs") {
      // Standard ODF: an applied (fill) style referenced by a <style:map> on each cell's base style.
      const autoStyles = ensureOdsAutoStyles(doc);
      const fillSt = doc.createElementNS(ODS.style, "style:style");
      const cp = doc.createElementNS(ODS.style, "style:table-cell-properties");
      cp.setAttributeNS(ODS.fo, "fo:background-color", spec.fill);
      fillSt.appendChild(cp);
      const fillName = internOdsStyle(doc, autoStyles, "table-cell", "ceCFfill", fillSt);
      const cond = styleMapCondition(spec.operator, spec.value, spec.value2);
      const base = a1RangeToOdfTarget(sheet.name, ranges[0]!).split(":")[0]!;
      // One derived base style per distinct original style, inheriting it (parent) plus the map.
      const derived = new Map<string, string>();
      const mkDerived = (orig: string): string => {
        const existing = derived.get(orig);
        if (existing) return existing;
        const st = doc.createElementNS(ODS.style, "style:style");
        st.setAttributeNS(ODS.style, "style:family", "table-cell");
        st.setAttributeNS(ODS.style, "style:parent-style-name", orig || "Default");
        const map = doc.createElementNS(ODS.style, "style:map");
        map.setAttributeNS(ODS.style, "style:condition", cond);
        map.setAttributeNS(ODS.style, "style:apply-style-name", fillName);
        map.setAttributeNS(ODS.style, "style:base-cell-address", base);
        st.appendChild(map);
        const used = new Set(Array.from(doc.getElementsByTagName("style:style")).map((s) => s.getAttribute("style:name")));
        let n = 1; while (used.has(`ceCond${n}`)) n++;
        const name = `ceCond${n}`;
        st.setAttributeNS(ODS.style, "style:name", name);
        autoStyles.appendChild(st);
        derived.set(orig, name);
        return name;
      };
      for (const g of ranges)
        for (let r = g.r1; r <= g.r2; r++)
          for (let c = g.c1; c <= g.c2; c++) { const cell = ensureCell(sheet, r, c); cell.style = mkDerived(cell.style ?? ""); cell.edited = true; }
      rule.operator = spec.operator; rule.formulas = [spec.value]; rule.dxf = { bg: spec.fill };
    } else {
      // Every other kind has no standard ODF form; write LibreOffice's calcext, in the one place
      // LibreOffice reads it from (inside the table).
      const container = ensureOdsCfContainer(doc, sheet);
      if (!container) return;
      const cfEl = doc.createElementNS(ODS.calcext, "calcext:conditional-format");
      cfEl.setAttributeNS(ODS.calcext, "calcext:target-range-address", target);
      const condition = calcextCondition(spec);
      if (condition !== undefined) {
        // A rule stated as a condition: it applies a named style, which must live in styles.xml.
        const fill = (spec as { fill?: string }).fill;
        const applied = fill ? internOdsCondStyle(wb, fill) : undefined;
        const cond = doc.createElementNS(ODS.calcext, "calcext:condition");
        cond.setAttributeNS(ODS.calcext, "calcext:value", condition);
        if (applied) cond.setAttributeNS(ODS.calcext, "calcext:apply-style-name", applied);
        cond.setAttributeNS(ODS.calcext, "calcext:base-cell-address", a1RangeToOdfTarget(sheet.name, ranges[0]!).split(":")[0]!);
        cfEl.appendChild(cond);
        if (spec.kind === "text") { rule.type = spec.operator; rule.text = spec.text; }
        else if (spec.kind === "expression") { rule.type = "expression"; rule.formulas = [spec.formula]; }
        else if (spec.kind === "dupUnique") rule.type = spec.unique ? "uniqueValues" : "duplicateValues";
        else if (spec.kind === "top") { rule.type = "top10"; rule.rank = spec.rank; rule.percent = spec.percent; rule.bottom = spec.bottom; }
        else if (spec.kind === "average") { rule.type = "aboveAverage"; rule.aboveAverage = !spec.below; rule.equalAverage = spec.equal; }
        if (fill) rule.dxf = { bg: fill };
      } else if (spec.kind === "timePeriod") {
        // Its own element, and it names the applied style with calcext:style rather than the
        // apply-style-name every other rule uses.
        const applied = internOdsCondStyle(wb, spec.fill);
        const di = doc.createElementNS(ODS.calcext, "calcext:date-is");
        const name = Object.entries(CALCEXT_DATE_PERIODS).find(([, xl]) => xl === spec.period)?.[0];
        if (!name) return; // a period LibreOffice has no name for
        di.setAttributeNS(ODS.calcext, "calcext:date", name);
        if (applied) di.setAttributeNS(ODS.calcext, "calcext:style", applied);
        cfEl.appendChild(di);
        rule.type = "timePeriod";
        rule.timePeriod = spec.period;
        rule.dxf = { bg: spec.fill };
      } else if (spec.kind === "iconSet") {
        const is = doc.createElementNS(ODS.calcext, "calcext:icon-set");
        is.setAttributeNS(ODS.calcext, "calcext:icon-set-type", spec.set);
        const stops = Array.from({ length: spec.count }, (_, i) => Math.round((i * 100) / spec.count));
        for (const v of stops) {
          const e = doc.createElementNS(ODS.calcext, "calcext:formatting-entry");
          e.setAttributeNS(ODS.calcext, "calcext:value", String(v));
          e.setAttributeNS(ODS.calcext, "calcext:type", "percent");
          is.appendChild(e);
        }
        cfEl.appendChild(is);
        rule.iconSet = { set: spec.set, cfvo: stops.map((v) => ({ type: "percent", val: v, gte: true })) };
      } else if (spec.kind === "colorScale") {
        const cs = doc.createElementNS(ODS.calcext, "calcext:color-scale");
        const types = spec.colors.length >= 3 ? ["minimum", "percentile", "maximum"] : ["minimum", "maximum"];
        types.forEach((ty, i) => { const e = doc.createElementNS(ODS.calcext, "calcext:color-scale-entry"); e.setAttributeNS(ODS.calcext, "calcext:type", ty); if (ty === "percentile") e.setAttributeNS(ODS.calcext, "calcext:value", "50"); e.setAttributeNS(ODS.calcext, "calcext:color", spec.colors[i]!); cs.appendChild(e); });
        cfEl.appendChild(cs);
        rule.colorScale = { cfvo: types.map((ty) => ({ type: ty === "minimum" ? "min" : ty === "maximum" ? "max" : "percentile", val: ty === "percentile" ? 50 : undefined })), colors: spec.colors };
      } else if (spec.kind === "dataBar") {
        const db = doc.createElementNS(ODS.calcext, "calcext:data-bar");
        db.setAttributeNS(ODS.calcext, "calcext:positive-color", spec.color);
        for (const ty of ["minimum", "maximum"]) { const e = doc.createElementNS(ODS.calcext, "calcext:formatting-entry"); e.setAttributeNS(ODS.calcext, "calcext:type", ty); db.appendChild(e); }
        cfEl.appendChild(db);
        rule.dataBar = { color: spec.color, min: { type: "min" }, max: { type: "max" } };
      }
      container.appendChild(cfEl);
    }
    sheet.condFormats.push({ ranges, rules: [rule] });
  }
  if (!sheet.condFormats?.length) sheet.condFormats = undefined;
  sheet.odsDirty = true;
}

// --- ods style write-back -------------------------------------------------


export function setOdsColWidth(wb: Workbook, sheet: Sheet, col: number, px: number): void {
  (sheet.colWidths ??= new Map()).set(col, px);
  const doc = wb.contentDoc;
  const table = sheet.tableEl;
  if (!doc || !table) return;
  const styleName = odsColStyle(doc, ensureOdsAutoStyles(doc), px);
  // Walk the column elements, tracking the running column index, and split the run at `col`.
  let idx = 0;
  for (const ch of Array.from(table.children)) {
    if (ch.localName !== "table-column") continue;
    const rep = Math.max(1, Number(ch.getAttribute("table:number-columns-repeated") || "1"));
    const start = idx + 1,
      end = idx + rep;
    idx = end;
    if (col < start || col > end) continue;
    const mk = (from: number, to: number, style?: string) => {
      const c = ch.cloneNode(false) as Element;
      const n = to - from + 1;
      if (n > 1) c.setAttributeNS(ODS.table, "table:number-columns-repeated", String(n));
      else c.removeAttribute("table:number-columns-repeated");
      if (style) c.setAttributeNS(ODS.table, "table:style-name", style);
      return c;
    };
    const parent = ch.parentNode!;
    if (start < col) parent.insertBefore(mk(start, col - 1), ch);
    parent.insertBefore(mk(col, col, styleName), ch);
    if (end > col) parent.insertBefore(mk(col + 1, end), ch);
    parent.removeChild(ch);
    return;
  }
}

// Set one row's height (px) by giving its row a row style (re-emitted by writeOds).
// `auto` records a height fitted to the content, which the office keeps fitting.
export function setOdsRowHeight(wb: Workbook, sheet: Sheet, row: number, px: number, auto = false): void {
  if (auto) (sheet.autoRows ??= new Set()).add(row);
  else sheet.autoRows?.delete(row);
  (sheet.rowHeights ??= new Map()).set(row, px);
  const doc = wb.contentDoc;
  if (!doc) return;
  const st = doc.createElementNS(ODS.style, "style:style");
  const p = doc.createElementNS(ODS.style, "style:table-row-properties");
  p.setAttributeNS(ODS.style, "style:row-height", `${(px / 96) * 2.54}cm`);
  if (auto) p.setAttributeNS(ODS.style, "style:use-optimal-row-height", "true");
  p.setAttributeNS(ODS.fo, "fo:break-before", "auto");
  st.appendChild(p);
  const name = internOdsStyle(doc, ensureOdsAutoStyles(doc), "table-row", "ro", st);
  (sheet.odsRowStyles ??= new Map()).set(row, name);
  sheet.odsDirty = true;
}

// Add or remove a merged range; writeOds emits the spans and covered cells.
export function setOdsMerge(sheet: Sheet, r1: number, c1: number, r2: number, c2: number, merge: boolean): void {
  sheet.odsDirty = true;
  const top = Math.min(r1, r2),
    left = Math.min(c1, c2),
    bottom = Math.max(r1, r2),
    right = Math.max(c1, c2);
  const merges = (sheet.merges ??= []);
  const idx = merges.findIndex((m) => m.r1 === top && m.c1 === left && m.r2 === bottom && m.c2 === right);
  if (merge) {
    if (idx === -1) merges.push({ r1: top, c1: left, r2: bottom, c2: right });
    // Mark covered cells edited so writeOds regenerates the row with covered-table-cells.
    for (let r = top; r <= bottom; r++)
      for (let c = left; c <= right; c++) {
        const cell = sheet.cells.get(key(r, c));
        if (cell) cell.edited = true;
      }
    const tl = sheet.cells.get(key(top, left));
    if (tl) tl.edited = true;
  } else if (idx !== -1) {
    merges.splice(idx, 1);
  }
  const tl = sheet.cells.get(key(top, left));
  if (tl) tl.edited = true;
}

/** Two row elements that say the same thing apart from how many times each repeats. */
function sameRow(a: Element, b: Element): boolean {
  // A repeated formula row is not a copy of it, and LibreOffice refuses the file.
  if (hasFormula(a) || hasFormula(b)) return false;
  const ra = a.getAttribute("table:number-rows-repeated"), rb = b.getAttribute("table:number-rows-repeated");
  a.removeAttribute("table:number-rows-repeated");
  b.removeAttribute("table:number-rows-repeated");
  const same = a.isEqualNode(b);
  if (ra != null) a.setAttributeNS(ODS.table, "table:number-rows-repeated", ra);
  if (rb != null) b.setAttributeNS(ODS.table, "table:number-rows-repeated", rb);
  return same;
}

function hasFormula(row: Element): boolean {
  for (let c = row.firstElementChild; c; c = c.nextElementSibling) if (c.hasAttribute("table:formula")) return true;
  return false;
}

/** Put a cell element at a column of a row, splitting the repeated cell that covered it. */
function putOdsCell(rowEl: Element, col: number, el: Element): void {
  let at = 1;
  for (let c = rowEl.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName !== "table-cell" && c.localName !== "covered-table-cell") continue;
    const rep = Math.max(1, Number(c.getAttribute("table:number-columns-repeated") || "1"));
    if (col >= at + rep) { at += rep; continue; }
    const part = (n: number): Element => {
      const p = c.cloneNode(true) as Element;
      if (n > 1) p.setAttributeNS(ODS.table, "table:number-columns-repeated", String(n));
      else p.removeAttribute("table:number-columns-repeated");
      return p;
    };
    if (col > at) rowEl.insertBefore(part(col - at), c);
    rowEl.insertBefore(el, c);
    if (at + rep - 1 > col) rowEl.insertBefore(part(at + rep - 1 - col), c);
    rowEl.removeChild(c);
    return;
  }
  // Past the row's last cell: pad with empty cells up to it.
  if (col > at) {
    const pad = rowEl.ownerDocument.createElementNS(ODS.table, "table:table-cell");
    if (col - at > 1) pad.setAttributeNS(ODS.table, "table:number-columns-repeated", String(col - at));
    rowEl.appendChild(pad);
  }
  rowEl.appendChild(el);
}

export function writeOds(wb: Workbook): void {
  writeOdsFreezes(wb); // frozen panes live in settings.xml, not content.xml
  writeOdsProtections(wb); // sheet / workbook protection lives on the table elements
  writeOdsPrintSetups(wb); // page setup spans styles.xml (layout + master) and the table itself
  writeOdsDefinedNames(wb); // workbook-level named ranges and expressions
  const doc = wb.contentDoc!;
  for (const sheet of wb.sheets) {
    const table = sheet.tableEl;
    if (!table) continue;
    // An untouched sheet keeps its original XML verbatim (repeats, header groups,
    // row attributes, covered cells); only touched sheets are re-emitted.
    let cellsDirty = false;
    for (const cell of sheet.cells.values())
      if (odsCellDirty(cell)) {
        cellsDirty = true;
        break;
      }
    if (!cellsDirty && !sheet.odsDirty) continue;
    // Preserve structural children (column definitions etc.) and drop everything holding rows -
    // including the outline row groups, which are rebuilt from the model below. Keeping them would
    // append the rows a second time on the next save.
    const keep: Element[] = [];
    for (const ch of Array.from(table.children)) {
      if (ch.localName !== "table-row" && ch.localName !== "table-header-rows" && ch.localName !== "table-rows" && ch.localName !== "table-row-group") {
        keep.push(ch);
      }
    }
    while (table.firstChild) table.removeChild(table.firstChild);
    for (const k of keep) table.appendChild(k);
    // Merge bookkeeping: covered positions and the span at each top-left.
    const covered = new Set<string>();
    const spanAt = new Map<string, { cs: number; rs: number }>();
    let mergeMaxCol = 0;
    for (const m of sheet.merges ?? []) {
      spanAt.set(key(m.r1, m.c1), { cs: m.c2 - m.c1 + 1, rs: m.r2 - m.r1 + 1 });
      mergeMaxCol = Math.max(mergeMaxCol, m.c2);
      for (let r = m.r1; r <= m.r2; r++)
        for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(key(r, c));
    }
    const maxRow = Math.max(1, sheet.maxRow);
    const maxCol = Math.max(1, sheet.maxCol, mergeMaxCol);
    // The last column needing an explicit cell on each row: content or a merge edge.
    const lastOnRow = new Map<number, number>();
    const noteLast = (r: number, c: number) => { if (c > (lastOnRow.get(r) ?? 0)) lastOnRow.set(r, c); };
    for (const k of [...sheet.cells.keys(), ...covered, ...spanAt.keys()]) { const i = k.indexOf(":"); noteLast(Number(k.slice(0, i)), Number(k.slice(i + 1))); }
    // Repeated content runs beyond the expansion cap, re-emitted verbatim.
    const runAt = new Map<number, { to: number; el: Element }>();
    let lastRow = maxRow;
    // Rows typed into a formatting-only run are built like any row, on the run's row as a template.
    const templAt = new Map<number, Element>();
    for (const rr of sheet.odsRowRuns ?? []) {
      let from = rr.from;
      if (rr.styleOnly && maxRow >= from) {
        const upTo = Math.min(rr.to, maxRow);
        for (let r = from; r <= upTo; r++) templAt.set(r, rr.el);
        from = upTo + 1;
      }
      if (from <= rr.to) runAt.set(from, { to: rr.to, el: rr.el });
      lastRow = Math.max(lastRow, rr.to);
    }
    // Model cells that sit inside a preserved content run (typed into after reading).
    const runRows = new Map<{ to: number; el: Element }, number[]>();
    const rowCells = new Map<number, Cell[]>();
    if (runAt.size) {
      const runs = [...runAt].map(([from, run]) => ({ from, run }));
      for (const cell of sheet.cells.values()) {
        const hit = runs.find((x) => cell.row >= x.from && cell.row <= x.run.to);
        if (!hit) continue;
        const list = rowCells.get(cell.row);
        if (list) list.push(cell);
        else {
          rowCells.set(cell.row, [cell]);
          const rows = runRows.get(hit.run);
          if (rows) rows.push(cell.row);
          else runRows.set(hit.run, [cell.row]);
        }
      }
      for (const rows of runRows.values()) rows.sort((x, y) => x - y);
    }
    // Rows with something of their own to write; every other row is an empty repeat.
    const busy = new Set<number>([...lastOnRow.keys(), ...templAt.keys(), ...(sheet.odsRowEls?.keys() ?? []), ...(sheet.odsRowStyles?.keys() ?? []),
      ...(sheet.hiddenRows ?? []), ...(sheet.filterHidden ?? []), ...(sheet.rowOutline?.keys() ?? []), ...(sheet.odsRowTails?.keys() ?? [])]);
    if (sheet.odsHeaderRows) for (let r = sheet.odsHeaderRows.from; r <= sheet.odsHeaderRows.to; r++) busy.add(r);
    for (const r of runAt.keys()) busy.add(r);
    const busyRows = [...busy].sort((x, y) => x - y);
    // Original header-rows group: its rows are re-wrapped in a fresh group element.
    const hdr = sheet.odsHeaderRows;
    const headerEl = hdr ? (hdr.el.cloneNode(false) as Element) : null;
    // Outline groups: ODF nests grouped rows in <table:table-row-group>, one level of nesting per
    // outline level. The stack opens a group as the level rises and pops as it falls.
    const groupStack: Element[] = [];
    const allGroups: Element[] = [];
    const appendRow = (rowEl: Element, r: number) => {
      if (hdr && headerEl && r >= hdr.from && r <= hdr.to) {
        if (!headerEl.parentNode) table.appendChild(headerEl);
        headerEl.appendChild(rowEl);
        return;
      }
      const level = Math.min(7, sheet.rowOutline?.get(r) ?? 0);
      while (groupStack.length > level) groupStack.pop();
      while (groupStack.length < level) {
        const g = doc.createElementNS(ODS.table, "table:table-row-group");
        (groupStack[groupStack.length - 1] ?? table).appendChild(g);
        groupStack.push(g);
        allGroups.push(g);
      }
      const parent = groupStack[groupStack.length - 1] ?? table;
      // A row identical to the one before it joins it as a repeat, so expanded runs fold back.
      const prev = parent.lastElementChild;
      if (prev?.localName === "table-row" && sameRow(prev, rowEl)) {
        const reps = (e: Element) => Math.max(1, Number(e.getAttribute("table:number-rows-repeated") || "1"));
        prev.setAttributeNS(ODS.table, "table:number-rows-repeated", String(reps(prev) + reps(rowEl)));
        return;
      }
      parent.appendChild(rowEl);
    };
    for (let r = 1; r <= lastRow; r++) {
      const run = runAt.get(r);
      if (run) {
        // A row of the run that now holds model cells (typed into) is written on its own, as the
        // run's row with those cells in place; the rest of the run stays one repeated element.
        const touched = runRows.get(run)?.filter((t) => t >= r);
        const stop = touched?.length ? touched[0]! - 1 : run.to;
        if (stop < r) {
          const own = run.el.cloneNode(true) as Element;
          own.removeAttribute("table:number-rows-repeated");
          for (const cell of rowCells.get(r) ?? []) putOdsCell(own, cell.col, makeOdsCell(doc, cell, !!cell.edited));
          appendRow(own, r);
          if (r < run.to) runAt.set(r + 1, run);
          continue;
        }
        // The preserved tail of a repeated content run: one clone with its repeat count.
        const clone = run.el.cloneNode(true) as Element;
        const n = stop - r + 1;
        if (n > 1) clone.setAttributeNS(ODS.table, "table:number-rows-repeated", String(n));
        else clone.removeAttribute("table:number-rows-repeated");
        appendRow(clone, r);
        if (stop < run.to) runAt.set(stop + 1, run);
        r = stop;
        continue;
      }
      if (r > maxRow) continue; // gaps past the content extent existed only as empty runs
      if (!busy.has(r)) {
        // A stretch of rows with nothing of their own: one empty row, repeated.
        let lo = 0, hi = busyRows.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (busyRows[mid]! > r) hi = mid; else lo = mid + 1; }
        const end = Math.min(maxRow, (busyRows[lo] ?? maxRow + 1) - 1);
        const empty = doc.createElementNS(ODS.table, "table:table-row");
        if (end > r) empty.setAttributeNS(ODS.table, "table:number-rows-repeated", String(end - r + 1));
        const filler = doc.createElementNS(ODS.table, "table:table-cell");
        if (maxCol > 1) filler.setAttributeNS(ODS.table, "table:number-columns-repeated", String(maxCol));
        empty.appendChild(filler);
        appendRow(empty, r);
        r = end;
        continue;
      }
      const templ = templAt.get(r);
      const orig = sheet.odsRowEls?.get(r) ?? templ;
      const rowEl = orig ? (orig.cloneNode(false) as Element) : doc.createElementNS(ODS.table, "table:table-row");
      rowEl.removeAttribute("table:number-rows-repeated");
      const rowStyle = sheet.odsRowStyles?.get(r);
      if (rowStyle) rowEl.setAttributeNS(ODS.table, "table:style-name", rowStyle);
      // Row visibility from the model (manual hide + filter). Authoritative so a filter that hides
      // or re-shows a row is persisted.
      if (sheet.filterHidden?.has(r) || sheet.hiddenRows?.has(r)) rowEl.setAttributeNS(ODS.table, "table:visibility", "collapse");
      else rowEl.removeAttributeNS(ODS.table, "visibility");
      // The last column needing an explicit cell: content or a merge edge on this row.
      const lastContent = lastOnRow.get(r) ?? 0;
      for (let c = 1; c <= lastContent; c++) {
        if (covered.has(key(r, c))) {
          const origCov = sheet.odsCoveredEls?.get(key(r, c));
          const cov = origCov ? (origCov.cloneNode(true) as Element) : doc.createElementNS(ODS.table, "table:covered-table-cell");
          cov.removeAttribute("table:number-columns-repeated");
          rowEl.appendChild(cov);
          continue;
        }
        const cell = getCell(sheet, r, c);
        const span = spanAt.get(key(r, c));
        if (!cell && !span) {
          // A gap between cells: one empty cell repeated up to the next thing on the row.
          let n = 1;
          while (c + n < lastContent && !getCell(sheet, r, c + n) && !covered.has(key(r, c + n)) && !spanAt.has(key(r, c + n))) n++;
          const gap = doc.createElementNS(ODS.table, "table:table-cell");
          if (n > 1) gap.setAttributeNS(ODS.table, "table:number-columns-repeated", String(n));
          rowEl.appendChild(gap);
          c += n - 1;
          continue;
        }
        const el = cell ? makeOdsCell(doc, cell, !!cell.edited) : doc.createElementNS(ODS.table, "table:table-cell");
        if (span) {
          if (span.cs > 1) el.setAttributeNS(ODS.table, "table:number-columns-spanned", String(span.cs));
          if (span.rs > 1) el.setAttributeNS(ODS.table, "table:number-rows-spanned", String(span.rs));
        }
        rowEl.appendChild(el);
      }
      const tail = sheet.odsRowTails?.get(r) ?? (templ ? styledTail(templ) : undefined);
      const fillTo = tail && lastContent < tail.startCol ? tail.startCol - 1 : maxCol;
      if (lastContent < fillTo) {
        const filler = doc.createElementNS(ODS.table, "table:table-cell");
        filler.setAttributeNS(ODS.table, "table:number-columns-repeated", String(fillTo - lastContent));
        rowEl.appendChild(filler);
      }
      // The row's long styled tail goes back as it was read.
      if (tail && lastContent < tail.startCol) rowEl.appendChild(tail.el.cloneNode(true));
      appendRow(rowEl, r);
    }
    // A group whose every row is hidden is a COLLAPSED group; that is what LibreOffice reads off
    // table:display to draw the +/- button, so mark it rather than relying on per-row visibility.
    for (const g of allGroups) {
      const rowsIn = Array.from(g.getElementsByTagName("*")).filter((e) => e.localName === "table-row");
      const collapsed = rowsIn.length > 0 && rowsIn.every((e) => e.getAttribute("table:visibility") === "collapse");
      if (collapsed) g.setAttributeNS(ODS.table, "table:display", "false");
      else g.removeAttributeNS(ODS.table, "display");
    }
  }
  wb.files["content.xml"] = serializeXml(doc);
}
