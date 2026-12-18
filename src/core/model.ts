import FormulaParser from "fast-formula-parser";
import { strFromU8, strToU8 } from "fflate";
// ---------------------------------------------------------------------------
// Model
// ---------------------------------------------------------------------------

export type CellKind = "n" | "s" | "b" | "e" | "blank";

/** Resolved visual formatting for a cell (read from the file's style pools). */
export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** Underline flavour as a CSS text-decoration-style (double/dotted/dashed/wavy); absent =
      plain solid. Preserved from the file so re-styling a cell keeps its flavour. */
  underlineStyle?: string;
  strike?: boolean;
  /** Font size in points (only when it differs from the workbook default). */
  fontSize?: number;
  /** Font family name (only when it differs from the workbook default). */
  fontFamily?: string;
  color?: string; // CSS text colour
  bg?: string; // CSS fill colour
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  /** Wrap text within the cell. */
  wrap?: boolean;
  /** Text rotation, in OOXML's terms: 1..90 turns the text anticlockwise by that many degrees,
      91..180 turns it clockwise by (value - 90), and 255 stacks the characters vertically. */
  rot?: number;
  /** Border presence + CSS colour per side. */
  borders?: { top?: string; right?: string; bottom?: string; left?: string };
  /** Theme colour references kept alongside the resolved colours, so switching the workbook's
      theme recolours the cell instead of baking in the palette it was read with. */
  colorRef?: import("./theme").ThemeColorRef;
  bgRef?: import("./theme").ThemeColorRef;
  borderRefs?: { top?: import("./theme").ThemeColorRef; right?: import("./theme").ThemeColorRef; bottom?: import("./theme").ThemeColorRef; left?: import("./theme").ThemeColorRef };
  /** The font follows the theme's heading (major) or body (minor) typeface. */
  fontScheme?: "major" | "minor";
  /** The cell is explicitly unlocked (xlsx `<protection locked="0"/>`, ODF cell-protect "none").
      Both formats default to locked, so absent = locked; this only matters once the sheet is
      protected, when locked cells become read-only. */
  unlocked?: boolean;
  /** The formula is hidden from the formula bar while the sheet is protected. Preserved for a
      faithful round-trip; sheetedit renders the value either way. */
  formulaHidden?: boolean;
}

/** A list-type data validation (dropdown): the ranges it covers and its allowed values,
    either inline (`values`) or a range reference resolved at render time (`rangeRef`). Stored on
    the sheet (not per cell) so a whole-column validation costs nothing. */
export interface DataValidation {
  ranges: { r1: number; c1: number; r2: number; c2: number }[];
  /** list dropdown: the inline allowed values (or a range via rangeRef). */
  values?: string[];
  rangeRef?: string;
  allowBlank?: boolean;
  /** Validation kind. Absent / "list" is the dropdown; the others constrain the entered value. */
  type?: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
  /** Comparison for the non-list, non-custom types. */
  operator?: "between" | "notBetween" | "equal" | "notEqual" | "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual";
  /** A condition sheetedit cannot model (ods: an in-list over a formula, say), as the file writes
      it. Shown on the cell and kept; the rule is not applied here. */
  raw?: string;
  /** Operand(s): the bound(s) for a comparison, or the expression for a custom rule. */
  formula1?: string;
  formula2?: string;
  /** What the file says when input is refused, and what it offers when the cell is selected.
      Both carry a title of their own in either format (xlsx errorTitle/promptTitle, ODF
      table:title), so a rule can explain itself rather than just rejecting a value. */
  errorTitle?: string;
  errorMessage?: string;
  /** stop / warning / information: how hard the refusal is. */
  errorStyle?: string;
  promptTitle?: string;
  promptMessage?: string;
}

/** A slicer: the interactive filter buttons Excel attaches to a pivot table. The selection lives in
    the slicer *cache* part (one `<x14:i x s>` per source item); the slicer part holds the view
    (caption, columns) and the drawing holds its anchor. Toggling an item re-filters the linked
    pivot(s) and the new selection is written back into the cache part. */
export interface SheetSlicer {
  /** Slicer view name (unique in the workbook) and the cache it reads. */
  name: string;
  cache: string;
  caption?: string;
  columnCount?: number;
  /** The pivot-cache field this slicer filters, by name (matches a source column header). */
  sourceName: string;
  /** Names of the pivot tables this slicer drives. */
  pivotTables: string[];
  /** What the slicer filters. "olap" is rendered read-only: we model no OLAP source to filter. */
  kind?: "pivot" | "table" | "olap";
  /** Built-in or custom slicer style name (SlicerStyleLight1 .. SlicerStyleDark6, or a custom one). */
  style?: string;
  /** Table slicers (x15:tableSlicerCache): the bound table's grid range and the column inside it. */
  table?: { sheetIndex: number; r1: number; c1: number; r2: number; c2: number; headerRows: number; col: number };
  /** Every item, in cache order, with its label and selected state. */
  items: { x: number; label: string; selected: boolean }[];
  anchor?: import("./chart-model").ChartAnchor;
  /** Part paths, so a selection change can be written back. */
  slicerPath?: string;
  cachePath?: string;
  /** Selection changed in the UI -> the cache part is rewritten on save. */
  dirty?: boolean;
}

/** A timeline: Excel's date-range filter for a pivot. The view part holds the caption and the
    granularity (level); the cache part holds the selected range and the overall bounds. Changing the
    range re-filters the linked pivot(s) and is written back into the cache part. */
export interface SheetTimeline {
  name: string;
  cache: string;
  caption?: string;
  /** Granularity: 0=years 1=quarters 2=months 3=days (CT_Timeline @level). */
  level?: string;
  /** The pivot cache field (a date column) this timeline filters. */
  sourceName: string;
  pivotTables: string[];
  /** ISO datetimes: the selected range, and the full range the data spans. */
  startDate?: string;
  endDate?: string;
  boundStart?: string;
  boundEnd?: string;
  anchor?: import("./chart-model").ChartAnchor;
  timelinePath?: string;
  cachePath?: string;
  dirty?: boolean;
}

/** A data-validation authoring spec (a DataValidation without its ranges), shared by both writers. */
export type DvSpec = { type?: DataValidation["type"]; operator?: DataValidation["operator"]; formula1?: string; formula2?: string; values?: string[]; rangeRef?: string; allowBlank?: boolean; errorTitle?: string; errorMessage?: string; errorStyle?: string; promptTitle?: string; promptMessage?: string };

/** A differential format (dxf) a conditional-formatting rule applies when it matches. */
export interface CfDxf { bg?: string; color?: string; bold?: boolean; italic?: boolean; }

/** One conditional-formatting rule (a subset of the xlsx cfRule types). */
export interface CfRule {
  priority: number;
  stopIfTrue?: boolean;
  type: string; // cellIs, containsText, notContainsText, beginsWith, endsWith, top10, aboveAverage, duplicateValues, uniqueValues, colorScale, dataBar
  operator?: string;
  formulas?: string[];
  text?: string;
  dxf?: CfDxf;
  rank?: number; // top10
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean; // aboveAverage direction
  equalAverage?: boolean;
  colorScale?: { cfvo: { type: string; val?: number }[]; colors: string[] };
  dataBar?: { color: string; min: { type: string; val?: number }; max: { type: string; val?: number } };
  iconSet?: { set: string; cfvo: { type: string; val?: number; gte?: boolean }[]; reverse?: boolean };
  timePeriod?: string; // timePeriod rule: today, yesterday, last7Days, thisMonth, ...
}

export interface CondFormat { ranges: { r1: number; c1: number; r2: number; c2: number }[]; rules: CfRule[]; }

/** A field that appears in a data-field slot (Sum of Sales, ...) with its aggregation. */
export interface PivotDataField { name: string; func?: string; }

/** A pivot table / data-pilot detected in a workbook. Read-only: the output is rendered as the
    ordinary cells it materialises; this describes the definition so the UI can surface it and so
    an edit to the source range can flag the cache for refresh. Format-agnostic. */
export interface PivotTableInfo {
  /**
   * Stable identity for collaboration.
   *
   * Not the name: every pivot authored in the app is called "PivotTable", so names collide
   * inside one workbook, never mind between two peers. Pivots read from a file take their
   * id from position, which every peer agrees on; ones authored in a session take a random
   * one, because two people each adding a pivot must end up with two.
   */
  cid?: string;
  name: string;
  /** Source data location, when it is a worksheet range (sheet name + 1-based inclusive range). */
  sourceSheet?: string;
  sourceRange?: { r1: number; c1: number; r2: number; c2: number };
  /** Output range on the host sheet (1-based inclusive), when known. */
  targetRange?: { r1: number; c1: number; r2: number; c2: number };
  rowFields: string[];
  colFields: string[];
  pageFields: string[];
  dataFields: PivotDataField[];
  /** Runtime (set when authored in-app): the spec that built this pivot, so it can be edited and
      refreshed. Absent for pivots read from a file. */
  authorSpec?: import("./pivot").PivotSpec;
  /** xlsx part paths for this pivot (its pivotTable + backing cache definition), for edit/delete. */
  part?: string;
  cachePart?: string;
  /** Host sheet name (where the output lives), so edit/refresh can find it. */
  hostSheet?: string;
}

/** xlsx-only: a pivot cache backed by a worksheet range, tracked so a source-data edit can set
    refreshOnLoad on its definition part (Excel then recomputes the pivot when the file opens). */
export interface PivotCacheRef {
  part: string; // e.g. "xl/pivotCache/pivotCacheDefinition1.xml"
  sourceSheet: string;
  source: { r1: number; c1: number; r2: number; c2: number };
  refreshFlagged?: boolean; // set once we have written refreshOnLoad, to avoid re-serialising
}

/** A phonetic-guide (furigana) run: the reading shown above base[sb..eb). */
export interface Phonetic {
  sb: number; // start base-char offset (inclusive)
  eb: number; // end base-char offset (exclusive)
  reading: string;
}

export interface Cell {
  row: number; // 1-based
  col: number; // 1-based
  /** Canonical/editable value: the literal, or the cached result for a formula cell. */
  value: string;
  /** A formula from a file saved without dynamic arrays: a range it yields gives the value on
      the cell's own row or column, as Excel reads it, instead of spilling. */
  implicit?: boolean;
  /** Phonetic guide (furigana) runs for a Japanese string cell, shown as ruby in the grid;
      the value stays the base text. Preserved untouched in the file's shared/inline string. */
  phonetic?: Phonetic[];
  /** Rich text: per-run styling for a multi-format string cell. Rendered as styled spans; the
      value stays the concatenated text. Preserved via the untouched shared/inline string. */
  richRuns?: TextRun[];
  /** Serialization hint for `value`. */
  kind: CellKind;
  /** Formatted text for the grid (number format applied). Falls back to `value`. */
  display?: string;
  /** `display` is the producer's own text (an .ods <text:p>), not ours: shown as is in every locale. */
  displayRaw?: boolean;
  /** Number format for this cell: an xlsx format code, a built-in numFmtId, or none. */
  numFmt?: string | number;
  /** Formula text in A1 syntax, without the leading "=". Undefined if not a formula. */
  formula?: string;
  /** The file carried this formula with NO cached result at all (openpyxl and friends write the
      <f> and leave the <v> out). Distinct from a cached result that happens to be the empty
      string, which is what IF(x="","",...) legitimately computes to. */
  uncomputed?: boolean;
  /** Legacy array formula: the A1 spill range this formula fills (xlsx <f t="array" ref>,
      ODF matrix span). Only the top-left cell carries the formula + this ref. */
  arrayRef?: string;
  /** This cell is filled by another cell's array formula (a spill result), not its own. */
  spill?: boolean;
  /** Transient (never saved): for a dynamic-array anchor, the bottom-right cell of the
      range its result last spilled into, so a later recalc can clear a stale/shrunk spill. */
  dynSpill?: { r: number; c: number };
  /** xlsx: the <c> element in the worksheet DOM (for surgical edits). */
  el?: Element;
  /** ods: the original <table:table-cell> element (cloned verbatim if untouched). */
  odfFormula?: string;
  /** Comments / notes on this cell (xlsx legacy comments + threaded comments), newest last.
      Shown as a marker with a hover popover; preserved via the untouched comment parts.
      ods: `src` is the position of the <office:annotation> a note was read from, so an edit
      rewrites that annotation and no other. */
  comments?: { author?: string; text: string; src?: number }[];
  /** Hyperlink on this cell (xlsx <hyperlinks>): an external URL, or an internal
      "Sheet!A1" / defined-name target. Rendered as a clickable link; preserved via the
      untouched sheet XML (sheetedit reads and follows it, it does not rewrite it). */
  link?: { href: string; internal?: boolean; tip?: string };
  /** ods: the cell's link does NOT cover its whole text (it anchors part of it, or there are
      several). The grid still shows the first, but a rewrite must not wrap everything in it. */
  linkPartial?: boolean;
  /** xlsx @s style index / ods @table:style-name, preserved across edits. */
  style?: string;
  /** Resolved visual formatting (fonts/fills/borders/alignment) for the grid. */
  cellStyle?: CellStyle;
  /** User changed the value/formula (forces regeneration). */
  edited?: boolean;
  /** ods: the hyperlink / note / data-validation was authored on this cell (patched on write,
      preserving the rest of the original cell element instead of rebuilding it from scratch). */
  linkDirty?: boolean;
  commentsDirty?: boolean;
  dvDirty?: boolean;
  /** Recalc changed the cached value. */
  recomputed?: boolean;
  /** xlsx: shared-formula group (@si) this cell belongs to. */
  sharedSi?: string;
  /** The formula itself was added/changed/removed (not just its cached value). */
  fDirty?: boolean;
  /** Transient (never saved): the last recalc could not honestly evaluate this
      formula. "name" = unknown function (typo), "eval" = parse/evaluation
      failure, "circular" = the cell takes part in a reference cycle. */
  calcFailed?: "name" | "eval" | "circular";
  /** numFmt changed (typed date / picker) and must be persisted to styles on save. */
  numFmtDirty?: boolean;
  /** ods: original office:value-type ("date", "time", "percentage", "currency"),
      preserved so an edit keeps the cell's type. */
  odsValueType?: string;
  /** ods: office:currency code ("EUR", ...) for currency cells. */
  odsCurrency?: string;
  /** ods: the table:content-validation-name this cell references, re-emitted on write. */
  odsValidationName?: string;
}

export interface Sheet {
  name: string;
  /**
   * Stable identity for collaboration. Not persisted, and not the name.
   *
   * A name is the wrong thing to address a sheet by: renaming one would move every cell
   * edit keyed to it, and two peers mid-rename would disagree about where an edit belongs.
   * Sheets already in the file take their id from their position when the file was read,
   * which is the same on every peer because every peer read the same file. Sheets added
   * during a session take a random one, because there is no shared file to derive it from
   * and two people each adding a sheet must end up with two.
   */
  cid?: string;
  /** The VBA code name (xlsx `<sheetPr codeName>`), which is how a sheet's macro module is named
      and the only way to tie a Worksheet_Change handler to the sheet it belongs to. */
  codeName?: string;
  /** Tab visibility (xlsx `<sheet state>`, ODF `table:display`). Absent = visible. Excel's
      "very hidden" cannot be undone from the UI, only by a macro, which is the point of it. */
  visibility?: "hidden" | "veryHidden";
  /** The visibility changed in the UI -> the workbook part is rewritten on save. */
  visibilityDirty?: boolean;
  /** xlsx `<sheetView showGridLines="0">`: the sheet is laid out as a document, so the grid is
      off and only the borders the cells carry are drawn. Absent = the gridlines show. */
  hideGridLines?: boolean;
  /** The sheet tab's colour (xlsx `<sheetPr><tabColor>`), as CSS. */
  tabColor?: string;
  /** A chart sheet (xls): no cells of its own, its one chart (charts[0]) is the sheet. */
  chartSheet?: boolean;
  /** An Excel 5 dialog sheet (xls WSBOOL fDialog): its frame and controls are drawing objects. */
  dialogSheet?: boolean;
  /** An Excel 4.0 (XLM) macro sheet: its cells are shown as the file stored them, never edited,
      and its formulas are never evaluated. The part is written back as it was read. */
  macroSheet?: boolean;
  /** An international macro sheet (xlsx intlsheet, xls INTL record). */
  macroIntl?: boolean;
  /** No cells a save could keep: an xlsx chart or dialog sheet, an .xlsb sheet kept as it is,
      or a tab whose part is missing. The grid is shown read-only. */
  noCells?: boolean;
  cells: Map<string, Cell>;
  maxRow: number; // 1-based extent of used cells (0 = empty)
  maxCol: number;
  /** 1-based column -> width in px (from the file's <cols>), when specified. */
  colWidths?: Map<number, number>;
  /** Pixels per character unit for this sheet's column widths: the workbook normal font's
      maximum digit width. Absent = Calibri 11's 7. */
  maxDigitWidth?: number;
  /** 1-based row -> height in px (from the file's <row ht>), when specified. */
  rowHeights?: Map<number, number>;
  /** Rows of rowHeights whose height the writer fitted to the content, not one set by hand. */
  autoRows?: Set<number>;
  /** The sheet's own defaults for rows/columns with no explicit size, in px (xlsx
      <sheetFormatPr defaultRowHeight/defaultColWidth>). Absent = the grid's own. */
  defaultRowHeight?: number;
  defaultColWidth?: number;
  /** 1-based rows / columns hidden in the file (<row hidden> / <col hidden> / ODF
      table:visibility). Rendered collapsed (zero size); preserved on save. */
  hiddenRows?: Set<number>;
  hiddenCols?: Set<number>;
  /** Outline (grouping) levels, 1-based index -> depth 1..7. A row/column absent from the map is at
      level 0, i.e. in no group. Rendered as collapsible bars in the gutter. */
  rowOutline?: Map<number, number>;
  colOutline?: Map<number, number>;
  /** The rows/columns carrying a collapsed group's summary marker (xlsx @collapsed). A group is
      shown collapsed when its members are hidden, which is what the file actually records. */
  rowCollapsed?: Set<number>;
  colCollapsed?: Set<number>;
  /** Where a group's summary line sits, from <outlinePr>. Excel defaults both to true (below /
      right); the toggle button is drawn on the summary line. */
  summaryBelow?: boolean;
  summaryRight?: boolean;
  /** Outline state changed in the UI -> the row/col attributes are rewritten on save. */
  outlineDirty?: boolean;
  /** Merged ranges (1-based, inclusive); the top-left cell holds the value. */
  merges?: { r1: number; c1: number; r2: number; c2: number }[];
  /** List-type data validations (dropdowns), matched to cells by range at render time. */
  validations?: DataValidation[];
  /** Conditional-formatting blocks (rules + the ranges they cover). */
  condFormats?: CondFormat[];
  /** Charts anchored on this sheet (rendered as an overlay; created/edited ones are written back). */
  charts?: import("./chart-model").ChartModel[];
  /** Embedded pictures anchored on this sheet (rendered on an overlay; move/resize is written back
      for xlsx, otherwise preserved on save). */
  images?: SheetImage[];
  /** Embedded OLE objects (a document, a sheet, a PDF), drawn as the preview picture the file
      stores for them. The object itself is never opened, only kept. */
  oleObjects?: SheetOleObject[];
  /** External data ranges (xlsx query tables) fed by a connection sheetedit does not refresh. */
  dataConnections?: SheetDataConnection[];
  /** Drawing shapes (rect / ellipse / line / ...) anchored on this sheet; rendered as an SVG overlay,
      authored + written back. */
  shapes?: SheetShape[];
  /** Slicers (interactive pivot filters) on this sheet; rendered as a clickable overlay. */
  slicers?: SheetSlicer[];
  /** Timelines (date-range pivot filters) on this sheet; rendered as a range overlay. */
  timelines?: SheetTimeline[];
  /** Form controls (checkboxes, dropdowns, spinners, buttons) over this sheet; rendered as an
      interactive overlay, with a state change written back into their parts. */
  controls?: SheetControl[];
  /** Sparklines (in-cell mini charts) hosted on this sheet; rendered in the host cell, preserved. */
  sparklines?: { type: "line" | "column" | "stacked"; color: string; negColor?: string; host: { r: number; c: number }; dataRef: string }[];
  /** Frozen panes: count of frozen leading rows / columns (from the file's <pane> /
      view settings). Rendered as sticky; preserved on save via the untouched view XML. */
  freeze?: { rows: number; cols: number };
  /** The freeze changed in the UI -> the view settings are rewritten on save. */
  freezeDirty?: boolean;
  /** The pane boundary is a draggable SPLIT rather than a frozen one. Both render the same way
      here (the leading pane stays put); the difference is what the file records. */
  paneSplit?: boolean;
  /** Page setup for printing (paper, margins, header/footer, print area, page breaks). Not used to
      render the grid, but shown as a print-area / page-break overlay and written back per format. */
  printSetup?: import("./print").PrintSetup;
  /** The print setup changed in the UI -> it is rewritten on save. */
  printDirty?: boolean;
  /** Sheet protection: whether the sheet is protected and which actions it blocks. Enforced in the
      grid (locked cells become read-only) and written back per format. */
  protection?: import("./protection").SheetProtection;
  /** The protection changed in the UI -> it is rewritten on save. */
  protectionDirty?: boolean;
  /** Autofilter range (1-based inclusive; first row = header). Drives sort/filter UI. */
  autoFilter?: { r1: number; c1: number; r2: number; c2: number };
  /** Pivot tables / data-pilots whose output lands on this sheet (read-only; rendered as cells). */
  pivotTables?: PivotTableInfo[];
  /** Runtime: per-column (1-based) set of allowed display values; a column absent from the map
      passes everything. Recomputed into filterHidden. */
  filters?: Map<number, Set<string>>;
  /** Runtime: rows hidden by the active filter (in addition to file-hidden rows). */
  filterHidden?: Set<number>;
  // xlsx
  doc?: Document;
  sheetData?: Element;
  path?: string;
  /** Column widths or row heights changed and the sheet XML must be re-serialized. */
  layoutDirty?: boolean;
  // ods
  tableEl?: Element;
  /** ods: 1-based row -> its table:style-name, preserved/updated so writeOds can re-emit it. */
  odsRowStyles?: Map<number, string>;
  /** ods: original <table:table-row> per expanded row index, so row attributes
      (visibility, default-cell-style-name, ...) survive a rebuild. */
  odsRowEls?: Map<number, Element>;
  /** ods: repeated content rows beyond REPEAT_CAP, preserved verbatim as runs. */
  odsRowRuns?: { from: number; to: number; el: Element; styleOnly?: boolean }[];
  /** ods: a long styled-but-empty run closing a row, kept as its element instead of as cells. */
  odsRowTails?: Map<number, { startCol: number; el: Element }>;
  /** ods: original covered-table-cell elements that carry content or attributes, by "r:c". */
  odsCoveredEls?: Map<string, Element>;
  /** ods: expanded row range of the original table:table-header-rows group. */
  odsHeaderRows?: { el: Element; from: number; to: number };
  /** ods: rows must be re-emitted (cell/merge/row-height edits); untouched sheets keep their XML. */
  odsDirty?: boolean;
  /** ods: this sheet's sparklines were authored/edited/removed, so writeOdsSparklines rebuilds its
      calcext:sparkline-groups from the model (untouched sheets keep their original group verbatim). */
  sparklinesDirty?: boolean;
  /** csv: each physical row's original text (without terminator) + terminator,
      for byte-exact re-emission of untouched rows (index 0 = row 1). `width` is
      the parsed field count, so trailing empty fields survive a rewrite. */
  csvRows?: { raw: string; terminator: string; dirty: boolean; width: number }[];
  /** csv: the file writes numbers the European way, "1 234,56". Its cells parse as numbers and
      keep their original text to display and to write back, and a typed value follows suit. */
  csvCommaDecimal?: boolean;
}

export interface Workbook {
  kind: "xlsx" | "ods" | "csv";
  sheets: Sheet[];
  files: Record<string, Uint8Array>;
  contentDoc?: Document; // ods
  contentPath?: string; // ods
  stylesDoc?: Document; // xlsx xl/styles.xml, kept for style writes
  stylesDirty?: boolean; // xlsx styles.xml changed and must be re-serialized
  /** csv: the sniffed (or hinted) field delimiter. */
  csvDelimiter?: string;
  /** Workbook-level defined names -> an A1 reference ("Sheet1!A1:A10", "A1"), so recalc
      can resolve named ranges in formulas. */
  definedNames?: Map<string, string>;
  /** Sheet-scoped names, read so they show and evaluate; the writer leaves them as they are. */
  localNames?: { name: string; sheet: string; ref: string }[];
  /** The workbook-level names changed and must be written back. */
  namesDirty?: boolean;
  /** Named data ranges: xlsx tables and ODF named database ranges, in one shape. */
  tables?: import("./table-ops").TableDef[];
  /** xlsx: pivot caches backed by a worksheet range; a source edit flags one for refresh. */
  pivotCaches?: PivotCacheRef[];
  /** xlsx: user-defined slicer styles from styles.xml, keyed by name. */
  slicerStyles?: Map<string, import("../adapters/xlsx/slicer-style-read").SlicerStyleDef>;
  /** The workbook's theme: the palette its cells reference and the heading / body fonts. */
  theme?: import("./theme").WorkbookTheme;
  /** The theme changed in the UI -> xl/theme/theme1.xml is rewritten on save. */
  themeDirty?: boolean;
  /** The resolved style pool a freshly rendered cell reads (xlsx cellXfs), kept so a theme switch
      can re-resolve the styles of cells that have not been touched. */
  themeStyles?: (CellStyle | undefined)[];
  /** The VBA project, when the file carries one (.xlsm/.xlsb). Read-only: the source is shown so a
      user can see what a workbook does. The bin itself is preserved untouched on save. */
  vba?: import("./vba").VbaProject;
  /** The modules are Excel 5/95 module sheets, whose files keep compiled code only: listed, no source. */
  vbaLegacy?: boolean;
  /** Workbook-level protection (locked sheet set / window layout). */
  /** The workbook's Normal-style font family: the one cells fall back to. */
  defaultFontName?: string;
  /** The sheet the file was last left on (xlsx <workbookView activeTab>, ODF ActiveTable). Opening
      on sheet one instead lands the reader somewhere the author did not leave them. */
  activeSheet?: number;
  protection?: import("./protection").WorkbookProtection;
  /** The workbook protection changed in the UI -> it is rewritten on save. */
  protectionDirty?: boolean;
  /** The workbook came from a legacy .xls: it is edited as xlsx parts and saved back as BIFF8. */
  xls?: import("../adapters/xls").XlsSource;
  /** The workbook came from an .xlsb: it is edited as xlsx parts and saved back as BIFF12. */
  xlsb?: import("../adapters/xlsb").XlsbSource;
  /** Read from an HTML table or Excel 2003 XML export: that source is never written back, saving
      writes xlsx, or BIFF8 .xls once setSaveFormat(wb, "xls") is called. */
  importedFrom?: "html" | "spreadsheetml";
}

/** A style change to apply to a cell (only the set fields change). */
export interface StyleChange {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number; // points
  fontFamily?: string;
  color?: string; // CSS "#rrggbb" text colour
  bg?: string; // CSS "#rrggbb" fill colour
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  wrap?: boolean;
  border?: boolean; // all-sides box border on/off (convenience)
  /** Per-side borders to set; each specified side is turned on/off, others kept. */
  borderSides?: { top?: boolean; right?: boolean; bottom?: boolean; left?: boolean };
  /** Lock (true) or unlock (false) the cell for sheet protection. */
  locked?: boolean;
}

/** A styled run within a rich-text (multi-format) cell string. */
export interface TextRun {
  text: string; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean;
  size?: number; color?: string; font?: string;
  /** The run states its own font in the file (xlsx <rPr>), rather than taking the cell's. It
      therefore does NOT inherit what it leaves unsaid: a plain run inside a bold cell is bold,
      one with a font of its own that says nothing about weight is not. */
  own?: boolean;
  /** ODF can anchor a hyperlink to PART of a cell's text, and carry several in one cell, which
      xlsx cannot: there a hyperlink covers whole cells. A run that carries one is its own link. */
  link?: { href: string; internal?: boolean };
}

/** An embedded picture anchored on a sheet. Rendered on an overlay; a move/resize updates `anchor`
    and sets `dirty`, which the writer flushes back (xlsx: the drawing anchor; ods: the draw:frame). */
export interface SheetImage {
  /**
   * Stable identity for collaboration. Derived from the sheet and the image's position in
   * it when the file was read, which every peer agrees on because every peer read the same
   * file. Images cannot be inserted or deleted in this editor, only moved, resized and
   * replaced, so that derivation is enough and never needs a random fallback.
   */
  cid?: string;
  anchor: import("./chart-model").ChartAnchor;
  dataUri: string;
  /** xlsx: the drawing part path + the anchor's index among the drawing's anchors, so a dirty
      move/resize can find and rewrite the exact anchor element on save. */
  drawingPath?: string;
  anchorIndex?: number;
  /** The media part path holding this picture's bytes (xlsx xl/media/..., ods Pictures/...), so a
      replace can swap them. */
  mediaPath?: string;
  /** ods: the draw:frame element (in the persistent contentDoc) and its anchor cell, so a move/
      resize can patch svg:x/y/width/height relative to that cell without re-parenting the frame. */
  odsFrameEl?: Element;
  odsAnchorCol?: number;
  odsAnchorRow?: number;
  /** ods: pixel offset (from the anchor cell) + size committed by a move/resize, applied on save. */
  odsFrame?: { x: number; y: number; w: number; h: number };
  /** Replacement bytes + extension picked in the UI; the writer swaps the media part on save. */
  replaceBytes?: Uint8Array;
  replaceExt?: string;
  /** Moved/resized/replaced in the UI -> written back; otherwise the parts stay verbatim. */
  dirty?: boolean;
}

/**
 * A form control: the checkboxes, dropdowns, spinners and buttons a workbook can put over the grid.
 * Their point is the LINKED CELL: a checkbox writes TRUE/FALSE into it, a dropdown writes the
 * 1-based index of the chosen item, a spinner writes its number. Formulas read that cell, so a
 * control is an input device for the sheet rather than decoration.
 *
 * xlsx keeps the state in a ctrlProps part and mirrors it in the legacy VML drawing that positions
 * the control; the VML is the only source for older files, so both are read and both written back.
 */
/**
 * What an ActiveX control's persisted binary says about how it looks and behaves, beyond its value.
 * Read per [MS-OFORMS]; only what a browser can honour is kept, and a colour the file states as a
 * Windows system-palette entry is left out rather than guessed at, since its meaning is the desktop
 * theme's, not the document's.
 */
export interface ControlVisuals {
  enabled?: boolean;
  locked?: boolean;
  /** TextBox: more than one line, and the scroll bars it asks for. */
  multiLine?: boolean;
  scrollBars?: number;
  maxLength?: number;
  /** The character a password box echoes, when it has one. */
  passwordChar?: string;
  /** ComboBox / ListBox: how many rows drop down, whether more than one may be picked, and
      whether the text part can be typed into (DisplayStyle 3) or only chosen from (7). */
  listRows?: number;
  multiSelect?: boolean;
  editable?: boolean;
  /** How many columns the list shows, and which one supplies the value (1-based; 0 = the row
      number). Excel shows a multi-column list as a grid, so a browser has to as well. */
  columnCount?: number;
  boundColumn?: number;
  /** Per-column widths in CSS px from the file's rgColumnInfo; an undefined entry is a column
      whose width the application chooses, so the renderer shares the leftover space out. */
  columnWidths?: (number | undefined)[];
  wordWrap?: boolean;
  /** The caption sits to the left of a checkbox / option button. */
  captionLeft?: boolean;
  /** CSS colours, when the file states a real RGB. */
  color?: string;
  background?: string;
  borderColor?: string;
  borderStyle?: number;
  specialEffect?: number;
  /** Range controls: 0 vertical, 1 horizontal, and how far a click moves the thumb. */
  orientation?: number;
  smallChange?: number;
  largeChange?: number;
  font?: {
    name?: string;
    sizePt?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    align?: "left" | "right" | "center";
  };
  /** The control's own picture as a data: URI, when the embedded format is one a page can show. */
  picture?: string;
  /** The CSS cursor the file's MousePointer names. */
  cursor?: string;
  /** The Accelerator character, which is an access key on the page. */
  accelerator?: string;
}

/**
 * An embedded OLE object. Only its preview is shown; the object's own bytes stay as they are.
 * Shares the picture fields the image overlay needs, so it is drawn and moved by the same layer.
 */
export interface SheetOleObject {
  cid?: string;
  anchor: import("./chart-model").ChartAnchor;
  /** What made the object: xlsx @progId ("Word.Document.12", "Package"), or the ODF frame name. */
  progId?: string;
  name?: string;
  /** The preview as a data: URI, when the package carries one in a format a page can draw. */
  dataUri?: string;
  /** Shown as an icon rather than its content (xlsx dvAspect="DVASPECT_ICON"). */
  asIcon?: boolean;
  /** xlsx: the shape id tying the worksheet's oleObject to its VML and drawing anchors. */
  shapeId?: string;
  vmlPath?: string;
  drawingPath?: string;
  /** ods: the draw:frame and its anchor cell, as for a picture. */
  odsFrameEl?: Element;
  odsAnchorCol?: number;
  odsAnchorRow?: number;
  odsFrame?: { x: number; y: number; w: number; h: number };
  /** Moved or resized -> its anchors are rewritten on save. */
  dirty?: boolean;
}

/** A range filled from an external data connection (OLE DB, ODBC, web, text) that is kept, not refreshed. */
export interface SheetDataConnection {
  name: string;
  /** The connection's kind, from xl/connections.xml @type (ODBC, OLE DB, web, text, ...). */
  kind?: string;
  description?: string;
  range: { r1: number; c1: number; r2: number; c2: number };
}

export interface SheetControl {
  /** Stable identity for collaboration; see Sheet.cid for why a position is not enough. */
  cid?: string;
  /** What the control is. Anything unrecognised is rendered as a label so it is never invisible. */
  kind: "checkbox" | "radio" | "dropdown" | "list" | "spin" | "scroll" | "button" | "label" | "groupBox" | "textbox" | "toggle" | "image";
  /** A container control (Frame / MultiPage / TabStrip) and what it holds. Its children have no
      anchor of their own: they sit at a position INSIDE the container, in HIMETRIC. */
  container?: {
    kind: "frame" | "multiPage" | "tabStrip";
    /** The container's own size, for turning a child's position into a fraction of the box. */
    size?: { cx: number; cy: number };
    children: {
      name?: string;
      /** Which site this is, so a write can find the child in the container's object stream. */
      siteIndex: number;
      kind: SheetControl["kind"];
      label?: string;
      value?: string;
      checked?: boolean;
      tooltip?: string;
      position?: { left: number; top: number };
    }[];
    /** One entry per page, for a MultiPage; the tabs a TabStrip shows. */
    pages?: { name: string; caption?: string }[];
    /** Which tab the file records as selected (0-based), when it records one. */
    selected?: number;
  };
  name: string;
  /** The text drawn on the control (from the VML textbox). */
  label?: string;
  /** A1 reference of the cell this control drives ("$B$1"), when it is linked to one. */
  linkedCell?: string;
  /** The macro assigned to the control (VML `<x:FmlaMacro>`), without its workbook prefix. */
  macro?: string;
  /** An ActiveX control rather than a form control. Its state lives in a persisted binary this
      does not write, and its click handler lives in the sheet's own code module. */
  activeX?: boolean;
  /** ActiveX: the control's persisted value, as the file spells it. */
  activeXValue?: string;
  /** ActiveX: the part holding that value, so a change can be written back into it. */
  activeXBinPath?: string;
  /** ActiveX: how the control looks and behaves, from the same binary. */
  visuals?: ControlVisuals;
  /** A third-party ActiveX control: its class id and the preview picture Excel stored for it.
      Its format is its vendor's, so it is drawn as a labelled placeholder and kept as is. */
  foreign?: { clsid: string; picture?: string };
  /** List controls: the range the items come from, and the 1-based selection (0 = nothing). */
  sourceRange?: string;
  selected?: number;
  /** Checkbox / radio state. */
  checked?: boolean;
  /** Spinner / scrollbar value and bounds. */
  value?: number;
  min?: number;
  max?: number;
  inc?: number;
  anchor?: import("./chart-model").ChartAnchor;
  /** Part paths + shape id, so a state change can be written back into both places. */
  propsPath?: string;
  vmlPath?: string;
  shapeId?: string;
  /** The user changed the state -> the parts are rewritten on save. */
  dirty?: boolean;
  /** Read from a .xls: the OBJ record and shape it came from, for the BIFF8 writer. */
  xls?: import("../adapters/xls/control").XlsControlExtra;
}

/** A supported drawing shape geometry. Anything else read from a file maps to "rect" for rendering
    but keeps its original preset name so it round-trips. */
/**
 * A geometry the grid can draw. This is the set of SHAPES, not of presets: OOXML names 187 of the
 * latter and many are the same drawing (every flowchart decision is a diamond, every star is a
 * star), so the reader folds them onto these. What is left over falls back to a rectangle, which
 * is honest for a decorative shape and misleading for one that means something by its outline -
 * hence the arrows, callouts and connectors below, which are here precisely because a box says
 * the wrong thing.
 */
export type ShapeGeom =
  | "rect" | "roundRect" | "ellipse" | "line" | "triangle" | "triangleDown" | "diamond"
  | "parallelogram" | "hexagon" | "pentagon" | "heptagon" | "octagon" | "decagon" | "dodecagon"
  | "star" | "trapezoid" | "trapezoidDown" | "chevron" | "homePlate" | "plus" | "corner"
  | "diagStripe" | "manualInput" | "snipRect"
  // Arrows. Direction is part of the meaning, so each one is its own geometry.
  | "rightArrow" | "leftArrow" | "upArrow" | "downArrow" | "leftRightArrow" | "upDownArrow"
  | "notchedArrow" | "bentArrow" | "quadArrow"
  // Callouts: a box with a tail pointing at whatever the note is about.
  | "callout" | "roundCallout" | "ovalCallout"
  // Braces and brackets: open outlines rather than closed shapes, used to bracket a range of
  // rows or columns. Rendered, not offered for authoring.
  | "leftBrace" | "rightBrace" | "bracePair" | "leftBracket" | "rightBracket" | "bracketPair"
  // Connectors between two points: right-angled turns, a curve, or an arc.
  | "elbow" | "curve" | "arc"
  // Curved and hollow shapes, drawn as closed paths.
  | "pie" | "chord" | "donut" | "moon" | "teardrop" | "frame" | "halfFrame" | "can" | "cube"
  | "cloud" | "wave" | "heart" | "lightningBolt" | "noSmoking"
  | "ribbon" | "scrollH" | "scrollV" | "gear6" | "gear9" | "funnel"
  // Flowchart symbols that are not one of the shapes above.
  | "flowDocument" | "flowMultidocument" | "flowPunchedTape" | "flowCollate"
  | "flowOfflineStorage" | "flowMagneticTape" | "flowDisplay" | "flowPredefined" | "flowStorage"
  // Marks drawn as lines only: chart symbols and corner tabs.
  | "chartX" | "chartStar" | "chartPlus" | "tabs";

/** A linear gradient fill. `angle` is in degrees clockwise from the positive x axis, as DrawingML
    measures it, and `pos` runs 0..1 along that direction. */
export interface ShapeGradient {
  angle: number;
  stops: { pos: number; color: string }[];
}

/** A drawing shape anchored on a sheet. Rendered as an SVG box over the grid; authored + written
    back (xlsx xdr:sp in the drawing part, ods draw:rect/ellipse/line/custom-shape). */
export interface SheetShape {
  /** Stable identity for collaboration; see Sheet.cid for why a position is not enough. */
  cid?: string;
  geom: ShapeGeom;
  /** The file's original preset geometry name (xlsx prst / ods class), preserved for a faithful
      round-trip of shapes whose geometry we render approximately as `geom`. */
  preset?: string;
  anchor: import("./chart-model").ChartAnchor;
  fill?: string;        // css hex, or undefined = no fill
  /** A gradient fill, when the file gives one. `fill` still carries its first stop, so anything
      wanting a single colour (the property editor, the writer) has one. */
  fillGradient?: ShapeGradient;
  stroke?: string;      // outline css hex, or undefined = no outline
  strokeWidth?: number; // px (default 1)
  text?: string;
  textColor?: string;
  /** How the text sits in the shape: the paragraphs' alignment (xlsx <a:pPr algn>) and the body's
      vertical anchor (<a:bodyPr anchor>). A callout's label is written to a corner, not centred. */
  textAlign?: "left" | "center" | "right";
  textValign?: "top" | "middle" | "bottom";
  /** Text size in points, as the file states it. A 40pt watermark drawn at the default size is
      not a watermark. */
  textSize?: number;
  textBold?: boolean;
  textItalic?: boolean;
  /** The text's own font family, when the file names one rather than a theme role. */
  textFont?: string;
  /** WordArt: the text's own effects. A warp is drawn along an arc where it is one, plain otherwise. */
  wordArt?: { warp?: string; outline?: string; outlineWidth?: number; gradient?: ShapeGradient; noFill?: boolean; shadow?: string; color?: string };
  /** Line ends, as the file names them (triangle / stealth / arrow / oval / diamond / none): the
      start of the line is its head end, the finish its tail end. */
  headEnd?: string;
  tailEnd?: string;
  /** The shape is mirrored on the axis (xlsx <a:xfrm flipH/flipV>). For a line that is the whole
      geometry: a flipped line runs from the other corner of its box. */
  flipH?: boolean;
  flipV?: boolean;
  /** The outline's dash pattern, as the file names it (dash / sysDash / dot / dashDot / ...).
      A dashed shaft usually means "planned" or "not yet"; drawn solid it says the opposite. */
  dash?: string;
  /** 0..1 fill opacity (<a:alpha>). A see-through watermark has to let the cells show through. */
  fillOpacity?: number;
  /** The first geometry adjustment (<a:gd name="adj1">), as a fraction: where an elbow turns. */
  adjust?: number;
  /** Clockwise rotation in degrees (xlsx <a:xfrm rot>, in 60000ths of one). */
  rotation?: number;
  /** A SmartArt part: where it sits inside the diagram's frame, in px from the frame's corner, as
      the diagram's cached drawing lays it out. */
  inFrame?: { x: number; y: number; w: number; h: number };
  /** Drawn but not edited: a SmartArt part, whose truth is the diagram's data, not this drawing. */
  readOnly?: boolean;
  /** For a shape inside a group: where it sits in the group's box, as fractions of it. The group
      shares one anchor, so its members are placed within that box rather than against the grid. */
  within?: { x: number; y: number; w: number; h: number };
  /** The shape's own size in px BEFORE the turn (<a:xfrm><a:ext>), which is not the anchor's:
      a shape rotated a quarter turn is anchored across the cells it ends up covering. Only
      meaningful together with `rotation`. */
  extent?: { w: number; h: number };
  /** The macro assigned to the shape (xlsx <xdr:sp macro>). A shape with one is a button: clicking
      it runs the macro, exactly as a form control's button does. */
  macro?: string;
  /** The shape's PAINT changed (the property dialog), as opposed to only its position. A move must
      not rewrite the fill, or a shape that takes its look from the theme loses it on save. */
  styleDirty?: boolean;
  /** Only the turn or the mirror changed. Kept apart from styleDirty for the same reason it
      exists: rewriting the paint to record a rotation would flatten a themed gradient. */
  xfrmDirty?: boolean;
  /** xlsx: the drawing part path + the anchor's index, to rewrite the exact anchor on save. */
  drawingPath?: string;
  anchorIndex?: number;
  /** ods: the draw shape element (in the persistent contentDoc) + its anchor cell, so a move/resize
      patches svg:x/y/width/height relative to that cell. */
  odsShapeEl?: Element;
  odsAnchorCol?: number;
  odsAnchorRow?: number;
  odsFrame?: { x: number; y: number; w: number; h: number };
  /** xls: the shape's OfficeArt record and rich text as read, written back as they were while untouched. */
  xls?: import("../adapters/xls/drawing").XlsShapeExtra;
  /** Created / moved / resized / restyled in the UI -> written back; otherwise preserved. */
  dirty?: boolean;
  /** A brand-new shape (authored in-app), so the writer emits it from scratch. */
  created?: boolean;
}

export const key = (row: number, col: number): string => `${row}:${col}`;

export function getCell(sheet: Sheet, row: number, col: number): Cell | undefined {
  return sheet.cells.get(key(row, col));
}

/** How far down and right a sheet's drawings reach, as a row and column count (one line of slack
    past the last one they touch). A picture anchored below the last row of data is part of the
    sheet, and a grid that stops at the data leaves it hanging past the last row with no way to
    scroll to it. Grouped shapes sit inside their group's box, so their own anchors say nothing
    about where the sheet ends. */
export function drawingExtent(sheet: Sheet): { rows: number; cols: number } {
  let rows = 0, cols = 0;
  const reach = (a?: { toRow: number; toCol: number }): void => {
    if (!a) return;
    rows = Math.max(rows, a.toRow + 1);
    cols = Math.max(cols, a.toCol + 1);
  };
  for (const im of sheet.images ?? []) reach(im.anchor);
  for (const o of sheet.oleObjects ?? []) reach(o.anchor);
  for (const sh of sheet.shapes ?? []) if (!sh.within) reach(sh.anchor);
  for (const ch of sheet.charts ?? []) reach(ch.anchor);
  for (const sl of sheet.slicers ?? []) reach(sl.anchor);
  for (const tl of sheet.timelines ?? []) reach(tl.anchor);
  return { rows, cols };
}

export function ensureCell(sheet: Sheet, row: number, col: number): Cell {
  let c = sheet.cells.get(key(row, col));
  if (!c) {
    c = { row, col, value: "", kind: "blank" };
    sheet.cells.set(key(row, col), c);
  }
  if (row > sheet.maxRow) sheet.maxRow = row;
  if (col > sheet.maxCol) sheet.maxCol = col;
  return c;
}

export function noteExtent(sheet: Sheet, row: number, col: number): void {
  if (row > sheet.maxRow) sheet.maxRow = row;
  if (col > sheet.maxCol) sheet.maxCol = col;
}

/** Typed value of a cell for the formula engine: number, boolean, string or null. */
export function typedValue(cell: Cell | undefined): number | boolean | string | null {
  if (!cell) return null;
  // Empty text (a formula's "" or a stored empty string) is text, not a blank: =A1 on it is "", not 0.
  if (cell.value === "") return cell.kind === "s" ? "" : null;
  switch (cell.kind) {
    case "n": {
      const n = Number(cell.value);
      return Number.isFinite(n) ? n : null;
    }
    case "b":
      return cell.value === "TRUE" || cell.value === "1" || cell.value === "true";
    case "blank":
      return null;
    default:
      return cell.value;
  }
}

/**
 * A CSS font stack for a font the file names.
 *
 * A bare family name is a trap: when the font is not installed the browser drops to its default
 * standard face, which is usually a serif and always a different width, so the text no longer fits
 * the columns the file sized for it. A condensed face keeps a condensed fallback - substituting a
 * full-width sans for "Aptos Narrow" was enough on its own to push a line 18% past its cell.
 */
export function fontStack(name: string | undefined): string {
  if (!name) return "";
  const quoted = `"${name.replace(/["\\]/g, "")}"`;
  return /narrow|condensed/i.test(name)
    ? `${quoted}, "Arial Narrow", "Liberation Sans Narrow", "Helvetica Neue", ui-sans-serif, sans-serif`
    : `${quoted}, ui-sans-serif, system-ui, sans-serif`;
}

export const isNumeric = (s: string): boolean => {
  const t = s.trim();
  return t !== "" && /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t);
};

// Numbers written the European way: "1 234,56". The group separator is a space, a non-breaking
// space or a narrow one, since that is what spreadsheets and banks export.
const GROUP_SPACE = /[\u0020\u00A0\u202F]/g;
const COMMA_NUMBER = /^[-+]?(?:\d{1,3}(?:[\u0020\u00A0\u202F]\d{3})+|\d+)(?:,\d+)?$/;

/** Does this text read as a European number, rather than as a plain one? */
export function isCommaDecimal(text: string): boolean {
  const t = text.trim();
  return COMMA_NUMBER.test(t) && (t.includes(",") || GROUP_SPACE.test(t));
}

/** The number behind a European field: "1 234,56" -> "1234.56". */
export function commaDecimalValue(text: string): string {
  return text.trim().replace(GROUP_SPACE, "").replace(",", ".");
}

/** The other way: "1234.56" -> "1 234,56", for a file that writes its numbers that way. */
export function commaDecimalText(value: string): string {
  if (!/^[-+]?\d+(?:\.\d+)?$/.test(value)) return value;
  const sign = value.startsWith("-") ? "-" : "";
  const [int, frac] = value.replace(/^[-+]/, "").split(".");
  return sign + int!.replace(/\B(?=(\d{3})+(?!\d))/g, " ") + (frac ? "," + frac : "");
}

export function numToStr(n: number): string {
  if (Number.isInteger(n)) return String(n);
  return String(parseFloat(n.toPrecision(15)));
}

/** A number as Excel shows it: 15 significant digits, the rest zeros (2^53+1 shows ...990). */
export const excelDigits = (n: number): number => (n === 0 || !Number.isFinite(n) ? n : Number(n.toPrecision(15)));

/** Apply a number format (code or built-in id) to a numeric value via SSF. */
export function formatNumber(fmt: string | number, value: string): string | undefined {
  const n = Number(value);
  if (!Number.isFinite(n)) return undefined;
  try {
    return FormulaParser.SSF.format(fmt, excelDigits(n));
  } catch {
    return undefined;
  }
}

/** Text shown in the grid for a cell: the formatted display, else the raw value. */
export const cellDisplay = (cell: Cell | undefined): string => (cell ? cell.display ?? cell.value : "");

// ---------------------------------------------------------------------------
// A1 helpers
// ---------------------------------------------------------------------------

export function colToLetters(col: number): string {
  let s = "";
  while (col > 0) {
    const m = (col - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function parseA1Ref(ref: string): { row: number; col: number } | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref);
  if (!m) return null;
  return { col: lettersToCol(m[1]!), row: Number(m[2]) };
}

export const MAX_COL = 16384; // XFD
export const MAX_ROW = 1048576;
export const REF_TOKEN = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\dA-Za-z_(])/g;

/** With `wrap`, a ref shifted past an edge comes round the other side, as relative names do in Excel.
    "signed" reads a wrapped ref as a negative offset instead, so one pushed past an edge is #REF!. */
export function shiftRefsInChunk(chunk: string, dr: number, dc: number, wrap: boolean | "signed" = false): string {
  return chunk.replace(REF_TOKEN, (m, cAbs: string, letters: string, rAbs: string, digits: string, off: number) => {
    const prev = off > 0 ? chunk[off - 1]! : "";
    if (/[A-Za-z0-9_$.[\]]/.test(prev)) return m; // inside a longer name (LOG10, tax2026, Table1[...])
    const col0 = lettersToCol(letters.toUpperCase());
    const row0 = Number(digits);
    if (col0 > MAX_COL || row0 > MAX_ROW) return m; // not a real cell ref (defined name)
    const around = (v: number, max: number): number => (wrap === true ? ((((v - 1) % max) + max) % max) + 1 : v);
    const signed = (v: number, max: number): number => (wrap === "signed" && v > max / 2 ? v - max : v);
    const col = cAbs ? col0 : around(signed(col0, MAX_COL) + dc, MAX_COL);
    const row = rAbs ? row0 : around(signed(row0, MAX_ROW) + dr, MAX_ROW);
    if (col < 1 || row < 1 || col > MAX_COL || row > MAX_ROW) return "#REF!";
    return cAbs + colToLetters(col) + rAbs + String(row);
  });
}

/**
 * Shift the relative A1 references in a formula by (dr, dc): the translation a
 * shared-formula child applies to its master's formula. Skips string literals
 * and quoted sheet names; absolute parts ($) stay put.
 */
export function shiftFormula(formula: string, dr: number, dc: number, wrap: boolean | "signed" = false): string {
  if (!dr && !dc) return formula;
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) j += 2; // doubled quote = escaped
          else {
            j++;
            break;
          }
        } else j++;
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }
    let next = formula.length;
    for (const q of ['"', "'"]) {
      const p = formula.indexOf(q, i);
      if (p !== -1 && p < next) next = p;
    }
    out += shiftRefsInChunk(formula.slice(i, next), dr, dc, wrap);
    i = next;
  }
  return out;
}

// ---------------------------------------------------------------------------
// XML helpers
// ---------------------------------------------------------------------------

/** A part written with a prefixed root namespace (<x:worksheet xmlns:x=...>, as the Open XML SDK
    does) made the default one, so lookups by plain tag name find its elements. */
const SPREADSHEETML = ["http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main"];

export function unprefixRoot(text: string): string {
  const m = /<([A-Za-z_][\w.-]*)(?::([A-Za-z_][\w.-]*))?\b[^>]*>/.exec(text.replace(/<\?[^]*?\?>|<!--[^]*?-->|<!DOCTYPE[^>]*>/g, (s) => " ".repeat(s.length)));
  if (!m?.[2]) return text; // the root has no prefix
  const p = m[1]!;
  const root = m[0];
  const uri = new RegExp(`\\sxmlns:${p}\\s*=\\s*["']([^"']*)["']`).exec(root)?.[1];
  // Only SpreadsheetML: drawing, theme, chart and ODF parts are read by their prefixed names.
  if (!uri || !SPREADSHEETML.includes(uri)) return text;
  // A default namespace too is fine only when it is the same one (both spellings in one part).
  const dflt = /\sxmlns\s*=\s*["']([^"']*)["']/.exec(root)?.[1];
  if (dflt != null && dflt !== uri) return text;
  if (new RegExp(`\\s${p}:[\\w.-]+\\s*=`).test(text)) return text; // prefixed attributes would lose their binding
  const head = text.slice(0, m.index);
  const body = text.slice(m.index)
    .replace(new RegExp(`<(/?)${p}:`, "g"), "<$1")
    .replace(new RegExp(`(\\s)xmlns:${p}(\\s*=\\s*(?:"[^"]*"|'[^']*'))`), dflt != null ? "" : "$1xmlns$2");
  return head + body;
}

export const parseXml = (file: Uint8Array): Document => parseXmlText(strFromU8(file));
export const parseXmlText = (text: string): Document => {
  const doc = new DOMParser().parseFromString(unprefixRoot(text), "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error("corrupt workbook XML");
  return doc;
};
// Optional parts (styles, rels): a broken one degrades instead of failing the open.
export const parseXmlOpt = (file: Uint8Array): Document | undefined => {
  try {
    return parseXml(file);
  } catch {
    return undefined;
  }
};

export function serializeXml(doc: Document): Uint8Array {
  return strToU8(serializeXmlText(doc));
}
export function serializeXmlText(doc: Document): string {
  const s = new XMLSerializer().serializeToString(doc);
  return s.startsWith("<?xml") ? s : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s;
}

export const firstByLocal = (parent: Element, local: string): Element | undefined => {
  for (const ch of Array.from(parent.children)) if (ch.localName === local) return ch;
  return undefined;
};

export const removeByLocal = (parent: Element, local: string): void => {
  for (const ch of Array.from(parent.children)) if (ch.localName === local) parent.removeChild(ch);
};


// xlsx and ods style writers so both stay consistent; affected borders become black.
export function mergeCellStyle(cur: CellStyle, change: StyleChange): CellStyle {
  const sides = {
    top: !!cur.borders?.top,
    right: !!cur.borders?.right,
    bottom: !!cur.borders?.bottom,
    left: !!cur.borders?.left,
  };
  if (change.border !== undefined) sides.top = sides.right = sides.bottom = sides.left = change.border;
  if (change.borderSides) Object.assign(sides, change.borderSides);
  const any = sides.top || sides.right || sides.bottom || sides.left;
  return {
    bold: change.bold ?? cur.bold,
    italic: change.italic ?? cur.italic,
    underline: change.underline ?? cur.underline,
    // Keep the file's underline flavour unless the underline is explicitly toggled off.
    underlineStyle: change.underline === false ? undefined : cur.underlineStyle,
    strike: change.strike ?? cur.strike,
    fontSize: change.fontSize ?? cur.fontSize,
    fontFamily: change.fontFamily ?? cur.fontFamily,
    color: change.color ?? cur.color,
    bg: change.bg ?? cur.bg,
    align: change.align ?? cur.align,
    valign: change.valign ?? cur.valign,
    wrap: change.wrap ?? cur.wrap,
    rot: cur.rot, // no UI control sets it; carried so a style edit does not straighten the text
    // `locked` is stated the way the formats state it; the model keeps the explicit-unlock flag.
    unlocked: change.locked === undefined ? cur.unlocked : !change.locked,
    formulaHidden: cur.formulaHidden,
    borders: any
      ? {
          top: sides.top ? "#000000" : undefined,
          right: sides.right ? "#000000" : undefined,
          bottom: sides.bottom ? "#000000" : undefined,
          left: sides.left ? "#000000" : undefined,
        }
      : undefined,
  };
}
