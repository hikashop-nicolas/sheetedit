import { t } from "./i18n";
import { capabilitiesOf } from "./capabilities";
import { dateToSerial, hasTimeFmt, isDateFmt, isTimeOnlyFmt, serialToEditText } from "./dates";
import { computeFill, type FillSource } from "./fill";
import { createFormulaBar } from "./ui/formulabar";
import { setupFormulaAssist } from "./ui/formula-assist";
import { setupQueryPanel } from "./ui/query-panel";
import { setupQueryEditor } from "./ui/pq-editor";
import { applyQueryResult, loadResultToNewSheet, listWorkbookTables, tableForQuery, touchedPositions, workbookHasQueries } from "../adapters/xlsx/tables";
import { setupFindBar } from "./ui/findbar";
import { buildToolbar, tbIcon } from "./ui/toolbar";
import { anchorRect, placePopup } from "./ui/place";
import { setupFloatBar } from "./ui/floatbar";
import { UndoHistory, applyFields, snapFields, type CellFields, type UndoCellChange } from "./history";
import type { Cell, CellStyle, DataValidation, Phonetic, ShapeGeom, Sheet, StyleChange, Workbook, SheetControl } from "./model";
import { fittedRows, refitRows, textRowHeight } from "./row-fit";
import { cannotOverflow, fontPx, hasSpillRoom } from "./spill";
import { localDateEditText, localDisplay, localNumberInput } from "./regional";
import { formulaToLocal, inputFromLocal } from "./formula-locale";
import { cellDisplay, colToLetters, drawingExtent, ensureCell, fontStack, getCell, key, parseA1Ref } from "./model";
import { setOdsAutoFilter, setOdsCellNumFmt, setOdsCellStyle, setOdsColWidth, setOdsMerge, setOdsRowHeight, setOdsSparkline } from "../adapters/ods";
import { makeFormulaEvaluator, sheetNeedsCalc, recalc } from "./recalc";
import { applyRunStyle, cellRuns, isRunStyleChange, runsUniform, setRunStyle } from "./richtext";
import { csvToXlsx, writeCsv } from "../adapters/csv";
import { applyLineOp, syncXlsxMerges, type LineOp } from "./structure";
import { columnFilterValues, filterHiddenRows, sortedPositions, sortRange } from "./range-ops";
import { addSheet, renameSheet, deleteSheet, moveSheet, setSheetVisibility, sheetsEditable, visibleSheetCount } from "./sheet-ops";
import { SHEETEDIT_CSS } from "./ui/styles.generated";
import { splitsArray } from "./array-member";
import { SHEET_LOCK_DEFAULTS, canEditRange, gridlessMessage, hasPassword, isBlocked, isGridless, isProtected, isStructureLocked, splitsPivot, type SheetLock, type SheetProtection } from "./protection";
import { DEFAULT_MARGINS, DEFAULT_PAPER, PAPER_SIZES, toggleBreak, type PrintSetup } from "./print";
import { BUILTIN_THEMES, setWorkbookTheme } from "./theme";
import { buildPrintJob, type PrintJob } from "./print-render";
import { isSigned, subNames, vbaPartOf } from "./vba";
import { editModuleSource, findSheetHandler, findWorkbookHandler, hasEventHandlers, runWorkbookMacro, runnableSubs } from "./vba-macro";
import { setupControlLayer } from "./ui/control-layer";
import { absoluteRange, absoluteRef, createXlsxControl, defaultLink, deleteXlsxControl, placementFor, updateXlsxControlLinks } from "../adapters/xlsx/control-create";
import { hasActiveX } from "../adapters/xlsx/control-read";
import { setActiveXText, setActiveXValue } from "../adapters/xlsx/activex-read";
import { setContainerChildValue } from "../adapters/xlsx/activex-form";
import { formDialog, type FormField } from "./ui/form-dialog";
import { computeCondVisuals, type CfVisual } from "../adapters/xlsx/condformat";
import { resolveNumbers } from "./chart-data";
import { setupChartLayer } from "./ui/chart-overlay";
import { setupImageLayer } from "./ui/image-layer";
import { setupShapeLayer, shapeSvg } from "./ui/shape-layer";
import { setupShapeBar } from "./ui/shape-floatbar";
import { POLY_GEOMS, SHAPE_GALLERY } from "./shape-geom";
import { setupSlicerLayer } from "./ui/slicer-layer";
import { setupTimelineLayer } from "./ui/timeline-layer";
import { outlineGutterWidth, setupOutlineLayer } from "./ui/outline-layer";
import { setupPaneDividers } from "./ui/pane-divider";
import { clearOutline, groupLines, maxOutlineLevel, outlineLevel, setGroupCollapsed, showOutlineLevel, ungroupLines, type Axis } from "./outline";
import { setupPivotUi } from "./ui/pivot-ui";
import { setupDialogs } from "./ui/dialogs";
import { openNameManager, type NameRow } from "./ui/name-manager";
import { absoluteRangeRef, findName, formulaUsesName, looksLikeCellRef, nameError, parseRangeRef, renameInFormula } from "./names";
import { validateCell } from "./datavalidation";
import { setupPivotLayer } from "./ui/pivot-layer";
import { setupChartUi } from "./ui/chart-insert";
import { readWorkbook, setCellInput, writeWorkbookAsync } from "./workbook";
import { assignDrawingIds, assignImageIds, assignPivotIds, assignSheetIds, newImageId, sheetById } from "./sheet-ops";
import { isSheetLoaded, loadAllSheets, loadSheet, onSheetLoaded } from "./lazy-sheet";
import { workbookFonts, type FontOptions } from "./fonts";
import { SETTINGS_GROUPS, readGroup, writeGroup, type SettingsGroup } from "./sheet-settings";
import { deleteImage, imagesInsertable, insertImage } from "./image-ops";
import { createTable, deleteTable, freeTableName, readTables, tablesAuthorable, updateTable } from "./table-ops";
import { unzipAsync } from "./zip";
import { looksLikeXls, XlsPasswordError, xlsCanWrite, xlsPasswordState, xlsSaveWarnings } from "../adapters/xls";
import { xlsbSaveWarnings } from "../adapters/xlsb";
import { importedSaveNotice, setSaveFormat as setWorkbookSaveFormat } from "../adapters/tabular";
import { deleteXlsxShape, flagXlsxPivotRefresh, reorderXlsxShape, setXlsxAutoFilter, setXlsxCellNumFmt, setXlsxCellStyle, setXlsxColWidth, setXlsxMerge, setXlsxRowHeight, setXlsxRowHidden, setXlsxSparkline } from "../adapters/xlsx";
// ---------------------------------------------------------------------------
// Editor
// ---------------------------------------------------------------------------

/** One cell's editable input: what the formula bar would show, on a named sheet. */
/**
 * One group of a sheet's settings: what is frozen, protected, validated, hidden, grouped,
 * how it prints. Per group rather than per sheet, so freezing a pane and setting a print
 * area at the same moment do not overwrite each other.
 */
export interface SheetSettingInfo {
  sheet: string;
  group: string;
  /** The group's value, as JSON, or "" when the sheet has none of that group. */
  value: string;
}

/**
 * A shape or a form control as a session carries it.
 *
 * A control's *state* is not here and does not need to be: a checkbox writes TRUE or FALSE
 * into its linked cell, and cells are already shared, so ticking one travels as the cell
 * edit it really is. What travels here is the thing itself, so the other person has the
 * control to tick.
 */
export interface SheetDrawingInfo {
  id: string;
  sheet: string;
  kind: "shape" | "control";
  /** The SheetShape or SheetControl, as JSON. Opaque here. */
  model: string;
}

/**
 * A pivot as a session carries it: its whole definition, as one value.
 *
 * The definition only. A pivot's output is ordinary cells, and cells are already shared, so
 * the person who builds or refreshes one publishes the result and everyone else sees the
 * same rows. Rebuilding it on each peer would write those cells a second time, from a
 * source range that may itself still be arriving.
 */
export interface SheetPivotInfo {
  id: string;
  sheet: string;
  /** The PivotTableInfo, as JSON. Opaque here; the editor is the only thing that reads it. */
  model: string;
}

/**
 * A chart as a session carries it: where it sits, and its whole definition.
 *
 * The definition travels as one value rather than field by field. Two people reconfiguring
 * the same chart at the same moment is rare, and a chart half from one person and half
 * from another would be a chart neither of them asked for; last writer wins is the honest
 * answer for something that is a single design decision.
 */
export interface SheetChartInfo {
  id: string;
  sheet: string;
  /** The ChartModel, as JSON. Opaque here; the editor is the only thing that reads it. */
  model: string;
}

/**
 * A picture as a session carries it.
 *
 * `dataUri` is the payload. A host that shares one is expected to move it out of the
 * shared document and put a reference in its place: a picture in a CRDT stays there for
 * the life of the session, still costing after someone replaces it with another.
 */
export interface SheetImageInfo {
  id: string;
  sheet: string;
  anchor: { fromCol: number; fromRow: number; fromColOff: number; fromRowOff: number; toCol: number; toRow: number; toColOff: number; toRowOff: number };
  dataUri: string;
}

/** A sheet as a session names it: by id, so a rename does not move anything. */
export interface SheetInfo {
  id: string;
  name: string;
  visibility?: "hidden" | "veryHidden";
}

export interface CellInput {
  /** The sheet's collaboration id, not its name: an id survives a rename. */
  sheet: string;
  /** 1-based, as the model counts them. */
  r: number;
  c: number;
  /** "=A1+1" for a formula, else the literal. Empty string means the cell was cleared. */
  input: string;
  /**
   * How the cell looks, as JSON, or "" when it is unformatted.
   *
   * Carried beside the input rather than inside it because the two change on completely
   * different rhythms: an input changes on every keystroke and is a few bytes, formatting
   * changes rarely and is an object. A host is expected to keep them apart for the same
   * reason.
   */
  fmt?: string;
}

/** Another person in a shared session, and the cell they are on. */
export interface PeerCell {
  /** Stable per peer, used only to tell one marker from another. */
  id: string;
  /** Any CSS colour, drawn as the cell's outline. */
  colour: string;
  name: string;
  sheet: string;
  r: number;
  c: number;
}

export interface SheetEditorOptions {
  onChange?: () => void;
  /**
   * Turns a picked picture into one the workbook can keep (say a phone's HEIC or WebP photo
   * into JPEG or PNG). Without it the picture goes in as picked. A rejection cancels the insert.
   */
  convertPicture?: (file: File) => Promise<{ name: string; bytes: Uint8Array; mime: string }>;
  /** Show a fullscreen button beside the zoom; the host enters or leaves fullscreen when it is pressed. */
  onFullscreen?: () => void;
  /** The cell this person moved to, for a shared session to publish. */
  onSelectionChanged?: (at: { sheet: string; r: number; c: number }) => void;
  /**
   * Asked before a row or column is inserted or deleted. Returning false cancels it.
   *
   * A shared session needs this: cells are addressed by row and column, so inserting a row
   * shifts every address below it on one side only, and the two documents diverge with
   * nobody told. The host owns both the policy and the explanation.
   */
  allowStructuralEdit?: (op: {
    kind: "insert" | "delete";
    axis: "row" | "col";
    /** The sheet it applies to. A row-header insert needs no selected cell, so a host that
     *  inferred the sheet from the selection would refuse one silently. */
    sheet: string;
    /** 1-based index of the first line affected, and how many. A session needs both to
     *  describe the operation to the other peers. */
    at: number;
    count: number;
  }) => boolean;
  /**
   * Which cells just changed, and to what. onChange says only that something happened,
   * which is no use to a collaboration binding: it would have to re-read the whole sheet
   * on every keystroke to find out what to send.
   */
  onCellsChanged?: (changes: CellInput[]) => void;
  /** Route plain-text input explicitly (the host knows the .csv/.tsv extension). */
  formatHint?: "csv" | "tsv";
  /** The document's file name; used to name a converted workbook. An HTML or Excel 2003 XML
      export named .xls is saved as a real .xls, any other name as .xlsx (see saveAs). */
  fileName?: string;
  /** What an HTML or Excel 2003 XML export is saved as; defaults from fileName. */
  saveAs?: "xls" | "xlsx";
  /** csv mode: receives the "Convert to XLSX" result. Without it, a download starts. */
  onConvert?: (bytes: Uint8Array, name: string) => void;
  /** The font picker: "Show my fonts" (default on) and "Get more fonts" from Google Fonts
      after an in-app consent (default off, as a third party then sees each request). */
  fonts?: FontOptions;
  /** The password of an encrypted .xls (createSheetEditor). */
  password?: string;
  /** createSheetEditorAsync: asked for the password of an encrypted .xls (again, with `wrong`, after
      a wrong one). Resolve null to give up. Without it the editor shows its own password prompt. */
  requestPassword?: (wrong: boolean) => Promise<string | null>;
}
export interface SheetEditor {
  getBytes(): Promise<Uint8Array>;
  /** What saving in the open format will not keep (for a legacy .xls: its charts, drawing shapes
      and chart sheets), as sentences to show before a save. Empty when nothing is lost. */
  saveWarnings(): string[];
  /** "html" or "spreadsheetml" when the file was an HTML table or Excel 2003 XML export, which is
      never written back: getBytes() then writes the save format (see setSaveFormat). */
  importedFrom(): "html" | "spreadsheetml" | null;
  /** Choose what an imported or new xlsx-backed workbook saves as: BIFF8 .xls or .xlsx. */
  setSaveFormat(format: "xls" | "xlsx"): void;
  /** For an imported workbook, a sentence saying what it is and what saving writes; else null. */
  importNotice(): string | null;
  /** The serialized text for text-backed workbooks (csv/tsv); null otherwise. */
  getText(): string | null;
  isDirty(): boolean;
  /** Reset the dirty flag after the host has persisted getBytes()/getText(). */
  markClean(): void;
  /** Read a cell's value by A1 reference on the active sheet ("" if empty or out of range). */
  getCellValue(ref: string): string;
  /** Set a cell's value by A1 reference on the active sheet (recalculates and marks dirty). */
  setCellValue(ref: string, value: string): void;
  /** Every non-empty cell's input, across all sheets. Used to seed a shared session. */
  cellInputs(): CellInput[];
  /**
   * Apply cell inputs from somewhere other than this editor: a collaboration peer.
   *
   * Recalculates and re-renders, and deliberately does not fire onChange or onCellsChanged
   * (which would echo the edit back to its sender) or push an undo step (which would put
   * someone else's typing into your undo stack). Cells on sheets this workbook does not
   * have are ignored rather than guessed at.
   */
  applyRemoteCells(changes: CellInput[]): void;
  sheetNames(): string[];
  /**
   * Hand printing to the host, or pass null to take it back.
   *
   * This editor prints by building its pages and calling window.print(). A WebView does
   * not implement that, so inside a native shell the print button built pages nobody ever
   * saw; such a host prints through the platform instead and takes the button over.
   */
  setPrintHandler(handler: (() => void) | null): void;
  /**
   * The pages this sheet would print, for a host that prints them itself.
   *
   * The grid holds only the rows near the viewport, so printing the surface prints a
   * screenful of a spreadsheet. These are the paginated pages instead, for the active
   * sheet, with the headers, footers and grid lines its print setup asks for.
   */
  printPages(): HTMLElement | null;
  /** The sheets, in order, as a session names them. */
  sheets(): SheetInfo[];
  /**
   * Every picture in the workbook.
   *
   * They can be moved, resized and replaced, but not inserted or removed, so this list is
   * the same on every peer and only its contents ever differ.
   */
  images(): SheetImageInfo[];
  setImagesReporter(handler: ((images: SheetImageInfo[]) => void) | null): void;
  /** Move, resize and replace pictures to match a peer's. Reports nothing back. */
  applyRemoteImages(images: SheetImageInfo[]): void;
  /**
   * The workbook's Power Query definitions, as the M section document, or null when it has
   * none. Definitions only: running a query is never done on another peer's behalf.
   */
  queries(): Promise<string | null>;
  setQueriesReporter(handler: ((sectionM: string) => void) | null): void;
  /**
   * Take a peer's query definitions.
   *
   * Stored, not run. A refresh reaches the network, so refreshing a definition someone
   * else wrote would let them choose what this browser fetches; the rows a refresh
   * produces travel as cells instead, published by whoever ran it.
   */
  applyRemoteQueries(sectionM: string): Promise<void>;
  /** The workbook's named data ranges: xlsx tables and ODF named database ranges. */
  tables(): import("./table-ops").TableDef[];
  setTablesReporter(handler: ((tables: import("./table-ops").TableDef[]) => void) | null): void;
  /** Take a peer's tables. Reports nothing back. */
  applyRemoteTables(tables: import("./table-ops").TableDef[]): void;
  /**
   * The workbook's VBA modules, as name to source.
   *
   * Source only, and deliberately so. A macro is arbitrary code, and running a peer's on
   * everyone's behalf would be strictly worse than refreshing their query: it reaches the
   * whole workbook rather than the network. Whoever wants to run one does so knowingly,
   * on code they can read first.
   */
  vbaModules(): Record<string, string>;
  setVbaReporter(handler: ((modules: Record<string, string>) => void) | null): void;
  /** Take a peer's macro source. Stored, never run. */
  applyRemoteVba(modules: Record<string, string>): void;
  /** The workbook's defined names, as name to reference. */
  definedNames(): Record<string, string>;
  setDefinedNamesReporter(handler: ((names: Record<string, string>) => void) | null): void;
  /** Take a peer's defined names. Reports nothing back. */
  applyRemoteDefinedNames(names: Record<string, string>): void;
  /** Every sheet's settings, one entry per group. */
  sheetSettings(): SheetSettingInfo[];
  setSheetSettingsReporter(handler: ((settings: SheetSettingInfo[]) => void) | null): void;
  /** Take a peer's sheet settings. Reports nothing back. */
  applyRemoteSheetSettings(settings: SheetSettingInfo[]): void;
  /** Every shape and form control in the workbook. */
  drawings(): SheetDrawingInfo[];
  setDrawingsReporter(handler: ((drawings: SheetDrawingInfo[]) => void) | null): void;
  /** Add, change and remove shapes and controls to match a peer's. Reports nothing back. */
  applyRemoteDrawings(drawings: SheetDrawingInfo[]): void;
  /** Every pivot in the workbook, with its definition. */
  pivots(): SheetPivotInfo[];
  setPivotsReporter(handler: ((pivots: SheetPivotInfo[]) => void) | null): void;
  /**
   * Take a peer's pivot definitions. Stored, not rebuilt: the output cells arrive through
   * the ordinary cell path, from whoever built them.
   */
  applyRemotePivots(pivots: SheetPivotInfo[]): void;
  /** Every chart in the workbook, with its definition. */
  charts(): SheetChartInfo[];
  setChartsReporter(handler: ((charts: SheetChartInfo[]) => void) | null): void;
  /** Add, change, move and remove charts to match a peer's. Reports nothing back. */
  applyRemoteCharts(charts: SheetChartInfo[]): void;
  /**
   * Be told when the sheets change: added, renamed, removed, reordered, hidden.
   *
   * A subscription like the rest of the collaboration surface, so an unshared workbook
   * pays nothing for it.
   */
  setSheetsReporter(handler: ((sheets: SheetInfo[]) => void) | null): void;
  /**
   * Make the sheets match a peer's. Adds, removes, renames, reorders and re-hides as
   * needed, and reports nothing back.
   */
  applyRemoteSheets(sheets: SheetInfo[]): void;
  /** The cell this person is on. A session publishes it on binding, so a peer is visible
   *  straight away instead of only once they next move. */
  selectedCell(): { sheet: string; r: number; c: number } | null;
  /** Show where the other people in a session are. Replaces the whole set each call. */
  setPeerCells(peers: PeerCell[]): void;
  /**
   * Apply a row/column insert or delete decided elsewhere: a shared session where one peer
   * puts these in order for everyone.
   *
   * Skips allowStructuralEdit (the host already decided), fires nothing (it is not this
   * person's edit), and clears the undo history, because a stack of snapshots taken before
   * the addresses moved would restore the document to a shape nobody else has.
   */
  applyRemoteStructural(op: { kind: "insert" | "delete"; axis: "row" | "col"; sheet: string; at: number; count: number }): void;
  /** Reading mode, for a host's fullscreen: no toolbars, and the grid cannot be edited or selected. */
  setReadingMode(on: boolean): void;
  destroy(): void;
}

export const ROWS_MIN = 24;
export const COLS_MIN = 12;
/** No longer cap rendering (both axes are virtualized); kept for API compatibility. */
export const ROWS_CAP = 5000;
export const ROW_H = 24; // uniform virtual row height (px) unless the sheet overrides a row
export const COL_W = 96; // uniform virtual column width (px) unless the sheet overrides a column
export const OVERSCAN = 15; // rows rendered beyond the viewport on each side
export const OVERSCAN_COLS = 4; // columns rendered beyond the viewport on each side
// A scroll redraws the window only once the viewport comes this close to its drawn edge.
const REDRAW_ROWS = 5;
const REDRAW_COLS = 1;
export const COLS_CAP = 256;
export const ROW_CHUNK = 20; // rows added when the scroll reaches the bottom
export const COL_CHUNK = 6; // columns added when the scroll reaches the right edge
export const EDGE_GROW = 60; // px from the far edge that counts as having arrived at it
export const STYLE_ID = "sheetedit-style";

export function injectStyles(): void {
  if (document.getElementById(STYLE_ID)) return;
  const s = document.createElement("style");
  s.id = STYLE_ID;
  s.textContent = SHEETEDIT_CSS;
  document.head.appendChild(s);
}

/** The sheet a workbook opens on: the one it was saved on when visible, else the first visible one. */
function openingSheet(wb: Workbook): number {
  const want = wb.activeSheet ?? 0;
  if (want > 0 && want < wb.sheets.length && !wb.sheets[want]?.visibility) return want;
  return Math.max(0, wb.sheets.findIndex((sh) => !sh.visibility));
}

export function createSheetEditor(
  container: HTMLElement,
  bytes: Uint8Array,
  options: SheetEditorOptions = {},
  preunzipped?: Record<string, Uint8Array>,
): SheetEditor {
  const original = bytes.slice();
  let dirty = false;
  injectStyles();

  let wb: Workbook;
  try {
    // Only the sheet on screen is parsed now; the others parse on first use or in idle time.
    wb = readWorkbook(bytes, { formatHint: options.formatHint, lazySheets: true, password: options.password }, preunzipped);
    if (wb.importedFrom) setWorkbookSaveFormat(wb, options.saveAs ?? (/\.xls$/i.test(options.fileName ?? "") ? "xls" : "xlsx"));
    // Before anything can be addressed: a sheet is named to a peer by its id, not its name.
    assignSheetIds(wb);
    assignImageIds(wb);
    assignPivotIds(wb);
    assignDrawingIds(wb);
    readTables(wb);
    // A workbook whose producer stored formulas without results renders as an empty grid,
    // because the grid draws cached values. Fill in those blanks once here; a file that
    // already carries its results skips this entirely, and a cached result is never replaced.
    // Only the sheet shown first is parsed and checked now; the idle loader checks each other one.
    const first = wb.sheets[openingSheet(wb)];
    if (first) loadSheet(first);
    if (wb.sheets.some((s) => isSheetLoaded(s) && sheetNeedsCalc(s))) recalc(wb, { keepCached: true });
  } catch (e) {
    // A file that cannot be opened must never lead to a blank editable grid
    // overwriting it: show the reason and return the original bytes on save.
    console.warn("[sheetedit] failed to open workbook", e);
    const errWrap = document.createElement("div");
    errWrap.className = "sheetedit-wrap";
    const banner = document.createElement("div");
    banner.className = "sheetedit-error";
    banner.setAttribute("role", "alert");
    banner.textContent = e instanceof XlsPasswordError ? t(e.code === "password-wrong" ? "xlsPasswordWrong" : "xlsPasswordTitle") : t("openFailed");
    errWrap.appendChild(banner);
    container.appendChild(errWrap);
    return {
      getBytes: () => Promise.resolve(original.slice()),
      saveWarnings: () => [],
      importedFrom: () => null,
      setSaveFormat: () => undefined,
      importNotice: () => null,
      getText: () => null,
      setPrintHandler: () => undefined,
      printPages: () => null, // nothing opened, so nothing to print
      isDirty: () => false,
      markClean: () => undefined,
      setReadingMode: () => undefined,
      getCellValue: () => "",
      setCellValue: () => undefined,
      cellInputs: () => [],
      applyRemoteCells: () => undefined,
      sheets: () => [],
      setSheetsReporter: () => undefined,
      applyRemoteSheets: () => undefined,
      images: () => [],
      setImagesReporter: () => undefined,
      applyRemoteImages: () => undefined,
      tables: () => [],
      setTablesReporter: () => undefined,
      applyRemoteTables: () => undefined,
      vbaModules: () => ({}),
      setVbaReporter: () => undefined,
      applyRemoteVba: () => undefined,
      definedNames: () => ({}),
      setDefinedNamesReporter: () => undefined,
      applyRemoteDefinedNames: () => undefined,
      sheetSettings: () => [],
      setSheetSettingsReporter: () => undefined,
      applyRemoteSheetSettings: () => undefined,
      drawings: () => [],
      setDrawingsReporter: () => undefined,
      applyRemoteDrawings: () => undefined,
      pivots: () => [],
      setPivotsReporter: () => undefined,
      applyRemotePivots: () => undefined,
      charts: () => [],
      setChartsReporter: () => undefined,
      applyRemoteCharts: () => undefined,
      queries: () => Promise.resolve(null),
      setQueriesReporter: () => undefined,
      applyRemoteQueries: () => Promise.resolve(),
      sheetNames: () => [],
      selectedCell: () => null,
      setPeerCells: () => undefined,
      applyRemoteStructural: () => undefined,
      destroy() {
        errWrap.remove();
      },
    };
  }
  // Trust the file's cached results on open (like Excel/LibreOffice); recalc only runs
  // after an edit. Recomputing on load would overwrite valid cached values whose inputs
  // are blank in this session (e.g. a DATEDIF age before a birthdate is entered).

  const caps = capabilitiesOf(wb);

  const wrap = document.createElement("div");
  wrap.className = "sheetedit-wrap";
  const toolbar = document.createElement("div");
  toolbar.className = "sheetedit-toolbar";
  const gridScroll = document.createElement("div");
  gridScroll.className = "sheetedit-grid";
  const tabs = document.createElement("div");
  tabs.className = "sheetedit-tabs";
  tabs.setAttribute("role", "tablist");
  tabs.setAttribute("aria-label", t("sheets"));
  // A transient message for an action protection refused, so a blocked edit is never silent.
  const notice = document.createElement("div");
  notice.className = "sheetedit-notice";
  notice.setAttribute("role", "status");
  notice.hidden = true;
  let noticeTimer: ReturnType<typeof setTimeout> | undefined;
  const showNotice = (text: string): void => {
    notice.textContent = text;
    notice.hidden = false;
    clearTimeout(noticeTimer);
    noticeTimer = setTimeout(() => { notice.hidden = true; }, 3200);
  };
  /**
   * Protection gate: true when the action may proceed. A refusal explains itself, because a
   * control that silently does nothing reads as a bug.
   */
  const allow = (ok: boolean, message: string): boolean => {
    if (!ok) showNotice(t(message));
    return ok;
  };
  const sheetAt = () => wb.sheets[active];
  /** Why cells of this rectangle cannot change: no cells, a locked cell, part of an array or a pivot table. */
  const editRefusal = (sheet: Sheet | undefined, g: { r1: number; c1: number; r2: number; c2: number }, formula = false): string | null =>
    isGridless(sheet) ? gridlessMessage(sheet) : !canEditRange(sheet, g) ? "protectedCell" : splitsArray(sheet, g, formula) ? "arrayPartEdit" : splitsPivot(sheet, g) ? "pivotPart" : null;
  /** Cell edits: refused with the reason editRefusal gives. A formula may re-enter an array at its anchor. */
  const allowRangeEdit = (g: { r1: number; c1: number; r2: number; c2: number }, formula = false): boolean => {
    const why = editRefusal(sheetAt(), g, formula);
    return why ? allow(false, why) : true;
  };
  const allowCellEdit = (r: number, c: number, formula = false): boolean => allowRangeEdit({ r1: r, c1: c, r2: r, c2: c }, formula);
  /** Non-cell actions gated by one of the sheet's per-action flags. */
  const allowAction = (flag: SheetLock, message = "protectedSheet"): boolean =>
    allow(!isBlocked(sheetAt(), flag), isGridless(sheetAt()) ? gridlessMessage(sheetAt()) : message);

  // --- formula bar + range picking state -------------------------------------
  let activeCell: { r: number; c: number } | null = null;
  // Selecting a cell is not editing it. The display overlays (rotated, wrapped, ruby, spilling,
  // multi-format text) used to give way to the plain <input> the moment it took focus, so a single
  // click flattened the cell to one unstyled line. They now stand until the text is actually being
  // changed: typed into, double-clicked, F2, or clicked a second time to place a caret.
  let editCell: { r: number; c: number } | null = null;
  // A text box drops line breaks, so a multi-line cell shown in one is that text without them.
  const singleLine = (text: string): string => text.replace(/[\r\n]/g, "");
  const isEditing = (r: number, c: number): boolean => editCell?.r === r && editCell.c === c;
  const beginEditing = (r: number, c: number): void => {
    if (isEditing(r, c)) return;
    endEditing();
    editCell = { r, c };
    tdAt(key(r, c))?.classList.add("editing");
    wrap.classList.add("sheetedit-cell-editing"); // the touch grips step aside from the text
  };
  const endEditing = (): void => {
    if (!editCell) return;
    tdAt(key(editCell.r, editCell.c))?.classList.remove("editing");
    wrap.classList.remove("sheetedit-cell-editing");
    editCell = null;
  };
  let barGrab = false; // pointerdown on the bar: skip the cell's blur-commit
  let skipFocusValue = false; // one focus event keeps the input's pending text
  let pickCb: ((ref: string) => void) | null = null;
  const refName = (r: number, c: number) => `${colToLetters(c)}${r}`;
  const rangeRef = (g: { r1: number; c1: number; r2: number; c2: number }) =>
    g.r1 === g.r2 && g.c1 === g.c2 ? refName(g.r1, g.c1) : `${refName(g.r1, g.c1)}:${refName(g.r2, g.c2)}`;
  // A CSV holds text: it is shown and edited exactly as written, in every locale.
  const regionalOn = wb.kind !== "csv";
  /** What a cell shows: its display in the user's region (decimal comma, local dates...). */
  const shownOf = (cell: Cell | undefined): string => (regionalOn ? localDisplay(cell) : cellDisplay(cell));
  /** User-typed text made invariant: local formulas, numbers and booleans. */
  const fromTyped = (raw: string): string => (regionalOn ? inputFromLocal(raw) : raw);
  const toLocalFormula = (f: string): string => (regionalOn ? formulaToLocal(f) : f);
  /** A cell's content as copied to the clipboard: formulas and numbers in the user's region. */
  const copyText = (cell: Cell | undefined): string =>
    !cell ? "" : cell.formula != null ? "=" + toLocalFormula(cell.formula) : cell.kind === "n" && regionalOn ? localNumberInput(cell.value) : cell.value;
  const rawOf = (r: number, c: number): string => {
    const live = getCell(wb.sheets[active]!, r, c);
    if (!live) return "";
    if (live.formula != null) return "=" + toLocalFormula(live.formula);
    // Date cells edit as a date, not as the underlying serial number.
    if (live.kind === "n" && isDateFmt(live.numFmt)) {
      const serial = Number(live.value);
      if (isTimeOnlyFmt(live.numFmt) && serial >= 0 && serial < 1) {
        const secs = Math.round(serial * 86400);
        const p2 = (n: number) => String(n).padStart(2, "0");
        return `${p2(Math.floor(secs / 3600))}:${p2(Math.floor((secs % 3600) / 60))}:${p2(secs % 60)}`;
      }
      const withTime = hasTimeFmt(live.numFmt);
      const text = (regionalOn ? localDateEditText(serial, withTime) : null) ?? serialToEditText(serial, withTime);
      if (text != null) return text;
    }
    if (live.kind === "n" && regionalOn) return localNumberInput(live.value);
    if (live.kind === "b" && regionalOn) return localDisplay(live);
    return live.value;
  };
  const fxbar = createFormulaBar({
    onInput: (v) => {
      if (!activeCell) return;
      const ip = inputAt(key(activeCell.r, activeCell.c));
      if (ip) ip.value = v;
      // Typing in the bar is editing the cell: mirroring the text into a hidden input would leave
      // the cell showing its old, formatted self while the bar says otherwise.
      beginEditing(activeCell.r, activeCell.c);
    },
    onEnter: (v) => {
      if (!activeCell) return;
      const before = rawOf(activeCell.r, activeCell.c);
      if (v !== before && v !== singleLine(before)) commitValue(activeCell.r, activeCell.c, fromTyped(v));
      fxbar.setValue(rawOf(activeCell.r, activeCell.c));
      endEditing();
    },
    onEscape: () => {
      if (pickCb) {
        pickCb = null;
        fxbar.setHint(null);
        return;
      }
      if (!activeCell) return;
      fxbar.setValue(rawOf(activeCell.r, activeCell.c));
      const ip = inputAt(key(activeCell.r, activeCell.c));
      if (ip) ip.value = displayValue(wb.sheets[active]!, activeCell.r, activeCell.c);
      endEditing();
    },
    onFn: (fn) => applyFn(fn),
    onAssist: (anchor) => formulaAssist?.open(anchor),
    onRefEnter: (text) => nameBoxEnter(text),
    onRefCancel: () => syncNameBox(),
  });
  // Wired up once commitValue/context helpers below exist (the button only fires on click).
  let formulaAssist: { open(anchor: HTMLElement): void; teardown(): void } | null = null;
  fxbar.input.addEventListener("pointerdown", () => {
    barGrab = true;
  });
  fxbar.input.addEventListener("focus", () => {
    setTimeout(() => (barGrab = false), 0);
  });
  if (wb.kind === "csv") wrap.append(toolbar, fxbar.el, gridScroll);
  else wrap.append(toolbar, fxbar.el, gridScroll, tabs);
  // A .xls whose charts or drawings the BIFF8 writer cannot keep says so up front, not on save.
  const saveWarnings = (): string[] => [...xlsSaveWarnings(wb), ...xlsbSaveWarnings(wb)].map((w) => t(w.key, { n: w.n ?? 0, names: w.names ?? "" }));
  if (saveWarnings().length) {
    const bar = document.createElement("div");
    bar.className = "sheetedit-infobar";
    bar.setAttribute("role", "status");
    const msg = document.createElement("p");
    msg.textContent = saveWarnings().join(" ");
    const close = document.createElement("button");
    close.type = "button";
    close.textContent = t("xlsNoticeClose");
    close.addEventListener("click", () => bar.remove());
    bar.append(msg, close);
    wrap.insertBefore(bar, toolbar);
  }
  wrap.appendChild(notice); // absolute, over the grid: never shifts the layout

  // Bottom bar, like the other editors: find on the left, zoom and fullscreen on the right.
  let zoomLevel = 1;
  const svgIcon = (inner: string): string => `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${inner}</svg>`;
  const ICON_FIND = svgIcon('<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>');
  const ICON_FS = svgIcon('<polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" x2="14" y1="3" y2="10"/><line x1="3" x2="10" y1="21" y2="14"/>');
  const ICON_FS_EXIT = svgIcon('<polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" x2="21" y1="10" y2="3"/><line x1="3" x2="10" y1="21" y2="14"/>');
  const bottomBar = document.createElement("div");
  bottomBar.className = "sheetedit-bottombar";
  const barButton = (className: string, html: string, label: string, onClick: () => void): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `sheetedit-bb-btn ${className}`;
    b.innerHTML = html;
    b.title = label;
    b.setAttribute("aria-label", label);
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", onClick);
    return b;
  };
  const findButton = barButton("sheetedit-bb-find", ICON_FIND, t("findReplace"), () => findBar.toggle());
  const zoomSlider = document.createElement("input");
  zoomSlider.type = "range";
  zoomSlider.className = "sheetedit-zoom-slider";
  zoomSlider.min = "30";
  zoomSlider.max = "300";
  zoomSlider.step = "5";
  zoomSlider.value = "100";
  zoomSlider.title = t("zoom");
  zoomSlider.setAttribute("aria-label", t("zoom"));
  const zoomLabel = document.createElement("span");
  zoomLabel.className = "sheetedit-zoom-label";
  zoomLabel.textContent = "100%";
  const fsButton = options.onFullscreen ? barButton("sheetedit-fs-btn", ICON_FS, t("fullscreen"), () => options.onFullscreen?.()) : null;
  const barGrow = document.createElement("span");
  barGrow.className = "sheetedit-bb-grow";
  bottomBar.append(findButton, barGrow, zoomSlider, zoomLabel);
  if (fsButton) bottomBar.append(fsButton);
  wrap.appendChild(bottomBar);

  // The grid is zoomed with CSS zoom: its own scroll and size stay in unzoomed pixels, so the
  // windowing keeps working, and the zoomed grid simply shows more or fewer cells.
  const setZoomLevel = (z: number, at?: { x: number; y: number }): void => {
    const next = Math.max(0.3, Math.min(3, Math.round(z * 100) / 100));
    zoomSlider.value = String(Math.round(next * 100));
    zoomLabel.textContent = `${Math.round(next * 100)}%`;
    if (next === zoomLevel) return;
    const old = zoomLevel;
    const rect = gridScroll.getBoundingClientRect();
    const px = at ? at.x - rect.left : rect.width / 2;
    const py = at ? at.y - rect.top : rect.height / 2;
    const lx = gridScroll.scrollLeft + px / old;
    const ly = gridScroll.scrollTop + py / old;
    zoomLevel = next;
    gridScroll.style.zoom = next === 1 ? "" : String(next);
    setStripRange(gridScroll);
    gridScroll.scrollLeft = Math.max(0, lx - px / next);
    gridScroll.scrollTop = Math.max(0, ly - py / next);
    renderWindow(true);
    onWindowResize();
  };
  zoomSlider.addEventListener("input", () => setZoomLevel(Number(zoomSlider.value) / 100));
  const gridObserver = typeof ResizeObserver === "undefined" ? null : new ResizeObserver(() => { if (!pinch) onWindowResize(); }); // a pinch settles it on release
  gridObserver?.observe(gridScroll);
  // Two-finger pinch zooms about the point between the fingers. A zoom step re-lays out every cell
  // (~100 ms on a phone), so while the fingers move the grid is only scaled with a transform, over a
  // grid pattern for the room it uncovers, and the zoom is applied once when they lift.
  let pinch: { dist: number; zoom: number; to: number; at: { x: number; y: number }; now: { x: number; y: number }; left: number; top: number } | null = null;
  let pinchRaf = 0;
  const touchDist = (e: TouchEvent): number => Math.hypot(e.touches[0]!.clientX - e.touches[1]!.clientX, e.touches[0]!.clientY - e.touches[1]!.clientY) || 1;
  const touchMid = (e: TouchEvent): { x: number; y: number } => ({ x: (e.touches[0]!.clientX + e.touches[1]!.clientX) / 2, y: (e.touches[0]!.clientY + e.touches[1]!.clientY) / 2 });
  const clearPinchPreview = (): void => {
    gridScroll.style.transform = "";
    gridScroll.style.transformOrigin = "";
    const area = gridScroll.parentElement;
    if (area) for (const k of ["overflow", "background", "backgroundSize", "backgroundPosition"] as const) area.style[k] = "";
  };
  const pinchFrame = (): void => {
    pinchRaf = 0;
    if (!pinch) return;
    // The scroller is CSS-zoomed, so its own transform works in unzoomed pixels. Its origin is
    // measured untransformed at the start: a rect read now would include this preview's scaling.
    const z = pinch.zoom;
    const k = pinch.to / z;
    gridScroll.style.transformOrigin = `${(pinch.at.x - pinch.left) / z}px ${(pinch.at.y - pinch.top) / z}px`;
    gridScroll.style.transform = `translate(${(pinch.now.x - pinch.at.x) / z}px, ${(pinch.now.y - pinch.at.y) / z}px) scale(${k})`;
    const area = gridScroll.parentElement;
    if (area) {
      const ar = area.getBoundingClientRect();
      const line = "var(--sheetedit-gridline)";
      area.style.overflow = "hidden";
      area.style.background = `linear-gradient(to right, ${line} 1px, transparent 1px), linear-gradient(to bottom, ${line} 1px, transparent 1px), var(--sheetedit-cell-bg)`;
      area.style.backgroundSize = `${baseColW * pinch.to}px ${baseRowH * pinch.to}px`;
      // Line the pattern up with a real cell, so the sheet seems to carry on past what is drawn.
      const cell = gridScroll.querySelector("td[data-rc]")?.getBoundingClientRect();
      area.style.backgroundPosition = cell ? `${cell.left - ar.left}px ${cell.top - ar.top}px` : "0 0";
    }
    zoomSlider.value = String(Math.round(pinch.to * 100));
    zoomLabel.textContent = `${Math.round(pinch.to * 100)}%`;
  };
  // Touch events keep going to the element first touched, even after it is re-rendered out of
  // the grid, so the gesture is followed on those elements, not on the grid.
  let pinchTargets: EventTarget[] = [];
  const unhookPinch = (): void => {
    for (const t of pinchTargets) {
      t.removeEventListener("touchmove", onPinchMove as EventListener);
      t.removeEventListener("touchend", endPinch as EventListener);
      t.removeEventListener("touchcancel", endPinch as EventListener);
    }
    pinchTargets = [];
  };
  gridScroll.addEventListener("touchstart", (e) => {
    if (e.touches.length !== 2) return;
    const at = touchMid(e);
    clearPinchPreview(); // a second pinch can start before the first one's release
    const rect = gridScroll.getBoundingClientRect();
    pinch = { dist: touchDist(e), zoom: zoomLevel, to: zoomLevel, at, now: at, left: rect.left, top: rect.top };
    unhookPinch();
    pinchTargets = [...new Set([e.touches[0]!.target, e.touches[1]!.target])];
    for (const t of pinchTargets) {
      t.addEventListener("touchmove", onPinchMove as EventListener, { passive: false });
      t.addEventListener("touchend", endPinch as EventListener, { passive: true });
      t.addEventListener("touchcancel", endPinch as EventListener, { passive: true });
    }
  }, { passive: true });
  function onPinchMove(e: TouchEvent): void {
    if (!pinch || e.touches.length !== 2) return;
    if (e.cancelable) e.preventDefault();
    pinch.to = Math.max(0.3, Math.min(3, pinch.zoom * (touchDist(e) / pinch.dist)));
    pinch.now = touchMid(e);
    if (!pinchRaf) pinchRaf = requestAnimationFrame(pinchFrame);
  }
  function endPinch(e: TouchEvent): void {
    if (!pinch || e.touches.length >= 2) return;
    if (pinchRaf) cancelAnimationFrame(pinchRaf);
    pinchRaf = 0;
    const p = pinch;
    pinch = null;
    unhookPinch();
    clearPinchPreview(); // setZoomLevel measures the unscaled grid; all of this lands in one frame
    setZoomLevel(p.to, p.at);
    gridScroll.scrollLeft -= (p.now.x - p.at.x) / zoomLevel;
    gridScroll.scrollTop -= (p.now.y - p.at.y) / zoomLevel;
  }

  // Reading, for a host's fullscreen: the grid and the sheet tabs only, and nothing can be touched but the tabs.
  const setReadingMode = (on: boolean): void => {
    wrap.classList.toggle("sheetedit-reading", on);
    if (on) (document.activeElement as HTMLElement | null)?.blur?.();
    // The window changes size around this, and a bigger one needs more rows drawn to fill it.
    requestAnimationFrame(() => { renderWindow(true); onWindowResize(); });
    wrap.style.setProperty("--se-tabs-h", `${tabs.isConnected ? tabs.offsetHeight : 0}px`);
    if (fsButton) {
      const label = t(on ? "exitFullscreen" : "fullscreen");
      fsButton.innerHTML = on ? ICON_FS_EXIT : ICON_FS;
      fsButton.title = label;
      fsButton.setAttribute("aria-label", label);
    }
  };
  container.appendChild(wrap);

  // The sheet the file was left on, when it names one and that sheet is visible: opening on sheet
  // one instead drops the reader somewhere the author did not leave them.
  let active = openingSheet(wb);
  let condVisuals = new Map<string, CfVisual>(); // conditional-format visuals for the active sheet, per render
  let sparkAt = new Map<string, NonNullable<Sheet["sparklines"]>[number]>(); // host cell -> sparkline, per render
  // Print decoration for the active sheet, per render: the lines that start a page and the print
  // area, so a cell can be marked without re-scanning the setup for every one of them.
  let brkRows = new Set<number>();
  let brkCols = new Set<number>();
  let printAreas: { r1: number; c1: number; r2: number; c2: number }[] = [];
  /** Border classes for a cell that sits on a page break or a print-area edge. */
  const markPrintEdges = (td: HTMLElement, sheet: Sheet, r: number, c: number): void => {
    if (brkRows.has(r)) td.classList.add("pgbrk-top");
    if (brkCols.has(c)) td.classList.add("pgbrk-left");
    if (!printAreas.length) return;
    let inside = false;
    for (const a of printAreas) {
      if (r < a.r1 || r > a.r2 || c < a.c1 || c > a.c2) continue;
      inside = true;
      if (r === a.r1) td.classList.add("pa-top");
      if (r === a.r2) td.classList.add("pa-bottom");
      if (c === a.c1) td.classList.add("pa-left");
      if (c === a.c2) td.classList.add("pa-right");
    }
    // Shade what would not be printed, but only within the used range: tinting the empty grid to
    // the right of a small print area would read as a rendering fault.
    if (!inside && r <= sheet.maxRow && c <= sheet.maxCol) td.classList.add("pa-out");
  };
  /** The pane the user last pointed at; a split shows some cells twice and this picks the copy
      they are actually working in. */
  let lastPane: Pane | null = null;
  /** Panes in lookup order: the one last touched first. */
  const lookupPanes = (): Pane[] => (lastPane && panes.includes(lastPane) ? [lastPane, ...panes.filter((p) => p !== lastPane)] : panes);
  const inputAt = (k: string): HTMLInputElement | undefined => {
    for (const p of lookupPanes()) { const el = p.inputs.get(k); if (el) return el; }
    return undefined;
  };
  const tdAt = (k: string): HTMLElement | undefined => {
    for (const p of lookupPanes()) { const el = p.tds.get(k); if (el) return el; }
    return undefined;
  };
  /** Every rendering of a cell: a split can put the same cell in two panes at once. */
  const tdsAt = (k: string): HTMLElement[] => {
    const out: HTMLElement[] = [];
    for (const p of panes) { const el = p.tds.get(k); if (el) out.push(el); }
    return out;
  };
  // Extra rows/columns the user added beyond the sheet's used extent (per active sheet).
  let extraRows = 0;
  let extraCols = 0;
  // Assigned once the toolbar is built; reflects the active cell's style on the toggle buttons.
  let syncToolbar: () => void = () => undefined;
  // Assigned with the defined-names helpers; keeps the name box in step with the selection.
  let syncNameBox: () => void = () => undefined;
  // Selection rectangle (1-based, inclusive) and the anchor for shift-extend.
  let sel: { r1: number; c1: number; r2: number; c2: number } | null = null;
  /** Where the other people in a session are, keyed by "sheet!r,c" for O(1) lookup per cell. */
  let peerCells = new Map<string, PeerCell[]>();
  let anchor: { r: number; c: number } | null = null;
  // Grid extent of the last render (whole-line selections are made against it).
  let renderedRows = 0;
  let renderedCols = 0;

  // Fill handle: a corner grip on the selection; dragging extends values,
  // series, patterns and relative formulas (core/fill.ts) in one undo step.
  const fillHandle = document.createElement("div");
  fillHandle.className = "sheetedit-fillhandle";
  let fillPreview: HTMLElement[] = [];
  const clearFillPreview = () => {
    for (const td of fillPreview) td.classList.remove("sheetedit-fillprev");
    fillPreview = [];
  };
  const placeFillHandle = () => {
    fillHandle.remove();
    placeGrips();
    if (!sel || touchSel) return;
    const td = tdAt(key(sel.r2, sel.c2));
    if (!td) return;
    td.classList.add("sheetedit-fillsrc");
    td.appendChild(fillHandle);
  };
  const applyFill = (er: number, ec: number) => {
    if (!sel) return;
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const { r1, c1, r2, c2 } = sel;
    let axis: "row" | "col";
    let dir: 1 | -1;
    let count: number;
    if (er > r2) [axis, dir, count] = ["row", 1, er - r2];
    else if (er < r1) [axis, dir, count] = ["row", -1, r1 - er];
    else if (ec > c2) [axis, dir, count] = ["col", 1, ec - c2];
    else if (ec < c1) [axis, dir, count] = ["col", -1, c1 - ec];
    else return;
    const positions: { r: number; c: number; raw: string }[] = [];
    if (axis === "row") {
      for (let c = c1; c <= c2; c++) {
        const source: FillSource[] = [];
        for (let r = r1; r <= r2; r++) {
          const cell = getCell(sheet, r, c);
          source.push({ value: cell?.value ?? "", formula: cell?.formula, kind: cell?.kind ?? "blank" });
        }
        const vals = computeFill(source, count, dir, "row");
        vals.forEach((raw, n) => positions.push({ r: dir === 1 ? r2 + 1 + n : r1 - 1 - n, c, raw }));
      }
    } else {
      for (let r = r1; r <= r2; r++) {
        const source: FillSource[] = [];
        for (let c = c1; c <= c2; c++) {
          const cell = getCell(sheet, r, c);
          source.push({ value: cell?.value ?? "", formula: cell?.formula, kind: cell?.kind ?? "blank" });
        }
        const vals = computeFill(source, count, dir, "col");
        vals.forEach((raw, n) => positions.push({ r, c: dir === 1 ? c2 + 1 + n : c1 - 1 - n, raw }));
      }
    }
    // The fill only writes outside the source range, so gate exactly the cells it would touch.
    // The filled cells form one rectangle beside the source.
    const box = { r1: Infinity, c1: Infinity, r2: 0, c2: 0 };
    for (const p2 of positions) { box.r1 = Math.min(box.r1, p2.r); box.c1 = Math.min(box.c1, p2.c); box.r2 = Math.max(box.r2, p2.r); box.c2 = Math.max(box.c2, p2.c); }
    const refusal = positions.length ? editRefusal(sheet, box) : null;
    if (refusal) {
      showNotice(t(refusal));
      return;
    }
    recordCells(positions.map((p2) => ({ r: p2.r, c: p2.c })), () => {
      for (const p2 of positions) setCellInput(sheet, p2.r, p2.c, p2.raw);
    });
    // Extend the selection over the filled range, like Excel.
    if (axis === "row") sel = { r1: Math.min(r1, dir === 1 ? r1 : r1 - count), c1, r2: Math.max(r2, dir === 1 ? r2 + count : r2), c2 };
    else sel = { r1, c1: Math.min(c1, dir === 1 ? c1 : c1 - count), r2, c2: Math.max(c2, dir === 1 ? c2 + count : c2) };
    recalc(wb);
    mark();
    renderGrid();
  };
  fillHandle.addEventListener("pointerdown", (e) => startFillDrag(e));
  // While a drag nears the grid's edge, scroll that way and re-run the drag where the finger is,
  // so a range can grow past the screen (the only way when zoomed in on a phone).
  const edgeScroller = (step: (x: number, y: number) => void) => {
    let x = 0, y = 0, raf = 0;
    const tick = (): void => {
      raf = 0;
      const box = gridScroll.getBoundingClientRect();
      const corner = gridScroll.querySelector("th.corner")?.getBoundingClientRect();
      const zone = 32;
      const left = box.left + (corner?.width ?? 0), top = box.top + (corner?.height ?? 0);
      const push = (d: number): number => Math.round(Math.max(-1, Math.min(1, d / zone)) * 16);
      const dx = x < left + zone ? push(x - left - zone) : x > box.right - zone ? push(x - box.right + zone) : 0;
      const dy = y < top + zone ? push(y - top - zone) : y > box.bottom - zone ? push(y - box.bottom + zone) : 0;
      if (!dx && !dy) return;
      const sl = gridScroll.scrollLeft, st = gridScroll.scrollTop;
      gridScroll.scrollLeft += dx;
      gridScroll.scrollTop += dy;
      if (gridScroll.scrollLeft === sl && gridScroll.scrollTop === st) return;
      renderWindow(true);
      step(Math.min(Math.max(x, left + 1), box.right - 2), Math.min(Math.max(y, top + 1), box.bottom - 2));
      raf = window.setTimeout(tick, 16); // a timer, not a frame: frames stall in occluded windows
    };
    return {
      at(px: number, py: number): void { x = px; y = py; if (!raf) raf = window.setTimeout(tick, 16); },
      stop(): void { if (raf) clearTimeout(raf); raf = 0; },
    };
  };
  /** Keep a touch drag's events on the grid, which outlives the cells re-rendered under the finger. */
  const holdPointer = (e: PointerEvent): void => {
    try { gridScroll.setPointerCapture(e.pointerId); } catch { /* the pointer is already gone */ }
  };
  const startFillDrag = (e: PointerEvent): void => {
    e.preventDefault();
    e.stopPropagation();
    if (!sel) return;
    hideTouchBar();
    if (e.pointerType === "touch") holdPointer(e);
    let last: { r: number; c: number } | null = null;
    const auto = edgeScroller((x, y) => preview(x, y));
    const onMove = (ev: PointerEvent) => {
      auto.at(ev.clientX, ev.clientY);
      preview(ev.clientX, ev.clientY);
    };
    const preview = (x: number, y: number) => {
      const cell = cellAtPoint(x, y);
      if (!cell || (last && cell.r === last.r && cell.c === last.c) || !sel) return;
      last = cell;
      clearFillPreview();
      // Preview the rectangle that the drop would fill.
      const { r1, c1, r2, c2 } = sel;
      let range: { fr: number; to: number; horizontal: boolean } | null = null;
      if (cell.r > r2) range = { fr: r2 + 1, to: cell.r, horizontal: false };
      else if (cell.r < r1) range = { fr: cell.r, to: r1 - 1, horizontal: false };
      else if (cell.c > c2) range = { fr: c2 + 1, to: cell.c, horizontal: true };
      else if (cell.c < c1) range = { fr: cell.c, to: c1 - 1, horizontal: true };
      if (!range) return;
      for (let i = range.fr; i <= range.to; i++) {
        // A cell can be on screen in both panes of a split, so mark every rendering of it.
        if (range.horizontal) for (let r = r1; r <= r2; r++) for (const td of tdsAt(key(r, i))) td.classList.add("sheetedit-fillprev");
        else for (let c = c1; c <= c2; c++) for (const td of tdsAt(key(i, c))) td.classList.add("sheetedit-fillprev");
      }
      fillPreview = [...document.querySelectorAll<HTMLElement>("td.sheetedit-fillprev")];
    };
    const onUp = (ev: PointerEvent) => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
      auto.stop();
      clearFillPreview();
      fillMode = false;
      const cell = ev.type === "pointerup" ? cellAtPoint(ev.clientX, ev.clientY) ?? last : null;
      if (cell) applyFill(cell.r, cell.c);
      else placeFillHandle();
    };
    window.addEventListener("pointermove", onMove, { passive: false });
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
  };

  // Touch, as in Excel mobile: round grips on two corners resize the selection, and lifting the
  // finger after a touch selection offers Cut, Copy, Paste, Clear and Fill. Fill turns the
  // bottom grip into a fill handle for the next drag.
  let touchSel = false;
  let fillMode = false;
  let gripDrag = false;
  const makeGrip = (corner: "tl" | "br"): HTMLElement => {
    const g = document.createElement("div");
    g.className = `sheetedit-grip sheetedit-grip-${corner}`;
    g.addEventListener("pointerdown", (e) => {
      if (corner === "br" && fillMode) return startFillDrag(e);
      e.preventDefault();
      e.stopPropagation();
      if (!sel) return;
      hideTouchBar();
      holdPointer(e);
      gripDrag = true;
      const fixed = corner === "br" ? { r: sel.r1, c: sel.c1 } : { r: sel.r2, c: sel.c2 };
      const to = (x: number, y: number): void => {
        const cell = cellAtPoint(x, y);
        if (!cell || !sel) return;
        anchor = fixed;
        setSel(fixed.r, fixed.c, cell.r, cell.c);
      };
      const auto = edgeScroller(to);
      // The grip's finger-sized target reaches into the neighbouring cells: a tap there (no drag)
      // is meant for the cell under the finger, not for the grip.
      const x0 = e.clientX, y0 = e.clientY;
      let moved = false;
      const onMove = (ev: PointerEvent): void => {
        if (!moved && Math.hypot(ev.clientX - x0, ev.clientY - y0) < 8) return;
        moved = true;
        auto.at(ev.clientX, ev.clientY);
        to(ev.clientX, ev.clientY);
      };
      const onUp = (ev: PointerEvent): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        window.removeEventListener("pointercancel", onUp);
        auto.stop();
        gripDrag = false;
        const tapped = !moved && ev.type === "pointerup" ? cellAtPoint(ev.clientX, ev.clientY) : null;
        if (tapped && sel && (tapped.r < sel.r1 || tapped.r > sel.r2 || tapped.c < sel.c1 || tapped.c > sel.c2)) {
          focusCell(tapped.r, tapped.c);
          return;
        }
        justDragged = true;
        setTimeout(() => (justDragged = false), 350);
        showTouchBar();
      };
      window.addEventListener("pointermove", onMove, { passive: false });
      window.addEventListener("pointerup", onUp);
      window.addEventListener("pointercancel", onUp);
    });
    return g;
  };
  const gripTL = makeGrip("tl");
  const gripBR = makeGrip("br");
  const placeGrips = (): void => {
    gripTL.remove();
    gripBR.remove();
    if (!sel || !touchSel) return;
    const tl = tdAt(key(sel.r1, sel.c1));
    const br = tdAt(key(sel.r2, sel.c2));
    gripBR.classList.toggle("fill", fillMode);
    if (tl && !fillMode) { tl.classList.add("sheetedit-selanchor"); tl.appendChild(gripTL); }
    if (br) { br.classList.add("sheetedit-fillsrc"); br.appendChild(gripBR); }
  };
  const touchBar = document.createElement("div");
  touchBar.className = "sheetedit-touchbar";
  touchBar.setAttribute("role", "toolbar");
  const hideTouchBar = (): void => touchBar.remove();
  const touchAction = (label: string, run: () => void | Promise<void>): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = t(label);
    b.addEventListener("pointerdown", (e) => e.stopPropagation());
    b.addEventListener("click", () => {
      hideTouchBar();
      void run();
    });
    return b;
  };
  const pasteFromClipboard = async (): Promise<void> => {
    if (!sel) return;
    let text: string;
    try { text = await navigator.clipboard.readText(); } catch { return showNotice(t("pasteBlocked")); }
    const sheet = wb.sheets[active];
    if (!sheet || !sel) return;
    pasteText(text, sel.r1, sel.c1);
  };
  const showTouchBar = (): void => {
    if (!sel) return hideTouchBar();
    // The selection's visible part: a corner scrolled away counts as the grid's own edge.
    const tl = tdAt(key(sel.r1, sel.c1))?.getBoundingClientRect();
    const br = tdAt(key(sel.r2, sel.c2))?.getBoundingClientRect();
    const gb = gridScroll.getBoundingClientRect();
    const box = { l: tl?.left ?? gb.left, t: tl?.top ?? gb.top, r: br?.right ?? gb.right, b: br?.bottom ?? gb.bottom };
    touchBar.replaceChildren(
      touchAction("touchCut", () => { const text = selectionTsv(); if (text) { toClipboard(text); clearRange(sel!); } }),
      touchAction("touchCopy", () => toClipboard(selectionTsv())),
      touchAction("touchPaste", pasteFromClipboard),
      touchAction("touchClear", () => clearRange(sel!)),
      touchAction("touchFill", () => { fillMode = true; placeGrips(); showNotice(t("touchFillHint")); }),
    );
    wrap.appendChild(touchBar);
    const g = gridScroll.getBoundingClientRect();
    const w = touchBar.offsetWidth, h = touchBar.offsetHeight;
    // Above the selection when there is room, else below it, and always inside the grid.
    const top = box.t - h - 10 >= g.top ? box.t - h - 10 : Math.min(box.b + 14, g.bottom - h - 4);
    const left = Math.min(Math.max(g.left + 4, (box.l + box.r) / 2 - w / 2), g.right - w - 4);
    touchBar.style.top = `${Math.max(g.top + 4, top)}px`;
    touchBar.style.left = `${Math.max(4, left)}px`;
  };
  gridScroll.addEventListener("scroll", () => { if (!gripDrag) hideTouchBar(); }, { passive: true });
  // A touch drag that selects must not also pan the page. Chrome only lets a touchmove cancel the
  // pan when a blocking listener was already on the path at touchstart, hence the one on the grid;
  // touch events stay with the element first touched even once it is re-rendered away, hence the
  // one added on that element (as for a pinch).
  const guard = (ev: Event): void => { if ((dragActive || gripDrag) && ev.cancelable) ev.preventDefault(); };
  gridScroll.addEventListener("touchmove", guard, { passive: false });
  gridScroll.addEventListener("touchstart", (e) => {
    if (e.touches.length !== 1) return;
    const target = e.target!;
    const done = (): void => {
      target.removeEventListener("touchmove", guard);
      target.removeEventListener("touchend", done);
      target.removeEventListener("touchcancel", done);
    };
    target.addEventListener("touchmove", guard, { passive: false });
    target.addEventListener("touchend", done, { passive: true });
    target.addEventListener("touchcancel", done, { passive: true });
  }, { passive: true });

  // The selection's outline. Excel's affordance for moving a block is its border, so the grid
  // draws one and takes a drag that starts on it as a move. pointer-events stay off: a click
  // inside the selection must still reach the cell under it.
  const selFrame = document.createElement("div");
  selFrame.className = "sheetedit-selframe";
  const placeSelFrame = () => {
    selFrame.remove();
    if (!sel) return;
    const tl = tdAt(key(sel.r1, sel.c1));
    const br = tdAt(key(sel.r2, sel.c2));
    // Both corners have to be rendered, and in the same pane, for one box to frame them.
    if (!tl || !br || tl.offsetParent == null || tl.offsetParent !== br.offsetParent) return;
    selFrame.style.width = `${br.offsetLeft + br.offsetWidth - tl.offsetLeft}px`;
    selFrame.style.height = `${br.offsetTop + br.offsetHeight - tl.offsetTop}px`;
    tl.classList.add("sheetedit-selanchor");
    tl.appendChild(selFrame);
  };
  /** The selection's outline in viewport coordinates, when it is on screen. */
  const selFrameRect = (): { l: number; t: number; r: number; b: number } | null => {
    if (!sel) return null;
    const tl = tdAt(key(sel.r1, sel.c1));
    const br = tdAt(key(sel.r2, sel.c2));
    if (!tl || !br) return null;
    const a = tl.getBoundingClientRect();
    const d = br.getBoundingClientRect();
    return { l: a.left, t: a.top, r: d.right, b: d.bottom };
  };
  const EDGE_GRAB = 5;
  /** Is this point on the selection's border, where a drag means "move these cells"? */
  const onSelEdge = (x: number, y: number): boolean => {
    const box = selFrameRect();
    if (!box) return false;
    const inside = x >= box.l - EDGE_GRAB && x <= box.r + EDGE_GRAB && y >= box.t - EDGE_GRAB && y <= box.b + EDGE_GRAB;
    if (!inside) return false;
    return (
      Math.abs(x - box.l) <= EDGE_GRAB ||
      Math.abs(x - box.r) <= EDGE_GRAB ||
      Math.abs(y - box.t) <= EDGE_GRAB ||
      Math.abs(y - box.b) <= EDGE_GRAB
    );
  };

  const paintSel = () => {
    // Iterate the rendered window's cells (bounded), not the selection rectangle
    // (which can span a million virtual rows after a select-all).
    for (const [k, td] of panes.flatMap((p) => [...p.tds])) {
      if (!sel) {
        td.classList.remove("sheetedit-sel");
        td.classList.remove("sheetedit-selanchor");
        continue;
      }
      const [r, c] = k.split(":").map(Number);
      td.classList.toggle("sheetedit-sel", r! >= sel.r1 && r! <= sel.r2 && c! >= sel.c1 && c! <= sel.c2);
      td.classList.remove("sheetedit-fillsrc");
      td.classList.remove("sheetedit-selanchor");
    }
    placeFillHandle();
    placeSelFrame();
    syncToolbar();
    syncNameBox();
  };
  const setSel = (r1: number, c1: number, r2: number, c2: number) => {
    sel = { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
    paintSel();
  };
  const selectCell = (r: number, c: number, extend: boolean) => {
    // The one funnel both a click and keyboard navigation pass through, which is why the
    // announcement lives here rather than in focusCell (only the keyboard reaches that).
    const namedSheet = wb.sheets[active];
    if (namedSheet) options.onSelectionChanged?.({ sheet: namedSheet.cid ?? namedSheet.name, r, c });
    if (extend && anchor) setSel(anchor.r, anchor.c, r, c);
    else {
      anchor = { r, c };
      setSel(r, c, r, c);
    }
  };

  // Rectangular range selection by dragging: mouse drag, or touch long-press then drag.
  // A plain tap still focuses a cell for editing; header/corner taps select a whole line.
  const cellAtPoint = (x: number, y: number): { r: number; c: number } | null => {
    // Look through what floats over the cells (the format bar, grips, pictures) to the cell itself.
    const stack = document.elementsFromPoint?.(x, y) ?? [document.elementFromPoint(x, y)];
    // A grip sits inside its corner cell's td, so it would answer for that cell: look past it.
    const td = stack.filter((el) => !el?.closest?.(".sheetedit-grip"))
      .map((el) => el?.closest?.("td[data-rc]") as HTMLElement | null).find((c) => c && wrap.contains(c)) ?? null;
    const rc = td?.dataset.rc;
    if (!rc) return null;
    const [r, c] = rc.split(":").map(Number);
    return { r, c };
  };
  let dragAnchor: { r: number; c: number } | null = null;
  let dragActive = false;
  // Dragging the selection's border moves the block, as in a spreadsheet. `moveFrom` is what
  // was grabbed, `moveGrab` the cell the pointer went down on, so the block follows the hand.
  let moveFrom: { r1: number; c1: number; r2: number; c2: number } | null = null;
  let moveGrab: { r: number; c: number } | null = null;
  let moveTo: { r: number; c: number } | null = null;
  const paintMovePreview = () => {
    for (const [k, td] of panes.flatMap((p) => [...p.tds])) {
      const [r, c] = k.split(":").map(Number);
      const on =
        !!moveFrom &&
        !!moveTo &&
        !!moveGrab &&
        r! >= moveFrom.r1 + (moveTo.r - moveGrab.r) &&
        r! <= moveFrom.r2 + (moveTo.r - moveGrab.r) &&
        c! >= moveFrom.c1 + (moveTo.c - moveGrab.c) &&
        c! <= moveFrom.c2 + (moveTo.c - moveGrab.c);
      td.classList.toggle("sheetedit-movedrop", on);
    }
  };
  let justDragged = false;
  let lpTimer: number | null = null;
  let lpStart: { x: number; y: number } | null = null;
  const pointersDown = new Set<number>(); // on the grid, to tell a pinch from a drag
  const dropPointer = (e: PointerEvent): void => { pointersDown.delete(e.pointerId); };
  window.addEventListener("pointerup", dropPointer);
  window.addEventListener("pointercancel", dropPointer);
  const dragScroll = edgeScroller((x, y) => {
    const cell = dragActive && dragAnchor ? cellAtPoint(x, y) : null;
    if (cell && dragAnchor) setSel(dragAnchor.r, dragAnchor.c, cell.r, cell.c);
  });
  gridScroll.addEventListener("pointerdown", (e) => {
    if (resizing) return;
    hideTouchBar();
    fillMode = false;
    if (touchSel !== (e.pointerType === "touch")) {
      touchSel = e.pointerType === "touch";
      placeFillHandle(); // grips for a finger, the small square for a mouse or pen
    }
    if (e.pointerType === "mouse" || e.isPrimary) pointersDown.clear(); // a new gesture; drops a lost pointerup
    pointersDown.add(e.pointerId);
    if (pointersDown.size > 1) {
      // A second finger: a pinch, so the first one's long-press or drag must not select.
      if (lpTimer != null) clearTimeout(lpTimer);
      lpTimer = null;
      dragActive = false;
      dragAnchor = null;
      return;
    }
    const cell = cellAtPoint(e.clientX, e.clientY);
    if (!cell) return;
    if (e.pointerType === "touch") {
      lpStart = { x: e.clientX, y: e.clientY };
      lpTimer = window.setTimeout(() => {
        lpTimer = null;
        dragActive = true;
        dragAnchor = cell;
        anchor = cell;
        holdPointer(e);
        (document.activeElement as HTMLElement | null)?.blur?.();
        setSel(cell.r, cell.c, cell.r, cell.c);
      }, 250);
    } else {
      if (pickCb) {
        // Range-pick mode: this gesture only selects the range for the pending
        // formula; preventDefault keeps the edited input focused.
        e.preventDefault();
        dragActive = true;
        anchor = cell;
        dragAnchor = cell;
        setSel(cell.r, cell.c, cell.r, cell.c);
        return;
      }
      if (sel && !pickCb && onSelEdge(e.clientX, e.clientY) && (e.target as HTMLElement)?.className !== "sheetedit-fillhandle") {
        e.preventDefault();
        moveFrom = { ...sel };
        moveGrab = cell;
        moveTo = cell;
        (document.activeElement as HTMLElement | null)?.blur?.();
        return;
      }
      dragAnchor = cell; // mouse: a click still edits; a drag selects
    }
  });
  gridScroll.addEventListener(
    "pointermove",
    (e) => {
      if (pointersDown.size > 1) return;
      if (e.pointerType === "touch") {
        if (lpTimer != null && lpStart) {
          if (Math.abs(e.clientX - lpStart.x) > 8 || Math.abs(e.clientY - lpStart.y) > 8) {
            clearTimeout(lpTimer); // moved before the long-press fired: it is a scroll
            lpTimer = null;
          }
          return;
        }
        if (!dragActive || !dragAnchor) return;
        dragScroll.at(e.clientX, e.clientY);
        const cell = cellAtPoint(e.clientX, e.clientY);
        if (cell) {
          e.preventDefault();
          setSel(dragAnchor.r, dragAnchor.c, cell.r, cell.c);
        }
      } else if (moveFrom && moveGrab) {
        if (e.buttons === 0) return;
        const cell = cellAtPoint(e.clientX, e.clientY);
        if (!cell) return;
        e.preventDefault();
        moveTo = cell;
        paintMovePreview();
      } else {
        if (!dragAnchor || e.buttons === 0) {
          // Not dragging: say that the border can be grabbed.
          gridScroll.classList.toggle("sheetedit-canmove", !!sel && onSelEdge(e.clientX, e.clientY));
          return;
        }
        const cell = cellAtPoint(e.clientX, e.clientY);
        if (!cell || (cell.r === dragAnchor.r && cell.c === dragAnchor.c && !dragActive)) return;
        if (!dragActive) {
          dragActive = true;
          anchor = dragAnchor;
          (document.activeElement as HTMLElement | null)?.blur?.();
        }
        e.preventDefault();
        dragScroll.at(e.clientX, e.clientY);
        setSel(dragAnchor.r, dragAnchor.c, cell.r, cell.c);
      }
    },
    { passive: false },
  );
  const endDrag = (e?: PointerEvent) => {
    dragScroll.stop();
    if (dragActive && !pickCb && e?.type === "pointerup" && e.pointerType === "touch") setTimeout(showTouchBar, 0);
    if (moveFrom && moveGrab) {
      const from = moveFrom;
      const dr = (moveTo?.r ?? moveGrab.r) - moveGrab.r;
      const dc = (moveTo?.c ?? moveGrab.c) - moveGrab.c;
      moveFrom = null;
      moveGrab = null;
      moveTo = null;
      paintMovePreview();
      moveRange(from, dr, dc);
      justDragged = true; // the trailing click must not drop a caret in the cell it landed on
      setTimeout(() => (justDragged = false), 350);
      return;
    }
    if (pickCb && dragActive && sel) {
      // Deliver the picked range to the pending formula insertion. No justDragged
      // here: the pick's pointerdown was prevented, so no trailing tap can follow.
      const cb = pickCb;
      pickCb = null;
      const ref = rangeRef(sel);
      dragAnchor = null;
      dragActive = false;
      cb(ref);
      return;
    }
    if (lpTimer != null) {
      clearTimeout(lpTimer);
      lpTimer = null;
    }
    dragAnchor = null;
    if (dragActive) {
      justDragged = true; // swallow the trailing tap so it does not enter edit mode
      setTimeout(() => (justDragged = false), 350);
    }
    dragActive = false;
  };
  window.addEventListener("pointerup", endDrag);
  window.addEventListener("pointercancel", endDrag);

  // Column-width / row-height drag from the header borders. `resizing` suppresses the
  // cell drag-select while a resize is in progress.
  let resizing = false;
  const startColResize = (e: PointerEvent, col: number, colEl: HTMLElement, startW: number) => {
    e.preventDefault();
    e.stopPropagation();
    resizing = true;
    const x0 = e.clientX;
    const onMove = (ev: PointerEvent) => {
      const w = Math.max(24, Math.round(startW + (ev.clientX - x0) / zoomLevel));
      colEl.style.width = `${w}px`;
      const mirror = stripColOf.get(colEl);
      if (mirror) mirror.style.width = `${w}px`;
    };
    const onUp = (ev: PointerEvent) => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      const w = Math.max(24, Math.round(startW + (ev.clientX - x0) / zoomLevel));
      const sheet = wb.sheets[active];
      if (sheet && wb.kind === "xlsx") {
        setXlsxColWidth(sheet, col, w);
        mark();
      } else if (sheet && wb.kind === "ods") {
        setOdsColWidth(wb, sheet, col, w);
        mark();
      } else if (sheet) {
        (sheet.colWidths ??= new Map()).set(col, w);
      }
      renderGrid();
      setTimeout(() => (resizing = false), 0);
    };
    window.addEventListener("pointermove", onMove, { passive: false });
    window.addEventListener("pointerup", onUp);
  };
  const startRowResize = (e: PointerEvent, row: number, rowEl: HTMLElement, startH: number) => {
    e.preventDefault();
    e.stopPropagation();
    resizing = true;
    const y0 = e.clientY;
    const onMove = (ev: PointerEvent) => {
      const h = Math.max(16, Math.round(startH + (ev.clientY - y0) / zoomLevel));
      rowEl.style.height = `${h}px`;
      const mirror = stripRowOf.get(rowEl as HTMLTableRowElement);
      if (mirror) mirror.style.height = `${h}px`;
    };
    const onUp = (ev: PointerEvent) => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      const h = Math.max(16, Math.round(startH + (ev.clientY - y0) / zoomLevel));
      const sheet = wb.sheets[active];
      if (sheet && wb.kind === "xlsx") {
        setXlsxRowHeight(sheet, row, h);
        mark();
      } else if (sheet && wb.kind === "ods") {
        setOdsRowHeight(wb, sheet, row, h);
        mark();
      } else if (sheet) {
        (sheet.rowHeights ??= new Map()).set(row, h);
      }
      renderGrid();
      setTimeout(() => (resizing = false), 0);
    };
    window.addEventListener("pointermove", onMove, { passive: false });
    window.addEventListener("pointerup", onUp);
  };

  // Style of the selection's top-left cell (used to toggle bold/italic/borders).
  const curStyle = () => (sel ? getCell(wb.sheets[active]!, sel.r1, sel.c1)?.cellStyle : undefined);
  // Apply a style change to every cell in the selection (xlsx only), then re-render.
  // Apply a style change to one cell using the active format's style writer.
  const setCellStyle = (sheet: Sheet, cell: Cell, change: StyleChange) => {
    if (wb.kind === "ods") setOdsCellStyle(wb, sheet, cell, change);
    else setXlsxCellStyle(wb, sheet, cell, change);
  };

  // Cells of the current selection, clamped to the sheet's used extent so styling a whole
  // column / select-all enumerates only real cells (not millions of empty ones); a high cap
  // still guards a pathological explicit range.
  const selPositions = (sheet: Sheet): { r: number; c: number }[] => {
    const out: { r: number; c: number }[] = [];
    if (!sel) return out;
    const r2 = Math.min(sel.r2, Math.max(sel.r1, sheet.maxRow));
    const c2 = Math.min(sel.c2, Math.max(sel.c1, sheet.maxCol));
    for (let r = sel.r1; r <= r2 && out.length < 200000; r++)
      for (let c = sel.c1; c <= c2 && out.length < 200000; c++) out.push({ r, c });
    return out;
  };

  // In-cell rich text: while a single cell is being edited with a sub-range of its text selected,
  // a run-applicable style change (bold/italic/underline/strike/colour/size/font) formats just that
  // range as a run rather than the whole cell. Returns the target, or null to fall through.
  const richRunTarget = (change: StyleChange): { r: number; c: number; start: number; end: number } | null => {
    if (!isRunStyleChange(change) || !activeCell) return null;
    const inp = inputAt(key(activeCell.r, activeCell.c));
    if (!inp || document.activeElement !== inp) return null; // must be actively editing this cell
    const start = inp.selectionStart ?? 0, end = inp.selectionEnd ?? 0;
    if (start >= end || (start === 0 && end === inp.value.length)) return null; // whole/none -> cell style
    return { r: activeCell.r, c: activeCell.c, start, end };
  };
  const applyRichRun = (rt: { r: number; c: number; start: number; end: number }, change: StyleChange) => {
    const sheet = wb.sheets[active]!;
    const inp = inputAt(key(rt.r, rt.c));
    // Commit any uncommitted typing first so the run offsets match the model's text.
    if (inp && inp.value !== rawOf(rt.r, rt.c)) commitValue(rt.r, rt.c, fromTyped(inp.value));
    const cell = getCell(sheet, rt.r, rt.c);
    if (!cell || cell.kind === "n" || cell.kind === "b" || cell.formula != null || cell.value === "") { syncToolbar(); return; }
    recordCells([{ r: rt.r, c: rt.c }], () => {
      const runs = applyRunStyle(cellRuns(cell), rt.start, rt.end, change);
      cell.richRuns = runsUniform(runs, cell) ? undefined : runs;
      cell.edited = true;
    });
    mark();
    // Leave edit mode so the cell paints its runs again straight away: styling part of the text is
    // the end of that edit, and waiting for the caret to leave the cell to see the result is no
    // way to pick a colour. The text selection stays, so the next change still targets the range.
    endEditing();
    renderGrid();
    const inp2 = inputAt(key(rt.r, rt.c)); // re-render replaced the input; restore the edit selection
    if (inp2) { inp2.focus(); try { inp2.setSelectionRange(rt.start, rt.end); } catch { /* ignore */ } }
    syncToolbar();
  };

  const applyStyle = (change: StyleChange) => {
    if ((wb.kind !== "xlsx" && wb.kind !== "ods") || !sel) return;
    // Changing which cells are locked is protection management, not formatting: like Excel, it
    // requires the sheet to be unprotected first. Everything else is gated on formatCells.
    if (change.locked !== undefined) {
      if (!allow(!isProtected(wb.sheets[active]), "protectedUnprotectFirst")) return;
    } else if (!allowAction("formatCells")) return;
    const rt = richRunTarget(change);
    if (rt) { applyRichRun(rt, change); return; }
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const positions = selPositions(sheet);
    const foldRuns = isRunStyleChange(change); // a run-applicable change must also update rich cells
    let touchedRuns = false;
    let resized: { r: number; from: number; to: number }[] = [];
    const setAutoRow = (r: number, px: number): void => {
      if (wb.kind === "ods") setOdsRowHeight(wb, sheet, r, px, true);
      else setXlsxRowHeight(sheet, r, px, true);
    };
    recordCells(positions, () => {
      for (const pos of positions) {
        const cell = ensureCell(sheet, pos.r, pos.c);
        setCellStyle(sheet, cell, change);
        if (foldRuns && cell.richRuns?.length) { const runs = setRunStyle(cell.richRuns, 0, cell.value.length, change); cell.richRuns = runsUniform(runs, cell) ? undefined : runs; cell.edited = true; touchedRuns = true; }
      }
      // A height the file fitted to the old size would clip the new one in other programs too.
      if (change.fontSize !== undefined) resized = refitRows(sheet, new Set(positions.map((p) => p.r)), sheet.defaultRowHeight ?? ROW_H);
      for (const x of resized) setAutoRow(x.r, x.to);
    }, {
      undoExtra: () => { for (const x of resized) setAutoRow(x.r, x.from); },
      redoExtra: () => { for (const x of resized) setAutoRow(x.r, x.to); },
    });
    mark();
    // Wrap toggles or wrap cells change row heights, so full re-render; a rich-cell run update needs
    // its overlay rebuilt; everything else patches the rendered cells in place, keeping focus/scroll.
    if (touchedRuns || change.wrap !== undefined || change.fontSize !== undefined || positions.some((p) => getCell(sheet, p.r, p.c)?.cellStyle?.wrap)) renderGrid();
    else patchStyle(positions);
    syncToolbar(); // reflect the new state on the toggle buttons (bold, align, ...)
  };

  // Apply a number format preset to the selection (General when fmt is undefined).
  const applyNumFmt = (fmt: string | number | undefined, currency?: string) => {
    if ((wb.kind !== "xlsx" && wb.kind !== "ods") || !sel) return;
    if (!allowAction("formatCells")) return;
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const positions = selPositions(sheet);
    recordCells(positions, () => {
      for (const pos of positions) {
        const cell = ensureCell(sheet, pos.r, pos.c);
        if (wb.kind === "ods") setOdsCellNumFmt(wb, sheet, cell, fmt, currency);
        else setXlsxCellNumFmt(wb, sheet, cell, fmt);
      }
    });
    mark();
    renderGrid();
  };

  // Furigana authoring: set (or clear, when the reading is empty) the phonetic guide on the
  // active text cell as a single whole-cell run. The write path emits it as rPh / text:ruby.
  const furiTarget = (): { sheet: Sheet; r: number; c: number; cell: Cell } | null => {
    if (wb.kind !== "xlsx" && wb.kind !== "ods") return null;
    const sheet = wb.sheets[active];
    const pos = activeCell ?? (sel ? { r: sel.r1, c: sel.c1 } : null);
    if (!sheet || !pos) return null;
    const cell = getCell(sheet, pos.r, pos.c);
    return cell && cell.value !== "" && cell.kind === "s" ? { sheet, r: pos.r, c: pos.c, cell } : null;
  };
  const applyFurigana = (reading: string): void => {
    const tgt = furiTarget();
    if (!tgt) return;
    recordCells([{ r: tgt.r, c: tgt.c }], () => {
      const rd = reading.trim();
      tgt.cell.phonetic = rd ? [{ sb: 0, eb: tgt.cell.value.length, reading: rd }] : undefined;
      tgt.cell.edited = true;
    });
    mark();
    renderGrid();
  };
  let furiPop: HTMLElement | null = null;
  /**
   * A one-line editor anchored to a button: what a shape's text needs and no more. The properties
   * dialog it replaces was reached by double-clicking the shape, which nobody discovered.
   */
  let textPop: HTMLElement | null = null;
  const promptText = (btn: HTMLElement, label: string, value: string, commit: (v: string) => void): void => {
    textPop?.remove();
    const pop = document.createElement("div");
    pop.className = "sheetedit-pop sheetedit-furi-pop";
    const input = document.createElement("input");
    input.type = "text";
    input.className = "sheetedit-furi-input";
    input.placeholder = label;
    input.setAttribute("aria-label", label);
    input.value = value;
    const close = (): void => {
      pop.remove();
      textPop = null;
      document.removeEventListener("pointerdown", onOutside, true);
    };
    const onOutside = (e: Event): void => {
      const n = e.target as Node;
      if (!pop.contains(n) && !btn.contains(n)) close();
    };
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); commit(input.value); close(); }
      else if (e.key === "Escape") { e.preventDefault(); close(); }
    });
    pop.appendChild(input);
    const r = btn.getBoundingClientRect();
    pop.style.left = `${Math.max(4, Math.min(r.left, window.innerWidth - 240))}px`;
    pop.style.top = `${r.bottom + 4}px`;
    document.body.appendChild(pop);
    textPop = pop;
    input.focus();
    input.select();
    setTimeout(() => document.addEventListener("pointerdown", onOutside, true));
  };

  const openFuriganaPopover = (btn: HTMLElement): void => {
    if (furiPop) {
      furiPop.remove();
      furiPop = null;
      return;
    }
    const tgt = furiTarget();
    if (!tgt) return; // furigana needs a non-empty text cell
    const pop = document.createElement("div");
    pop.className = "sheetedit-pop sheetedit-furi-pop";
    const input = document.createElement("input");
    input.type = "text";
    input.className = "sheetedit-furi-input";
    input.placeholder = t("furiReading");
    input.setAttribute("aria-label", t("furiReading"));
    input.value = tgt.cell.phonetic?.[0]?.reading ?? "";
    const close = () => {
      pop.remove();
      furiPop = null;
      document.removeEventListener("pointerdown", onOutside, true);
    };
    const onOutside = (e: Event) => {
      const n = e.target as Node;
      if (!pop.contains(n) && !btn.contains(n)) close();
    };
    const commit = () => {
      applyFurigana(input.value);
      close();
    };
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        commit();
      } else if (e.key === "Escape") {
        e.preventDefault();
        close();
      }
    });
    const row = document.createElement("div");
    row.className = "sheetedit-furi-row";
    const mkBtn = (label: string, fn: () => void) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "sheetedit-pop-item";
      b.textContent = label;
      b.addEventListener("click", fn);
      return b;
    };
    row.append(
      mkBtn(t("furiSet"), commit),
      mkBtn(t("furiRemove"), () => {
        applyFurigana("");
        close();
      }),
    );
    pop.append(input, row);
    document.body.appendChild(pop);
    furiPop = pop;
    const r = btn.getBoundingClientRect();
    pop.style.left = `${Math.round(r.left)}px`;
    pop.style.top = `${Math.round(r.bottom + 4)}px`;
    input.focus();
    input.select();
    setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
  };

  // Apply a border mode across the selection, computing per-cell sides from each cell's
  // position in the rectangle (e.g. "outer" only borders the perimeter).
  type BorderMode = "all" | "outer" | "top" | "bottom" | "left" | "right" | "none";
  const applyBorder = (mode: BorderMode) => {
    if ((wb.kind !== "xlsx" && wb.kind !== "ods") || !sel) return;
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const { r1, c1 } = sel;
    const r2 = Math.min(sel.r2, Math.max(r1, sheet.maxRow)); // clamp to the used extent
    const c2 = Math.min(sel.c2, Math.max(c1, sheet.maxCol));
    const positions = selPositions(sheet);
    recordCells(positions, () => {
      for (const pos of positions) {
        const { r, c } = pos;
        let sides: StyleChange["borderSides"] = {};
        if (mode === "all") sides = { top: true, right: true, bottom: true, left: true };
        else if (mode === "none") sides = { top: false, right: false, bottom: false, left: false };
        else {
          if ((mode === "outer" || mode === "top") && r === r1) sides.top = true;
          if ((mode === "outer" || mode === "bottom") && r === r2) sides.bottom = true;
          if ((mode === "outer" || mode === "left") && c === c1) sides.left = true;
          if ((mode === "outer" || mode === "right") && c === c2) sides.right = true;
        }
        if (Object.keys(sides).length) setCellStyle(sheet, ensureCell(sheet, r, c), { borderSides: sides });
      }
    });
    mark();
    patchStyle(positions); // borders are style-only; patch in place, keeping focus and scroll
  };

  let borderPop: HTMLElement | null = null;
  const openBorderPopover = (btn: HTMLElement) => {
    if (borderPop) {
      borderPop.remove();
      borderPop = null;
      return;
    }
    const pop = document.createElement("div");
    pop.className = "sheetedit-pop";
    pop.setAttribute("role", "menu");
    const close = (refocus = false) => {
      pop.remove();
      borderPop = null;
      document.removeEventListener("pointerdown", onOutside, true);
      if (refocus) btn.focus();
    };
    const onOutside = (e: Event) => {
      const tgt = e.target as Node;
      if (!pop.contains(tgt) && !btn.contains(tgt)) close();
    };
    // Keyboard: Escape closes (returning focus to the trigger); arrows roam the items.
    pop.addEventListener("keydown", (e) => {
      const items = Array.from(pop.querySelectorAll<HTMLButtonElement>(".sheetedit-pop-item"));
      const i = items.indexOf(document.activeElement as HTMLButtonElement);
      if (e.key === "Escape") {
        e.preventDefault();
        close(true);
      } else if (e.key === "ArrowDown") {
        e.preventDefault();
        items[(i + 1) % items.length]?.focus();
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        items[(i - 1 + items.length) % items.length]?.focus();
      }
    });
    const opts: [string, BorderMode][] = [
      [t("borderAll"), "all"],
      [t("borderOuter"), "outer"],
      [t("borderTop"), "top"],
      [t("borderBottom"), "bottom"],
      [t("borderLeft"), "left"],
      [t("borderRight"), "right"],
      [t("borderNone"), "none"],
    ];
    for (const [label, mode] of opts) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "sheetedit-pop-item";
      b.setAttribute("role", "menuitem");
      b.textContent = label;
      b.addEventListener("click", () => {
        applyBorder(mode);
        close(true);
      });
      pop.appendChild(b);
    }
    document.body.appendChild(pop);
    borderPop = pop;
    placePopup(pop, anchorRect(btn) ?? toolbar.getBoundingClientRect(), { floor: wrap, gap: 4 });
    (pop.firstElementChild as HTMLElement | null)?.focus({ preventScroll: true }); // move focus into the menu
    setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
  };

  // Merge the selection into one cell, or unmerge when the selection sits on an
  // existing merge. Merging a region first clears any merges it overlaps.
  const setMerge = (sheet: Sheet, mr1: number, mc1: number, mr2: number, mc2: number, on: boolean) => {
    if (wb.kind === "ods") setOdsMerge(sheet, mr1, mc1, mr2, mc2, on);
    else setXlsxMerge(sheet, mr1, mc1, mr2, mc2, on);
  };
  const toggleMerge = () => {
    if ((wb.kind !== "xlsx" && wb.kind !== "ods") || !sel) return;
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const { r1, c1, r2, c2 } = sel;
    const merges = sheet.merges ?? [];
    const within = (m: { r1: number; c1: number; r2: number; c2: number }) =>
      r1 >= m.r1 && c1 >= m.c1 && r2 <= m.r2 && c2 <= m.c2;
    const intersects = (m: { r1: number; c1: number; r2: number; c2: number }) =>
      !(r2 < m.r1 || r1 > m.r2 || c2 < m.c1 || c1 > m.c2);
    const containing = merges.find(within); // selection inside (or equal to) a merge
    const ops: { r1: number; c1: number; r2: number; c2: number; on: boolean }[] = [];
    if (containing) {
      ops.push({ r1: containing.r1, c1: containing.c1, r2: containing.r2, c2: containing.c2, on: false });
    } else if (r1 !== r2 || c1 !== c2) {
      for (const m of merges.filter(intersects)) ops.push({ r1: m.r1, c1: m.c1, r2: m.r2, c2: m.c2, on: false });
      ops.push({ r1, c1, r2, c2, on: true });
    } else {
      return; // a single, unmerged cell: nothing to do
    }
    const positions: { r: number; c: number }[] = [];
    let np = 0;
    for (const o of ops)
      for (let r = o.r1; r <= o.r2 && np < 4000; r++) for (let c = o.c1; c <= o.c2 && np < 4000; c++, np++) positions.push({ r, c });
    const sh = sheet;
    recordCells(
      positions,
      () => {
        for (const o of ops) setMerge(sh, o.r1, o.c1, o.r2, o.c2, o.on);
      },
      {
        undoExtra: () => {
          for (const o of [...ops].reverse()) setMerge(sh, o.r1, o.c1, o.r2, o.c2, !o.on);
        },
        redoExtra: () => {
          for (const o of ops) setMerge(sh, o.r1, o.c1, o.r2, o.c2, o.on);
        },
      },
    );
    mark();
    renderGrid();
  };

  // csv mode: convert the grid into a real workbook and hand it to the host
  // (or download it standalone). Values, formulas and column widths carry over.
  const doConvert = () => {
    const bytes = csvToXlsx(wb);
    const name = (options.fileName ?? "sheet").replace(/\.(csv|tsv|txt)$/i, "") + ".xlsx";
    if (options.onConvert) {
      options.onConvert(bytes, name);
      return;
    }
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    const a = document.createElement("a");
    a.href = url;
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  };

  // Parts built only for some workbooks register their own cleanup here for destroy().
  const partTeardowns: (() => void)[] = [];
  // The cell editor's text selection, kept while a font dialog has the focus.
  let savedSel: { el: HTMLInputElement | HTMLTextAreaElement; start: number; end: number } | null = null;
  const toolbarHandle = buildToolbar({
    toolbar,
    docFonts: workbookFonts(wb),
    defaultFont: wb.defaultFontName,
    fontOptions: options.fonts,
    notify: showNotice,
    captureSel: () => {
      const el = document.activeElement;
      savedSel = (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement) && wrap.contains(el)
        ? { el, start: el.selectionStart ?? 0, end: el.selectionEnd ?? 0 } : null;
    },
    restoreSel: () => {
      const s = savedSel;
      savedSel = null;
      if (!s?.el.isConnected) return;
      s.el.focus();
      try { s.el.setSelectionRange(s.start, s.end); } catch { /* not a text field */ }
    },
    wrap,
    styled: wb.kind === "xlsx" || wb.kind === "ods",
    convert: wb.kind === "csv" ? doConvert : null,
    onUndo: () => doUndo(),
    onRedo: () => doRedo(),
    findReplace: () => findBar.toggle(),
    applyStyle,
    applyNumFmt,
    curStyle,
    openBorderPopover,
    toggleMerge,
    editFurigana: openFuriganaPopover,
    // A toolbar menu owns the screen while it is open; the float bar offers the same controls.
    onMenuToggle: (open) => floatBar?.setSuppressed(open),
  });
  // Authoring controls the editor appends after the style cluster; collected so the toolbar can
  // fold the ones that don't fit into its "⋯" overflow menu.
  const trailingIcons: HTMLElement[] = [];

  // Power Query panel: only when the workbook carries a DataMashup payload. Refresh writes
  // the result through the model (undo-recorded when the target sheet is active) and the
  // table part's @ref is resized by applyQueryResult.
  if (caps.powerQuery) {
    // Files attached for File.Contents, shared between the quick-refresh panel and the editor.
    const pqFiles: Record<string, Uint8Array> = {};
    // The quick-refresh panel + on-open auto-refresh only make sense once queries exist.
    if (workbookHasQueries(wb.files)) {
      const panel = setupQueryPanel({
        wrap,
        wb,
        attachedFiles: pqFiles,
        apply: (target, result, opts) => {
          const run = () => applyQueryResult(wb, target, result);
          // On-open auto-refresh is silent: no undo step and no dirty mark (it wasn't a user edit).
          if (!opts?.silent && target.sheetIndex === active) recordCells(touchedPositions(target, result), run);
          else run();
          recalc(wb);
          if (!opts?.silent) mark();
          renderGrid();
          return { rows: result.rows.length };
        },
        markEdited: () => mark(),
      });
      // "Refresh data when opening the file": auto-refresh the flagged queries now.
      void panel.runOnLoad();
      const QUERY_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><ellipse cx="8" cy="3.5" rx="5" ry="2"/><path d="M3 3.5v4c0 1.1 2.2 2 5 2 .7 0 1.4-.06 2-.16M3 7.5v4c0 1.1 2.2 2 5 2 .5 0 1-.03 1.4-.09"/><path d="M13 8.5v3M11.5 10l1.5 1.5L14.5 10"/></svg>`;
      const qBtn = tbIcon(QUERY_ICON, t("queries"), () => panel.open(qBtn));
      trailingIcons.push(qBtn);
    }

    // Full Power Query editor (Applied Steps + live preview). Always available for xlsx so the
    // first query can be authored in a query-less workbook; the save path bootstraps the payload.
    const newGuid = (): string => { try { return `{${crypto.randomUUID().toUpperCase()}}`; } catch { return "{00000000-0000-0000-0000-000000000000}"; } };
    const editor = setupQueryEditor({
      wrap,
      wb,
      attachedFiles: pqFiles,
      save: (newM) => {
        void import("mlang/qdeff").then(({ writeWorkbookSectionM }) => {
          wb.files = writeWorkbookSectionM(wb.files, newM, newGuid());
          mark();
          reportQueries();
        });
      },
      loadQuery: (name, result) => {
        // Load into the query's existing destination table if there is one, otherwise onto a
        // fresh sheet. Either way recalc, refresh the tabs and jump to where it landed.
        const existing = tableForQuery(listWorkbookTables(wb), name);
        const sheetIdx = existing ? existing.sheetIndex : loadResultToNewSheet(wb, name, result).sheetIndex;
        if (existing) applyQueryResult(wb, existing, result);
        recalc(wb);
        mark();
        if (sheetIdx === active) { renderTabs(); renderGrid(); }
        else switchSheet(sheetIdx);
        return { sheetName: wb.sheets[sheetIdx]?.name ?? name, rows: result.rows.length };
      },
    });
    partTeardowns.push(editor.teardown);
    const EDIT_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M11 2.5l2.5 2.5M8.5 5L11 2.5 13.5 5 5 13.5H2.5V11z"/></svg>`;
    const eBtn = tbIcon(EDIT_ICON, t("queryEdit"), () => {
      void import("mlang/qdeff").then(({ readWorkbookQueries }) => {
        const q = readWorkbookQueries(wb.files);
        // No queries yet: open an empty section so the editor's Get Data can add the first one.
        editor.open(q ? q.mashup.sectionM : "section Section1;\r\n");
      });
    });
    trailingIcons.push(eBtn);
  }

  const mark = () => {
    if (!dirty) {
      dirty = true;
    }
    options.onChange?.();
    reportSheets();
    reportImages();
    reportCharts();
    reportPivots();
    reportDrawings();
    reportSheetSettings();
    reportDefinedNames();
    reportVba();
    reportTables();
  };

  // --- sheets, for a collaboration session -----------------------------------------
  //
  // Reported from mark() rather than from each of add/rename/delete/move/hide, so an
  // operation added later is covered without anyone remembering to wire it up. The
  // signature check is what makes that cheap: mark() runs on every edit, and almost none
  // of them touch the sheet list.
  let sheetsReporter: ((sheets: SheetInfo[]) => void) | null = null;
  let imagesReporter: ((images: SheetImageInfo[]) => void) | null = null;
  let lastImagesSig: string | null = null;
  let applyingRemoteImages = false;
  let tablesReporter: ((tables: import("./table-ops").TableDef[]) => void) | null = null;
  let lastTablesSig: string | null = null;
  let applyingRemoteTables = false;
  let vbaReporter: ((modules: Record<string, string>) => void) | null = null;
  let lastVbaSig: string | null = null;
  let applyingRemoteVba = false;
  let namesReporter: ((names: Record<string, string>) => void) | null = null;
  let lastNamesSig: string | null = null;
  let applyingRemoteNames = false;
  let settingsReporter: ((settings: SheetSettingInfo[]) => void) | null = null;
  let lastSettingsSig: string | null = null;
  let applyingRemoteSettings = false;
  let drawingsReporter: ((drawings: SheetDrawingInfo[]) => void) | null = null;
  let lastDrawingsSig: string | null = null;
  let applyingRemoteDrawings = false;
  let pivotsReporter: ((pivots: SheetPivotInfo[]) => void) | null = null;
  let lastPivotsSig: string | null = null;
  let applyingRemotePivots = false;
  let chartsReporter: ((charts: SheetChartInfo[]) => void) | null = null;
  let lastChartsSig: string | null = null;
  let applyingRemoteCharts = false;
  let lastSheetsSig: string | null = null;
  let applyingRemoteSheets = false;

  const sheetInfos = (): SheetInfo[] =>
    wb.sheets.map((sh) => ({ id: sh.cid ?? sh.name, name: sh.name, visibility: sh.visibility }));

  const reportSheets = (): void => {
    if (!sheetsReporter) return;
    const infos = sheetInfos();
    const sig = JSON.stringify(infos);
    if (sig === lastSheetsSig) return;
    lastSheetsSig = sig;
    if (applyingRemoteSheets) return; // a peer's change is not ours to announce back
    sheetsReporter(infos);
  };

  const imageInfos = (): SheetImageInfo[] => {
    const out: SheetImageInfo[] = [];
    for (const sh of wb.sheets) {
      for (const im of sh.images ?? []) {
        if (!im.cid) continue;
        out.push({ id: im.cid, sheet: sh.cid ?? sh.name, anchor: { ...im.anchor }, dataUri: im.dataUri });
      }
    }
    return out;
  };

  const reportImages = (): void => {
    if (!imagesReporter) return;
    const infos = imageInfos();
    // The signature covers the payloads, which are large. Compared rather than hashed
    // because mark() runs on every keystroke and almost none of them touch a picture: a
    // string compare of unchanged data is cheap, and re-hashing it would not be.
    const sig = JSON.stringify(infos);
    if (sig === lastImagesSig) return;
    lastImagesSig = sig;
    if (applyingRemoteImages) return;
    imagesReporter(infos);
  };

  // --- Power Query definitions ------------------------------------------------------
  //
  // The definitions are shared; running them is not. A refresh reaches the network through
  // Web.Contents and friends, so applying a peer's query and refreshing it automatically
  // would let anyone in a session make everyone else's browser fetch a URL of their
  // choosing, including addresses on a private network that only that person can reach.
  //
  // Nothing is lost by refusing. A refresh writes its rows into cells, and cells are
  // already shared, so whoever refreshes publishes the data and everyone sees the same
  // rows without running anything. Refreshing stays a deliberate act by the person doing
  // it, on a definition they can read first.
  const newQueryGuid = (): string => {
    try {
      return `{${crypto.randomUUID().toUpperCase()}}`;
    } catch {
      return "{00000000-0000-0000-0000-000000000000}";
    }
  };
  let queriesReporter: ((sectionM: string) => void) | null = null;
  let lastQueriesM: string | null = null;
  let applyingRemoteQueries = false;

  const currentSectionM = async (): Promise<string | null> => {
    try {
      const { readWorkbookQueries } = await import("mlang/qdeff");
      return readWorkbookQueries(wb.files)?.mashup.sectionM ?? null;
    } catch {
      return null;
    }
  };

  const reportQueries = (): Promise<void> => {
    if (!queriesReporter) return Promise.resolve();
    // Read now, not when the section arrives: this returns before the read finishes, and
    // by then the flag has been cleared, so a peer's change would look like a local one.
    const fromRemote = applyingRemoteQueries;
    return currentSectionM().then((sectionM) => {
      if (sectionM == null || sectionM === lastQueriesM) return;
      lastQueriesM = sectionM;
      if (fromRemote) return; // a peer's definitions are not ours to announce back
      queriesReporter?.(sectionM);
    });
  };

  const reportTables = (): void => {
    if (!tablesReporter) return;
    const tables = wb.tables ?? [];
    const sig = JSON.stringify(tables);
    if (sig === lastTablesSig) return;
    lastTablesSig = sig;
    if (applyingRemoteTables) return;
    tablesReporter(tables.map((t) => ({ ...t })));
  };

  const vbaObject = (): Record<string, string> =>
    Object.fromEntries((wb.vba?.modules ?? []).map((m) => [m.name, m.source ?? ""]));

  const reportVba = (): void => {
    if (!vbaReporter) return;
    const modules = vbaObject();
    const sig = JSON.stringify(modules);
    if (sig === lastVbaSig) return;
    lastVbaSig = sig;
    if (applyingRemoteVba) return;
    vbaReporter(modules);
  };

  const namesObject = (): Record<string, string> => Object.fromEntries(wb.definedNames ?? new Map());

  const reportDefinedNames = (): void => {
    if (!namesReporter) return;
    const names = namesObject();
    const sig = JSON.stringify(names);
    if (sig === lastNamesSig) return;
    lastNamesSig = sig;
    if (applyingRemoteNames) return;
    namesReporter(names);
  };

  const settingInfos = (): SheetSettingInfo[] => {
    const out: SheetSettingInfo[] = [];
    for (const sh of wb.sheets) {
      const sheetId = sh.cid ?? sh.name;
      for (const group of SETTINGS_GROUPS) {
        const value = readGroup(sh, group);
        // An empty group still travels as "", so clearing a print area reaches the others
        // rather than looking like a peer that has not caught up.
        out.push({ sheet: sheetId, group, value: value === undefined ? "" : JSON.stringify(value) });
      }
    }
    return out;
  };

  const reportSheetSettings = (): void => {
    if (!settingsReporter) return;
    const infos = settingInfos();
    const sig = JSON.stringify(infos);
    if (sig === lastSettingsSig) return;
    lastSettingsSig = sig;
    if (applyingRemoteSettings) return;
    settingsReporter(infos);
  };

  const drawingInfos = (): SheetDrawingInfo[] => {
    const out: SheetDrawingInfo[] = [];
    for (const sh of wb.sheets) {
      const sheetId = sh.cid ?? sh.name;
      for (const sp of sh.shapes ?? []) {
        if (sp.cid) out.push({ id: sp.cid, sheet: sheetId, kind: "shape", model: JSON.stringify(sp) });
      }
      for (const ct of sh.controls ?? []) {
        if (ct.cid) out.push({ id: ct.cid, sheet: sheetId, kind: "control", model: JSON.stringify(ct) });
      }
    }
    return out;
  };

  const reportDrawings = (): void => {
    if (!drawingsReporter) return;
    const infos = drawingInfos();
    const sig = JSON.stringify(infos);
    if (sig === lastDrawingsSig) return;
    lastDrawingsSig = sig;
    if (applyingRemoteDrawings) return;
    drawingsReporter(infos);
  };

  const pivotInfos = (): SheetPivotInfo[] => {
    const out: SheetPivotInfo[] = [];
    for (const sh of wb.sheets) {
      for (const pv of sh.pivotTables ?? []) {
        if (!pv.cid) continue;
        out.push({ id: pv.cid, sheet: sh.cid ?? sh.name, model: JSON.stringify(pv) });
      }
    }
    return out;
  };

  const reportPivots = (): void => {
    if (!pivotsReporter) return;
    const infos = pivotInfos();
    const sig = JSON.stringify(infos);
    if (sig === lastPivotsSig) return;
    lastPivotsSig = sig;
    if (applyingRemotePivots) return;
    pivotsReporter(infos);
  };

  const chartInfos = (): SheetChartInfo[] => {
    const out: SheetChartInfo[] = [];
    for (const sh of wb.sheets) {
      for (const ch of sh.charts ?? []) {
        out.push({ id: ch.id, sheet: sh.cid ?? sh.name, model: JSON.stringify(ch) });
      }
    }
    return out;
  };

  const reportCharts = (): void => {
    if (!chartsReporter) return;
    const infos = chartInfos();
    const sig = JSON.stringify(infos);
    if (sig === lastChartsSig) return;
    lastChartsSig = sig;
    if (applyingRemoteCharts) return;
    chartsReporter(infos);
  };

  // Find and replace: finds across every sheet, replaces on the active one.
  const findBar = setupFindBar({
    container: wrap,
    beforeEl: bottomBar,
    getWorkbook: () => wb,
    getActiveSheet: () => active,
    setActiveSheet: (i) => switchSheet(i),
    focusCell: (r, c) => focusCell(r, c),
    commitValue: (r, c, raw) => commitValue(r, c, raw),
    textOf: (si, r, c) => copyText(getCell(wb.sheets[si]!, r, c)),
    fromText: (text) => fromTyped(text),
    applyBatch: (changes) => {
      const sheet = wb.sheets[active];
      if (!sheet || !changes.length) return;
      recordCells(changes.map((ch) => ({ r: ch.r, c: ch.c })), () => {
        for (const ch of changes) setCellInput(sheet, ch.r, ch.c, ch.raw);
      });
      recalc(wb);
      mark();
      renderGrid();
      // Excel raises Worksheet_Change for a replace-all too, with the whole affected block.
      fireSheetChange({
        r1: Math.min(...changes.map((ch) => ch.r)), c1: Math.min(...changes.map((ch) => ch.c)),
        r2: Math.max(...changes.map((ch) => ch.r)), c2: Math.max(...changes.map((ch) => ch.c)),
      });
    },
  });
  wrap.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
      e.preventDefault();
      findBar.show();
    } else if (e.ctrlKey && e.key === "F3" && caps.definedNames) {
      e.preventDefault(); // Excel's Name Manager shortcut
      openNames();
    }
  });

  const peerKey = (sheet: string, r: number, c: number): string => `${sheet}!${r},${c}`;

  /**
   * Mark a cell another person is on. An outline rather than a background, so it sits on
   * top of the cell's own selection and validation colours instead of replacing them.
   * Called as each cell is rendered, because the grid is virtualized: painting once would
   * lose every marker the moment someone scrolled.
   */
  const paintPeers = (td: HTMLElement, sheet: string, r: number, c: number): void => {
    const here = peerCells.get(peerKey(sheet, r, c));
    td.querySelector(".sheetedit-peerflags")?.remove();
    if (!here?.length) {
      td.classList.remove("sheetedit-peer");
      td.style.removeProperty("--sheetedit-peer-colour");
      td.removeAttribute("data-peers");
      td.removeAttribute("title");
      return;
    }
    td.classList.add("sheetedit-peer");
    // A cell has one outline, so it can only carry one colour; with several people on the
    // same cell the outline says "someone is here" and each name badge says who, in that
    // person's own colour.
    td.style.setProperty("--sheetedit-peer-colour", here[0].colour);
    td.setAttribute("data-peers", here.map((p) => p.name).join(", "));
    td.title = here.map((p) => p.name).join(", ");

    const flags = document.createElement("span");
    flags.className = "sheetedit-peerflags";
    for (const peer of here) {
      const flag = document.createElement("i");
      flag.className = "sheetedit-peerflag";
      flag.textContent = peer.name;
      flag.style.background = peer.colour;
      flags.appendChild(flag);
    }
    td.appendChild(flags);
  };

  const displayValue = (sheet: Sheet, r: number, c: number): string => shownOf(getCell(sheet, r, c));

  const refreshDisplays = (sheet: Sheet, except?: HTMLInputElement) => {
    for (const [k, input] of panes.flatMap((p) => [...p.inputs])) {
      if (input === except) continue;
      const [r, c] = k.split(":").map(Number);
      input.value = displayValue(sheet, r!, c!);
      const cell = getCell(sheet, r!, c!);
      input.parentElement?.classList.toggle("num", cell?.kind === "n");
      input.parentElement?.classList.toggle("sheetedit-calcerr", !!cell?.calcFailed);
      if (cell?.calcFailed) input.title = t(cell.calcFailed === "circular" ? "calcCircular" : cell.calcFailed === "name" ? "calcName" : "calcEval");
      else input.removeAttribute("title");
    }
  };

  // --- undo / redo ------------------------------------------------------------
  const history = new UndoHistory();
  /** A cell's editable input, which is what the formula bar shows and setCellInput takes. */
  const inputOf = (sheet: Sheet, r: number, c: number): string => {
    const cell = getCell(sheet, r, c);
    if (!cell) return "";
    return cell.formula != null ? `=${cell.formula}` : cell.value;
  };

  /**
   * A cell's formatting, as it travels: the number format, the resolved look, and the
   * per-run text a rich cell carries. "" for a cell with none of it, so clearing formatting
   * reaches the other side rather than looking like a peer who has not caught up.
   */
  const formatOf = (sheet: Sheet, r: number, c: number): string => {
    const cell = getCell(sheet, r, c);
    if (!cell) return "";
    const fmt = {
      numFmt: cell.numFmt,
      cellStyle: cell.cellStyle,
      richRuns: cell.richRuns,
      phonetic: cell.phonetic,
    };
    const empty = fmt.numFmt === undefined && !fmt.cellStyle && !fmt.richRuns && !fmt.phonetic;
    return empty ? "" : JSON.stringify(fmt);
  };

  /** Put a peer's formatting on a cell. */
  const applyFormatTo = (sheet: Sheet, r: number, c: number, fmt: string): void => {
    const cell = ensureCell(sheet, r, c);
    let parsed: { numFmt?: string | number; cellStyle?: Cell["cellStyle"]; richRuns?: Cell["richRuns"]; phonetic?: Cell["phonetic"] } = {};
    if (fmt !== "") {
      try {
        parsed = JSON.parse(fmt) as typeof parsed;
      } catch {
        return; // unreadable; leave the cell as it is rather than strip its formatting
      }
    }
    // The number format goes through the format-specific setter, which also writes the
    // style the file needs; assigning the field alone would show correctly and save wrong.
    if (cell.numFmt !== parsed.numFmt) {
      if (wb.kind === "ods") setOdsCellNumFmt(wb, sheet, cell, parsed.numFmt, undefined);
      else if (wb.kind === "xlsx") setXlsxCellNumFmt(wb, sheet, cell, parsed.numFmt);
      else cell.numFmt = parsed.numFmt;
    }
    cell.cellStyle = parsed.cellStyle;
    cell.richRuns = parsed.richRuns;
    cell.phonetic = parsed.phonetic;
    cell.edited = true;
  };

  const recordCells = (
    positions: { r: number; c: number }[],
    mutate: () => void,
    extra?: { undoExtra?: () => void; redoExtra?: () => void },
  ) => {
    const sheet = wb.sheets[active]!;
    const changes: UndoCellChange[] = positions.map((pos) => ({ r: pos.r, c: pos.c, before: snapFields(getCell(sheet, pos.r, pos.c)), after: null }));
    mutate();
    for (const ch of changes) ch.after = snapFields(getCell(sheet, ch.r, ch.c));
    if (wb.kind === "xlsx" && wb.pivotCaches) flagXlsxPivotRefresh(wb, sheet.name, positions);
    history.push({ sheet: active, cells: changes, ...extra });
    options.onCellsChanged?.(
      positions.map((pos) => ({
        sheet: sheet.cid ?? sheet.name,
        r: pos.r,
        c: pos.c,
        input: inputOf(sheet, pos.r, pos.c),
        fmt: formatOf(sheet, pos.r, pos.c),
      })),
    );
  };
  const applyStep = (step: { sheet: number; cells: UndoCellChange[]; undoExtra?: () => void; redoExtra?: () => void }, dir: "undo" | "redo") => {
    if (step.sheet !== active) {
      active = step.sheet;
      extraRows = 0;
      extraCols = 0;
      sel = null;
      anchor = null;
      renderTabs();
    }
    const sheet = wb.sheets[step.sheet]!;
    for (const ch of step.cells) applyFields(sheet, ch.r, ch.c, dir === "undo" ? ch.before : ch.after);
    (dir === "undo" ? step.undoExtra : step.redoExtra)?.();
    recalc(wb);
    mark();
    renderGrid();
  };

  // --- undo for sheet-level settings -------------------------------------------
  // A cell edit records its own fields, but protection, page setup, panes and outline grouping live
  // on the sheet, so a step for one of those carries a before/after snapshot of those fields
  // instead. Maps and sets are copied, or undo would hand back the very object it is meant to
  // restore.
  const SETTING_KEYS = ["protection", "printSetup", "freeze", "paneSplit", "rowOutline", "colOutline",
    "rowCollapsed", "colCollapsed", "hiddenRows", "hiddenCols", "summaryBelow", "summaryRight"] as const;
  type SettingKey = (typeof SETTING_KEYS)[number];
  type SettingsSnap = { [K in SettingKey]?: Sheet[K] };
  const cloneSetting = <T,>(v: T): T => (v instanceof Map ? (new Map(v) as T) : v instanceof Set ? (new Set(v) as T) : v);
  const snapSettings = (sheet: Sheet): SettingsSnap => {
    const out: SettingsSnap = {};
    for (const k of SETTING_KEYS) Object.assign(out, { [k]: cloneSetting(sheet[k]) });
    return out;
  };
  const restoreSettings = (sheet: Sheet, snap: SettingsSnap): void => {
    for (const k of SETTING_KEYS) Object.assign(sheet, { [k]: cloneSetting(snap[k]) });
    // The dirty flags are forced rather than restored: the model has just diverged from whatever was
    // last written, so every affected part has to be re-emitted. Restoring a stale "clean" flag
    // after a save would leave the undone change missing from the file.
    sheet.protectionDirty = true;
    sheet.printDirty = true;
    sheet.freezeDirty = true;
    sheet.outlineDirty = true;
    if (wb.kind === "ods") sheet.odsDirty = true;
  };
  /** Run a change to this sheet's settings as an undoable step. */
  const recordSettings = (mutate: () => void): void => {
    const si = active;
    const sheet = wb.sheets[si];
    if (!sheet) return;
    const before = snapSettings(sheet);
    mutate();
    const after = snapSettings(sheet);
    history.push({
      sheet: si,
      cells: [],
      undoExtra: () => { const s2 = wb.sheets[si]; if (s2) restoreSettings(s2, before); },
      redoExtra: () => { const s2 = wb.sheets[si]; if (s2) restoreSettings(s2, after); },
    });
  };
  /** The same, for a change that lives on the workbook rather than a sheet. */
  const recordWorkbook = (apply: () => void, revert: () => void): void => {
    apply();
    history.push({ sheet: active, cells: [], undoExtra: revert, redoExtra: apply });
  };

  const doUndo = () => {
    const step = history.popUndo();
    if (step) applyStep(step, "undo");
  };
  const doRedo = () => {
    const step = history.popRedo();
    if (step) applyStep(step, "redo");
  };

  // --- row / column insertion and deletion -------------------------------------
  // A structural op rewrites references workbook-wide and shifts every recorded
  // undo position, so the history is reduced to the op itself: undo replays the
  // inverse shift, then restores dropped cells, formulas, merges and sizes from
  // a snapshot taken here.
  interface LineSnap {
    formulas: { s: number; r: number; c: number; formula: string; odfFormula?: string }[];
    removed: { r: number; c: number; fields: CellFields | null }[];
    merges: { r1: number; c1: number; r2: number; c2: number }[];
    sizes: [number, number][];
  }
  const captureLineSnap = (op: LineOp): LineSnap => {
    const sheet = wb.sheets[active]!;
    const formulas: LineSnap["formulas"] = [];
    wb.sheets.forEach((s, si) => {
      for (const cell of s.cells.values())
        if (cell.formula != null) formulas.push({ s: si, r: cell.row, c: cell.col, formula: cell.formula, odfFormula: cell.odfFormula });
    });
    const removed: LineSnap["removed"] = [];
    if (op.kind === "delete") {
      for (const cell of sheet.cells.values()) {
        const i = op.axis === "row" ? cell.row : cell.col;
        if (i >= op.at && i < op.at + op.count) removed.push({ r: cell.row, c: cell.col, fields: snapFields(cell) });
      }
    }
    const sizeMap = op.axis === "row" ? sheet.rowHeights : sheet.colWidths;
    return {
      formulas,
      removed,
      merges: (sheet.merges ?? []).map((m) => ({ ...m })),
      sizes: sizeMap ? [...sizeMap.entries()] : [],
    };
  };
  const undoLineOp = (si: number, op: LineOp, snap: LineSnap) => {
    const sheet = wb.sheets[si]!;
    const inverse: LineOp = { ...op, kind: op.kind === "insert" ? "delete" : "insert" };
    applyLineOp(wb, si, inverse, false); // formulas come back from the snapshot below
    sheet.merges = snap.merges.map((m) => ({ ...m }));
    if (wb.kind === "xlsx") syncXlsxMerges(sheet);
    else sheet.odsDirty = true;
    for (const rc of snap.removed) if (rc.fields) applyFields(sheet, rc.r, rc.c, rc.fields);
    for (const f of snap.formulas) {
      const cell = getCell(wb.sheets[f.s]!, f.r, f.c);
      if (cell && cell.formula !== f.formula) {
        cell.formula = f.formula;
        cell.odfFormula = f.odfFormula;
        cell.fDirty = true;
        cell.edited = true;
      }
    }
    for (const [i, px] of snap.sizes) {
      const map = op.axis === "row" ? sheet.rowHeights : sheet.colWidths;
      if (map?.get(i) === px) continue;
      if (op.axis === "row") {
        if (wb.kind === "ods") setOdsRowHeight(wb, sheet, i, px);
        else setXlsxRowHeight(sheet, i, px);
      } else {
        if (wb.kind === "ods") setOdsColWidth(wb, sheet, i, px);
        else setXlsxColWidth(sheet, i, px);
      }
    }
  };
  const lineOp = (op: LineOp) => {
    const si = active;
    const sheet = wb.sheets[si]!;
    // Each of the four insert/delete actions has its own protection flag.
    const flag: SheetLock = op.axis === "row"
      ? (op.kind === "insert" ? "insertRows" : "deleteRows")
      : (op.kind === "insert" ? "insertColumns" : "deleteColumns");
    if (!allowAction(flag)) return;
    if (
      options.allowStructuralEdit?.({
        kind: op.kind,
        axis: op.axis,
        sheet: sheet.cid ?? sheet.name,
        at: op.at,
        count: op.count,
      }) === false
    )
      return;
    const snap = captureLineSnap(op);
    applyLineOp(wb, si, op);
    history.clear();
    history.push({ sheet: si, cells: [], undoExtra: () => undoLineOp(si, op, snap), redoExtra: () => applyLineOp(wb, si, op) });
    sel = null;
    anchor = null;
    activeCell = null;
    recalc(wb);
    mark();
    renderGrid();
  };

  // Context menu on a row/column header: insert before/after and delete, acting on
  // the clicked line or on the selected whole-line run that contains it.
  let lineMenu: HTMLElement | null = null;
  const closeLineMenu = () => {
    lineMenu?.remove();
    lineMenu = null;
  };
  /** Set (or clear) the pane boundary and re-render; the write path picks it up from freezeDirty. */
  const setFreeze = (rows: number, cols: number, asSplit?: boolean): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    recordSettings(() => {
      sheet.freeze = rows > 0 || cols > 0 ? { rows, cols } : undefined;
      sheet.paneSplit = sheet.freeze && asSplit ? true : undefined;
      sheet.freezeDirty = true;
    });
    mark();
    renderGrid();
  };

  /** Set (or clear) this sheet's protection and re-render; the write path picks it up from the flag. */
  const setSheetProtection = (prot: SheetProtection | undefined): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    // Unprotecting drops the file's password hash with it, which the dialog warns about.
    recordSettings(() => {
      sheet.protection = prot;
      sheet.protectionDirty = true;
    });
    mark();
    renderGrid();
  };
  const setStructureProtection = (on: boolean): void => {
    const before = wb.protection;
    const after = on ? { ...wb.protection, structure: true } : { ...wb.protection, structure: undefined };
    const set = (v: typeof before): void => { wb.protection = v; wb.protectionDirty = true; renderTabs(); };
    recordWorkbook(() => set(after), () => set(before));
    mark();
  };
  // Protect-sheet dialog: the allowances, phrased as permissions the way Excel and Calc phrase
  // them, then stored as the formats' blocked-action flags.
  const PROT_ALLOWANCES: { key: string; label: string; flag: SheetLock; on: boolean }[] = [
    { key: "selectLocked", label: "protAllowSelectLocked", flag: "selectLockedCells", on: true },
    { key: "format", label: "protAllowFormat", flag: "formatCells", on: false },
    { key: "insertRows", label: "protAllowInsertRows", flag: "insertRows", on: false },
    { key: "insertCols", label: "protAllowInsertCols", flag: "insertColumns", on: false },
    { key: "deleteRows", label: "protAllowDeleteRows", flag: "deleteRows", on: false },
    { key: "deleteCols", label: "protAllowDeleteCols", flag: "deleteColumns", on: false },
    { key: "sort", label: "protAllowSort", flag: "sort", on: false },
    { key: "filter", label: "protAllowFilter", flag: "autoFilter", on: false },
  ];
  const openProtectDialog = (): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const cur = sheet.protection;
    const fields: FormField[] = [{ key: "note", label: t("protectNote"), type: "note" }];
    if (hasPassword(cur)) fields.push({ key: "pwnote", label: t("protectPasswordNote"), type: "note" });
    fields.push({ key: "allowHead", label: t("protectAllow"), type: "note" });
    for (const a of PROT_ALLOWANCES) {
      // Pre-tick from the current state when re-opening on an already-protected sheet.
      const blocked = cur?.locks?.[a.flag] ?? SHEET_LOCK_DEFAULTS[a.flag];
      fields.push({ key: a.key, label: t(a.label), type: "checkbox", value: cur ? !blocked : a.on });
    }
    formDialog(wrap, t("protectSheet"), fields, (vals) => {
      const locks: Partial<Record<SheetLock, boolean>> = {};
      for (const a of PROT_ALLOWANCES) locks[a.flag] = !vals[a.key]; // allowed here = not blocked in the file
      // Excel's default protect also blocks objects and scenarios; match it.
      setSheetProtection({ sheet: true, locks: { ...locks, objects: true, scenarios: true }, ...(cur?.password ? { password: cur.password } : {}) });
    });
  };

  /**
   * Run one macro against the workbook. The whole run is a single undo step, and a run that stops
   * part-way is rolled back by runWorkbookMacro before it returns, so a half-run macro can never
   * be saved.
   */
  const runMacro = (source: string, moduleName: string, procName: string): { ok: boolean; text: string } => {
    const res = runWorkbookMacro(wb, source, moduleName, procName, {
      activeSheet: active,
      selection: sel ? { r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2 } : undefined,
      activeCell: activeCell ?? undefined,
      fileName: options.fileName,
      // Worksheet.PrintOut opens the browser's print dialog, which is the only printing a page has.
      print: (sheetIndex) => doPrint({ scope: "sheet" }, sheetIndex),
      controlItems: (ctl) => controlItemsFor(ctl),
      onControlChange: (sheetIndex, ctl) => persistControlState(sheetIndex, ctl),
      // A MsgBox that asks a question is answered by the user, not by us: the branch it guards is
      // usually the destructive one. confirm() is the only synchronous ask a page has, and the
      // interpreter is synchronous, so that is what it gets.
      ask: (prompt, buttons) => {
        const yes = typeof confirm === "function" ? confirm(prompt) : false;
        // vbYesNo / vbYesNoCancel answer vbYes(6) / vbNo(7); the rest answer vbOK(1) / vbCancel(2).
        const set = buttons & 0x0f;
        return set === 4 || set === 3 ? (yes ? 6 : 7) : yes ? 1 : 2;
      },
    });
    if (!res.ok) {
      const where = res.error?.line != null ? ` (${res.error.module}, line ${res.error.line})` : ` (${res.error?.module})`;
      return { ok: false, text: `${t("vbaRunFailed")} ${res.error?.message ?? ""}${where}` };
    }
    if (res.undo && res.redo) {
      history.push({ sheet: active, cells: [], undoExtra: res.undo, redoExtra: res.redo });
      recalc(wb);
      mark(); // only when the macro actually changed something: a MsgBox does not dirty a workbook
    }
    if (res.activeSheet != null && res.activeSheet !== active && wb.sheets[res.activeSheet]) switchSheet(res.activeSheet);
    renderTabs();
    renderGrid();
    const out = res.messages.length ? `\n${t("vbaRunOutput")}: ${res.messages.join(" | ")}` : "";
    return { ok: true, text: `${t("vbaRunOk")}${out}` };
  };

  /** Show the workbook's macro source, and run a procedure from it. */
  const openMacroViewer = (): void => {
    const project = wb.vba;
    const bin = vbaPartOf(wb.files);
    const signedProject = !!bin && isSigned(bin);
    const modal = document.createElement("div");
    modal.className = "sheetedit-modal";
    const card = document.createElement("div");
    card.className = "sheetedit-card is-wide";
    const h = document.createElement("h3");
    h.textContent = t("vbaTitle");
    card.appendChild(h);
    const note = document.createElement("p");
    note.className = "sheetedit-note";
    note.textContent = project?.modules.length ? t("vbaNote") : t("vbaNone");
    card.appendChild(note);

    // The consent gate. Only shown when this workbook actually has handlers to run, so a workbook
    // with ordinary macros is not asked a question that means nothing for it.
    if (hasEventHandlers(wb)) {
      const row = document.createElement("label");
      row.className = "sheetedit-field is-inline sheetedit-vba-events";
      const box = document.createElement("input");
      box.type = "checkbox";
      box.checked = eventsEnabled;
      box.addEventListener("change", () => {
        eventsEnabled = box.checked;
        // Turning it on is the moment the user consents, so Workbook_Open runs then rather than
        // silently at open time before there was anyone to ask.
        if (eventsEnabled) fireEvent(findWorkbookHandler(wb, "Workbook_Open"));
      });
      const span = document.createElement("span");
      span.textContent = t("vbaEvents");
      row.append(box, span);
      const why = document.createElement("p");
      why.className = "sheetedit-note";
      why.textContent = t("vbaEventsNote");
      card.append(row, why);
    }
    if (signedProject) {
      const note = document.createElement("p");
      note.className = "sheetedit-note";
      note.textContent = t("vbaSigned");
      card.appendChild(note);
    }
    // An ActiveX control draws nothing on the grid, so without this the user sees a gap where a
    // control should be and no reason for it.
    if (hasActiveX(wb.files)) {
      const note = document.createElement("p");
      note.className = "sheetedit-note";
      note.textContent = t("vbaActiveX");
      card.appendChild(note);
    }

    if (project?.modules.length) {
      const list = document.createElement("div");
      list.className = "sheetedit-vba-list";
      // Editable: the source IS the macro now that sheetedit can write it back. Saving parses it
      // first, so syntactic nonsense cannot reach the file.
      const pre = document.createElement("textarea");
      pre.className = "sheetedit-vba-src";
      pre.spellcheck = false;
      const runs = document.createElement("div");
      runs.className = "sheetedit-vba-runs";
      const status = document.createElement("p");
      status.className = "sheetedit-note sheetedit-vba-status";
      let current = 0;
      const show = (i: number): void => {
        current = i;
        const mod = project.modules[i]!;
        pre.value = mod.source;
        for (const [j, b] of [...list.children].entries()) b.classList.toggle("is-current", j === i);
        // Naming the procedures is what makes a long module readable at a glance.
        const subs = subNames(mod.source);
        note.textContent = wb.vbaLegacy ? t("vbaLegacyModule") : subs.length ? `${t("vbaNote")}  ${t("vbaSubs")}: ${subs.join(", ")}` : t("vbaNote");
        pre.readOnly = !!wb.vbaLegacy; // Excel 5/95 modules: no source to show or edit
        // Only the procedures that can run on their own get a button: a Sub needing arguments has
        // nothing to supply them, and a Function is not something a user "runs".
        status.textContent = "";
        runs.textContent = "";
        const save = document.createElement("button");
        save.type = "button";
        save.className = "sheetedit-dlg-btn";
        save.textContent = t("vbaSave");
        // A signed project cannot be rewritten without invalidating its signature, so say that
        // before the user has typed an edit rather than after they try to save it.
        if (signedProject) { save.disabled = true; save.title = t("vbaSigned"); }
        else if (wb.vbaLegacy) { save.disabled = true; save.title = t("vbaLegacyModule"); }
        save.addEventListener("click", () => {
          const target = project.modules[current]!;
          const res = editModuleSource(wb, target.name, pre.value);
          status.classList.toggle("is-error", !res.ok);
          if (!res.ok) { status.textContent = `${t("vbaSaveFailed")} ${res.error ?? ""}`; return; }
          if (res.undo && res.redo) history.push({ sheet: active, cells: [], undoExtra: res.undo, redoExtra: res.redo });
          mark();
          show(current); // the Run list follows whatever the module now declares
          status.textContent = t("vbaSaved"); // after show(), which clears the status line
        });
        runs.appendChild(save);
        const runnable = runnableSubs(mod.source);
        if (!runnable.length) {
          const none = document.createElement("span");
          none.className = "sheetedit-note";
          none.textContent = t("vbaRunNone");
          runs.appendChild(none);
          return;
        }

        for (const name of runnable) {
          const b = document.createElement("button");
          b.type = "button";
          b.className = "sheetedit-dlg-btn";
          b.textContent = `${t("vbaRun")}: ${name}`;
          b.addEventListener("click", () => {
            const res = runMacro(mod.source, mod.name, name);
            status.textContent = res.text;
            status.classList.toggle("is-error", !res.ok);
          });
          runs.appendChild(b);
        }
      };
      project.modules.forEach((mod, i) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-vba-mod";
        b.textContent = mod.name;
        b.addEventListener("click", () => show(i));
        list.appendChild(b);
      });
      card.append(list, pre, runs, status);
      show(0);
    }
    const actions = document.createElement("div");
    actions.className = "sheetedit-actions";
    const close = document.createElement("button");
    close.className = "sheetedit-dlg-btn";
    close.textContent = t("chartCancel");
    close.addEventListener("click", () => modal.remove());
    actions.appendChild(close);
    card.appendChild(actions);
    modal.appendChild(card);
    wrap.appendChild(modal);
    modal.addEventListener("mousedown", (e) => { if (e.target === modal) modal.remove(); });
  };

  // --- workbook theme ----------------------------------------------------------
  /**
   * Switch the workbook's palette. Cells reference the theme by index, so this recolours every
   * cell that used it and rewrites only theme1.xml; cells given an explicit colour are untouched.
   */
  const openThemeDialog = (): void => {
    const modal = document.createElement("div");
    modal.className = "sheetedit-modal";
    const card = document.createElement("div");
    card.className = "sheetedit-card";
    const h = document.createElement("h3");
    h.textContent = t("themeTitle");
    card.appendChild(h);
    const note = document.createElement("p");
    note.className = "sheetedit-note";
    note.textContent = t("themeNote");
    card.appendChild(note);
    const close = () => modal.remove();

    const list = document.createElement("div");
    list.className = "sheetedit-theme-list";
    const current = wb.theme;
    // The file's own theme leads the list when it is not one of the built-ins, so switching away
    // and back is possible without losing it.
    const known = BUILTIN_THEMES.some((th) => th.name === current?.name);
    const options = current && !known ? [current, ...BUILTIN_THEMES] : BUILTIN_THEMES;
    for (const theme of options) {
      const opt = document.createElement("button");
      opt.type = "button";
      opt.className = "sheetedit-theme-opt";
      opt.dataset.theme = theme.name;
      if (theme.name === current?.name) opt.classList.add("is-current");
      const name = document.createElement("span");
      name.className = "sheetedit-theme-name";
      name.textContent = theme.name;
      opt.appendChild(name);
      if (theme.name === current?.name) {
        const tag = document.createElement("span");
        tag.className = "sheetedit-theme-tag";
        tag.textContent = t("themeCurrent");
        opt.appendChild(tag);
      }
      // The six accents are what a palette is recognised by.
      const chips = document.createElement("span");
      chips.className = "sheetedit-theme-swatches";
      for (const slot of ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"] as const) {
        const chip = document.createElement("span");
        chip.className = "sheetedit-theme-chip";
        chip.style.background = theme.colors[slot]; // the palette itself: data, not styling
        chips.appendChild(chip);
      }
      opt.appendChild(chips);
      opt.addEventListener("click", () => {
        close();
        // Switching back to the previous palette is an exact inverse: the cells kept their theme
        // references, so re-resolving against the old theme restores every colour it had changed.
        const previous = wb.theme;
        const next = { ...theme, colors: { ...theme.colors } };
        recordWorkbook(
          () => setWorkbookTheme(wb, next),
          () => { if (previous) setWorkbookTheme(wb, previous); },
        );
        mark();
        renderGrid();
      });
      list.appendChild(opt);
    }
    card.appendChild(list);
    const actions = document.createElement("div");
    actions.className = "sheetedit-actions";
    const cancel = document.createElement("button");
    cancel.className = "sheetedit-dlg-btn";
    cancel.textContent = t("chartCancel");
    cancel.addEventListener("click", close);
    actions.appendChild(cancel);
    card.appendChild(actions);
    modal.appendChild(card);
    wrap.appendChild(modal);
    modal.addEventListener("mousedown", (e) => { if (e.target === modal) close(); });
  };

  // --- print setup -------------------------------------------------------------
  /** Change the active sheet's page setup and flag it for the writer. */
  const updatePrint = (change: (p: PrintSetup) => void): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    recordSettings(() => {
      const p: PrintSetup = { ...(sheet.printSetup ?? {}) };
      change(p);
      sheet.printSetup = p;
      sheet.printDirty = true;
    });
    mark();
    renderGrid();
  };
  const MARGIN_PRESETS: Record<string, PrintSetup["margins"]> = {
    narrow: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
    normal: { ...DEFAULT_MARGINS },
    wide: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 },
  };
  /** Which preset the current margins match, for pre-selecting the dropdown. */
  const marginPresetName = (m: PrintSetup["margins"]): string => {
    for (const [name, preset] of Object.entries(MARGIN_PRESETS))
      if (m && preset && (["left", "right", "top", "bottom", "header", "footer"] as const).every((k) => Math.abs(m[k] - preset[k]) < 0.001)) return name;
    return "normal";
  };
  /**
   * Lay the print area out as pages and hand them to the browser. The pages live in the document
   * (off-screen) rather than in an iframe, so they inherit the fonts already loaded, and a print
   * stylesheet hides everything else.
   */
  let printRoot: HTMLElement | null = null;
  /** Set by a host that prints through its platform rather than through window.print(). */
  let printHandler: (() => void) | null = null;
  const doPrint = (job: PrintJob, sheetIndex = active): void => {
    printRoot?.remove();
    const result = buildPrintJob(wb, sheetIndex, options.fileName ?? "", job);
    if (!result) {
      showNotice(t("printNothing"));
      return;
    }
    // One @page rule covers the whole job, so a workbook whose sheets disagree on paper cannot be
    // printed faithfully in one go. Say so rather than silently printing them all at one size.
    if (result.mixedPaper) showNotice(t("printMixedPaper"));
    printRoot = result.root;
    if (printHandler) {
      // The host places and prints the pages itself; letting go of them here keeps the
      // cleanup below from pulling them out of wherever it put them.
      printRoot = null;
      printHandler();
      return;
    }
    document.body.appendChild(printRoot);
    // Marks this as our own print, which is what the stylesheet's "hide everything else"
    // rule is scoped to: a host printing our pages inside its own document must not have
    // its page hidden by us.
    document.documentElement.classList.add("sheetedit-printing");
    const cleanup = (): void => {
      printRoot?.remove();
      printRoot = null;
      document.documentElement.classList.remove("sheetedit-printing");
    };
    // afterprint is the reliable signal in every current browser; the timeout is the belt and
    // braces for one that fires nothing, so the pages can never be left behind in the document.
    window.addEventListener("afterprint", cleanup, { once: true });
    setTimeout(() => { if (printRoot) cleanup(); }, 60000);
    // Force layout before printing rather than waiting for a frame: requestAnimationFrame is
    // throttled in a background tab, which left the pages built and the dialog never opened.
    void printRoot.offsetHeight;
    window.print();
  };

  /** Ask what the job covers, then print it. A single-sheet workbook with no selection just prints. */
  /**
   * The pages this sheet would print, built and handed over rather than printed.
   *
   * The grid on screen holds only the rows near the viewport, so printing the surface
   * prints a screenful. A host that prints the document itself takes these instead. It
   * covers the active sheet: choosing a scope is a question, and this answers without
   * asking one.
   */
  const buildPrintPages = (): HTMLElement | null => {
    const result = buildPrintJob(wb, active, options.fileName ?? "", { scope: "sheet" });
    return result ? result.root : null;
  };

  const openPrintScopeDialog = (): void => {
    const cur = sel;
    const multiSheet = wb.sheets.length > 1;
    const hasSelection = !!cur && (cur.r1 !== cur.r2 || cur.c1 !== cur.c2);
    if (!multiSheet && !hasSelection) {
      doPrint({ scope: "sheet" });
      return;
    }
    const options2 = [{ value: "sheet", label: t("printScopeSheet") }];
    if (multiSheet) options2.push({ value: "all", label: t("printScopeAll") });
    if (hasSelection) options2.push({ value: "selection", label: t("printScopeSelection") });
    formDialog(wrap, t("printScope"), [{ key: "scope", label: t("printScope"), type: "select", value: "sheet", options: options2 }], (vals) => {
      const scope = String(vals.scope);
      doPrint(scope === "selection" && cur ? { scope: "sheet", selection: { ...cur } } : { scope: scope === "all" ? "all" : "sheet" });
    });
  };

  const openPrintDialog = (): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const p = sheet.printSetup ?? {};
    const scaling = p.fitToPage && (p.fitToWidth || p.fitToHeight) ? "fit" : p.scale != null && p.scale !== 100 ? "percent" : "none";
    const fields: FormField[] = [
      { key: "note", label: t("printNoPrinting"), type: "note" },
      { key: "orientation", label: t("printOrientation"), type: "select", value: p.orientation ?? "portrait", options: [
        { value: "portrait", label: t("printPortrait") },
        { value: "landscape", label: t("printLandscape") },
      ] },
      { key: "paper", label: t("printPaper"), type: "select", value: String(p.paperSize ?? DEFAULT_PAPER), options: Object.entries(PAPER_SIZES).map(([id, s]) => ({ value: id, label: s.name })) },
      { key: "scaling", label: t("printScaling"), type: "select", value: scaling, options: [
        { value: "none", label: t("printScaleNormal") },
        { value: "percent", label: t("printScalePercent") },
        { value: "fit", label: t("printScaleFit") },
      ] },
      { key: "scale", label: t("printScaleValue"), type: "text", value: String(p.scale ?? 100), showFor: { key: "scaling", values: ["percent"] } },
      { key: "margins", label: t("printMargins"), type: "select", value: marginPresetName(p.margins), options: [
        { value: "narrow", label: t("printMarginNarrow") },
        { value: "normal", label: t("printMarginNormal") },
        { value: "wide", label: t("printMarginWide") },
      ] },
      { key: "gridLines", label: t("printGridLines"), type: "checkbox", value: !!p.gridLines },
      { key: "headings", label: t("printHeadings"), type: "checkbox", value: !!p.headings },
      { key: "centerH", label: t("printCenterH"), type: "checkbox", value: !!p.horizontalCentered },
      { key: "centerV", label: t("printCenterV"), type: "checkbox", value: !!p.verticalCentered },
      { key: "hint", label: t("printFieldHint"), type: "note" },
      { key: "hl", label: t("printHeaderLeft"), type: "text", value: p.header?.left ?? "" },
      { key: "hc", label: t("printHeaderCenter"), type: "text", value: p.header?.center ?? "" },
      { key: "hr", label: t("printHeaderRight"), type: "text", value: p.header?.right ?? "" },
      { key: "fc", label: t("printFooterCenter"), type: "text", value: p.footer?.center ?? "" },
    ];
    formDialog(wrap, t("printSetup"), fields, (vals) => {
      updatePrint((next) => {
        next.orientation = String(vals.orientation) as PrintSetup["orientation"];
        next.paperSize = Number(vals.paper) || DEFAULT_PAPER;
        const mode = String(vals.scaling);
        // The three scaling modes are mutually exclusive, so each one clears the others.
        if (mode === "fit") { next.fitToPage = true; next.fitToWidth = 1; next.fitToHeight = 0; next.scale = 100; }
        else if (mode === "percent") { next.fitToPage = false; next.fitToWidth = undefined; next.fitToHeight = undefined; next.scale = Math.min(400, Math.max(10, Number(vals.scale) || 100)); }
        else { next.fitToPage = false; next.fitToWidth = undefined; next.fitToHeight = undefined; next.scale = 100; }
        next.margins = { ...MARGIN_PRESETS[String(vals.margins)]! };
        next.gridLines = !!vals.gridLines;
        next.headings = !!vals.headings;
        next.horizontalCentered = !!vals.centerH;
        next.verticalCentered = !!vals.centerV;
        const hl = String(vals.hl), hc = String(vals.hc), hr = String(vals.hr), fc = String(vals.fc);
        next.header = hl || hc || hr ? { ...(hl ? { left: hl } : {}), ...(hc ? { center: hc } : {}), ...(hr ? { right: hr } : {}) } : undefined;
        next.footer = fc ? { center: fc } : undefined;
      });
    });
  };

  /**
   * The shape gallery: pick a shape and it lands on the sheet. Every geometry the grid can draw is
   * offered, drawn as itself - a picture of a cloud needs no translating, and naming sixty shapes
   * in eight languages would buy nothing a preview does not already say. The eleven that already
   * have names keep them as the accessible label; the rest fall back to their English name.
   *
   * ODF is offered only the shapes its writer can express. The others would be saved as plain
   * rectangles, and a shape that turns into a box on save is worse than one never offered.
   */
  let shapeGallery: HTMLElement | null = null;
  const closeShapeGallery = (): void => { shapeGallery?.remove(); shapeGallery = null; };
  const GEOM_LABEL: Partial<Record<ShapeGeom, string>> = {
    rect: "shapeRect", roundRect: "shapeRoundRect", ellipse: "shapeEllipse", triangle: "shapeTriangle",
    diamond: "shapeDiamond", parallelogram: "shapeParallelogram", pentagon: "shapePentagon",
    hexagon: "shapeHexagon", star: "shapeStar", rightArrow: "shapeArrow", line: "shapeLine",
  };
  /** "leftRightArrow" -> "Left right arrow", for the shapes with no translated name of their own. */
  const geomName = (geom: ShapeGeom): string => {
    const key = GEOM_LABEL[geom];
    if (key) return t(key);
    const words = geom.replace(/([A-Z])/g, " $1").toLowerCase().trim();
    return words.charAt(0).toUpperCase() + words.slice(1);
  };
  /** What the ODF writer can put in a file: its own primitives, plus anything we can hand it as a
      polygon. A curved shape would go in as a rectangle, so it is not offered. */
  const odfCanWrite = (geom: ShapeGeom): boolean =>
    geom === "rect" || geom === "roundRect" || geom === "ellipse" || geom === "line" || POLY_GEOMS.includes(geom);
  const openShapeGallery = (anchor: HTMLElement, onPick?: (geom: ShapeGeom) => void): void => {
    if (shapeGallery) { closeShapeGallery(); return; }
    const odf = wb.kind === "ods";
    const biff = !!wb.xls;
    const pop = document.createElement("div");
    pop.className = "sheetedit-pop sheetedit-shapegallery";
    pop.setAttribute("role", "menu");
    pop.setAttribute("aria-label", t("shapeInsert"));
    for (const cat of SHAPE_GALLERY) {
      const geoms = cat.geoms.filter((g) => (!odf || odfCanWrite(g)) && (!biff || xlsCanWrite(g)));
      if (!geoms.length) continue;
      const head = document.createElement("div");
      head.className = "sheetedit-gallery-head";
      head.textContent = t(cat.label);
      pop.appendChild(head);
      const grid = document.createElement("div");
      grid.className = "sheetedit-gallery-grid";
      for (const geom of geoms) {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-gallery-item";
        b.setAttribute("role", "menuitem");
        b.innerHTML = shapeSvg({ geom, stroke: "currentColor", strokeWidth: 1, anchor: { fromCol: 1, fromRow: 1, fromColOff: 0, fromRowOff: 0, toCol: 1, toRow: 1, toColOff: 0, toRowOff: 0 } }, 22, 18);
        b.title = geomName(geom);
        b.setAttribute("aria-label", geomName(geom));
        b.addEventListener("click", () => {
          closeShapeGallery();
          if (onPick) onPick(geom);
          else insertShape(geom, toolbarHandle.colours());
        });
        grid.appendChild(b);
      }
      pop.appendChild(grid);
    }
    // A button folded into the "⋯" menu is hidden, so its own rectangle is 0x0 and the gallery
    // would open in the top-left corner of the screen. The menu row hands over its place instead.
    const handed = (anchor as HTMLElement & { openAt?: DOMRect }).openAt;
    (anchor as HTMLElement & { openAt?: DOMRect }).openAt = undefined;
    document.body.appendChild(pop);
    shapeGallery = pop;
    placePopup(pop, anchorRect(anchor, handed) ?? toolbar.getBoundingClientRect(), { floor: wrap, gap: 4, marginRight: 4 });
    (pop.querySelector("button") as HTMLElement | null)?.focus({ preventScroll: true });
    pop.addEventListener("keydown", (e) => { if (e.key === "Escape") { closeShapeGallery(); anchor.focus(); } });
    setTimeout(() => {
      const away = (e: MouseEvent): void => {
        if (shapeGallery && !shapeGallery.contains(e.target as Node)) { closeShapeGallery(); document.removeEventListener("mousedown", away); }
      };
      document.addEventListener("mousedown", away);
    });
  };

  const openLineMenu = (e: MouseEvent, axisOf: "row" | "col", line: number) => {
    const axis = axisOf;
    e.preventDefault();
    closeLineMenu();
    let base = line;
    let n = 1;
    if (sel) {
      const wholeRows = axis === "row" && sel.c1 === 1 && sel.c2 >= renderedCols && line >= sel.r1 && line <= sel.r2;
      const wholeCols = axis === "col" && sel.r1 === 1 && sel.r2 >= renderedRows && line >= sel.c1 && line <= sel.c2;
      if (wholeRows) {
        base = sel.r1;
        n = sel.r2 - sel.r1 + 1;
      } else if (wholeCols) {
        base = sel.c1;
        n = sel.c2 - sel.c1 + 1;
      }
    }
    const label = (one: string, many: string) => (n === 1 ? t(one) : t(many, { n }));
    const items: [string, LineOp][] = axis === "row"
      ? [
          [label("rowInsAbove", "rowsInsAbove"), { axis, kind: "insert", at: base, count: n }],
          [label("rowInsBelow", "rowsInsBelow"), { axis, kind: "insert", at: base + n, count: n }],
          [label("rowDelOne", "rowsDel"), { axis, kind: "delete", at: base, count: n }],
        ]
      : [
          [label("colInsBefore", "colsInsBefore"), { axis, kind: "insert", at: base, count: n }],
          [label("colInsAfter", "colsInsAfter"), { axis, kind: "insert", at: base + n, count: n }],
          [label("colDelOne", "colsDel"), { axis, kind: "delete", at: base, count: n }],
        ];
    const pop = document.createElement("div");
    pop.className = "sheetedit-pop";
    for (const [text, op] of items) {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "sheetedit-pop-item";
      b.textContent = text;
      b.addEventListener("click", () => {
        closeLineMenu();
        lineOp(op);
      });
      pop.appendChild(b);
    }
    // Outline grouping: group/ungroup the clicked span, and clear the axis when it has groups.
    if (caps.outline) {
      const sheet = wb.sheets[active];
      const axis: Axis = axisOf;
      const limit = axis === "row" ? totalRows : totalCols;
      const from = base, to = base + n - 1;
      const act = (text: string, run: () => void) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => {
          closeLineMenu();
          if (!sheet) return;
          recordSettings(() => { run(); if (wb.kind === "ods") sheet.odsDirty = true; });
          mark();
          renderGrid();
        });
        pop.appendChild(b);
      };
      const sep = document.createElement("div");
      sep.className = "sheetedit-pop-sep";
      pop.appendChild(sep);
      act(t("outlineGroup"), () => groupLines(sheet!, axis, from, to));
      if (sheet && outlineLevel(sheet, axis, base) > 0) {
        act(t("outlineUngroup"), () => ungroupLines(sheet, axis, from, to));
        const level = outlineLevel(sheet, axis, base);
        act(t("outlineCollapse"), () => setGroupCollapsed(sheet, axis, base, level, true, limit));
        act(t("outlineExpand"), () => setGroupCollapsed(sheet, axis, base, level, false, limit));
      }
      if (sheet && maxOutlineLevel(sheet, axis) > 0) act(t("outlineClear"), () => clearOutline(sheet, axis));
    }
    // Freeze panes, expressed on the axis whose header was clicked.
    if (caps.freezePanes) {
      const sheet = wb.sheets[active];
      const fr = sheet?.freeze?.rows ?? 0, fc = sheet?.freeze?.cols ?? 0;
      const sep2 = document.createElement("div");
      sep2.className = "sheetedit-pop-sep";
      pop.appendChild(sep2);
      const item = (text: string, run: () => void) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => { closeLineMenu(); run(); });
        pop.appendChild(b);
      };
      // "Freeze rows above" pins everything before the clicked line, which is what you want when
      // you right-click the first row of the body.
      if (axis === "row") item(t("freezeRowsAbove"), () => setFreeze(Math.max(0, base - 1), fc));
      else item(t("freezeColsLeft"), () => setFreeze(fr, Math.max(0, base - 1)));
      if (fr > 0 || fc > 0) item(t("unfreeze"), () => setFreeze(0, 0));
    }
    // Print: a page break at the clicked line, and repeating this run on every page.
    if (caps.printSetup) {
      const sheet = wb.sheets[active];
      const p = sheet?.printSetup;
      const sep3 = document.createElement("div");
      sep3.className = "sheetedit-pop-sep";
      pop.appendChild(sep3);
      const item = (text: string, run: () => void) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => { closeLineMenu(); run(); });
        pop.appendChild(b);
      };
      const breaks = (axisOf === "row" ? p?.rowBreaks : p?.colBreaks) ?? [];
      // A break at line 1 would start a page before the sheet begins, so it is never offered.
      if (base > 1) {
        item(breaks.includes(base) ? t("printBreakRemove") : t("printBreakAdd"), () =>
          updatePrint((next) => {
            if (axisOf === "row") next.rowBreaks = toggleBreak(next.rowBreaks, base);
            else next.colBreaks = toggleBreak(next.colBreaks, base);
          }));
      }
      const titles = axisOf === "row" ? p?.titleRows : p?.titleCols;
      const span = { from: base, to: base + n - 1 };
      const sameSpan = titles && titles.from === span.from && titles.to === span.to;
      item(sameSpan ? t("printTitlesClear") : t(axisOf === "row" ? "printTitleRows" : "printTitleCols"), () =>
        updatePrint((next) => {
          const value = sameSpan ? undefined : span;
          if (axisOf === "row") next.titleRows = value;
          else next.titleCols = value;
        }));
    }
    document.body.appendChild(pop);
    lineMenu = pop;
    pop.style.left = `${Math.round(Math.min(e.clientX, window.innerWidth - pop.offsetWidth - 8))}px`;
    pop.style.top = `${Math.round(Math.min(e.clientY, window.innerHeight - pop.offsetHeight - 8))}px`;
    const onOutside = (ev: Event) => {
      if (!pop.contains(ev.target as Node)) {
        closeLineMenu();
        document.removeEventListener("pointerdown", onOutside, true);
      }
    };
    setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
  };

  // Commit a raw value into a cell and refresh (shared by the grid and the formula bar).
  const commitValue = (r: number, c: number, raw: string) => {
    const sheet = wb.sheets[active]!;
    if (!allowCellEdit(r, c, raw.startsWith("="))) return;
    recordCells([{ r, c }], () => setCellInput(sheet, r, c, raw));
    recalc(wb);
    mark();
    // A wrap cell's new text may change its row height; a validated cell may gain/lose its
    // invalid flag; a conditional-format edit can recolour the whole range; any of these needs a
    // re-render. Otherwise just refresh displays.
    if (
      getCell(sheet, r, c)?.cellStyle?.wrap ||
      textRowHeight(getCell(sheet, r, c)) > baseRowH ||
      dvForCell(sheet, r, c) ||
      sheet.condFormats?.length ||
      spilledRows.has(r) || // a neighbour's spill has to stop at the text just typed
      spillOf(sheet, getCell(sheet, r, c), r, c)
    )
      renderGrid();
    else refreshDisplays(sheet);
    if (sheet.charts?.length) chartLayer.update(); // live-update any chart reading this cell
    fireSheetChange({ r1: r, c1: c, r2: r, c2: c });
  };

  // On-device formula assistant: the fx-bar sparkle opens a popover that turns a plain-language
  // request into a formula (via localml) and, on Insert, writes it into the active cell.
  const assistTarget = () => activeCell ?? (sel ? { r: sel.r1, c: sel.c1 } : { r: 1, c: 1 });
  formulaAssist = setupFormulaAssist({
    wrap,
    getContext: () => {
      const sheet = wb.sheets[active]!;
      const headers: { col: string; name: string }[] = [];
      for (let c = 1; c <= Math.min(sheet.maxCol, 26); c++) {
        const v = getCell(sheet, 1, c)?.value;
        if (v != null && String(v).trim()) headers.push({ col: colToLetters(c), name: String(v).slice(0, 24) });
      }
      const tgt = assistTarget();
      return { cell: `${colToLetters(tgt.c)}${tgt.r}`, headers };
    },
    onAccept: (formula) => {
      const tgt = assistTarget();
      commitValue(tgt.r, tgt.c, formula);
      renderGrid();
      fxbar.setValue(rawOf(tgt.r, tgt.c));
    },
  });

  // Sigma / function insertion: with a selected row or column run and no edit in
  // progress, write =FN(range) into the cell after the run; otherwise switch to
  // range-pick mode and insert FN(range) at the caret of the pending edit.
  const applyFn = (fn: string) => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    const cellInput = activeCell ? inputAt(key(activeCell.r, activeCell.c)) : undefined;
    const editingBar = document.activeElement === fxbar.input;
    const editingCell = !!cellInput && document.activeElement === cellInput;
    // A selected single-row/column run wins: a multi-cell selection means the user
    // is not mid-edit (shift-click keeps focus on the anchor input).
    const run = sel && (sel.r1 !== sel.r2 || sel.c1 !== sel.c2) && (sel.r1 === sel.r2 || sel.c1 === sel.c2);
    if (run && sel) {
      const ref = rangeRef(sel);
      const vertical = sel.c1 === sel.c2;
      const tr = vertical ? sel.r2 + 1 : sel.r1;
      const tc = vertical ? sel.c1 : sel.c2 + 1;
      commitValue(tr, tc, `=${fn}(${ref})`);
      renderGrid();
      skipFocusValue = false;
      focusCell(tr, tc);
      return;
    }
    const target = activeCell ?? (sel ? { r: sel.r1, c: sel.c1 } : null);
    if (!target) return;
    const editing = editingBar || editingCell;
    const editor = editingBar ? fxbar.input : (inputAt(key(target.r, target.c)) ?? fxbar.input);
    fxbar.setHint(t("pickRange"));
    pickCb = (ref) => {
      fxbar.setHint(null);
      const base = editing ? editor.value : ""; // not editing: start a fresh formula
      const empty = base.trim() === "" || base.trim() === "=";
      const insert = toLocalFormula(`${fn}(${ref})`);
      const caret = editing ? (editor.selectionStart ?? base.length) : 0;
      const next = empty ? `=${insert}` : base.slice(0, caret) + insert + base.slice(caret);
      // Focus first (its handler may reset the value), then write the pending text.
      skipFocusValue = true;
      editor.focus();
      skipFocusValue = false;
      editor.value = next;
      fxbar.setValue(next);
      const ip = inputAt(key(target.r, target.c));
      if (ip && ip !== editor) ip.value = next;
      const pos = (empty ? 1 : caret) + insert.length;
      editor.setSelectionRange(pos, pos);
      activeCell = target;
      fxbar.setRef(refName(target.r, target.c));
    };
  };

  // Clear every cell in a selection rectangle (multi-cell Delete).
  const clearRange = (range: { r1: number; c1: number; r2: number; c2: number }) => {
    const sheet = wb.sheets[active]!;
    if (!allowRangeEdit(range)) return;
    // Only existing cells matter (clearing a blank cell is a no-op), so a
    // whole-column selection over a virtualized grid stays bounded.
    const positions: { r: number; c: number }[] = [];
    for (const cell of sheet.cells.values())
      if (cell.row >= range.r1 && cell.row <= range.r2 && cell.col >= range.c1 && cell.col <= range.c2)
        positions.push({ r: cell.row, c: cell.col });
    recordCells(positions, () => {
      for (const pos of positions) setCellInput(sheet, pos.r, pos.c, "");
    });
    recalc(wb);
    mark();
    refreshDisplays(sheet);
  };
  /**
   * Move the cells of `from` by (dr, dc): everything the cells carry travels, the source is
   * emptied and whatever stood in the target is replaced, in one undoable step.
   */
  const moveRange = (from: { r1: number; c1: number; r2: number; c2: number }, dr: number, dc: number) => {
    if (!dr && !dc) return;
    const sheet = wb.sheets[active]!;
    const to = { r1: from.r1 + dr, c1: from.c1 + dc, r2: from.r2 + dr, c2: from.c2 + dc };
    if (to.r1 < 1 || to.c1 < 1 || to.r2 > totalRows || to.c2 > totalCols) return;
    if (!allowRangeEdit(from) || !allowRangeEdit(to)) return;
    const within = (range: { r1: number; c1: number; r2: number; c2: number }, r: number, c: number) =>
      r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2;
    // Only cells that exist can move or be overwritten, which keeps a whole-column move bounded.
    const moving: { r: number; c: number; fields: CellFields | null }[] = [];
    const touched = new Map<string, { r: number; c: number }>();
    const note = (r: number, c: number) => touched.set(`${r}:${c}`, { r, c });
    for (const cell of sheet.cells.values()) {
      if (within(from, cell.row, cell.col)) {
        moving.push({ r: cell.row + dr, c: cell.col + dc, fields: snapFields(cell) });
        note(cell.row, cell.col);
        note(cell.row + dr, cell.col + dc);
      } else if (within(to, cell.row, cell.col)) note(cell.row, cell.col);
    }
    if (!moving.length && !touched.size) return;
    const positions = [...touched.values()];
    recordCells(positions, () => {
      // Clear both rectangles first: the source empties, the target is replaced, and an
      // overlapping move still reads its cells from the snapshot rather than from the sheet.
      for (const pos of positions) if (within(from, pos.r, pos.c) || within(to, pos.r, pos.c)) applyFields(sheet, pos.r, pos.c, null);
      for (const m of moving) applyFields(sheet, m.r, m.c, m.fields);
    });
    recalc(wb);
    mark();
    refreshDisplays(sheet);
    setSel(to.r1, to.c1, to.r2, to.c2);
    anchor = { r: to.r1, c: to.c1 };
  };

  // Copy a multi-cell selection as TSV (a single cell keeps the native copy).
  const copyRange = (e: ClipboardEvent) => {
    if (!sel) return;
    const sheet = wb.sheets[active]!;
    if (sel.r1 === sel.r2 && sel.c1 === sel.c2) {
      // Single cell: copy its raw content, unless the user selected text inside
      // the input (then the native text copy is what they asked for).
      const tgt = e.target as HTMLElement | null;
      if (tgt instanceof HTMLInputElement && tgt.selectionStart !== tgt.selectionEnd) return;
      const cell = getCell(sheet, sel.r1, sel.c1);
      e.clipboardData?.setData("text/plain", copyText(cell));
      e.preventDefault();
      return;
    }
    e.clipboardData?.setData("text/plain", selectionTsv());
    e.preventDefault();
  };
  /** The selection as tab-separated text, clamped to the used extent so a whole column stays bounded. */
  const selectionTsv = (): string => {
    if (!sel) return "";
    const sheet = wb.sheets[active]!;
    const r2 = Math.min(sel.r2, Math.max(sel.r1, sheet.maxRow));
    const c2 = Math.min(sel.c2, Math.max(sel.c1, sheet.maxCol));
    const lines: string[] = [];
    for (let r = sel.r1; r <= r2; r++) {
      const vals: string[] = [];
      for (let c = sel.c1; c <= c2; c++) {
        const cell = getCell(sheet, r, c);
        vals.push(copyText(cell));
      }
      lines.push(vals.join("\t"));
    }
    return lines.join("\n");
  };
  /** Put text on the clipboard from a key press, where no cut/copy event of our own will fire. */
  const toClipboard = (text: string): void => {
    void navigator.clipboard?.writeText?.(text).catch(() => copyViaTextarea(text));
    if (!navigator.clipboard?.writeText) copyViaTextarea(text);
  };
  const copyViaTextarea = (text: string): void => {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.cssText = "position:fixed;opacity:0;pointer-events:none";
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand("copy"); } catch { /* nothing more to try */ }
    ta.remove();
  };
  // Paste a TSV block (e.g. an Excel range) across cells, starting at the focused one.
  const pasteTsv = (e: ClipboardEvent, r0: number, c0: number) => {
    const text = e.clipboardData?.getData("text/plain") ?? "";
    if (!text.includes("\t") && !text.includes("\n")) return; // single value: native paste
    e.preventDefault();
    pasteText(text, r0, c0);
  };
  const pasteText = (text: string, r0: number, c0: number) => {
    const sheet = wb.sheets[active]!;
    const rows = text.replace(/\r\n?/g, "\n").split("\n");
    if (rows.length && rows[rows.length - 1] === "") rows.pop(); // Excel's trailing newline
    const grid2 = rows.map((line) => line.split("\t"));
    const height = grid2.length, width = Math.max(...grid2.map((g) => g.length));
    if (!allowRangeEdit({ r1: r0, c1: c0, r2: r0 + height - 1, c2: c0 + width - 1 })) return;
    const positions: { r: number; c: number }[] = [];
    grid2.forEach((vals, i) => vals.forEach((_v, j) => positions.push({ r: r0 + i, c: c0 + j })));
    recordCells(positions, () => {
      grid2.forEach((vals, i) => vals.forEach((val, j) => setCellInput(sheet, r0 + i, c0 + j, fromTyped(val))));
    });
    recalc(wb);
    mark();
    renderGrid(); // the paste may extend the used range; rebuild
    focusCell(r0, c0);
  };

  // --- virtualized grid rendering ---------------------------------------------
  // Both axes are windowed: only the rows and columns intersecting the viewport
  // (plus an overscan) get DOM. Spacer rows/columns keep the scrollbar geometry,
  // so there is no rendering cap in either direction; the only limits left are
  // the file formats' own grid bounds. Offsets are uniform (ROW_H / COL_W) with
  // small sorted indexes of custom-sized lines, so any position is O(log n).
  let totalRows = 0;
  let totalCols = 0;
  let heightRows: number[] = [];
  let heightPrefix: number[] = [];
  let widthCols: number[] = [];
  let widthPrefix: number[] = [];
  /**
   * A scrolling viewport over the sheet. There is always the main pane; a row SPLIT adds a second
   * one below it that scrolls rows on its own while sharing the horizontal scroll. Each pane keeps
   * its own rendered window and its own cell elements, because a split can show the same row twice.
   */
  interface Pane {
    scrollEl: HTMLElement;
    tableEl: HTMLTableElement | null;
    winR1: number; winR2: number; winC1: number; winC2: number;
    inputs: Map<string, HTMLInputElement>;
    tds: Map<string, HTMLElement>;
    /** Only the top band draws the column header; the band below continues under it. */
    header: boolean;
    /** Only the left band draws the row-number column; the band right of it continues past it. */
    rowHeader: boolean;
    /** Which quadrant this is: row band 0/1 (above/below a row split), column band 0/1. */
    band: { r: 0 | 1; c: 0 | 1 };
    /** The drawn window's scrolling rows and spacers, so a scroll can patch it rather than redraw. */
    rows?: { els: Map<number, HTMLTableRowElement>; top: HTMLTableRowElement; bottom: HTMLTableRowElement; fr: number; fz: { fr: number; fc: number; headerH: number }; strip?: { top: HTMLTableRowElement; bottom: HTMLTableRowElement } };
  }
  const newPane = (scrollEl: HTMLElement, r: 0 | 1, c: 0 | 1): Pane =>
    ({ scrollEl, tableEl: null, winR1: 1, winR2: 0, winC1: 1, winC2: 0, inputs: new Map(), tds: new Map(), header: r === 0, rowHeader: c === 0, band: { r, c } });
  const mainPane: Pane = newPane(gridScroll, 0, 0);
  let panes: Pane[] = [mainPane];
  /** The pane currently being built, so the cell builders write into the right maps. */
  let cur: Pane = mainPane;

  // The extra viewports. A row split adds a band below, a column split adds a band to the right,
  // and both together give Excel's four panes. Each pane scrolls the axis its boundary cuts and
  // shares the other: panes in the same row band scroll vertically together, panes in the same
  // column band scroll horizontally together.
  const mkPane = (cls: string, r: 0 | 1, c: 0 | 1): Pane => {
    const el = document.createElement("div");
    el.className = `sheetedit-grid ${cls}`;
    el.style.display = "none";
    return newPane(el, r, c);
  };
  const splitPane = mkPane("sheetedit-grid-split", 1, 0);
  const rightPane = mkPane("sheetedit-grid-right", 0, 1);
  const rightSplitPane = mkPane("sheetedit-grid-right sheetedit-grid-split", 1, 1);
  const splitScroll = splitPane.scrollEl;
  // Two column bands side by side, each stacking its row bands.
  const gridArea = document.createElement("div");
  gridArea.className = "sheetedit-gridarea";
  const colBand0 = document.createElement("div");
  colBand0.className = "sheetedit-colband";
  const colBand1 = document.createElement("div");
  colBand1.className = "sheetedit-colband sheetedit-colband-right";
  // Take gridScroll's place in the wrap FIRST, then adopt it: assembling the other way round would
  // put the area inside a band that is inside the area.
  gridScroll.replaceWith(gridArea);
  colBand0.append(gridScroll, splitScroll);
  colBand1.append(rightPane.scrollEl, rightSplitPane.scrollEl);
  gridArea.append(colBand0, colBand1);

  let syncing = false;
  /** Mirror the axis a pane does not own onto the panes that share it. */
  const shareScroll = (from: Pane): void => {
    if (syncing) return;
    syncing = true;
    for (const p of panes) {
      if (p === from) continue;
      if (p.band.r === from.band.r) p.scrollEl.scrollTop = from.scrollEl.scrollTop;
      if (p.band.c === from.band.c) p.scrollEl.scrollLeft = from.scrollEl.scrollLeft;
    }
    syncing = false;
  };

  /** A freshly opened split has to be snapped to the rendered boundary once its rows exist. */
  let snapSplit = false;
  /** Lay the panes out for the sheet's boundary: one viewport, or two split at the boundary. */
  const layoutPanes = (sheet: Sheet): void => {
    const rows = sheet.paneSplit ? sheet.freeze?.rows ?? 0 : 0;
    const cols = sheet.paneSplit ? sheet.freeze?.cols ?? 0 : 0;
    const rowOn = rows > 0, colOn = cols > 0;
    if ((rowOn || colOn) && panes.length < 2) snapSplit = true;
    const wanted = [mainPane];
    if (colOn) wanted.push(rightPane);
    if (rowOn) wanted.push(splitPane);
    if (rowOn && colOn) wanted.push(rightSplitPane);
    panes = wanted;
    for (const p of [splitPane, rightPane, rightSplitPane]) {
      const on = wanted.includes(p);
      p.scrollEl.style.display = on ? "block" : "none";
      if (!on) { p.tableEl = null; p.scrollEl.innerHTML = ""; }
    }
    colBand1.style.display = colOn ? "flex" : "none";
    // The leading bands are exactly as big as their boundary. This runs before the lines exist, so
    // start from the layout model and correct it against the rendered ones in fitSplitSizes.
    const hh = headerH();
    const bandH = rowOn ? `0 0 ${Math.max(ROW_H * 2, hh + yOfRow(rows + 1))}px` : "";
    gridScroll.style.flex = bandH;
    rightPane.scrollEl.style.flex = bandH;
    colBand0.style.flex = colOn ? `0 0 ${Math.max(60, rnW() + xOfCol(cols + 1))}px` : "1";
  };

  /**
   * Trim the top viewport to the rendered bottom of its last row, so a split does not leave a
   * sliver of the next row showing. The declared row heights and the rendered ones differ, which is
   * exactly the gap this closes.
   */
  const fitSplitSizes = (): void => {
    const sheet = wb.sheets[active];
    const rows = sheet?.paneSplit ? sheet.freeze?.rows ?? 0 : 0;
    const cols = sheet?.paneSplit ? sheet.freeze?.cols ?? 0 : 0;
    if (panes.length < 2) return;
    const gr = gridScroll.getBoundingClientRect();
    const last = rows > 0 ? (gridScroll.querySelector(`th.rownum[data-r="${rows}"]`) as HTMLElement | null) : null;
    if (last) {
      const h = last.getBoundingClientRect().bottom - gr.top;
      if (h > ROW_H) { const v = `0 0 ${Math.round(h)}px`; gridScroll.style.flex = v; rightPane.scrollEl.style.flex = v; }
    }
    const lastC = cols > 0 ? (gridScroll.querySelector(`th.colhead[data-c="${cols}"]`) as HTMLElement | null) : null;
    if (lastC) {
      const w = lastC.getBoundingClientRect().right - gr.left;
      if (w > 40) colBand0.style.flex = `0 0 ${Math.round(w)}px`;
    }
    // Line the lower viewport up with the first row past the boundary, so it does not open showing
    // the tail of the row above. Only on creation: after that the pane scrolls where the user puts it.
    if (!snapSplit) return;
    // Only give up the snap once the reference lines were actually there to measure: an early
    // render can happen before the panes have any size, and a half-applied snap looks like a bug.
    let done = true;
    const firstBelow = rows > 0 ? (splitScroll.querySelector(`th.rownum[data-r="${rows + 1}"]`) as HTMLElement | null) : null;
    if (rows > 0 && !firstBelow) done = false;
    if (firstBelow) {
      const d = firstBelow.getBoundingClientRect().top - splitScroll.getBoundingClientRect().top;
      if (Math.abs(d) > 0.5) splitScroll.scrollTop += d;
    }
    const rel = rightPane.scrollEl;
    const firstRight = cols > 0 ? (rel.querySelector(`th.colhead[data-c="${cols + 1}"]`) as HTMLElement | null) : null;
    if (cols > 0 && !firstRight) done = false;
    if (firstRight) {
      const d = firstRight.getBoundingClientRect().left - rel.getBoundingClientRect().left;
      if (Math.abs(d) > 0.5) { rel.scrollLeft += d; rightSplitPane.scrollEl.scrollLeft = rel.scrollLeft; }
      else if (rel.clientWidth === 0) done = false;
    }
    snapSplit = !done;
  };

  let coveredSet = new Set<string>();
  let spanAtMap = new Map<string, { rs: number; cs: number }>();
  /** A merge's rectangle, by its top-left cell: what the border composition needs. */
  let mergeAtMap = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
  /** Where each merge is drawn (its first visible cell) -> the cell whose value it shows. */
  let mergeStartAt = new Map<string, { r: number; c: number }>();

  // Wrap: computed extra height (px) so a wrapped cell's text fits, measured against the
  // column width. Keyed by row for the active sheet; recomputed on render / resize / edit.
  const wrapH = new Map<number, number>();
  let measureEl: HTMLElement | null = null;
  const measureWrap = (text: string, widthPx: number, cs: CellStyle | undefined): number => {
    // Re-attach as well as create: a render clears the grid, which detaches the twin, and a
    // detached element measures as zero.
    if (!measureEl) {
      measureEl = document.createElement("div");
      measureEl.className = "sheetedit-measure";
    }
    if (!measureEl.isConnected) gridScroll.appendChild(measureEl);
    measureEl.style.width = `${widthPx}px`;
    measureEl.style.fontWeight = cs?.bold ? "700" : "";
    measureEl.style.fontStyle = cs?.italic ? "italic" : "";
    measureEl.style.fontSize = cs?.fontSize ? `${cs.fontSize}pt` : "";
    measureEl.style.fontFamily = fontStack(cs?.fontFamily);
    measureEl.textContent = text || " ";
    return measureEl.offsetHeight;
  };
  // The width one line of a cell's text wants, for the spill test below. Each measurement forces a
  // layout, so a width once measured is kept: the same label in the same font measures the same, and
  // a grid repeats its labels across rows, sheets and every re-render. Cleared when web fonts finish
  // loading, since a width taken in a fallback font would then be stale.
  const lineWidths = new Map<string, number>();
  // Removed in destroy(): the listener's scope holds the whole grid.
  const onFontsLoaded = (): void => lineWidths.clear();
  if (typeof document !== "undefined" && document.fonts?.addEventListener) {
    document.fonts.addEventListener("loadingdone", onFontsLoaded);
  }
  let measureLineEl: HTMLElement | null = null;
  const measureLine = (text: string, f: { bold?: boolean; italic?: boolean; size?: number; font?: string }): number => {
    const cacheKey = `${f.bold ? 1 : 0}${f.italic ? 1 : 0}|${f.size ?? ""}|${f.font ?? ""}|${text}`;
    const known = lineWidths.get(cacheKey);
    if (known != null) return known;
    if (!measureLineEl) {
      measureLineEl = document.createElement("div");
      measureLineEl.className = "sheetedit-measure1";
    }
    if (!measureLineEl.isConnected) gridScroll.appendChild(measureLineEl);
    measureLineEl.style.fontWeight = f.bold ? "700" : "";
    measureLineEl.style.fontStyle = f.italic ? "italic" : "";
    measureLineEl.style.fontSize = f.size ? `${f.size}pt` : "";
    measureLineEl.style.fontFamily = fontStack(f.font);
    measureLineEl.textContent = text;
    const w = measureLineEl.offsetWidth;
    // A detached twin measures 0; do not remember that. The cap keeps a huge workbook from growing it forever.
    if (w > 0) {
      if (lineWidths.size > 20_000) lineWidths.clear();
      lineWidths.set(cacheKey, w);
    }
    return w;
  };
  /** What a cell's text measures across, runs and the editor's own side padding included. */
  const measureCell = (cell: Cell): number => {
    const cs = cell.cellStyle;
    const pad = 16; // the editor's 8px each side
    if (cell.richRuns?.length)
      return pad + cell.richRuns.reduce((a, run) => a + measureLine(run.text, { bold: run.bold ?? cs?.bold, italic: run.italic ?? cs?.italic, size: run.size ?? cs?.fontSize, font: run.font ?? cs?.fontFamily }), 0);
    return pad + measureLine(shownOf(cell), { bold: cs?.bold, italic: cs?.italic, size: cs?.fontSize, font: cs?.fontFamily });
  };

  /**
   * How far a too-long text may bleed into its neighbours, in px each way, as Excel does it:
   * text spills, numbers do not, and a spill stops at the first cell that holds anything. The
   * direction follows the alignment, so a right-aligned label spills left over its own label
   * column. Without this a heading in a narrow column simply disappears at the gridline.
   */
  const SPILL_MAX_COLS = 64;
  const spillOf = (sheet: Sheet, cell: Cell | undefined, r: number, c: number): { left: number; right: number } | undefined => {
    if (!cell || cell.kind === "n" || cell.cellStyle?.wrap || cell.phonetic?.length) return undefined;
    if (spanAtMap.has(key(r, c)) || coveredSet.has(key(r, c))) return undefined;
    if (!shownOf(cell).trim()) return undefined;
    // Most text cells cannot reach their neighbour whatever the font: skip measuring those.
    const colW = effColW(sheet, c);
    const cs = cell.cellStyle;
    const largestPt = cell.richRuns?.length ? Math.max(cs?.fontSize ?? 0, ...cell.richRuns.map((run) => run.size ?? 0)) || undefined : cs?.fontSize;
    if (cannotOverflow(shownOf(cell), fontPx(largestPt), colW)) return undefined;
    const free = (dir: -1 | 1, budget: number): number => {
      let got = 0;
      for (let n = c + dir, i = 0; got < budget && n >= 1 && i < SPILL_MAX_COLS; n += dir, i++) {
        if (coveredSet.has(key(r, n)) || spanAtMap.has(key(r, n))) break;
        const nb = getCell(sheet, r, n);
        if (nb && shownOf(nb) !== "") break;
        got += effColW(sheet, n);
      }
      return Math.min(got, budget);
    };
    const align = cell.cellStyle?.align ?? "left";
    // Measuring a formatted label forces layout. A blocked label cannot spill.
    if (!hasSpillRoom(align, free)) return undefined;
    const over = measureCell(cell) - colW;
    if (over <= 0) return undefined;
    const out =
      align === "right" ? { left: free(-1, over), right: 0 }
      : align === "center" ? { left: free(-1, over / 2), right: free(1, over / 2) }
      : { left: 0, right: free(1, over) };
    return out.left > 0 || out.right > 0 ? out : undefined;
  };

  /** Rows currently showing a spill: an edit in one of them has to re-render, since a spill
      depends on whether the neighbours are empty and a display refresh would not notice. */
  const spilledRows = new Set<number>();
  /** Widen a display overlay past its own cell by what the spill allows. */
  const applySpill = (ov: HTMLElement, r: number, spill: { left: number; right: number } | undefined): void => {
    if (!spill) return;
    if (spill.left > 0) ov.style.left = `${-spill.left}px`;
    if (spill.right > 0) ov.style.right = `${-spill.right}px`;
    spilledRows.add(r);
  };

  const computeWrapHeights = (sheet: Sheet): void => {
    wrapH.clear();
    // A merged cell's text has the whole merge to wrap in, and the rows it covers already provide
    // the height, so a merge spanning rows is never grown: Excel's auto-fit skips merged cells for
    // exactly that reason. Measuring one against its top-left column alone turned an eleven-row
    // text box into a page of blank grid.
    const mergeAt = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
    for (const m of sheet.merges ?? []) mergeAt.set(key(m.r1, m.c1), m);
    for (const cell of sheet.cells.values()) {
      if (!cell.cellStyle?.wrap || cell.value === "") continue;
      if (sheet.hiddenRows?.has(cell.row) || sheet.hiddenCols?.has(cell.col)) continue;
      const merge = mergeAt.get(key(cell.row, cell.col));
      if (merge && merge.r2 > merge.r1) continue; // spans rows: those rows are the space it gets
      let width = effColW(sheet, cell.col);
      if (merge) for (let c = merge.c1 + 1; c <= merge.c2; c++) width += effColW(sheet, c);
      const h = measureWrap(shownOf(cell) ?? cell.value, width, cell.cellStyle) + 2; // gridline buffer
      if (h > (sheet.defaultRowHeight ?? ROW_H)) wrapH.set(cell.row, Math.max(wrapH.get(cell.row) ?? 0, h));
    }
    for (const [r, h] of fittedRows(sheet, sheet.defaultRowHeight ?? ROW_H)) wrapH.set(r, Math.max(wrapH.get(r) ?? 0, h));
  };

  // Effective row height / column width: a hidden line collapses to zero; otherwise the
  // file's custom size, a wrap-grown height, or the default. Drive the size index and the DOM.
  // A sheet may set its own default size for unsized lines; baseRowH/baseColW are that default
  // for the sheet on screen, and the uniform stride the virtual offsets are built on.
  let baseRowH = ROW_H;
  let baseColW = COL_W;
  const effRowH = (sheet: Sheet, r: number): number =>
    sheet.hiddenRows?.has(r) || sheet.filterHidden?.has(r)
      ? 0
      : Math.max(sheet.rowHeights?.get(r) ?? sheet.defaultRowHeight ?? ROW_H, wrapH.get(r) ?? 0);
  const effColW = (sheet: Sheet, c: number): number =>
    sheet.hiddenCols?.has(c) ? 0 : (sheet.colWidths?.get(c) ?? sheet.defaultColWidth ?? COL_W);
  const rowShown = (sheet: Sheet, r: number): boolean => !sheet.hiddenRows?.has(r) && !sheet.filterHidden?.has(r);

  const rebuildSizeIndexes = (sheet: Sheet) => {
    baseRowH = sheet.defaultRowHeight ?? ROW_H;
    baseColW = sheet.defaultColWidth ?? COL_W;
    heightRows = [...new Set([...(sheet.rowHeights?.keys() ?? []), ...(sheet.hiddenRows ?? []), ...(sheet.filterHidden ?? []), ...wrapH.keys()])].sort((a, b) => a - b);
    heightPrefix = [0];
    for (const r of heightRows) heightPrefix.push(heightPrefix[heightPrefix.length - 1]! + (effRowH(sheet, r) - baseRowH));
    widthCols = [...new Set([...(sheet.colWidths?.keys() ?? []), ...(sheet.hiddenCols ?? [])])].sort((a, b) => a - b);
    widthPrefix = [0];
    for (const c of widthCols) widthPrefix.push(widthPrefix[widthPrefix.length - 1]! + (effColW(sheet, c) - baseColW));
  };
  const sumBefore = (lines: number[], prefix: number[], i: number): number => {
    let lo = 0;
    let hi = lines.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (lines[mid]! < i) lo = mid + 1;
      else hi = mid;
    }
    return prefix[lo]!;
  };
  const yOfRow = (r: number): number => (r - 1) * baseRowH + sumBefore(heightRows, heightPrefix, r);
  const xOfCol = (c: number): number => (c - 1) * baseColW + sumBefore(widthCols, widthPrefix, c);
  const lineAt = (pos: number, total: number, ofLine: (i: number) => number): number => {
    let lo = 1;
    let hi = Math.max(1, total);
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (ofLine(mid) <= pos) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };
  const viewportH = (): number => gridScroll.clientHeight || 600; // jsdom has no layout
  const viewportW = (): number => gridScroll.clientWidth || 1200;
  /** Rendered height of the column-header row. The table has no <thead> (the header row is appended
      straight to it), and the declared row height is not the rendered one, so measure the corner cell. */
  const headerH = (): number => {
    const corner = gridScroll.querySelector("th.corner") as HTMLElement | null;
    return corner ? corner.getBoundingClientRect().height : ROW_H;
  };
  /** Row-number column width: grows with the digit count of the last row, plus the outline gutter. */
  const rnW = (): number => Math.max(44, 18 + String(totalRows).length * 8) + outlineGutterWidth(wb.sheets[active]);

  /** An anchor for a w x h box in the middle of what the sheet is showing. A new drawing put at
      the selection landed on A1 of a sheet nobody had clicked in yet, which on a long sheet is
      wherever the file happens to start rather than where the user is looking. */
  const centredAnchor = (w: number, h: number): import("./chart-model").ChartAnchor => {
    // The row numbers and the column header are sticky, so they cover the content behind them:
    // the part of the grid actually on show starts past both.
    const left = Math.max(0, gridScroll.scrollLeft + (viewportW() - rnW()) / 2 - w / 2);
    const top = Math.max(0, gridScroll.scrollTop + (viewportH() - headerH()) / 2 - h / 2);
    const at = (pos: number, total: number, of: (i: number) => number): { line: number; off: number } => {
      const line = lineAt(pos, total, of);
      return { line, off: Math.round(pos - of(line)) };
    };
    const c1 = at(left, totalCols, xOfCol), c2 = at(left + w, totalCols, xOfCol);
    const r1 = at(top, totalRows, yOfRow), r2 = at(top + h, totalRows, yOfRow);
    return {
      fromCol: c1.line, fromColOff: c1.off, fromRow: r1.line, fromRowOff: r1.off,
      toCol: c2.line, toColOff: c2.off, toRow: r2.line, toRowOff: r2.off,
    };
  };

  // Chart overlay + create/edit UI: a floating Chart.js layer glued to the cells (xlsx/ods only),
  // Chart.js lazy-loaded on the first chart.
  const chartsOn = caps.charts;
  const getSelRect = (): { r1: number; c1: number; r2: number; c2: number } =>
    sel ?? (activeCell ? { r1: activeCell.r, c1: activeCell.c, r2: activeCell.r, c2: activeCell.c } : { r1: 1, c1: 1, r2: 1, c2: 1 });
  const chartLayer = chartsOn
    ? setupChartLayer({
        wrap,
        panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
        getSheet: () => wb.sheets[active],
        getWorkbook: () => wb,
        geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
        onSelect: (c) => { if (c) chartUi.showEdit(c); else chartUi.hideEdit(); },
        onEdit: () => { mark(); },
      })
    : { refresh: () => undefined, update: () => undefined, select: () => undefined, boxRect: () => null, teardown: () => undefined };
  const imageLayer = setupImageLayer({
    wrap,
    panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
    getSheet: () => wb.sheets[active],
    geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
    editable: () => wb.kind === "xlsx" || wb.kind === "ods",
    onEdit: () => { mark(); imageLayer.refresh(); },
    onReplace: (im) => replaceImage(im),
    onDelete: imagesInsertable(wb) ? (im) => removeImage(im) : undefined,
  });
  // Replace a picture's bytes: pick a new image file, swap the data URI + stage the bytes for the
  // writer (keeping the anchor). The media part is rewritten on save.
  /**
   * Put a picture where the selection is.
   *
   * Sized to the picture's own pixels rather than to the selected range: a photo squeezed
   * into whatever cells happened to be selected is never what anyone wanted, and it can be
   * dragged from there.
   */
  /** The table the selection is inside, if any. */
  const tableAtSelection = (): import("./table-ops").TableDef | undefined => {
    const sheet = wb.sheets[active];
    if (!sheet || !sel) return undefined;
    const sheetId = sheet.cid ?? sheet.name;
    const at = { r: sel.r1, c: sel.c1 };
    return (wb.tables ?? []).find(
      (t) => t.sheet === sheetId && at.r >= t.r1 && at.r <= t.r2 && at.c >= t.c1 && at.c <= t.c2,
    );
  };

  /**
   * Make a table over the selection, or offer to remove the one already there.
   *
   * One button for both, because "create a table here" and "there is already a table here"
   * are the same gesture from the person's side, and a second button that is disabled most
   * of the time teaches nothing.
   */
  const createTableFromSelection = (): void => {
    const sheet = wb.sheets[active];
    if (!sheet || !sel) return;
    if (!allowAction("formatCells")) return;

    const existing = tableAtSelection();
    if (existing) {
      formDialog(
        wrap,
        t("tableAt", { name: existing.name }),
        [
          { key: "name", label: t("tableName"), type: "text", value: existing.name },
          { key: "remove", label: t("tableDelete"), type: "checkbox", value: "" },
        ],
        (v) => {
          if (v.remove !== "") deleteTable(wb, sheet, existing.cid);
          else if (String(v.name ?? "").trim() && v.name !== existing.name) {
            updateTable(wb, sheet, existing.cid, { name: String(v.name).trim() });
          }
          mark();
          renderGrid();
        },
      );
      return;
    }

    const box = { r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2 };
    formDialog(
      wrap,
      t("tableCreate"),
      [
        { key: "name", label: t("tableName"), type: "text", value: freeTableName(wb) },
        { key: "header", label: t("tableHeaderRow"), type: "checkbox", value: "on" },
      ],
      (v) => {
        const made = createTable(
          wb,
          sheet,
          box,
          { name: String(v.name ?? "").trim() || undefined, headerRow: v.header !== "" },
        );
        if (!made) return;
        mark();
        renderGrid();
      },
    );
  };

  const pickAndInsertImage = (): void => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.style.display = "none";
    input.addEventListener("change", async () => {
      const file = input.files?.[0];
      input.remove();
      if (!file) return;
      const picked = await pickedPicture(file);
      if (!picked) return;
      const { bytes, ext } = picked;
      const size = await imagePixelSize(bytes, picked.mime);
      const sheet = wb.sheets[active];
      const at = { r: sel?.r1 ?? 1, c: sel?.c1 ?? 1 };
      const anchor = {
        fromCol: at.c, fromRow: at.r, fromColOff: 0, fromRowOff: 0,
        toCol: at.c, toRow: at.r, toColOff: size.w, toRowOff: size.h,
      };
      const im = insertImage(wb, sheet, bytes, ext, anchor);
      if (!im) return;
      im.cid = newImageId();
      im.dirty = true;
      mark();
      imageLayer.refresh();
    });
    document.body.appendChild(input);
    input.click();
  };

  /** A picked picture's bytes, extension and type, through the host's converter when it has one. */
  const pickedPicture = async (file: File): Promise<{ bytes: Uint8Array; ext: string; mime: string } | null> => {
    if (options.convertPicture) {
      try {
        const p = await options.convertPicture(file);
        return { bytes: p.bytes, ext: (p.name.split(".").pop() || p.mime.split("/")[1] || "png").toLowerCase(), mime: p.mime };
      } catch {
        return null;
      }
    }
    const ext = (file.name.split(".").pop() || (file.type.split("/")[1] ?? "png")).toLowerCase();
    return { bytes: new Uint8Array(await file.arrayBuffer()), ext, mime: file.type || `image/${ext}` };
  };

  /** A picture's natural size, so it goes in at its own proportions. */
  const imagePixelSize = (bytes: Uint8Array, mime: string): Promise<{ w: number; h: number }> =>
    new Promise((resolve) => {
      const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }));
      const probe = new Image();
      probe.onload = () => {
        URL.revokeObjectURL(url);
        // Capped so a photograph does not arrive covering the whole sheet.
        const scale = Math.min(1, 320 / Math.max(1, probe.naturalWidth));
        resolve({ w: Math.round(probe.naturalWidth * scale) || 160, h: Math.round(probe.naturalHeight * scale) || 120 });
      };
      probe.onerror = () => {
        URL.revokeObjectURL(url);
        resolve({ w: 160, h: 120 });
      };
      probe.src = url;
    });

  const removeImage = (im: import("./model").SheetImage): void => {
    if (!deleteImage(wb, wb.sheets[active], im)) return;
    mark();
    imageLayer.refresh();
  };

  const replaceImage = (im: import("./model").SheetImage): void => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.style.display = "none";
    input.addEventListener("change", async () => {
      const file = input.files?.[0];
      input.remove();
      if (!file) return;
      const picked = await pickedPicture(file);
      if (!picked) return;
      const { bytes, ext } = picked;
      const mime = picked.mime;
      let bin = "";
      for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
      im.replaceBytes = bytes;
      im.replaceExt = ext;
      im.dataUri = `data:${mime};base64,${btoa(bin)}`;
      im.dirty = true;
      mark();
      imageLayer.refresh();
    });
    document.body.appendChild(input);
    input.click();
  };
  const shapeLayer = setupShapeLayer({
    wrap,
    panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
    getSheet: () => wb.sheets[active],
    geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
    editable: () => wb.kind === "xlsx" || wb.kind === "ods",
    onEdit: () => { mark(); shapeLayer.refresh(); shapeBar?.refresh(); },
    onSelect: (sh) => {
      // A picked-up shape is what the user is working on now: leave the cell, which commits its
      // text as any other blur does and lets a phone put its keyboard away.
      if (sh) {
        endEditing();
        const ae = document.activeElement;
        if (ae instanceof HTMLElement && wrap.contains(ae) && ae.matches("input, textarea")) ae.blur();
      }
      shapeBar?.refresh();
    },
    onDelete: (sh) => deleteShape(sh),
    runMacro: wb.vba ? (name) => runControlMacro(name) : undefined,
    rotateTitle: t("shapeRotate"),
    macroTitle: t("ctrlMacroRun"),
  });
  // The bar that edits the selected shape. It replaces the old double-click dialog, so every
  // property has one home rather than two that drift apart.
  const shapeBar = (wb.kind === "xlsx" || wb.kind === "ods")
    ? setupShapeBar({
        wrap,
        bounds: () => gridScroll.getBoundingClientRect(),
        shapeRect: () => shapeLayer.selectedRect(),
        shape: () => shapeLayer.selected(),
        onChange: () => { mark(); shapeLayer.refresh(); shapeBar?.refresh(); },
        // Re-cut the selected shape. The file's own preset name has to go with it, or the writer
        // would round-trip the shape it used to be.
        swapGeometry: (btn) => openShapeGallery(btn, (geom) => {
          const sh = shapeLayer.selected();
          if (!sh) return;
          sh.geom = geom;
          sh.preset = undefined;
          sh.dirty = true;
          sh.styleDirty = true;
          mark();
          shapeLayer.refresh();
          shapeBar?.refresh();
        }),
        editText: (btn) => {
          const sh = shapeLayer.selected();
          if (!sh) return;
          promptText(btn, t("shapeTextEdit"), sh.text ?? "", (text) => {
            sh.text = text.trim() || undefined;
            sh.dirty = true;
            sh.styleDirty = true;
            mark();
            shapeLayer.refresh();
            shapeBar?.refresh();
          });
        },
        // ODF stacking is document order too, but its shapes are patched in place rather than
        // re-ordered, so the control is offered only where it is actually persisted.
        reorder: wb.kind === "xlsx"
          ? (to) => {
              const sheet = wb.sheets[active];
              const sh = shapeLayer.selected();
              if (!sheet || !sh || !reorderXlsxShape(wb, sheet, sh, to)) return;
              const list = sheet.shapes ?? [];
              const at = list.indexOf(sh);
              if (at >= 0) { list.splice(at, 1); if (to === "front") list.push(sh); else list.unshift(sh); }
              mark();
              shapeLayer.refresh();
              shapeBar?.refresh();
            }
          : undefined,
      })
    : null;

  // Remove a shape: drop it from the model, and (for a saved shape) stage the drawing edit.
  const deleteShape = (sh: import("./model").SheetShape): void => {
    const sheet = wb.sheets[active]!;
    const arr = sheet.shapes;
    const i = arr?.indexOf(sh) ?? -1;
    if (!arr || i < 0) return;
    arr.splice(i, 1);
    if (!arr.length) sheet.shapes = undefined;
    if (wb.kind === "xlsx" && sh.drawingPath != null && sh.anchorIndex != null) deleteXlsxShape(wb, sheet, sh);
    else if (wb.kind === "ods" && sh.odsShapeEl) sh.odsShapeEl.parentNode?.removeChild(sh.odsShapeEl);
    mark(); shapeLayer.refresh();
  };
  const slicerLayer = setupSlicerLayer({
    wrap,
    panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
    getSheet: () => wb.sheets[active],
    getWorkbook: () => wb,
    geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
    onChange: (sl) => { applySlicer(sl); mark(); slicerLayer.refresh(); },
  });
  /** "$D$1:$D$3" (optionally sheet-qualified) -> a 1-based inclusive range. */
  const parseRangeRefLocal = (ref: string): { r1: number; c1: number; r2: number; c2: number } | null => {
    const body = (ref.includes("!") ? ref.slice(ref.lastIndexOf("!") + 1) : ref).replace(/\$/g, "");
    const [a, b] = body.split(":");
    const p1 = parseA1Ref(a ?? "");
    const p2 = b ? parseA1Ref(b) : p1;
    if (!p1 || !p2) return null;
    return { r1: Math.min(p1.row, p2.row), c1: Math.min(p1.col, p2.col), r2: Math.max(p1.row, p2.row), c2: Math.max(p1.col, p2.col) };
  };

  /** The values a list control draws from. Shared by the control layer and by VBA's OLEObjects.
      An ActiveX listFillRange is usually a DEFINED NAME rather than a reference, which is what the
      real files use, so the name is resolved before the reference is parsed. */
  const controlItemRowsFor = (ctl: SheetControl): string[][] => {
    const raw = ctl.sourceRange
      ? wb.definedNames?.get(ctl.sourceRange) ?? wb.definedNames?.get(ctl.sourceRange.toUpperCase()) ?? ctl.sourceRange
      : undefined;
    // A named range may name another sheet; its own sheet is where the items live.
    const named = raw?.includes("!") ? raw.split("!") : undefined;
    const sheet = named ? wb.sheets.find((s) => s.name === named[0]!.replace(/^'|'$/g, "")) ?? wb.sheets[active] : wb.sheets[active];
    const rng = raw ? parseRangeRefLocal(named ? named[1]! : raw) : null;
    if (!sheet || !rng) return [];
    const rows: string[][] = [];
    for (let r = rng.r1; r <= rng.r2; r++) {
      const row: string[] = [];
      for (let c = rng.c1; c <= rng.c2; c++) row.push(displayValue(sheet, r, c));
      rows.push(row);
    }
    return rows;
  };
  /** One item per row, which is what a single-column control lists. */
  const controlItemsFor = (ctl: SheetControl): string[] => controlItemRowsFor(ctl).flat();

  /** A macro changed an ActiveX control's own state: persist it into the control's binary. The
      linked cell is written by the object model, so it is already in the run's undo step. */
  const persistControlState = (sheetIndex: number, ctl: SheetControl): void => {
    if (!ctl.activeX || !ctl.activeXBinPath || ctl.activeXValue === undefined) return;
    const bin = wb.files[ctl.activeXBinPath];
    const next = bin ? setActiveXValue(bin, ctl.activeXValue) : undefined;
    if (next) wb.files[ctl.activeXBinPath] = next;
    if (sheetIndex === active) controlLayer.refresh();
  };

  /**
   * Persist a change to a control INSIDE a container, into the container's own storage.
   *
   * A refusal leaves the file alone: the writer will not touch a storage it could not read back,
   * so the grid is re-rendered from the model, which puts the control back as the file has it.
   */
  const writeContainerChild = (ctl: SheetControl, siteIndex: number, value: string): void => {
    const bin = ctl.activeXBinPath ? wb.files[ctl.activeXBinPath] : undefined;
    const out = bin ? setContainerChildValue(bin, siteIndex, value) : undefined;
    if (!out || !ctl.activeXBinPath) { controlLayer.refresh(); return; }
    wb.files[ctl.activeXBinPath] = out;
    ctl.dirty = true;
    mark();
  };

  /**
   * Whether this control's caption can actually be rewritten, asked by re-writing the caption it
   * already has: the writer refuses any stream it would not vouch for, so a successful no-op write
   * is exactly the test. Offering an edit that cannot be saved would be worse than offering none.
   */
  const captionWritable = (ctl: SheetControl): boolean => {
    if (!ctl.activeX || !ctl.activeXBinPath) return false; // a form control's text is in the drawing
    const bin = wb.files[ctl.activeXBinPath];
    return !!bin && !!setActiveXText(bin, "caption", ctl.label ?? "x");
  };

  /**
   * Rename a control: set the caption it shows, and write it into the control's own binary.
   *
   * An ActiveX control states its caption in its persisted stream, so this is a real format write
   * and can fail - the writer refuses a stream it would not vouch for, and a control that carries
   * no caption property yet has its blocks rebuilt to add one. A refusal leaves the file alone and
   * says so rather than showing a caption the file does not have.
   */
  const editControlCaption = (ctl: SheetControl): void => {
    const current = ctl.label ?? "";
    formDialog(wrap, t("ctrlCaptionEdit"), [
      { key: "caption", label: t("ctrlCaption"), type: "text", value: current },
    ], (vals) => {
      const next = String(vals.caption ?? "").trim();
      if (next === current) return;
      const bin = ctl.activeXBinPath ? wb.files[ctl.activeXBinPath] : undefined;
      const out = bin ? setActiveXText(bin, "caption", next) : undefined;
      // The affordance is only offered where a write is known to succeed (see captionWritable),
      // so a refusal here means the stream changed under us: leave the file exactly as it was.
      if (!out || !ctl.activeXBinPath) return;
      wb.files[ctl.activeXBinPath] = out;
      ctl.label = next;
      ctl.dirty = true;
      mark();
      controlLayer.refresh();
    });
  };

  // Form controls. A control exists to drive its linked cell, so a change writes there and
  // recalculates, exactly as it would in Excel.
  // Only xlsx models controls this way; ODF keeps them in office:forms, which is preserved rather
  // than rendered, so the layer is not built at all for other formats.
  const controlLayer = setupControlLayer({
    wrap,
    panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
    getSheet: () => wb.sheets[active],
    geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
    inertTitle: t("ctrlMacroInert"),
    macroTitle: t("ctrlMacroRun"),
    activeXTitle: t("ctrlActiveX"),
    runMacro: (name) => runControlMacro(name),
    // Only xlsx writes controls back, so only there is dragging one offered.
    editable: () => wb.kind === "xlsx",
    onPlace: (ctl) => {
      const sheet = wb.sheets[active];
      if (!sheet) return;
      updateXlsxControlLinks(wb, ctl, sheet);
      mark();
      renderGrid();
    },
    itemsFor: (ctl) => controlItemsFor(ctl),
    itemRowsFor: (ctl) => controlItemRowsFor(ctl),
    // Only xlsx writes controls back, and only an ActiveX control keeps its caption where we can
    // rewrite it; a form control's text lives in the sheet's drawing, which is another job.
    onEditCaption: wb.kind === "xlsx" ? (ctl) => editControlCaption(ctl) : undefined,
    // A control inside a Frame keeps its state in the container's storage, so the write goes
    // there. Offered only where the storage came back writable, tested the same way a caption is.
    onContainerChild: wb.kind === "xlsx" ? (ctl, siteIndex, value) => writeContainerChild(ctl, siteIndex, value) : undefined,
    canEditCaption: (ctl) => captionWritable(ctl),
    editCaptionTitle: t("ctrlCaptionEdit"),
    onChange: (changed) => {
      const sheet = wb.sheets[active];
      // An ActiveX control keeps its own state in a persisted binary, so the change goes there as
      // well as to any linked cell. A part whose layout was not understood is left alone.
      for (const ctl of changed) {
        if (!ctl.activeX || !ctl.activeXBinPath || ctl.activeXValue === undefined) continue;
        const bin = wb.files[ctl.activeXBinPath];
        const next = bin ? setActiveXValue(bin, ctl.activeXValue) : undefined;
        if (next) wb.files[ctl.activeXBinPath] = next;
      }
      // A control with no linked cell still remembers its own state; there is just nowhere to put
      // it. A radio that cleared its group brings the rest along, in one undo step.
      const writes = changed.flatMap((ctl) => {
        const at = ctl.linkedCell ? parseA1Ref(ctl.linkedCell.replace(/\$/g, "").split("!").pop() ?? "") : null;
        if (!at) return [];
        // An ActiveX list writes the chosen TEXT to its linked cell where a form control writes the
        // 1-based index, which is the difference between the two families that actually shows.
        const value = ctl.kind === "checkbox" || ctl.kind === "radio"
          ? (ctl.checked ? "TRUE" : "FALSE")
          : ctl.kind === "dropdown" || ctl.kind === "list"
            ? (ctl.activeX ? ctl.activeXValue ?? "" : String(ctl.selected ?? 0))
            : String(ctl.value ?? 0);
        return [{ r: at.row, c: at.col, value }];
      });
      if (sheet && writes.length) {
        recordCells(writes.map((w) => ({ r: w.r, c: w.c })), () => {
          for (const w of writes) setCellInput(sheet, w.r, w.c, w.value);
        });
        recalc(wb);
      }
      mark();
      renderGrid();
    },
  });

  // --- the workbook's own event macros -----------------------------------------
  // Excel runs Workbook_Open and Worksheet_Change by itself. sheetedit does not, unless the user
  // turns it on: a workbook that runs code the moment it opens is exactly what Excel's own
  // "enable content" bar exists for. The consent lasts for this session and is never persisted.
  let eventsEnabled = false;
  let inEvent = false;

  /** Run one event handler, if there is one and the user allowed it. */
  const fireEvent = (handler: { module: string; source: string; proc: string } | undefined, target?: { sheetIndex: number; rect: { r1: number; c1: number; r2: number; c2: number } }): void => {
    if (!eventsEnabled || !handler || inEvent) return;
    // A Worksheet_Change handler that writes a cell would otherwise fire itself, for ever.
    inEvent = true;
    try {
      const res = runWorkbookMacro(wb, handler.source, handler.module, handler.proc, {
        activeSheet: active,
        selection: sel ? { r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c2 } : undefined,
        activeCell: activeCell ?? undefined,
        fileName: options.fileName,
        ...(target ? { eventTarget: target } : {}),
      });
      if (!res.ok) { showNotice(`${t("vbaEventFailed")} ${res.error?.message ?? ""}`); return; }
      if (res.undo && res.redo) {
        history.push({ sheet: active, cells: [], undoExtra: res.undo, redoExtra: res.redo });
        recalc(wb);
        mark();
        renderGrid();
      }
      if (res.messages.length) showNotice(res.messages.join(" | "));
    } finally {
      inEvent = false;
    }
  };

  /** Worksheet_Change, with the cells that changed as its Target. */
  const fireSheetChange = (rect: { r1: number; c1: number; r2: number; c2: number }): void => {
    if (!eventsEnabled || inEvent) return;
    fireEvent(findSheetHandler(wb, active, "Worksheet_Change"), { sheetIndex: active, rect });
  };

  /**
   * Run the macro a control names. Excel qualifies the name with its module when it needs to; the
   * VML usually carries the bare Sub name, so the module that declares it is looked up here.
   */
  const runControlMacro = (name: string): void => {
    const bare = name.replace(/^.*[!.]/, "");
    const mod = wb.vba?.modules.find((m) => runnableSubs(m.source).some((s) => s.toLowerCase() === bare.toLowerCase()));
    if (!mod) { showNotice(`${t("ctrlMacroMissing")} ${name}`); return; }
    const proc = runnableSubs(mod.source).find((s) => s.toLowerCase() === bare.toLowerCase())!;
    showNotice(runMacro(mod.source, mod.name, proc).text);
  };

  /** Add a control at the selection, linked to the cell below it by default. */
  const insertControl = (kind: SheetControl["kind"]): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    // Where the user is looking, in order of how clearly they asked for it. With no selection at
    // all, drop it clear of the used range: defaulting to A1 lands it on top of the header row,
    // which is the one place a control is guaranteed to be in the way.
    const at = activeCell ?? (sel ? { r: sel.r1, c: sel.c1 } : { r: 1, c: Math.max(1, sheet.maxCol + 2) });
    const created = createXlsxControl(wb, sheet, {
      kind,
      label: kind === "checkbox" || kind === "button" ? t("ctrlNewLabel") : undefined,
      // Default to the cell just right of the control, which is where a reader looks for its value.
      linkedCell: defaultLink(at.r, at.c + 3),
      sourceRange: kind === "dropdown" ? undefined : undefined,
      at: placementFor(at.r, at.c),
    });
    if (!created) return;
    mark();
    renderGrid();
    openControlDialog(created);
  };

  /** Edit a control's label, linked cell and item source, or delete it. */
  const openControlDialog = (ctl: SheetControl): void => {
    const fields: FormField[] = [
      { key: "note", label: t("ctrlNote"), type: "note" },
      { key: "label", label: t("ctrlLabel"), type: "text", value: ctl.label ?? "" },
      { key: "link", label: t("ctrlLinkedCell"), type: "text", value: (ctl.linkedCell ?? "").replace(/\$/g, "") },
    ];
    if (ctl.kind === "dropdown" || ctl.kind === "list")
      fields.push({ key: "range", label: t("ctrlSourceRange"), type: "text", value: (ctl.sourceRange ?? "").replace(/\$/g, "") });
    // Only offered when the workbook has macros to offer, and only the Subs that can run alone.
    const macros = (wb.vba?.modules ?? []).flatMap((m) => runnableSubs(m.source));
    if (macros.length || ctl.macro) {
      const options = [{ value: "", label: t("ctrlMacroNone") }, ...macros.map((m) => ({ value: m, label: m }))];
      // A macro the workbook no longer has still shows, so assigning it away is possible.
      if (ctl.macro && !macros.includes(ctl.macro)) options.push({ value: ctl.macro, label: ctl.macro });
      fields.push({ key: "macro", label: t("ctrlMacro"), type: "select", options, value: ctl.macro ?? "" });
    }
    fields.push({ key: "remove", label: t("ctrlDelete"), type: "checkbox", value: false });
    formDialog(wrap, t("ctrlEdit"), fields, (vals) => {
      const sheet = wb.sheets[active];
      if (!sheet) return;
      if (vals.remove) {
        deleteXlsxControl(wb, sheet, ctl);
        mark();
        renderGrid();
        return;
      }
      const link = String(vals.link).trim();
      const range = vals.range == null ? "" : String(vals.range).trim();
      // A reference that does not parse is rejected rather than written as nonsense.
      if (link && !absoluteRef(link)) { showNotice(t("ctrlBadRef")); return; }
      if (range && !absoluteRange(range)) { showNotice(t("ctrlBadRef")); return; }
      ctl.label = String(vals.label).trim() || undefined;
      ctl.linkedCell = link ? absoluteRef(link) : undefined;
      if (vals.range != null) ctl.sourceRange = range ? absoluteRange(range) : undefined;
      if (vals.macro != null) ctl.macro = String(vals.macro) || undefined;
      updateXlsxControlLinks(wb, ctl, sheet);
      mark();
      renderGrid();
    });
  };

  // The row-outline gutter, left of the row numbers.
  const outlineLayer = setupOutlineLayer({
    wrap,
    gridScroll,
    getSheet: () => wb.sheets[active],
    geom: () => {
      const hh = headerH();
      return {
        headerH: hh,
        totalRows,
        rowRect: (r: number) => {
          const th = gridScroll.querySelector(`th.rownum[data-r="${r}"]`) as HTMLElement | null;
          if (!th) return null;
          const gr = gridScroll.getBoundingClientRect();
          const rc = th.getBoundingClientRect();
          return { top: rc.top - gr.top + gridScroll.scrollTop - hh, height: rc.height };
        },
      };
    },
    onToggle: (level, line, collapse) => {
      const sheet = wb.sheets[active];
      if (!sheet) return;
      recordSettings(() => {
        setGroupCollapsed(sheet, "row", line, level, collapse, totalRows);
        if (wb.kind === "ods") sheet.odsDirty = true;
      });
      mark(); renderGrid();
    },
    onLevel: (level) => {
      const sheet = wb.sheets[active];
      if (!sheet) return;
      recordSettings(() => {
        showOutlineLevel(sheet, "row", level, totalRows);
        if (wb.kind === "ods") sheet.odsDirty = true;
      });
      mark(); renderGrid();
    },
  });
  // The frozen / split boundary bars: drag to move, double-click to remove. Every measurement comes
  // off the rendered headers, since the declared line sizes and the rendered ones differ.
  const paneDividers = setupPaneDividers({
    wrap,
    panes: () => panes.map((p) => p.scrollEl),
    getSheet: () => wb.sheets[active],
    geom: () => {
      const headEl = (sel: string): HTMLElement | null => wrap.querySelector(sel) as HTMLElement | null;
      const nearest = (sel: string, attr: string, coord: (r: DOMRect) => number, size: (r: DOMRect) => number, client: number): number => {
        let best = 0, bestD = Infinity;
        for (const el of Array.from(wrap.querySelectorAll(sel)) as HTMLElement[]) {
          const line = Number(el.dataset[attr] ?? "0");
          if (!line) continue;
          const r = el.getBoundingClientRect();
          for (const [edge, n] of [[coord(r), line - 1], [coord(r) + size(r), line]] as const) {
            const d = Math.abs(edge - client);
            if (d < bestD) { bestD = d; best = n; }
          }
        }
        return best;
      };
      return {
        // A row split's boundary is the seam between the two containers; a freeze's is the top edge
        // of the first row below it, or the bottom edge of the last row above when that is offscreen.
        rowBoundaryY: (rows: number) => {
          if (panes.includes(splitPane)) return splitScroll.getBoundingClientRect().top;
          const below = headEl(`th.rownum[data-r="${rows + 1}"]`);
          if (below) return below.getBoundingClientRect().top;
          const above = headEl(`th.rownum[data-r="${rows}"]`);
          return above ? above.getBoundingClientRect().bottom : null;
        },
        colBoundaryX: (cols: number) => {
          if (panes.includes(rightPane)) return rightPane.scrollEl.getBoundingClientRect().left;
          const after = headEl(`th.colhead[data-c="${cols + 1}"]`);
          if (after) return after.getBoundingClientRect().left;
          const before = headEl(`th.colhead[data-c="${cols}"]`);
          return before ? before.getBoundingClientRect().right : null;
        },
        bodyTop: () => {
          const r1 = headEl('th.rownum[data-r="1"]');
          return r1 ? r1.getBoundingClientRect().top : gridScroll.getBoundingClientRect().top;
        },
        nearestRow: (clientY: number) => nearest("th.rownum", "r", (r) => r.top, (r) => r.height, clientY),
        nearestCol: (clientX: number) => nearest("th.colhead", "c", (r) => r.left, (r) => r.width, clientX),
      };
    },
    onMove: (rows, cols) => setFreeze(rows, cols, wb.sheets[active]?.paneSplit),
  });
  const timelineLayer = setupTimelineLayer({
    wrap,
    panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
    getSheet: () => wb.sheets[active],
    geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
    onChange: (tl) => { applyTimeline(tl); mark(); timelineLayer.refresh(); },
  });
  const pivotLayer = setupPivotLayer({
    wrap,
    panes: () => panes.map((p) => ({ el: p.scrollEl, header: p.header, rowHeader: p.rowHeader })),
    getSheet: () => wb.sheets[active],
    geom: () => ({ xOfCol, yOfRow, colAt: (px) => lineAt(px, totalCols, xOfCol), rowAt: (px) => lineAt(px, totalRows, yOfRow), rnW: rnW(), headerH: headerH() }),
    label: (name) => t("pivotTag", { name }),
    onTag: (pivot, x, y) => openPivotMenu(pivot, x, y),
  });
  const chartUi = chartsOn
    ? setupChartUi({
        wrap,
        gridScroll,
        getWorkbook: () => wb,
        activeSheetName: () => wb.sheets[active]?.name ?? "Sheet1",
        onCreate: (m) => { (wb.sheets[active].charts ??= []).push(m); mark(); chartLayer.refresh(); },
        onDelete: (m) => { const cs = wb.sheets[active]?.charts; const i = cs?.indexOf(m) ?? -1; if (cs && i >= 0) cs.splice(i, 1); mark(); chartLayer.refresh(); },
        onChange: () => { mark(); chartLayer.refresh(); },
        boxRect: (id) => chartLayer.boxRect(id),
      })
    : { openInsert: () => undefined, showEdit: () => undefined, hideEdit: () => undefined, teardown: () => undefined };
  if (chartsOn) {
    const CHART_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 2v12h12"/><rect x="4" y="8" width="2.2" height="4"/><rect x="8" y="5" width="2.2" height="7"/><rect x="12" y="9" width="2.2" height="3"/></svg>`;
    trailingIcons.push(tbIcon(CHART_ICON, t("chartInsert"), () => chartUi.openInsert(getSelRect())));
  }
  if (tablesAuthorable(wb)) {
    const TABLE_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="3" width="12" height="10" rx="1"/><path d="M2 6.5h12M6 6.5V13M10 6.5V13"/></svg>`;
    trailingIcons.push(tbIcon(TABLE_ICON, t("tableCreate"), () => createTableFromSelection()));
  }
  if (imagesInsertable(wb)) {
    const IMAGE_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="3" width="12" height="10" rx="1"/><circle cx="5.75" cy="6.5" r="1.15"/><path d="M2.5 12l3.5-3.5 2.5 2.5L11 8l2.5 2.5"/></svg>`;
    trailingIcons.push(tbIcon(IMAGE_ICON, t("imageInsert"), () => pickAndInsertImage()));
  }
  // Authoring controls, each advertised only when the open format supports it (see capabilities.ts).
  if (caps.autofilter) {
    const FILTER_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 3h12l-4.5 5.5V13l-3 1.5V8.5z"/></svg>`;
    trailingIcons.push(tbIcon(FILTER_ICON, t("filterToggle"), () => toggleAutoFilter()));
  }
  if (caps.pivots) {
    const PIVOT_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="2" width="12" height="12" rx="1"/><path d="M2 6h12M6 6v8M6 6V2"/><path d="M9 9.5l2 2M11 9.5l-2 2"/></svg>`;
    trailingIcons.push(tbIcon(PIVOT_ICON, t("pivotInsert"), () => openPivotDialog()));
  }
  // A table slicer needs xlsx parts, so it rides on the same capability as pivots.
  if (caps.pivots && wb.kind === "xlsx") {
    const SLICER_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="2" width="10" height="12" rx="1.5"/><rect x="5" y="5" width="6" height="2.2" rx="0.6"/><rect x="5" y="9" width="6" height="2.2" rx="0.6"/></svg>`;
    trailingIcons.push(tbIcon(SLICER_ICON, t("slicerInsert"), () => addTableSlicer()));
  }
  if (caps.freezePanes) {
    const FREEZE_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="2" width="12" height="12" rx="1"/><path d="M2 6h12M6 2v12"/></svg>`;
    // A small menu, like Excel's: freeze at the cursor, or just the top row / first column.
    const freezeBtn: HTMLButtonElement = tbIcon(FREEZE_ICON, t("freezePanes"), () => {
      closeLineMenu();
      const sheet = wb.sheets[active];
      const cur = sel ? { r: sel.r1, c: sel.c1 } : { r: 1, c: 1 };
      const pop = document.createElement("div");
      pop.className = "sheetedit-pop";
      const item = (text: string, rows: number, cols: number, asSplit?: boolean) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => { closeLineMenu(); setFreeze(rows, cols, asSplit); });
        pop.appendChild(b);
      };
      // "Freeze at this cell" pins everything above and left of the selection, as Excel does.
      item(t("freezeHere"), Math.max(0, cur.r - 1), Math.max(0, cur.c - 1));
      item(t("freezeTopRow"), 1, 0);
      item(t("freezeFirstCol"), 0, 1);
      // A split is the same boundary, but draggable and recorded as such where the format allows.
      item(t("splitHere"), Math.max(0, cur.r - 1), Math.max(0, cur.c - 1), true);
      if ((sheet?.freeze?.rows ?? 0) > 0 || (sheet?.freeze?.cols ?? 0) > 0) item(t("unfreeze"), 0, 0);
      document.body.appendChild(pop);
      lineMenu = pop;
      const r = freezeBtn.getBoundingClientRect();
      pop.style.left = `${Math.round(Math.min(r.left, window.innerWidth - pop.offsetWidth - 8))}px`;
      pop.style.top = `${Math.round(r.bottom + 4)}px`;
      const onOutside = (ev: Event) => {
        if (!pop.contains(ev.target as Node)) { closeLineMenu(); document.removeEventListener("pointerdown", onOutside, true); }
      };
      setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
    });
    trailingIcons.push(freezeBtn);
  }
  // Macros: shown when the workbook actually has some, so the button is never a dead end.
  if (wb.vba?.modules.length) {
    const VBA_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m5.5 5.5-3 2.5 3 2.5M10.5 5.5l3 2.5-3 2.5"/></svg>`;
    trailingIcons.push(tbIcon(VBA_ICON, t("vbaTitle"), () => openMacroViewer()));
  }
  if (caps.formControls) {
    const CTRL_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="3" width="5" height="5" rx="1"/><path d="m3.2 5.5 1.1 1.1 1.6-2"/><rect x="9" y="3" width="5" height="5" rx="1"/><path d="m10.2 5 1.3 1.3L12.8 5"/><path d="M2 11.5h12"/></svg>`;
    const ctrlBtn: HTMLButtonElement = tbIcon(CTRL_ICON, t("ctrlInsert"), () => {
      closeLineMenu();
      const pop = document.createElement("div");
      pop.className = "sheetedit-pop";
      const item = (text: string, run: () => void) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => { closeLineMenu(); run(); });
        pop.appendChild(b);
      };
      item(t("ctrlAddCheckbox"), () => insertControl("checkbox"));
      item(t("ctrlAddDropdown"), () => insertControl("dropdown"));
      item(t("ctrlAddSpinner"), () => insertControl("spin"));
      const existing = wb.sheets[active]?.controls ?? [];
      if (existing.length) {
        const sep = document.createElement("div");
        sep.className = "sheetedit-pop-sep";
        pop.appendChild(sep);
        for (const ctl of existing) item(`${t("ctrlEdit")}: ${ctl.label ?? ctl.name}`, () => openControlDialog(ctl));
      }
      document.body.appendChild(pop);
      lineMenu = pop;
      const r = ctrlBtn.getBoundingClientRect();
      pop.style.left = `${Math.round(Math.min(r.left, window.innerWidth - pop.offsetWidth - 8))}px`;
      pop.style.top = `${Math.round(r.bottom + 4)}px`;
      const onOutside = (ev: Event) => {
        if (!pop.contains(ev.target as Node)) { closeLineMenu(); document.removeEventListener("pointerdown", onOutside, true); }
      };
      setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
    });
    trailingIcons.push(ctrlBtn);
  }
  if (caps.themes) {
    const THEME_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="8" cy="8" r="6"/><path d="M8 2a6 6 0 0 0 0 12 3 3 0 0 0 0-6 3 3 0 0 1 0-6z"/></svg>`;
    trailingIcons.push(tbIcon(THEME_ICON, t("themeTitle"), () => openThemeDialog()));
  }
  if (caps.printSetup) {
    const PRINT_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4.5 6.5V2.5h7v4"/><rect x="2" y="6.5" width="12" height="5" rx="1"/><path d="M4.5 10h7v3.5h-7z"/></svg>`;
    const printBtn: HTMLButtonElement = tbIcon(PRINT_ICON, t("printSetup"), () => {
      closeLineMenu();
      const p = wb.sheets[active]?.printSetup;
      const pop = document.createElement("div");
      pop.className = "sheetedit-pop";
      const item = (text: string, run: () => void) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => { closeLineMenu(); run(); });
        pop.appendChild(b);
      };
      item(t("printNow"), () => openPrintScopeDialog());
      item(t("printSetup"), () => openPrintDialog());
      const sep = document.createElement("div");
      sep.className = "sheetedit-pop-sep";
      pop.appendChild(sep);
      // The print area comes from the selection, so it is only offered when there is one.
      if (sel) item(t("printAreaSet"), () => updatePrint((next) => { next.printArea = [{ ...sel! }]; }));
      if (p?.printArea?.length) item(t("printAreaClear"), () => updatePrint((next) => { next.printArea = undefined; }));
      if (p?.rowBreaks?.length || p?.colBreaks?.length)
        item(t("printBreaksClear"), () => updatePrint((next) => { next.rowBreaks = undefined; next.colBreaks = undefined; }));
      document.body.appendChild(pop);
      lineMenu = pop;
      const r = printBtn.getBoundingClientRect();
      pop.style.left = `${Math.round(Math.min(r.left, window.innerWidth - pop.offsetWidth - 8))}px`;
      pop.style.top = `${Math.round(r.bottom + 4)}px`;
      const onOutside = (ev: Event) => {
        if (!pop.contains(ev.target as Node)) { closeLineMenu(); document.removeEventListener("pointerdown", onOutside, true); }
      };
      setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
    });
    trailingIcons.push(printBtn);
  }
  if (caps.protection) {
    const LOCK_ICON =`<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="7" width="10" height="7" rx="1.5"/><path d="M5.5 7V4.8a2.5 2.5 0 0 1 5 0V7"/></svg>`;
    const protBtn: HTMLButtonElement = tbIcon(LOCK_ICON, t("protection"), () => {
      closeLineMenu();
      const sheet = wb.sheets[active];
      const pop = document.createElement("div");
      pop.className = "sheetedit-pop";
      const item = (text: string, run: () => void) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-pop-item";
        b.textContent = text;
        b.addEventListener("click", () => { closeLineMenu(); run(); });
        pop.appendChild(b);
      };
      if (isProtected(sheet)) item(t("unprotectSheet"), () => setSheetProtection(undefined));
      else item(t("protectSheet"), () => openProtectDialog());
      // Cell locking only makes sense while the sheet is unprotected (Excel behaves the same).
      if (!isProtected(sheet)) {
        const sep = document.createElement("div");
        sep.className = "sheetedit-pop-sep";
        pop.appendChild(sep);
        item(t("lockCells"), () => applyStyle({ locked: true }));
        item(t("unlockCells"), () => applyStyle({ locked: false }));
      }
      const sep2 = document.createElement("div");
      sep2.className = "sheetedit-pop-sep";
      pop.appendChild(sep2);
      if (isStructureLocked(wb)) item(t("unprotectStructure"), () => setStructureProtection(false));
      else item(t("protectStructure"), () => setStructureProtection(true));
      document.body.appendChild(pop);
      lineMenu = pop;
      const r = protBtn.getBoundingClientRect();
      pop.style.left = `${Math.round(Math.min(r.left, window.innerWidth - pop.offsetWidth - 8))}px`;
      pop.style.top = `${Math.round(r.bottom + 4)}px`;
      const onOutside = (ev: Event) => {
        if (!pop.contains(ev.target as Node)) { closeLineMenu(); document.removeEventListener("pointerdown", onOutside, true); }
      };
      setTimeout(() => document.addEventListener("pointerdown", onOutside, true), 0);
    });
    trailingIcons.push(protBtn);
  }
  if (caps.hyperlinks) {
    const LINK_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6.5 9.5 13 3M9.5 3H13v3.5M12 9.5V12a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h2.5"/></svg>`;
    trailingIcons.push(tbIcon(LINK_ICON, t("linkEdit"), () => openLinkDialog()));
  }
  if (caps.dataValidation) {
    const DV_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="3" width="12" height="10" rx="1.5"/><path d="M5 6.5h6M5 9.5h4M11 9l1 1 1.5-1.5"/></svg>`;
    trailingIcons.push(tbIcon(DV_ICON, t("dvEdit"), () => openDvDialog()));
  }
  if (caps.definedNames) {
    const NAMES_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2.5 4.5h4l1 1.5-1 1.5h-4zM2.5 9.5h11M2.5 12.5h7M9.5 6h4"/></svg>`;
    trailingIcons.push(tbIcon(NAMES_ICON, t("nameManager"), () => openNames()));
  }
  if (caps.comments) {
    const NOTE_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 3h10a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1H7l-3 2.5V11H3a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z"/></svg>`;
    trailingIcons.push(tbIcon(NOTE_ICON, t("noteEdit"), () => openNoteDialog()));
  }
  if (caps.conditionalFormat) {
    const CF_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="2" width="5" height="5" rx="1"/><rect x="9" y="2" width="5" height="5" rx="1"/><rect x="2" y="9" width="5" height="5" rx="1"/><rect x="9" y="9" width="5" height="5" rx="1"/></svg>`;
    trailingIcons.push(tbIcon(CF_ICON, t("cfEdit"), () => openCfDialog()));
  }
  if (caps.sparklines) {
    const SPARK_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 11l3-4 3 2 3-5 3 3"/></svg>`;
    trailingIcons.push(tbIcon(SPARK_ICON, t("sparkEdit"), () => openSparkDialog()));
  }
  if (caps.shapes) {
    const SHAPE_ICON = `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2" y="4" width="7" height="7" rx="1"/><circle cx="11.5" cy="10.5" r="3.5"/></svg>`;
    const shapeBtn = tbIcon(SHAPE_ICON, t("shapeInsert"), () => openShapeGallery(shapeBtn));
    trailingIcons.push(shapeBtn);
  }
  toolbarHandle.setTrailing(trailingIcons);
  syncToolbar = () => toolbarHandle.syncActive();
  syncToolbar();

  // A frozen-pane cell stays put when the grid scrolls: sticky to the top (a frozen row),
  // the left (a frozen column), or both (the frozen corner). z-index stacks it under the
  // row/column headers but over ordinary cells.
  const freezeCell = (td: HTMLElement, opts: { left?: number; top?: number; z: number }): void => {
    td.classList.add("frz");
    td.style.position = "sticky";
    if (opts.left != null) td.style.left = `${opts.left}px`;
    if (opts.top != null) td.style.top = `${opts.top}px`;
    td.style.zIndex = String(opts.z);
  };

  // Apply a cell's visual style (fill/borders on the td, font/colour/align on the input) after
  // resetting the style-derived properties, so this both builds a fresh cell and re-styles an
  // existing one in place (a patch that avoids a full renderGrid, keeping focus and scroll).
  /**
   * Black or white, whichever the eye can actually read on `bg`. Uses the WCAG relative-luminance
   * weighting rather than a plain average, since green carries far more apparent brightness than
   * blue and a naive mean calls a mid-green dark.
   */
  const readableOn = (bg: string): string => {
    const m = /^#?([0-9a-f]{6})$/i.exec(bg.trim());
    if (!m) return "";
    const n = parseInt(m[1]!, 16);
    const lin = (c: number): number => {
      const v = c / 255;
      return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
    };
    const L = 0.2126 * lin((n >> 16) & 0xff) + 0.7152 * lin((n >> 8) & 0xff) + 0.0722 * lin(n & 0xff);
    return L > 0.4 ? "#1a1a1a" : "#f5f5f5";
  };

  /**
   * The borders to draw around a merged range. Excel keeps each covered cell's own border, and the
   * merge shows the ones on its outside edge, so a box drawn round C6:C7 has its bottom edge on
   * C7 - the cell the grid never renders. Reading only the top-left cell dropped that edge.
   */
  const mergedBorders = (sheet: Sheet, m: { r1: number; c1: number; r2: number; c2: number }): NonNullable<CellStyle["borders"]> => {
    const out: NonNullable<CellStyle["borders"]> = {};
    const edge = (r: number, c: number, side: "top" | "right" | "bottom" | "left"): void => {
      const b = getCell(sheet, r, c)?.cellStyle?.borders?.[side];
      if (b && !out[side]) out[side] = b;
    };
    for (let c = m.c1; c <= m.c2; c++) { edge(m.r1, c, "top"); edge(m.r2, c, "bottom"); }
    for (let r = m.r1; r <= m.r2; r++) { edge(r, m.c1, "left"); edge(r, m.c2, "right"); }
    return out;
  };

  const applyCellVisualStyle = (td: HTMLElement, input: HTMLInputElement, cell: Cell | undefined, merge?: { r1: number; c1: number; r2: number; c2: number }): void => {
    td.style.background = "";
    td.style.boxShadow = "";
    td.classList.remove("va-top", "va-bottom");
    input.style.fontWeight = "";
    input.style.fontStyle = "";
    input.style.textDecoration = "";
    input.style.textDecorationStyle = "";
    input.style.fontSize = "";
    input.style.fontFamily = "";
    input.style.color = "";
    input.style.textAlign = "";
    const cs = cell?.cellStyle;
    if (!cs) return;
    if (cs.bg) {
      td.style.background = cs.bg;
      // A spreadsheet's default text colour is BLACK, not the UI theme's foreground. A cell the
      // file fills but gives no colour to therefore has to be read against that fill, or a pale
      // fill in dark mode puts light text on light ground and the value disappears.
      if (!cs.color) input.style.color = readableOn(cs.bg);
    }
    const sheetNow = wb.sheets[active];
    const merged = merge && sheetNow ? mergedBorders(sheetNow, merge) : undefined;
    const bd = merged && Object.keys(merged).length ? { ...cs.borders, ...merged } : cs.borders;
    if (bd) {
      // The right/bottom fallback stands in for the gridline the cell's own borders paint over.
      // On a sheet that hides its gridlines there is none to stand in for.
      const g = wb.sheets[active]?.hideGridLines ? "transparent" : "#e3e3e6";
      const sh = [`inset -1px 0 0 0 ${bd.right ?? g}`, `inset 0 -1px 0 0 ${bd.bottom ?? g}`];
      if (bd.top) sh.push(`inset 0 1px 0 0 ${bd.top}`);
      if (bd.left) sh.push(`inset 1px 0 0 0 ${bd.left}`);
      td.style.boxShadow = sh.join(", ");
    }
    if (cs.bold) input.style.fontWeight = "700";
    if (cs.italic) input.style.fontStyle = "italic";
    if (cs.underline || cs.strike) {
      input.style.textDecoration = `${cs.underline ? "underline" : ""} ${cs.strike ? "line-through" : ""}`.trim();
      if (cs.underline && cs.underlineStyle) input.style.textDecorationStyle = cs.underlineStyle;
    }
    if (cs.fontSize) input.style.fontSize = `${cs.fontSize}pt`;
    if (cs.fontFamily) input.style.fontFamily = fontStack(cs.fontFamily);
    if (cs.color) input.style.color = cs.color;
    if (cs.align) input.style.textAlign = cs.align;
    if (cs.valign === "top") td.classList.add("va-top");
    else if (cs.valign === "bottom") td.classList.add("va-bottom");
  };

  // Re-style the given cells in place (only those currently rendered), preserving the DOM,
  // focus and scroll. Used for non-geometry style changes instead of a full renderGrid.
  const patchStyle = (positions: { r: number; c: number }[]): void => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    for (const pos of positions) {
      const td = tdAt(key(pos.r, pos.c));
      const input = inputAt(key(pos.r, pos.c));
      if (td && input) {
        const cell = getCell(sheet, pos.r, pos.c);
        applyCellVisualStyle(td, input, cell, mergeAtMap.get(key(pos.r, pos.c)));
        buildCellOverlay(td, sheet, cell, pos.r, pos.c);
      }
    }
  };

  // Draw a mini line / column / win-loss sparkline into a cell-sized canvas.
  const drawSparkline = (cv: HTMLCanvasElement, type: "line" | "column" | "stacked", color: string, valuesRaw: number[], negColor = "#d1493f"): void => {
    const w = cv.clientWidth || 60, h = cv.clientHeight || 18;
    const dpr = window.devicePixelRatio || 1;
    cv.width = Math.round(w * dpr); cv.height = Math.round(h * dpr);
    const ctx = cv.getContext("2d"); if (!ctx) return;
    ctx.scale(dpr, dpr);
    const vals = valuesRaw.filter((v) => !isNaN(v));
    if (!vals.length) return;
    const pad = 1;
    if (type === "stacked") { // win/loss: equal up/down bars from the middle
      const n = valuesRaw.length, bw = (w - pad * 2) / n, mid = h / 2;
      valuesRaw.forEach((v, i) => { if (isNaN(v) || v === 0) return; const x = pad + i * bw; ctx.fillStyle = v > 0 ? color : negColor; const bh = h * 0.32; ctx.fillRect(x + bw * 0.15, v > 0 ? mid - bh : mid, bw * 0.7, bh); });
      return;
    }
    const lo = Math.min(...vals), hi = Math.max(...vals), span = hi - lo || 1;
    const yOf = (v: number): number => h - pad - ((v - lo) / span) * (h - pad * 2);
    const n = valuesRaw.length, step = n > 1 ? (w - pad * 2) / (n - 1) : 0;
    if (type === "column") {
      const bw = (w - pad * 2) / n;
      valuesRaw.forEach((v, i) => { if (isNaN(v)) return; const x = pad + i * bw; const y = yOf(v); ctx.fillStyle = v < 0 ? negColor : color; ctx.fillRect(x + bw * 0.15, y, bw * 0.7, h - pad - y); });
    } else {
      ctx.strokeStyle = color; ctx.lineWidth = 1; ctx.lineJoin = "round"; ctx.beginPath();
      let started = false;
      valuesRaw.forEach((v, i) => { if (isNaN(v)) return; const x = pad + i * step, y = yOf(v); if (started) ctx.lineTo(x, y); else { ctx.moveTo(x, y); started = true; } });
      ctx.stroke();
    }
  };

  // Build one data cell's <td> (input, styles, listeners). Extracted from buildRow so a
  // frozen column can reuse it outside the horizontal window loop.
  /**
   * (Re)build a cell's display overlay: the layer that actually draws the text for a rotated,
   * multi-format, ruby, wrapped or spilling cell. The plain <input> under it only shows while the
   * cell has focus, so a style change that patched the input alone left every one of those cells
   * looking exactly as before until something forced a full re-render.
   */
  const buildCellOverlay = (td: HTMLElement, sheet: Sheet, cell: Cell | undefined, r: number, c: number): void => {
    for (const cls of ["has-rot", "has-rich", "has-ruby", "has-wrap", "has-spill"]) td.classList.remove(cls);
    for (const old of Array.from(td.querySelectorAll(".sheetedit-cellrot, .sheetedit-cellrich, .sheetedit-ruby, .sheetedit-cellwrap, .sheetedit-cellspill"))) old.remove();
    // Rotated text: a text input cannot be turned, so the rotation is drawn on an overlay and
    // the input (still upright) takes over on focus. Column headings set sideways to fit a
    // narrow column are the usual case; read flat they are just clipped to two letters.
    if (cell?.cellStyle?.rot && cell.value !== "") {
      td.classList.add("has-rot");
      const cs = cell.cellStyle;
      const rot = cs.rot ?? 0;
      const ov = document.createElement("div");
      // 255 is OOXML's "stacked": upright characters, one under the next, not a turned line.
      ov.className = rot === 255 ? "sheetedit-cellrot stacked" : "sheetedit-cellrot";
      ov.setAttribute("aria-hidden", "true");
      const sp = document.createElement("span");
      sp.textContent = shownOf(cell);
      // 1..90 is anticlockwise by that many degrees; 91..180 is clockwise by (value - 90).
      if (rot !== 255) sp.style.transform = `rotate(${rot <= 90 ? -rot : rot - 90}deg)`;
      if (cs.color) ov.style.color = cs.color;
      if (cs.bold) ov.style.fontWeight = "700";
      if (cs.italic) ov.style.fontStyle = "italic";
      if (cs.fontSize) ov.style.fontSize = `${cs.fontSize}pt`;
      if (cs.fontFamily) ov.style.fontFamily = fontStack(cs.fontFamily);
      ov.appendChild(sp);
      td.appendChild(ov);
    } else if (cell?.richRuns?.length) {
      td.classList.add("has-rich");
      const ov = document.createElement("div");
      // A multi-format cell wraps if its style says so, like any other: the runs are how the
      // text is painted, not a reason to draw it on one clipped line.
      ov.className = cell.cellStyle?.wrap ? "sheetedit-cellrich wrapped" : "sheetedit-cellrich";
      ov.setAttribute("aria-hidden", "true");
      for (const run of cell.richRuns) {
        // A run carrying its own link is drawn as one and follows it on click. The overlay is
        // hidden from assistive tech (the input already carries the text), so the cell's link
        // button is what reaches these without a mouse - it offers every link the cell has.
        const sp = document.createElement(run.link ? "a" : "span");
        if (run.link) {
          sp.className = "sheetedit-runlink";
          (sp as HTMLAnchorElement).href = run.link.internal ? "#" : run.link.href;
          sp.title = run.link.href;
          sp.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); openLink(run.link!); });
        }
        sp.textContent = run.text;
        // A run with a font of its own overrides the cell's outright, so what it does not state
        // is off rather than inherited.
        if (run.own) {
          sp.style.fontWeight = run.bold ? "700" : "400";
          sp.style.fontStyle = run.italic ? "italic" : "normal";
        } else {
          if (run.bold) sp.style.fontWeight = "700";
          if (run.italic) sp.style.fontStyle = "italic";
        }
        const deco = `${run.underline ? "underline " : ""}${run.strike ? "line-through" : ""}`.trim();
        if (deco) sp.style.textDecoration = deco;
        if (run.size) sp.style.fontSize = `${run.size}pt`;
        if (run.color) sp.style.color = run.color;
        if (run.font) sp.style.fontFamily = fontStack(run.font);
        ov.appendChild(sp);
      }
      // The runs style what they state and inherit the rest from the cell, as they do in the
      // file: a run with no <rPr> of its own is the cell's own font. Without this base, half a
      // two-run title rendered in the grid's default face and colour while the other half was
      // right, and it only looked correct once the cell was selected and the input showed.
      const cs = cell.cellStyle;
      // Unwrapped, the overlay lays its runs out as flex items, and text-align does nothing to
      // those: a centred title sat hard left until the cell was clicked and the (correctly
      // aligned) input took over. Wrapped, it is block flow, where text-align is the one that works.
      if (cs?.align) ov.style.textAlign = cs.align;
      if (cs?.align && !cs.wrap) ov.style.justifyContent = cs.align === "center" ? "center" : cs.align === "right" ? "flex-end" : "flex-start";
      if (cs?.valign && !cs.wrap) ov.style.alignItems = cs.valign === "top" ? "flex-start" : cs.valign === "bottom" ? "flex-end" : "center";
      if (cs?.color) ov.style.color = cs.color;
      if (cs?.bold) ov.style.fontWeight = "700";
      if (cs?.italic) ov.style.fontStyle = "italic";
      if (cs?.fontSize) ov.style.fontSize = `${cs.fontSize}pt`;
      if (cs?.fontFamily) ov.style.fontFamily = fontStack(cs.fontFamily);
      applySpill(ov, r, spillOf(sheet, cell, r, c));
      td.appendChild(ov);
    } else if (cell?.phonetic?.length) {
      // Furigana: render the phonetic guide as ruby in a display overlay. The input keeps the
      // base text (edited/saved as-is); CSS shows the ruby until the cell is focused for editing.
      td.classList.add("has-ruby");
      td.appendChild(buildRuby(shownOf(cell), cell.phonetic));
    } else if (cell?.cellStyle?.wrap && cell.value !== "") {
      // Wrap: the single-line input can't wrap, so show a wrapping display overlay (hidden
      // while editing). The row was grown to fit by computeWrapHeights.
      td.classList.add("has-wrap");
      const ov = document.createElement("div");
      ov.className = "sheetedit-cellwrap";
      ov.setAttribute("aria-hidden", "true");
      ov.textContent = shownOf(cell);
      const cs = cell.cellStyle;
      if (cs.align) ov.style.textAlign = cs.align;
      if (cs.color) ov.style.color = cs.color;
      if (cs.bold) ov.style.fontWeight = "700";
      if (cs.italic) ov.style.fontStyle = "italic";
      if (cs.fontSize) ov.style.fontSize = `${cs.fontSize}pt`;
      if (cs.fontFamily) ov.style.fontFamily = fontStack(cs.fontFamily);
      td.appendChild(ov);
    } else {
      const spill = spillOf(sheet, cell, r, c);
      if (spill) {
        td.classList.add("has-spill");
        const ov = document.createElement("div");
        ov.className = "sheetedit-cellspill";
        ov.setAttribute("aria-hidden", "true");
        ov.textContent = shownOf(cell!);
        const cs = cell?.cellStyle;
        if (cs?.align) ov.style.textAlign = cs.align;
        if (cs?.color) ov.style.color = cs.color;
        if (cs?.bold) ov.style.fontWeight = "700";
        if (cs?.italic) ov.style.fontStyle = "italic";
        if (cs?.fontSize) ov.style.fontSize = `${cs.fontSize}pt`;
        if (cs?.fontFamily) ov.style.fontFamily = fontStack(cs.fontFamily);
        applySpill(ov, r, spill);
        td.appendChild(ov);
      }
    }
  };

  const buildCell = (sheet: Sheet, r: number, c: number): HTMLTableCellElement => {
      const td = document.createElement("td");
      td.dataset.rc = key(r, c);
      cur.tds.set(key(r, c), td);
      const sp = spanAtMap.get(key(r, c));
      if (sp) {
        if (sp.rs > 1) td.rowSpan = sp.rs;
        if (sp.cs > 1) td.colSpan = sp.cs;
      }
      const cell = getCell(sheet, r, c);
      if (cell?.kind === "n") td.classList.add("num");
      markPrintEdges(td, sheet, r, c);
      const sheetProtected = isProtected(sheet);
      const sheetGridless = isGridless(sheet);
      const input = document.createElement("input");
      input.type = "text";
      input.value = shownOf(cell);
      input.setAttribute("aria-label", `${colToLetters(c)}${r}`);
      paintPeers(td, sheet.cid ?? sheet.name, r, c);
      // A locked cell on a protected sheet stays selectable and copyable (Excel's default) but
      // refuses typing. readOnly does that natively, keyboard navigation included.
      if (sheetProtected && !cell?.cellStyle?.unlocked) {
        input.readOnly = true;
        td.classList.add("locked");
        input.title = t("protectedCell");
      } else if (sheetGridless) {
        input.readOnly = true;
        input.title = t(gridlessMessage(sheet));
      }
      if (cell?.calcFailed) {
        td.classList.add("sheetedit-calcerr");
        input.title = t(cell.calcFailed === "circular" ? "calcCircular" : cell.calcFailed === "name" ? "calcName" : "calcEval");
      }
      // Apply the file's visual style (fill/borders on the cell, font/colour/align on the text).
      applyCellVisualStyle(td, input, cell, mergeAtMap.get(key(r, c)));
      // Hyperlink affordance: style the text as a link and add a small open button.
      // Every link the cell carries: the whole-cell one, or one per run for a cell whose links
      // belong to its pieces (which is an ODF shape - xlsx links cover whole cells).
      const runLinks = (cell?.richRuns ?? []).filter((run) => run.link).map((run) => ({ text: run.text, link: run.link! }));
      if (cell?.link || runLinks.length) {
        td.classList.add("has-link");
        const lb = document.createElement("button");
        lb.type = "button";
        lb.className = "sheetedit-linkbtn";
        lb.tabIndex = -1;
        lb.title = runLinks.length > 1 ? runLinks.map((x) => x.link.href).join("\n") : (cell?.link?.tip || cell?.link?.href || runLinks[0]!.link.href);
        lb.setAttribute("aria-label", t("linkOpen"));
        lb.innerHTML = `<svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6.5 9.5 13 3M9.5 3H13v3.5M12 9.5V12a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h2.5"/></svg>`;
        lb.addEventListener("mousedown", (e) => e.preventDefault());
        lb.addEventListener("click", (e) => {
          e.stopPropagation();
          if (runLinks.length > 1) openLinkMenu(td, runLinks);
          else openLink(cell?.link ?? runLinks[0]!.link);
        });
        td.appendChild(lb);
      }
      // Data-validation dropdown: a caret that opens the allowed-value list; the cell is flagged
      // when its value is not one of them.
      const dv = dvForCell(sheet, r, c);
      // A rule sheetedit cannot model is still a rule: mark the cell and say what it is.
      if (dv?.raw) {
        td.classList.add("sheetedit-dv-raw");
        const prompt = [dv.promptTitle, dv.promptMessage].filter(Boolean).join(": ");
        td.title = [t("dvRawRule", { rule: dv.raw }), prompt].filter(Boolean).join("\n");
      } else if (dv) {
        const isList = (dv.type ?? "list") === "list";
        const cur = cellDisplay(cell);
        const allowed = isList ? resolveDvValues(dv, sheet) : [];
        // Flag a cell whose value breaks the rule (list membership, or the typed constraint).
        if (cur !== "" && !validateCell(dv, cell?.value ?? "", cur, allowed)) {
          td.classList.add("sheetedit-dv-invalid");
          // The rule's own error text, when the file gives one: an outline says something is
          // wrong, the message says what.
          const msg = [dv.errorTitle, dv.errorMessage].filter(Boolean).join(": ");
          if (msg) td.title = msg;
        }
        // The input message is guidance for a cell that is not (yet) wrong, so it goes on as a
        // tooltip regardless of the value.
        const prompt = [dv.promptTitle, dv.promptMessage].filter(Boolean).join(": ");
        if (prompt && !td.title) td.title = prompt;
        // A dropdown caret only for list rules; the constraint rules just outline invalid input.
        if (isList) {
          td.classList.add("has-dv");
          const caret = document.createElement("button");
          caret.type = "button";
          caret.className = "sheetedit-dvbtn";
          caret.tabIndex = -1;
          caret.title = t("dvChoose");
          caret.setAttribute("aria-label", t("dvChoose"));
          caret.innerHTML = `<svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 6l4 4 4-4"/></svg>`;
          caret.addEventListener("mousedown", (e) => e.preventDefault());
          caret.addEventListener("click", (e) => { e.stopPropagation(); openDvMenu(td, r, c, dv); });
          td.appendChild(caret);
        }
      }
      // Autofilter: a caret on each header-row cell that opens the sort/filter menu.
      const af = sheet.autoFilter;
      if (af && r === af.r1 && c >= af.c1 && c <= af.c2) {
        td.classList.add("has-filter");
        if (sheet.filters?.has(c)) td.classList.add("sheetedit-filter-on");
        const fb = document.createElement("button");
        fb.type = "button";
        fb.className = "sheetedit-filterbtn";
        fb.tabIndex = -1;
        fb.title = t("filterToggle");
        fb.setAttribute("aria-label", t("filterToggle"));
        fb.innerHTML = `<svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 3h12l-4.5 5.5V13l-3 1.5V8.5z"/></svg>`;
        fb.addEventListener("mousedown", (e) => e.preventDefault());
        fb.addEventListener("click", (e) => { e.stopPropagation(); openFilterMenu(td, c); });
        td.appendChild(fb);
      }
      // Conditional formatting: override fill/text/bold from the matched rule's dxf, or render a
      // colour-scale fill / data bar.
      const cfv = condVisuals.get(key(r, c));
      if (cfv) {
        if (cfv.bg) {
          td.style.background = cfv.bg;
          if (!cfv.color && !cell?.cellStyle?.color) input.style.color = readableOn(cfv.bg);
        }
        if (cfv.color) input.style.color = cfv.color;
        if (cfv.bold) input.style.fontWeight = "bold";
        if (cfv.italic) input.style.fontStyle = "italic";
        if (cfv.bar) {
          td.classList.add("has-cfbar");
          const bar = document.createElement("div");
          bar.className = "sheetedit-cfbar";
          bar.style.width = `${Math.round(cfv.bar.pct * 100)}%`;
          bar.style.background = cfv.bar.color;
          td.insertBefore(bar, td.firstChild);
        }
        if (cfv.icon) {
          td.classList.add("has-cficon");
          const ic = document.createElement("span");
          ic.className = "sheetedit-cficon";
          ic.innerHTML = cfv.icon;
          td.insertBefore(ic, td.firstChild);
        }
      }
      // Sparkline: a mini line/column/win-loss chart drawn into the host cell.
      const spk = sparkAt.get(key(r, c));
      if (spk) {
        td.classList.add("has-spark");
        const cv = document.createElement("canvas");
        cv.className = "sheetedit-spark";
        const vals = resolveNumbers(wb, { ref: spk.dataRef }).map((v) => (v == null ? NaN : v));
        requestAnimationFrame(() => drawSparkline(cv, spk.type, spk.color, vals, spk.negColor ?? undefined));
        td.insertBefore(cv, td.firstChild);
      }
      // Comments / notes: a corner marker with a hover popover.
      if (cell?.comments?.length) {
        td.classList.add("has-comment");
        const mark = document.createElement("span");
        mark.className = "sheetedit-commark";
        mark.title = cell.comments.map((cm) => (cm.author ? `${cm.author}: ` : "") + cm.text).join("\n");
        td.appendChild(mark);
        td.addEventListener("mouseenter", () => showComment(td, cell.comments!));
        td.addEventListener("mouseleave", hideComment);
      }
      if (isEditing(r, c)) td.classList.add("editing"); // a re-render must not drop the caret's cell out of edit
      td.appendChild(input);
      buildCellOverlay(td, sheet, cell, r, c);
      cur.inputs.set(key(r, c), input);
      return td;
  };

  /**
   * The cell inputs' events, handled once per pane instead of by listeners on every input, so a
   * redraw while scrolling builds plain elements. Capture keeps them ahead of other handlers.
   */
  let wasActiveInput: HTMLInputElement | null = null; // the caret was already on this cell at mousedown
  let cancelInput: HTMLInputElement | null = null; // Escape: its blur discards the typed text
  const cellEvents = (pane: Pane): void => {
    type At = { input: HTMLInputElement; r: number; c: number };
    // Only a pane's current cell inputs: a stale one (replaced by a re-render) is ignored.
    const cellOf = (t: EventTarget | null): At | null => {
      if (!(t instanceof HTMLInputElement)) return null;
      const rc = t.parentElement?.dataset.rc;
      if (!rc || pane.inputs.get(rc) !== t) return null;
      const [r, c] = rc.split(":").map(Number);
      return { input: t, r: r!, c: c! };
    };
    const on = <K extends keyof HTMLElementEventMap>(type: K, fn: (e: HTMLElementEventMap[K], at: At) => void): void =>
      pane.scrollEl.addEventListener(type, (e) => {
        const at = cellOf(e.target);
        if (at) fn(e as HTMLElementEventMap[K], at);
      }, true);
    // Shift-click extends the selection from the anchor (no caret/edit).
    on("mousedown", (e, { input, r, c }) => {
      if (e.shiftKey) {
        e.preventDefault();
        selectCell(r, c, true);
        wasActiveInput = null; // extending a range is not a caret placement, whatever came before it
        return;
      }
      // A click on the cell that already holds the caret places a caret in its text; the click
      // that brought the caret here only selects, as it does in Excel.
      wasActiveInput = activeCell?.r === r && activeCell.c === c ? input : null;
    });
    on("click", (_e, { input, r, c }) => {
      if (wasActiveInput === input && !justDragged) beginEditing(r, c);
    });
    on("dblclick", (_e, { r, c }) => beginEditing(r, c));
    on("focus", (_e, { input, r, c }) => {
      if (justDragged) {
        input.blur(); // a range was just drag-selected; do not enter edit on the trailing tap
        return;
      }
      selectCell(r, c, false); // tapping a cell selects it; toolbar styles target the selection
      activeCell = { r, c };
      syncNameBox();
      // Show the editable underlying value (formula or raw), not the formatted display.
      if (skipFocusValue) skipFocusValue = false;
      else input.value = rawOf(r, c);
      fxbar.setValue(input.value);
    });
    on("input", (_e, { input, r, c }) => {
      fxbar.setValue(input.value);
      beginEditing(r, c); // the text is changing: the input, not the overlay, is what the cell shows
    });
    on("blur", (e, { input, r, c }) => {
      const sheet = wb.sheets[active]!;
      refocusAfter(e);
      if (barGrab) return; // focus is moving into the formula bar: the edit continues there
      endEditing();
      if (cancelInput === input) {
        // Escape: discard whatever is in the input, restore the display.
        cancelInput = null;
        input.value = displayValue(sheet, r, c);
        return;
      }
      const raw = input.value;
      const before = rawOf(r, c);
      if (raw === before || raw === singleLine(before)) {
        input.value = displayValue(sheet, r, c);
        return;
      }
      commitValue(r, c, fromTyped(raw));
      input.value = displayValue(sheet, r, c);
      input.parentElement?.classList.toggle("num", getCell(sheet, r, c)?.kind === "n");
    });
    // Typing into a cell that is only selected replaces its content, as in Excel; the click
    // that selected it may have left a caret anywhere in the text.
    const replaceIfSelected = ({ input, r, c }: At): void => {
      if (isEditing(r, c)) return;
      input.select();
      beginEditing(r, c);
    };
    on("compositionstart", (_e, at) => replaceIfSelected(at));
    // Phone keyboards often send text without a usable keydown (key "Unidentified").
    on("beforeinput", (e, at) => {
      if (e.inputType.startsWith("insert") && e.inputType !== "insertCompositionText") replaceIfSelected(at);
    });
    on("keydown", (e, at) => {
      const { input, r, c } = at;
      if ((e.key.length === 1 || e.key === "Dead") && !e.metaKey && (!e.ctrlKey || e.altKey)) replaceIfSelected(at);
      const moveTo = (rr: number, cc: number) => {
        if (rr < 1 || cc < 1 || rr > totalRows || cc > totalCols) return;
        e.preventDefault();
        input.blur();
        focusCell(rr, cc);
      };
      if (e.key === "F2") {
        // Excel's key for "edit this cell": the caret goes to the end of what is there.
        e.preventDefault();
        beginEditing(r, c);
        const end = input.value.length;
        try { input.setSelectionRange(end, end); } catch { /* selection is best-effort */ }
      } else if (e.key === "Enter") {
        e.preventDefault();
        input.blur();
        if (r + 1 <= totalRows) focusCell(r + 1, c);
      } else if (e.key === "Escape") {
        cancelInput = input;
        input.blur();
      } else if (e.key === "ArrowDown") moveTo(r + 1, c);
      else if (e.key === "ArrowUp") moveTo(r - 1, c);
      // Left/right leave the cell only from the caret's edge, so in-cell editing stays natural.
      else if (e.key === "ArrowLeft" && input.selectionStart === 0 && input.selectionEnd === 0) moveTo(r, c - 1);
      else if (e.key === "ArrowRight" && input.selectionStart === input.value.length && input.selectionEnd === input.value.length) moveTo(r, c + 1);
      else if (e.key === "Home" && (e.ctrlKey || e.metaKey)) moveTo(1, 1);
      else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") {
        // Mid-edit, native text undo applies; otherwise grid-level undo/redo.
        if (input.value === rawOf(r, c)) {
          e.preventDefault();
          if (e.shiftKey) doRedo();
          else doUndo();
        }
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "y") {
        e.preventDefault();
        doRedo();
      }
    });
  };
  for (const p of [mainPane, splitPane, rightPane, rightSplitPane]) cellEvents(p);

  // A ruby display element for base text annotated by phonetic runs (base[sb..eb) -> reading).
  const buildRuby = (base: string, runs: Phonetic[]): HTMLElement => {
    const wrap = document.createElement("div");
    wrap.className = "sheetedit-ruby";
    wrap.setAttribute("aria-hidden", "true");
    let pos = 0;
    for (const p of [...runs].filter((x) => x.reading).sort((a, b) => a.sb - b.sb)) {
      const sb = Math.max(pos, Math.min(base.length, p.sb));
      const eb = Math.max(sb, Math.min(base.length, p.eb || base.length));
      if (sb > pos) wrap.appendChild(document.createTextNode(base.slice(pos, sb)));
      const ruby = document.createElement("ruby");
      ruby.appendChild(document.createTextNode(base.slice(sb, eb)));
      const rt = document.createElement("rt");
      rt.textContent = p.reading;
      ruby.appendChild(rt);
      wrap.appendChild(ruby);
      pos = eb;
    }
    if (pos < base.length) wrap.appendChild(document.createTextNode(base.slice(pos)));
    return wrap;
  };

  // Sticky header cells cost every scroll frame on a phone, so plain sheets draw headers in strips
  // held by scroll-driven animations; the table keeps empty gaps for them. Freezes stay sticky.
  const stripsSupported = typeof CSS !== "undefined" && !!CSS.supports?.("animation-timeline", "scroll()");
  let stripRows = false; // the pane being built puts its row numbers in the row strip
  const stripRowOf = new WeakMap<HTMLTableRowElement, HTMLTableRowElement>(); // table row -> its number's row
  const stripColOf = new WeakMap<HTMLElement, HTMLElement>(); // table col -> header strip col
  type Strips = { col: HTMLElement; colTable: HTMLTableElement; row: HTMLElement; rowTable: HTMLTableElement; corner: HTMLElement; cornerTable: HTMLTableElement };
  const stripsOf = new WeakMap<HTMLElement, Strips>();
  const stripsFor = (scrollEl: HTMLElement): Strips => {
    let st = stripsOf.get(scrollEl);
    if (!st) {
      const part = (cls: string): [HTMLElement, HTMLTableElement] => {
        const box = document.createElement("div");
        box.className = `sheetedit-strip ${cls}`;
        const table = document.createElement("table");
        table.className = "sheetedit-table sheetedit-striptable";
        box.append(table);
        return [box, table];
      };
      const [col, colTable] = part("sheetedit-colstrip");
      const [row, rowTable] = part("sheetedit-rowstrip");
      const [corner, cornerTable] = part("sheetedit-cornerstrip");
      st = { col, colTable, row, rowTable, corner, cornerTable };
      stripsOf.set(scrollEl, st);
    }
    return st;
  };
  const dropStrips = (scrollEl: HTMLElement): void => {
    const st = stripsOf.get(scrollEl);
    if (st) for (const el of [st.col, st.row, st.corner]) el.remove();
  };
  /** The animations move the strips by the scroll range, which they cannot read themselves. */
  const setStripRange = (el: HTMLElement): void => {
    if (!stripsOf.get(el)?.col.isConnected) return;
    el.style.setProperty("--se-maxy", String(Math.max(0, el.scrollHeight - el.clientHeight)));
    el.style.setProperty("--se-maxx", String(Math.max(0, el.scrollWidth - el.clientWidth)));
  };
  const spacerRow = (h: number): HTMLTableRowElement => {
    const tr = document.createElement("tr");
    tr.appendChild(document.createElement("td")); // as the table's own spacers: an empty th is not 0 tall
    tr.style.height = `${h}px`;
    return tr;
  };

  const buildRow = (sheet: Sheet, r: number, c1: number, c2: number, fz: { fr: number; fc: number; headerH: number }): HTMLTableRowElement => {
    const tr = document.createElement("tr");
    const withRowNums = cur.rowHeader; // the band right of a column split continues past them
    tr.style.height = `${effRowH(sheet, r)}px`;
    const frozenRow = r <= fz.fr;
    const rowTop = fz.headerH + yOfRow(r); // where a frozen row sticks, just below the header
    const rn = document.createElement("th");
    rn.className = "rownum";
    rn.dataset.r = String(r); // the outline gutter measures rows off these
    if (brkRows.has(r)) rn.classList.add("pgbrk-top"); // carry the break line into the gutter
    // The number is laid over the header cell, not put inside it: in flow, a line of text is a
    // floor under the row, so a sheet's short spacer rows all came out ~18px tall. The rows then
    // no longer matched the geometry the shape / image / chart overlays are positioned with, and
    // every one of them drifted further down the sheet.
    const rnLabel = document.createElement("span");
    rnLabel.className = "sheetedit-rownum-label";
    rnLabel.textContent = String(r);
    rn.appendChild(rnLabel);
    rn.title = t("selectRow", { row: r });
    rn.addEventListener("click", () => {
      if (resizing) return;
      anchor = { r, c: 1 };
      setSel(r, 1, r, totalCols);
    });
    rn.addEventListener("contextmenu", (e) => openLineMenu(e, "row", r));
    const rgrip = document.createElement("div");
    rgrip.className = "sheetedit-rowgrip";
    rgrip.addEventListener("pointerdown", (e) => startRowResize(e, r, tr, sheet.rowHeights?.get(r) ?? baseRowH));
    rn.appendChild(rgrip);
    if (frozenRow) {
      rn.classList.add("frz");
      rn.style.top = `${rowTop}px`;
      rn.style.zIndex = "7"; // a frozen row's number sticks above its own frozen cells
    }
    if (withRowNums && stripRows) {
      // The number goes in the row strip; the table keeps an empty cell as wide.
      const gap = document.createElement("td"); // a th would be sticky, which is what the strips avoid
      gap.className = "sheetedit-rngap";
      tr.appendChild(gap);
      const srow = document.createElement("tr");
      srow.style.height = tr.style.height;
      srow.appendChild(rn);
      stripRowOf.set(tr, srow);
    } else if (withRowNums) tr.appendChild(rn);
    // Frozen columns: always rendered (independent of the horizontal window), sticky-left.
    for (let c = 1; c <= fz.fc; c++) {
      const start = mergeStartAt.get(key(r, c));
      if (!start && (sheet.hiddenCols?.has(c) || coveredSet.has(key(r, c)))) continue;
      const td = buildCell(sheet, start?.r ?? r, start?.c ?? c);
      freezeCell(td, { left: rnW() + xOfCol(c), top: frozenRow ? rowTop : undefined, z: frozenRow ? 6 : 3 });
      tr.appendChild(td);
    }
    tr.appendChild(document.createElement("td")); // left spacer column
    for (let c = c1; c <= c2; c++) {
      // A merge is drawn once, at the first cell of it that is on screen; every other cell it
      // covers is skipped, including its own top-left when that sits in a hidden column.
      const start = mergeStartAt.get(key(r, c));
      if (!start && (sheet.hiddenCols?.has(c) || coveredSet.has(key(r, c)))) continue;
      const td = buildCell(sheet, start?.r ?? r, start?.c ?? c);
      if (frozenRow) freezeCell(td, { top: rowTop, z: 4 });
      tr.appendChild(td);
    }
    tr.appendChild(document.createElement("td")); // right spacer column
    return tr;
  };

  /** Render (or re-render) the visible window: colgroup, header and data rows.
      Explicit coordinates let a full rebuild render for a scroll position the
      empty container cannot hold yet (the browser clamps scrollTop at 0 until
      the spacers exist). */
  let renderingWindow = false;
  const renderWindow = (force = false, yAt?: number, xAt?: number): void => {
    const sheet = wb.sheets[active];
    if (!sheet || renderingWindow) return;
    renderingWindow = true;
    const was = cur;
    try {
      for (const p of panes) {
        if (!p.tableEl) continue;
        cur = p;
        // Explicit coordinates belong to the pane that asked; the others use their own scroll.
        renderWindowInner(force, p === was ? yAt : undefined, p === was ? xAt : undefined);
      }
    } finally {
      cur = was;
      renderingWindow = false;
    }
  };
  /** Re-render just one pane (its own scroll moved). */
  const renderPane = (pane: Pane): void => {
    if (!pane.tableEl || renderingWindow) return;
    renderingWindow = true;
    const was = cur;
    try { cur = pane; renderWindowInner(false); } finally { cur = was; renderingWindow = false; }
  };
  const renderWindowInner = (force: boolean, yAt?: number, xAt?: number): void => {
    const sheet = wb.sheets[active]!;
    const tableEl = cur.tableEl!;
    const scroller = cur.scrollEl;
    const keepTop = scroller.scrollTop;
    const keepLeft = scroller.scrollLeft;
    const y = yAt ?? keepTop;
    const x = Math.max(0, (xAt ?? keepLeft) - rnW()); // grid area starts after the row-number column
    const v1 = lineAt(y, totalRows, yOfRow);
    const v2 = lineAt(y + (scroller.clientHeight || viewportH()), totalRows, yOfRow);
    const h1 = lineAt(x, totalCols, xOfCol);
    const h2 = lineAt(x + (scroller.clientWidth || viewportW()), totalCols, xOfCol);
    // Still well inside what is drawn: a redraw of every cell for each row scrolled is what made flings stutter.
    if (!force && Math.max(1, v1 - REDRAW_ROWS) >= cur.winR1 && Math.min(totalRows, v2 + REDRAW_ROWS) <= cur.winR2 && Math.max(1, h1 - REDRAW_COLS) >= cur.winC1 && Math.min(totalCols, h2 + REDRAW_COLS) <= cur.winC2) return;
    let r1 = Math.max(1, v1 - OVERSCAN);
    let r2 = Math.min(totalRows, v2 + OVERSCAN);
    let c1 = Math.max(1, h1 - OVERSCAN_COLS);
    let c2 = Math.min(totalCols, h2 + OVERSCAN_COLS);
    // A merge reaching into the window must render whole (its top-left carries the
    // value and the spans), so extend the window over intersecting merges.
    for (const m of sheet.merges ?? []) {
      const intersects = m.r2 >= r1 && m.r1 <= r2 && m.c2 >= c1 && m.c1 <= c2;
      if (!intersects) continue;
      if (m.r1 < r1) r1 = Math.max(1, m.r1);
      if (m.c1 < c1) c1 = Math.max(1, m.c1);
      if (m.r2 > r2) r2 = Math.min(totalRows, m.r2);
      if (m.c2 > c2) c2 = Math.min(totalCols, m.c2);
    }
    if (!force && r1 >= cur.winR1 && r2 <= cur.winR2 && c1 >= cur.winC1 && c2 <= cur.winC2) return;

    // Keep an in-progress edit alive across the re-render when its cell stays
    // near the window; a far-away edit commits (blur) before its DOM goes away.
    let pin: { r: number; c: number; val: string; ss: number | null; se: number | null } | null = null;
    const ae = document.activeElement;
    if (ae instanceof HTMLInputElement && scroller.contains(ae)) {
      const rc = ae.closest("td")?.getAttribute("data-rc");
      if (rc) {
        const [pr, pc] = rc.split(":").map(Number);
        pin = { r: pr!, c: pc!, val: ae.value, ss: ae.selectionStart, se: ae.selectionEnd };
        const nearR = pin.r >= r1 - 200 && pin.r <= r2 + 200;
        const nearC = pin.c >= c1 - 50 && pin.c <= c2 + 50;
        if (nearR && nearC) {
          r1 = Math.min(r1, pin.r);
          r2 = Math.max(r2, pin.r);
          c1 = Math.min(c1, pin.c);
          c2 = Math.max(c2, pin.c);
        } else {
          ae.blur();
          pin = null;
        }
      }
    }

    // With a SPLIT the boundary is between real viewports, so nothing is sticky inside any of them;
    // a freeze keeps the sticky rows / columns as before.
    const fr = sheet.paneSplit ? 0 : sheet.freeze?.rows ?? 0;
    const fc = sheet.paneSplit ? 0 : sheet.freeze?.cols ?? 0;
    const ec1 = Math.max(c1, fc + 1); // horizontal window starts after the frozen columns
    const er1 = Math.max(r1, fr + 1); // vertical window starts after the frozen rows

    const strips = stripsSupported && panes.length === 1 && !fr && !fc && cur.header && cur.rowHeader;
    stripRows = strips;

    // A vertical scroll within reach of the drawn rows: keep the rows that stay, build the new ones.
    const kept = cur.rows;
    if (!force && kept && kept.top.parentNode === tableEl && !!kept.strip === strips && kept.fr === fr && c1 === cur.winC1 && c2 === cur.winC2 && !sheet.merges?.length && r1 <= cur.winR2 && r2 >= cur.winR1) {
      for (const [r, tr] of kept.els) {
        if (r >= er1 && r <= r2) continue;
        for (const td of tr.querySelectorAll<HTMLElement>("td[data-rc]")) {
          cur.tds.delete(td.dataset.rc!);
          cur.inputs.delete(td.dataset.rc!);
        }
        tr.remove();
        stripRowOf.get(tr)?.remove();
        kept.els.delete(r);
      }
      const oldR1 = Math.max(cur.winR1, fr + 1);
      const first = kept.top.nextSibling;
      const sp = kept.strip;
      const sFirst = sp?.top.nextSibling ?? null;
      const put = (tr: HTMLTableRowElement, before: Node | null, sBefore: Node | null): void => {
        tableEl.insertBefore(tr, before);
        if (sp) sp.top.parentNode!.insertBefore(stripRowOf.get(tr)!, sBefore);
      };
      for (let r = er1; r <= r2 && r < oldR1; r++) if (rowShown(sheet, r)) { const tr = buildRow(sheet, r, ec1, c2, kept.fz); put(tr, first, sFirst); kept.els.set(r, tr); }
      for (let r = Math.max(er1, cur.winR2 + 1); r <= r2; r++) if (rowShown(sheet, r)) { const tr = buildRow(sheet, r, ec1, c2, kept.fz); put(tr, kept.bottom, sp?.bottom ?? null); kept.els.set(r, tr); }
      kept.top.style.height = `${Math.max(0, yOfRow(er1) - yOfRow(fr + 1))}px`;
      kept.bottom.style.height = `${Math.max(0, yOfRow(totalRows + 1) - yOfRow(r2 + 1))}px`;
      if (sp) {
        sp.top.style.height = kept.top.style.height;
        sp.bottom.style.height = kept.bottom.style.height;
      }
      cur.winR1 = r1;
      cur.winR2 = r2;
      // The table was never emptied, so the scroll position needs no restoring; reading it here
      // would force a layout of the whole table on every patch.
      paintSel();
      return;
    }

    cur.inputs = new Map();
    cur.tds = new Map();
    tableEl.textContent = "";

    // Column skeleton: row numbers, the frozen columns, a left spacer for the window's
    // horizontal offset, the window's columns, a right spacer. Frozen rows/columns render
    // regardless of the scroll position; the window covers only the rest.
    const gridW = xOfCol(totalCols + 1);
    const leftW = Math.max(0, xOfCol(ec1) - xOfCol(fc + 1)); // gap between frozen cols and window
    const rightW = Math.max(0, gridW - xOfCol(c2 + 1));
    const colgroup = document.createElement("colgroup");
    const addCol = (w: number) => {
      const col = document.createElement("col");
      col.style.width = `${w}px`;
      colgroup.appendChild(col);
      return col;
    };
    // Hidden columns are skipped everywhere (colgroup, header, cells) so they collapse.
    // The col elements are kept by column number for the resize grips.
    const colElByC = new Map<number, HTMLElement>();
    const paneRnW = cur.rowHeader ? rnW() : 0;
    if (cur.rowHeader) addCol(rnW());
    for (let c = 1; c <= fc; c++) if (!sheet.hiddenCols?.has(c)) colElByC.set(c, addCol(effColW(sheet, c)));
    addCol(leftW);
    for (let c = ec1; c <= c2; c++) if (!sheet.hiddenCols?.has(c)) colElByC.set(c, addCol(effColW(sheet, c)));
    addCol(rightW);
    tableEl.appendChild(colgroup);
    tableEl.style.width = `${paneRnW + gridW}px`;

    // A column header cell (letter, select-column click, resize grip).
    const makeColHead = (c: number, colEl: HTMLElement): HTMLTableCellElement => {
      const th = document.createElement("th");
      th.className = "colhead";
      th.dataset.c = String(c); // the pane divider snaps to these edges
      if (brkCols.has(c)) th.classList.add("pgbrk-left");
      th.textContent = colToLetters(c);
      th.title = t("selectColumn", { col: colToLetters(c) });
      th.addEventListener("click", () => {
        if (resizing) return;
        anchor = { r: 1, c };
        setSel(1, c, totalRows, c);
      });
      th.addEventListener("contextmenu", (e) => openLineMenu(e, "col", c));
      const grip = document.createElement("div");
      grip.className = "sheetedit-colgrip";
      grip.addEventListener("pointerdown", (e) => startColResize(e, c, colEl, sheet.colWidths?.get(c) ?? baseColW));
      th.appendChild(grip);
      return th;
    };

    const head = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner";
    corner.title = t("selectAll");
    corner.addEventListener("click", () => {
      anchor = { r: 1, c: 1 }; // a later shift-click extends from A1, not a stale anchor
      setSel(1, 1, totalRows, totalCols);
    });
    if (cur.rowHeader) head.appendChild(corner);
    for (let c = 1; c <= fc; c++) {
      if (sheet.hiddenCols?.has(c)) continue;
      const th = makeColHead(c, colElByC.get(c)!);
      freezeCell(th, { left: rnW() + xOfCol(c), z: 9 }); // header is already sticky-top
      head.appendChild(th);
    }
    head.appendChild(document.createElement("th")); // left spacer
    for (let c = ec1; c <= c2; c++) if (!sheet.hiddenCols?.has(c)) head.appendChild(makeColHead(c, colElByC.get(c)!));
    head.appendChild(document.createElement("th")); // right spacer
    // The pane below a split continues under the header the top pane already draws.
    const st = strips ? stripsFor(cur.scrollEl) : null;
    let stripHeadH = 0;
    if (st) {
      if (!st.col.isConnected) cur.scrollEl.append(st.col, st.row, st.corner);
      // The corner stays put on both axes; the header row keeps an empty cell in its place.
      const lead = document.createElement("td");
      lead.className = "sheetedit-rngap";
      const cornerRow = document.createElement("tr");
      cornerRow.appendChild(head.replaceChild(lead, corner));
      const cornerCols = document.createElement("colgroup");
      cornerCols.appendChild(document.createElement("col")).style.width = `${rnW()}px`;
      st.cornerTable.replaceChildren(cornerCols, cornerRow);
      st.cornerTable.style.width = `${rnW()}px`;
      const headCols = colgroup.cloneNode(true) as HTMLElement;
      colgroup.childNodes.forEach((col, i) => stripColOf.set(col as HTMLElement, headCols.childNodes[i] as HTMLElement));
      st.colTable.replaceChildren(headCols, head);
      st.colTable.style.width = tableEl.style.width;
      stripHeadH = head.offsetHeight; // the table leaves a gap this tall for it
      cornerRow.style.height = `${stripHeadH}px`;
      const gap = spacerRow(stripHeadH);
      gap.className = "sheetedit-headgap";
      (gap.firstChild as HTMLTableCellElement).colSpan = fc + (c2 - ec1 + 1) + 3;
      tableEl.appendChild(gap);
    } else {
      dropStrips(cur.scrollEl);
      if (cur.header) tableEl.appendChild(head);
    }

    // Frozen rows stick just below the header; measure the header height only when
    // needed (the read forces a layout on the still-empty table).
    const fz = { fr, fc, headerH: fr > 0 ? head.offsetHeight || 0 : 0 };

    const cellCols = fc + (c2 - ec1 + 1) + 3; // rownum + frozen cols + spacer + window + spacer
    for (let r = 1; r <= fr; r++) if (rowShown(sheet, r)) tableEl.appendChild(buildRow(sheet, r, ec1, c2, fz)); // frozen rows
    const topSpacer = document.createElement("tr");
    topSpacer.appendChild(document.createElement("td")).colSpan = cellCols;
    topSpacer.style.height = `${Math.max(0, yOfRow(er1) - yOfRow(fr + 1))}px`;
    tableEl.appendChild(topSpacer);
    let stripSpacers: { top: HTMLTableRowElement; bottom: HTMLTableRowElement } | undefined;
    if (st) {
      const numCols = document.createElement("colgroup");
      numCols.appendChild(document.createElement("col")).style.width = `${rnW()}px`;
      stripSpacers = { top: spacerRow(0), bottom: spacerRow(0) };
      stripSpacers.top.style.height = topSpacer.style.height;
      st.rowTable.replaceChildren(numCols, spacerRow(stripHeadH), stripSpacers.top);
      st.rowTable.style.width = `${rnW()}px`;
    }
    const els = new Map<number, HTMLTableRowElement>();
    for (let r = er1; r <= r2; r++) {
      if (!rowShown(sheet, r)) continue;
      const tr = tableEl.appendChild(buildRow(sheet, r, ec1, c2, fz));
      els.set(r, tr);
      if (st) st.rowTable.appendChild(stripRowOf.get(tr)!);
    }
    const bottomSpacer = document.createElement("tr");
    bottomSpacer.appendChild(document.createElement("td")).colSpan = cellCols;
    bottomSpacer.style.height = `${Math.max(0, yOfRow(totalRows + 1) - yOfRow(r2 + 1))}px`;
    tableEl.appendChild(bottomSpacer);
    if (st && stripSpacers) {
      stripSpacers.bottom.style.height = bottomSpacer.style.height;
      st.rowTable.appendChild(stripSpacers.bottom);
    }
    cur.rows = { els, top: topSpacer, bottom: bottomSpacer, fr, fz, strip: stripSpacers };

    cur.winR1 = r1;
    cur.winR2 = r2;
    cur.winC1 = c1;
    cur.winC2 = c2;

    // Any layout forced while the table was empty clamps the scroll position to 0;
    // the spacers are back, so put it back too.
    if (scroller.scrollTop !== keepTop) scroller.scrollTop = keepTop;
    if (scroller.scrollLeft !== keepLeft) scroller.scrollLeft = keepLeft;
    if (st) setStripRange(scroller);

    if (pin) {
      const inp = inputAt(key(pin.r, pin.c));
      if (inp && document.activeElement !== inp) {
        skipFocusValue = true;
        inp.focus({ preventScroll: true }); // focus-scroll would fight the window logic
        skipFocusValue = false;
        inp.value = pin.val;
        fxbar.setValue(pin.val);
        try {
          inp.setSelectionRange(pin.ss, pin.se);
        } catch {
          /* selection restore is best-effort */
        }
      }
    }
    paintSel();
  };

  /** Follow a cell hyperlink: open an external URL in a new tab, or jump to an internal
      "Sheet!A1" / defined-name target. */
  const openLink = (link: { href: string; internal?: boolean }): void => {
    if (!link.internal) {
      window.open(link.href, "_blank", "noopener,noreferrer");
      return;
    }
    let loc = link.href;
    if (wb.definedNames?.has(loc)) loc = wb.definedNames.get(loc)!;
    const m = /^(?:'([^']+)'|([^!]+))!(.+)$/.exec(loc);
    const sheetName = m ? (m[1] ?? m[2]) : undefined;
    const ref = (m ? m[3] : loc).replace(/\$/g, "").split(":")[0];
    if (sheetName) {
      const idx = wb.sheets.findIndex((s) => s.name === sheetName);
      if (idx >= 0) switchSheet(idx);
    }
    const p = parseA1Ref(ref);
    if (p) focusCell(p.row, p.col);
  };

  // Data-validation dropdowns: find the list validation covering a cell, and resolve its
  // allowed values (inline, or from a referenced range read live).
  const dvForCell = (sheet: Sheet, r: number, c: number): DataValidation | null => {
    for (const v of sheet.validations ?? [])
      if (v.ranges.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2)) return v;
    return null;
  };
  const resolveDvValues = (dv: DataValidation, home: Sheet): string[] => {
    if (dv.values) return dv.values;
    if (!dv.rangeRef) return [];
    let ref = dv.rangeRef;
    if (wb.definedNames?.has(ref)) ref = wb.definedNames.get(ref)!;
    const m = /^(?:'([^']+)'|([^!]+))!(.+)$/.exec(ref);
    const target = m ? wb.sheets.find((s) => s.name === (m[1] ?? m[2])) : home;
    const body = (m ? m[3] : ref).replace(/\$/g, "");
    if (!target) return [];
    const [a, b] = body.split(":");
    const p1 = parseA1Ref(a ?? "");
    const p2 = b ? parseA1Ref(b) : p1;
    if (!p1 || !p2) return [];
    const out: string[] = [];
    for (let r = p1.row; r <= p2.row; r++)
      for (let c = p1.col; c <= p2.col; c++) {
        const cell = getCell(target, r, c);
        const d = cell ? cellDisplay(cell) : "";
        if (d !== "") out.push(d);
      }
    return out;
  };
  /** A cell can carry several links, one per run. Offer them rather than silently following the
      first, which is what the grid used to do. */
  function openLinkMenu(td: HTMLElement, links: { text: string; link: { href: string; internal?: boolean } }[]): void {
    const menu = document.createElement("div");
    menu.className = "sheetedit-pop sheetedit-dvmenu";
    for (const { text, link } of links) {
      const it = document.createElement("button");
      it.type = "button";
      it.className = "sheetedit-pop-item";
      it.textContent = text.trim() || link.href;
      it.title = link.href;
      it.addEventListener("click", () => { menu.remove(); openLink(link); });
      menu.appendChild(it);
    }
    wrap.appendChild(menu);
    const rect = td.getBoundingClientRect();
    menu.style.left = `${Math.min(rect.left, window.innerWidth - menu.offsetWidth - 6)}px`;
    menu.style.top = `${rect.bottom + 2}px`;
    const close = (e: MouseEvent): void => { if (!menu.contains(e.target as Node)) { menu.remove(); document.removeEventListener("mousedown", close); } };
    setTimeout(() => document.addEventListener("mousedown", close), 0);
  }

  function openDvMenu(td: HTMLElement, r: number, c: number, dv: DataValidation): void {
    const values = resolveDvValues(dv, wb.sheets[active]!);
    const menu = document.createElement("div");
    menu.className = "sheetedit-pop sheetedit-dvmenu";
    const add = (label: string, val: string): void => {
      const it = document.createElement("button");
      it.type = "button";
      it.className = "sheetedit-pop-item";
      it.textContent = label;
      it.addEventListener("click", () => { menu.remove(); commitValue(r, c, val); });
      menu.appendChild(it);
    };
    if (dv.allowBlank) add(t("dvBlank"), "");
    for (const v of values) add(regionalOn ? localNumberInput(v) : v, v);
    if (!values.length && !dv.allowBlank) { const e = document.createElement("div"); e.className = "sheetedit-pop-item"; e.style.opacity = ".6"; e.textContent = t("dvEmpty"); menu.appendChild(e); }
    wrap.appendChild(menu);
    const rect = td.getBoundingClientRect();
    menu.style.left = `${Math.min(rect.left, window.innerWidth - menu.offsetWidth - 6)}px`;
    menu.style.top = `${rect.bottom + 2}px`;
    const close = (e: MouseEvent): void => { if (!menu.contains(e.target as Node)) { menu.remove(); document.removeEventListener("mousedown", close); } };
    setTimeout(() => document.addEventListener("mousedown", close), 0);
  }

  // ---- Sort & filter (autofilter) ----
  const columnValues = (sheet: Sheet, col: number): string[] => columnFilterValues(sheet, col);
  // Recompute which data rows are hidden from the per-column value filters, write the row-hidden
  // state, and re-render.
  const recomputeFilter = (sheet: Sheet): void => {
    const af = sheet.autoFilter; if (!af) return;
    const hidden = filterHiddenRows(sheet);
    for (let r = af.r1 + 1; r <= af.r2; r++) {
      const wasHidden = sheet.filterHidden?.has(r) ?? false;
      if (hidden.has(r) !== wasHidden && wb.kind === "xlsx") setXlsxRowHidden(sheet, r, hidden.has(r));
    }
    sheet.filterHidden = hidden.size ? hidden : undefined;
    // ODS persists row visibility from the model on save; flag the sheet so it is re-emitted.
    if (wb.kind === "ods") sheet.odsDirty = true;
    mark();
    renderGrid();
  };
  // Sort the autofilter data rows by a column. The ordering itself lives in range-ops, shared with
  // VBA's Range.Sort so the two cannot disagree about what "sorted" means.
  const sortByColumn = (sheet: Sheet, col: number, asc: boolean): void => {
    const af = sheet.autoFilter; if (!af) return;
    const r0 = af.r1 + 1;
    if (af.r2 <= r0) return;
    // Sorting rewrites the data rows, so it needs both the sort permission and writable cells.
    if (!allowAction("sort")) return;
    if (!allowRangeEdit({ r1: r0, c1: af.c1, r2: af.r2, c2: af.c2 })) return;
    const rect = { r1: af.r1, c1: af.c1, r2: af.r2, c2: af.c2 };
    recordCells(sortedPositions(rect, true), () => sortRange(sheet, rect, [{ col, ascending: asc }], true));
    recalc(wb);
    sheet.filters = undefined; sheet.filterHidden = undefined; // sort invalidates the value filter
    mark();
    renderGrid();
  };

  function openFilterMenu(td: HTMLElement, col: number): void {
    const sheet = wb.sheets[active]!;
    const menu = document.createElement("div");
    menu.className = "sheetedit-pop sheetedit-filtermenu";
    const btn = (label: string, fn: () => void): void => { const b = document.createElement("button"); b.type = "button"; b.className = "sheetedit-pop-item"; b.textContent = label; b.addEventListener("click", () => { menu.remove(); fn(); }); menu.appendChild(b); };
    btn(t("filterSortAsc"), () => sortByColumn(sheet, col, true));
    btn(t("filterSortDesc"), () => sortByColumn(sheet, col, false));
    const sep = document.createElement("div"); sep.className = "sheetedit-pop-sep"; menu.appendChild(sep);
    const values = columnValues(sheet, col);
    const active0 = sheet.filters?.get(col);
    const list = document.createElement("div"); list.className = "sheetedit-filter-list";
    const boxes: HTMLInputElement[] = [];
    const allWrap = document.createElement("label"); allWrap.className = "sheetedit-filter-opt";
    const allCb = document.createElement("input"); allCb.type = "checkbox"; allCb.checked = !active0;
    allCb.addEventListener("change", () => boxes.forEach((b) => { b.checked = allCb.checked; }));
    allWrap.append(allCb, Object.assign(document.createElement("span"), { textContent: t("filterSelectAll") }));
    list.appendChild(allWrap);
    for (const v of values) {
      const l = document.createElement("label"); l.className = "sheetedit-filter-opt";
      const cb = document.createElement("input"); cb.type = "checkbox"; cb.checked = !active0 || active0.has(v);
      boxes.push(cb);
      l.append(cb, Object.assign(document.createElement("span"), { textContent: v === "" ? t("filterBlanks") : v }));
      list.appendChild(l);
    }
    menu.appendChild(list);
    const foot = document.createElement("div"); foot.className = "sheetedit-filter-foot";
    const ok = document.createElement("button"); ok.type = "button"; ok.className = "sheetedit-chart-btn primary"; ok.textContent = t("chartApply");
    ok.addEventListener("click", () => {
      menu.remove();
      const allowed = new Set<string>(); values.forEach((v, i) => { if (boxes[i]!.checked) allowed.add(v); });
      sheet.filters ??= new Map();
      if (allowed.size === values.length) sheet.filters.delete(col); else sheet.filters.set(col, allowed);
      if (!sheet.filters.size) sheet.filters = undefined;
      recomputeFilter(sheet);
    });
    foot.appendChild(ok);
    menu.appendChild(foot);
    wrap.appendChild(menu);
    const rect = td.getBoundingClientRect();
    menu.style.left = `${Math.min(rect.left, window.innerWidth - menu.offsetWidth - 6)}px`;
    menu.style.top = `${rect.bottom + 2}px`;
    const close = (e: MouseEvent): void => { if (!menu.contains(e.target as Node)) { menu.remove(); document.removeEventListener("mousedown", close); } };
    setTimeout(() => document.addEventListener("mousedown", close), 0);
  }

  // Toggle the autofilter over the current selection (or the used range), or clear it.
  // Excel's "current region": the contiguous block of non-empty cells containing the active cell,
  // bounded by empty rows/columns and the used range. Used as the filter range when the user has
  // not explicitly selected one, so a filter is scoped to the data table, not the whole sheet.
  const currentRegion = (sheet: Sheet, r0: number, c0: number): { r1: number; c1: number; r2: number; c2: number } => {
    const has = (r: number, c: number): boolean => { const v = getCell(sheet, r, c); return !!v && v.value !== "" && v.kind !== "blank"; };
    const rowHas = (r: number, a: number, b: number): boolean => { for (let c = a; c <= b; c++) if (has(r, c)) return true; return false; };
    const colHas = (c: number, a: number, b: number): boolean => { for (let r = a; r <= b; r++) if (has(r, c)) return true; return false; };
    let r1 = r0, c1 = c0, r2 = r0, c2 = c0;
    const maxR = Math.max(1, sheet.maxRow), maxC = Math.max(1, sheet.maxCol);
    let grew = true;
    while (grew) {
      grew = false;
      if (r1 > 1 && rowHas(r1 - 1, c1, c2)) { r1--; grew = true; }
      if (r2 < maxR && rowHas(r2 + 1, c1, c2)) { r2++; grew = true; }
      if (c1 > 1 && colHas(c1 - 1, r1, r2)) { c1--; grew = true; }
      if (c2 < maxC && colHas(c2 + 1, r1, r2)) { c2++; grew = true; }
    }
    return { r1, c1, r2, c2 };
  };

  const toggleAutoFilter = (): void => {
    const sheet = wb.sheets[active]!;
    if (wb.kind !== "xlsx" && wb.kind !== "ods") return;
    if (sheet.autoFilter) {
      if (wb.kind === "xlsx") { setXlsxAutoFilter(sheet, null); if (sheet.filterHidden) for (const r of sheet.filterHidden) setXlsxRowHidden(sheet, r, false); }
      else setOdsAutoFilter(wb, sheet, null);
      sheet.autoFilter = undefined; sheet.filters = undefined; sheet.filterHidden = undefined;
    } else {
      const s = getSelRect();
      // Explicit multi-cell selection wins; otherwise scope to the data region around the cell.
      const range = (s.r2 > s.r1 || s.c2 > s.c1) ? s : currentRegion(sheet, s.r1, s.c1);
      sheet.autoFilter = range;
      if (wb.kind === "xlsx") setXlsxAutoFilter(sheet, `${colToLetters(range.c1)}${range.r1}:${colToLetters(range.c2)}${range.r2}`);
      else setOdsAutoFilter(wb, sheet, range);
    }
    mark();
    renderGrid();
  };


  const { openPivotMenu, openPivotDialog, closeMenu: closePivotMenu, applySlicer, applyTimeline, addTableSlicer } = setupPivotUi({
    wb, wrap,
    active: () => active,
    getSelRect,
    mark: () => mark(),
    renderGrid: () => renderGrid(),
    switchSheet: (i) => switchSheet(i),
    refreshPivotLayer: () => pivotLayer.refresh(),
    refreshSlicers: () => slicerLayer.refresh(),
    setRowHidden: (sheet, row, hidden) => { if (wb.kind === "xlsx") setXlsxRowHidden(sheet, row, hidden); else { (sheet.hiddenRows ??= new Set())[hidden ? "add" : "delete"](row); sheet.odsDirty = true; } },
    currentRegion: (sheet, r, c) => currentRegion(sheet, r, c),
    chartsOn,
    chartInsert: (rect) => chartUi.openInsert(rect),
  });
  // The sparkline hosted by the single focused cell, if any (drives the float-bar actions).
  const focusedSparkline = (): { r: number; c: number } | null => {
    const s = getSelRect();
    if (s.r1 !== s.r2 || s.c1 !== s.c2) return null;
    const sheet = wb.sheets[active]!;
    return sheet.sparklines?.some((sp) => sp.host.r === s.r1 && sp.host.c === s.c1) ? { r: s.r1, c: s.c1 } : null;
  };
  const sparkSingle = (sheet: Sheet, host: { r: number; c: number }, spec: Parameters<typeof setXlsxSparkline>[2]): void => {
    if (wb.kind === "ods") setOdsSparkline(sheet, host, spec);
    else setXlsxSparkline(sheet, host, spec);
  };
  const deleteFocusedSparkline = (): void => {
    const h = focusedSparkline();
    if (!h) return;
    sparkSingle(wb.sheets[active]!, h, null);
    mark(); renderGrid();
  };

  const { openLinkDialog, openDvDialog, openCfDialog, openSparkDialog, insertShape, openNoteDialog } = setupDialogs({
    wb, wrap,
    active: () => active,
    getSelRect,
    mark: () => mark(),
    renderGrid: () => renderGrid(),
    refreshShapes: () => shapeLayer.refresh(),
    viewBox: (w, h) => centredAnchor(w, h),
    applySparkline: (sheet, host, spec) => sparkSingle(sheet, host, spec),
  });

  // --- defined names: the Name Manager and the name box ----------------------------
  const nameRows = (): NameRow[] => [
    ...[...(wb.definedNames ?? new Map<string, string>())].map(([name, ref]) => ({ name, ref })),
    ...(wb.localNames ?? []).map((n) => ({ name: n.name, ref: n.ref, sheet: n.sheet })),
  ];
  const selectionRef = (): string => absoluteRangeRef(wb.sheets[active]!.name, getSelRect());
  /** Add, edit or delete a workbook-level name as one undo step; a rename follows into formulas. */
  const changeName = (from: string | null, to: { name: string; ref: string } | null): void => {
    const before = new Map(wb.definedNames ?? []);
    const after = new Map<string, string>();
    const fromKey = from != null ? findName(before, from) : undefined;
    for (const [k, v] of before) {
      if (k !== fromKey) after.set(k, v);
      else if (to) after.set(to.name, to.ref); // an edit keeps the name's place in the list
    }
    if (to && fromKey == null) after.set(to.name, to.ref);
    // Formulas naming the old name are rewritten, so a rename does not leave them at #NAME?.
    const rewrites: { sheet: Sheet; cell: Cell; was: string; now: string }[] = [];
    if (fromKey != null && to && to.name !== fromKey) {
      loadAllSheets(wb);
      for (const sheet of wb.sheets)
        for (const cell of sheet.cells.values())
          if (cell.formula != null && formulaUsesName(cell.formula, fromKey))
            rewrites.push({ sheet, cell, was: cell.formula, now: renameInFormula(cell.formula, fromKey, to.name) });
    }
    const setNames = (m: Map<string, string>, which: "was" | "now"): void => {
      wb.definedNames = new Map(m);
      wb.namesDirty = true;
      for (const rw of rewrites) {
        rw.cell.formula = rw[which];
        rw.cell.edited = true;
        rw.cell.fDirty = true;
        if (wb.kind === "ods") rw.sheet.odsDirty = true;
      }
    };
    recordWorkbook(() => setNames(after, "now"), () => setNames(before, "was"));
    if (rewrites.length)
      options.onCellsChanged?.(rewrites.map((rw) => ({ sheet: rw.sheet.cid ?? rw.sheet.name, r: rw.cell.row, c: rw.cell.col, input: inputOf(rw.sheet, rw.cell.row, rw.cell.col), fmt: formatOf(rw.sheet, rw.cell.row, rw.cell.col) })));
    recalc(wb);
    mark();
    renderGrid();
    syncNameBox();
  };
  const openNames = (startNew = false): void => {
    openNameManager({ wrap, rows: nameRows, selectionRef, apply: changeName }, { startNew });
  };
  /** Select a rectangle on a sheet (by name, or the active one) and bring it into view. */
  const goToRange = (sheetName: string | undefined, r: { r1: number; c1: number; r2: number; c2: number }): boolean => {
    const idx = sheetName != null ? wb.sheets.findIndex((sh) => sh.name.toLowerCase() === sheetName.toLowerCase()) : active;
    if (idx < 0) return false;
    switchSheet(idx);
    focusCell(r.r1, r.c1);
    activeCell = { r: r.r1, c: r.c1 };
    anchor = { r: r.r1, c: r.c1 };
    setSel(r.r1, r.c1, r.r2, r.c2);
    return true;
  };
  /** The name box took Enter: go to a name, a cell or a range, or define a new name (as Excel). */
  const nameBoxEnter = (text: string): void => {
    const done = (): void => { fxbar.refInput.blur(); syncNameBox(); };
    if (!text) return done();
    const key = caps.definedNames ? findName(wb.definedNames, text) : undefined;
    const local = caps.definedNames ? wb.localNames?.find((n) => n.sheet === wb.sheets[active]?.name && n.name.toLowerCase() === text.toLowerCase()) : undefined;
    const target = local?.ref ?? (key != null ? wb.definedNames!.get(key)! : text);
    const range = parseRangeRef(target);
    if (range) {
      if (!goToRange(range.sheet, range.rect)) showNotice(t("nameBoxBad", { text }));
      return done();
    }
    if (key != null || local) {
      showNotice(t("nameNotRange", { name: text }));
      return done();
    }
    const bad = caps.definedNames && !looksLikeCellRef(text) ? nameError(text, wb.definedNames?.keys() ?? []) : "chars";
    if (bad) {
      showNotice(t("nameBoxBad", { text }));
      return done();
    }
    changeName(null, { name: text, ref: selectionRef() });
    showNotice(t("nameDefined", { name: text }));
    done();
  };
  /** The name box shows the selection's name when it is exactly a named range, else the cell. */
  syncNameBox = (): void => {
    const sheetName = wb.sheets[active]?.name;
    let shown: string | undefined;
    if (sel && wb.definedNames?.size && sheetName != null) {
      for (const [name, ref] of wb.definedNames) {
        const p = parseRangeRef(ref);
        if (!p || (p.sheet ?? sheetName).toLowerCase() !== sheetName.toLowerCase()) continue;
        const r = p.rect;
        if (r.r1 === sel.r1 && r.c1 === sel.c1 && r.r2 === sel.r2 && r.c2 === sel.c2) { shown = name; break; }
      }
    }
    const at = activeCell ?? (sel ? { r: sel.r1, c: sel.c1 } : null);
    fxbar.setRef(shown ?? (at ? refName(at.r, at.c) : ""));
  };

  // Comment popover: shown while hovering a cell that carries notes / threaded comments.
  let commentPop: HTMLElement | null = null;
  const hideComment = (): void => { commentPop?.remove(); commentPop = null; };
  const showComment = (td: HTMLElement, comments: { author?: string; text: string }[]): void => {
    hideComment();
    const pop = document.createElement("div");
    pop.className = "sheetedit-compop";
    for (const cm of comments) {
      const block = document.createElement("div");
      block.className = "sheetedit-comitem";
      if (cm.author) { const a = document.createElement("div"); a.className = "sheetedit-comauthor"; a.textContent = cm.author; block.appendChild(a); }
      const txt = document.createElement("div");
      txt.className = "sheetedit-comtext";
      txt.textContent = cm.text;
      block.appendChild(txt);
      pop.appendChild(block);
    }
    wrap.appendChild(pop);
    const rect = td.getBoundingClientRect();
    pop.style.left = `${Math.min(rect.right + 4, window.innerWidth - pop.offsetWidth - 8)}px`;
    pop.style.top = `${Math.min(rect.top, window.innerHeight - pop.offsetHeight - 8)}px`;
    commentPop = pop;
  };

  /** Focus a cell, scrolling it into the rendered window first if needed. */
  const focusCell = (r: number, c: number): void => {
    if (r < 1 || c < 1 || r > totalRows || c > totalCols) return;
    let inp = inputAt(key(r, c));
    if (!inp) {
      const y = yOfRow(r);
      const x = rnW() + xOfCol(c);
      if (y < gridScroll.scrollTop) gridScroll.scrollTop = y;
      else if (y > gridScroll.scrollTop + viewportH() - ROW_H * 2)
        gridScroll.scrollTop = Math.max(0, y - Math.max(ROW_H * 2, viewportH() - ROW_H * 2));
      if (x < gridScroll.scrollLeft + rnW()) gridScroll.scrollLeft = Math.max(0, x - rnW());
      else if (x > gridScroll.scrollLeft + viewportW() - COL_W)
        gridScroll.scrollLeft = Math.max(0, x - Math.max(COL_W, viewportW() - COL_W * 2));
      renderWindow(true);
      inp = inputAt(key(r, c));
    }
    inp?.focus({ preventScroll: true });
  };

  // A plain timeout throttle: requestAnimationFrame stalls in occluded windows,
  // which would leave the window stale after a programmatic scroll.
  // Clipboard events land on the focused element and bubble to the document.
  // Grid inputs, and the body after a drag selection blurred the grid, both
  // resolve here; the formula bar keeps its native text behavior.
  const onDocCopy = (e: ClipboardEvent) => {
    const tgt = e.target as HTMLElement | null;
    if (tgt?.closest?.(".sheetedit-fxbar")) return;
    const inWrap = tgt instanceof Node && wrap.contains(tgt);
    if (inWrap || tgt === document.body) copyRange(e);
  };
  const onDocPaste = (e: ClipboardEvent) => {
    const tgt = e.target as HTMLElement | null;
    if (tgt?.closest?.(".sheetedit-fxbar")) return;
    const td = tgt?.closest?.("td[data-rc]") as HTMLElement | null;
    if (td && wrap.contains(td)) {
      const [r, c] = (td.dataset.rc ?? "").split(":").map(Number);
      if (r && c) pasteTsv(e, r, c);
      return;
    }
    if (tgt === document.body && sel) pasteTsv(e, sel.r1, sel.c1);
  };
  /** True when the grid, rather than the formula bar or the page around it, owns this event. */
  const gridOwns = (e: Event): boolean => {
    const tgt = e.target as HTMLElement | null;
    if (tgt?.closest?.(".sheetedit-fxbar")) return false;
    if (tgt && tgt !== document.body && !wrap.contains(tgt)) return false;
    return !!sel;
  };
  // Delete empties the selected cells, as a spreadsheet does. It used to be handled on the cell's
  // own input, which a drag selection has blurred, so clearing a block you had just selected did
  // nothing at all. While a cell is actually being edited the key belongs to the caret.
  /** Text selected inside the focused cell: the key belongs to that text, not to the cells. */
  const editingText = (e: Event): boolean => {
    const tgt = e.target as HTMLElement | null;
    return tgt instanceof HTMLInputElement && !!tgt.closest("td[data-rc]") && tgt.selectionStart !== tgt.selectionEnd;
  };
  const onDocKeyDown = (e: KeyboardEvent) => {
    if (editCell || !gridOwns(e)) return;
    if ((e.key === "Delete" || e.key === "Backspace") && !e.ctrlKey && !e.metaKey && !e.altKey) {
      if (editingText(e)) return;
      e.preventDefault();
      clearRange(sel!);
      return;
    }
    // Undo and redo, which were on the cell's input too: after a drag, a move or a Delete the
    // grid holds no focus, and ctrl+Z reached nothing.
    if ((e.ctrlKey || e.metaKey) && !e.altKey && e.key.toLowerCase() === "z") {
      e.preventDefault();
      if (e.shiftKey) doRedo();
      else doUndo();
      return;
    }
    if ((e.ctrlKey || e.metaKey) && !e.altKey && e.key.toLowerCase() === "y") {
      e.preventDefault();
      doRedo();
      return;
    }
    // Cut, which is how a block of cells is moved: take the text, then empty the cells. The
    // browser raises no cut event of its own once a drag selection has blurred the grid, and
    // preventing the key keeps it from raising one later over cells that are already empty.
    if ((e.ctrlKey || e.metaKey) && !e.altKey && e.key.toLowerCase() === "x") {
      if (editingText(e)) return; // cutting text out of a cell, not the cells themselves
      const text = selectionTsv();
      if (!text) return;
      e.preventDefault();
      toClipboard(text);
      clearRange(sel!);
    }
  };
  document.addEventListener("keydown", onDocKeyDown);
  document.addEventListener("copy", onDocCopy);
  document.addEventListener("paste", onDocPaste);

  let scrollScheduled = false;
  /** Scrolling to the end of the sheet extends it. The grid used to stop dead at the last row the
      file mentions, and getting past it meant finding a "+ rows" button: a spreadsheet is supposed
      to keep going. One chunk per arrival at the edge, never past the format's own limits. */
  /** Rows added at the bottom only lengthen the bottom spacers: a whole redraw per wheel burst
      into the empty rows cost about 40 ms on a desktop. False when a pane has no kept window. */
  const growRowsInPlace = (): boolean => {
    const sheet = wb.sheets[active];
    if (!sheet || panes.some((p) => p.tableEl && !(p.rows && p.rows.bottom.parentNode === p.tableEl))) return false;
    totalRows = renderedRows = Math.min(caps.maxRows, Math.max(ROWS_MIN, sheet.maxRow + 6, drawingExtent(sheet).rows) + extraRows);
    for (const p of panes) {
      if (!p.rows) continue;
      p.rows.bottom.style.height = `${Math.max(0, yOfRow(totalRows + 1) - yOfRow(p.winR2 + 1))}px`;
      if (p.rows.strip) p.rows.strip.bottom.style.height = p.rows.bottom.style.height;
    }
    if (stripRows) setStripRange(gridScroll);
    return true;
  };
  const growAtEdge = (el: HTMLElement): "rows" | "cols" | null => {
    let grew: "rows" | "cols" | null = null;
    // Each axis is judged on its own, and only where there is something to scroll: a pane whose
    // rows already fit is at its bottom edge at all times, and would otherwise grow a chunk every
    // time the user scrolled it sideways.
    const canDown = el.scrollHeight > el.clientHeight + 1;
    const canRight = el.scrollWidth > el.clientWidth + 1;
    if (canDown && el.scrollHeight - el.scrollTop - el.clientHeight < EDGE_GROW && totalRows < caps.maxRows) {
      extraRows += ROW_CHUNK;
      grew = "rows";
    }
    if (canRight && el.scrollWidth - el.scrollLeft - el.clientWidth < EDGE_GROW && totalCols < caps.maxCols) {
      extraCols += COL_CHUNK;
      grew = "cols"; // new columns change the column skeleton: a whole redraw
    }
    return grew;
  };

  /** A sheet shorter or narrower than the screen has no edge to scroll to, so it could never grow
      (a new sheet on a tall phone): pad it until it overflows. */
  const fillViewport = (): boolean => {
    const el = mainPane.scrollEl;
    if (!el.clientHeight || !el.clientWidth) return false; // not laid out yet, or no layout at all
    let grew = false;
    if (!rowsUnbounded && el.scrollHeight <= el.clientHeight + EDGE_GROW && totalRows < caps.maxRows) {
      extraRows += ROW_CHUNK;
      grew = true;
    }
    if (!colsUnbounded && el.scrollWidth <= el.clientWidth + EDGE_GROW && totalCols < caps.maxCols) {
      extraCols += COL_CHUNK;
      grew = true;
    }
    return grew;
  };
  let filling = false;
  // A host with no size of its own grows with the grid, so the grid never overflows it: filling
  // that axis would add rows on every render, without end. Found once, it stops until a resize.
  let rowsUnbounded = false;
  let colsUnbounded = false;
  const fillScreen = (): void => {
    if (filling) return;
    filling = true;
    try {
      const el = mainPane.scrollEl;
      for (let pass = 0; pass < 50; pass++) {
        const [h, w, rows, cols] = [el.clientHeight, el.clientWidth, extraRows, extraCols];
        if (!fillViewport()) break;
        renderGrid();
        const tall = extraRows > rows && el.clientHeight > h;
        const wide = extraCols > cols && el.clientWidth > w;
        if (tall) { extraRows = rows; rowsUnbounded = true; }
        if (wide) { extraCols = cols; colsUnbounded = true; }
        if (tall || wide) {
          renderGrid();
          break;
        }
      }
    } finally {
      filling = false;
    }
  };

  const onPaneScroll = (pane: Pane) => () => {
    shareScroll(pane); // the panes sharing this axis follow along
    if (scrollScheduled) return;
    scrollScheduled = true;
    setTimeout(() => {
      scrollScheduled = false;
      // A grown sheet is a new set of spacers: re-render it whole rather than patch the window.
      // Mid-pinch the sheet does not grow (a whole re-render a frame); the release does it once.
      const grew = pinch ? null : growAtEdge(pane.scrollEl);
      if (grew === "cols" || (grew === "rows" && !growRowsInPlace())) renderGrid();
      else for (const p of panes) renderPane(p); // a shared axis moved the neighbours too
    }, 16);
  };
  for (const p of [mainPane, splitPane, rightPane, rightSplitPane]) {
    p.scrollEl.addEventListener("scroll", onPaneScroll(p));
    p.scrollEl.addEventListener("pointerdown", () => { lastPane = p; }, true);
  }

  /**
   * Committing on blur can re-render the grid, which detaches the cell the focus is moving to (a
   * click, tap or Tab): focus then lands nowhere and the next keystrokes are lost. Follow it.
   */
  const refocusAfter = (e?: FocusEvent): void => {
    const next = e?.relatedTarget instanceof HTMLInputElement ? e.relatedTarget : null;
    const rc = next?.closest("td")?.getAttribute("data-rc");
    if (!next || !rc) return;
    const sheet = wb.sheets[active];
    setTimeout(() => {
      if (next.isConnected || wb.sheets[active] !== sheet) return;
      const ae = document.activeElement;
      if (ae && ae !== document.body) return; // focus went somewhere on purpose
      inputAt(rc)?.focus({ preventScroll: true });
    });
  };
  /** The grid cell being typed into, with its text and caret (a rebuild would lose them). */
  const pendingCell = (): { sheet: Sheet; r: number; c: number; val: string; ss: number | null; se: number | null } | null => {
    const ae = document.activeElement;
    if (!(ae instanceof HTMLInputElement) || !panes.some((p) => p.scrollEl.contains(ae))) return null;
    const rc = ae.closest("td")?.getAttribute("data-rc");
    if (!rc) return null;
    const [r, c] = rc.split(":").map(Number);
    if (!isEditing(r!, c!)) return null; // only selected: an undo or a sort may have changed it
    return { sheet: wb.sheets[active]!, r: r!, c: c!, val: ae.value, ss: ae.selectionStart, se: ae.selectionEnd };
  };
  const restorePending = (pin: NonNullable<ReturnType<typeof pendingCell>>): void => {
    const inp = inputAt(key(pin.r, pin.c));
    if (!inp) {
      // Out of the new window: commit what was typed rather than drop it.
      if (isEditing(pin.r, pin.c) && pin.val !== rawOf(pin.r, pin.c)) setTimeout(() => { if (wb.sheets[active] === pin.sheet) commitValue(pin.r, pin.c, fromTyped(pin.val)); });
      endEditing();
      return;
    }
    if (document.activeElement === inp) return;
    skipFocusValue = true;
    inp.focus({ preventScroll: true });
    skipFocusValue = false;
    inp.value = pin.val;
    fxbar.setValue(pin.val);
    try { inp.setSelectionRange(pin.ss, pin.se); } catch { /* selection restore is best-effort */ }
  };
  /** The text being typed into a cell (or the formula bar) that has not been committed yet. */
  const uncommitted = (): { r: number; c: number; val: string } | null => {
    if (!editCell) return null;
    const { r, c } = editCell;
    const ae = document.activeElement;
    const inp = inputAt(key(r, c));
    const val = ae === fxbar.input ? fxbar.input.value : ae === inp && inp ? inp.value : null;
    if (val == null) return null;
    const before = rawOf(r, c);
    return val === before || val === singleLine(before) ? null : { r, c, val };
  };
  /** Commits a pending edit so a save includes it; the cell stays in edit with its text and caret. */
  const flushEdit = (): void => {
    const p = uncommitted();
    if (!p) return;
    const ae = document.activeElement as HTMLInputElement;
    const [ss, se] = [ae.selectionStart, ae.selectionEnd];
    commitValue(p.r, p.c, fromTyped(p.val));
    const inp = inputAt(key(p.r, p.c));
    if (inp) inp.value = p.val; // refreshDisplays put the formatted value back
    if (document.activeElement === inp || document.activeElement === fxbar.input) {
      fxbar.setValue(p.val);
      try { (document.activeElement as HTMLInputElement).setSelectionRange(ss, se); } catch { /* best-effort */ }
    }
    beginEditing(p.r, p.c);
  };
  const renderGrid = () => {
    const sheet = wb.sheets[active];
    if (!sheet) return;
    // Clearing the grid drops the focused input: keep the cell being typed into, text and caret.
    const pin = pendingCell();
    for (const p of panes) { p.inputs = new Map(); p.tds = new Map(); }
    // A sheet laid out as a document turns its gridlines off; only the borders it draws itself stay.
    wrap.classList.toggle("sheetedit-nogrid", !!sheet.hideGridLines);
    // Draw the grid in the workbook's own default font, not the UI's: the column widths in the
    // file were measured against that font, so a wider stand-in pushes text out of its cells.
    wrap.style.setProperty("--sheetedit-cell-font", fontStack(wb.defaultFontName) || "");
    const keepTop = gridScroll.scrollTop;
    const keepLeft = gridScroll.scrollLeft;
    gridScroll.innerHTML = "";
    const drawn = drawingExtent(sheet);
    totalRows = Math.min(caps.maxRows, Math.max(ROWS_MIN, sheet.maxRow + 6, drawn.rows) + extraRows);
    totalCols = Math.min(caps.maxCols, Math.max(COLS_MIN, sheet.maxCol + 2, drawn.cols) + extraCols);
    renderedRows = totalRows;
    renderedCols = totalCols;
    condVisuals = sheet.condFormats?.length && !sheet.macroSheet ? computeCondVisuals(sheet, { evaluator: makeFormulaEvaluator(wb), sheetName: sheet.name }, dateToSerial(new Date().getFullYear(), new Date().getMonth() + 1, new Date().getDate())) : new Map();
    sparkAt = new Map();
    for (const sp of sheet.sparklines ?? []) sparkAt.set(key(sp.host.r, sp.host.c), sp);
    brkRows = new Set(sheet.printSetup?.rowBreaks ?? []);
    brkCols = new Set(sheet.printSetup?.colBreaks ?? []);
    // Only an explicit print area is drawn; the implicit "whole used range" is not a boundary the
    // user set, so outlining it would be noise.
    printAreas = sheet.printSetup?.printArea ?? [];
    computeWrapHeights(sheet); // measure wrap cells so rows grow to fit
    rebuildSizeIndexes(sheet);
    spilledRows.clear();

    // Merged ranges: the top-left cell spans; covered cells are not rendered.
    coveredSet = new Set<string>();
    spanAtMap = new Map<string, { rs: number; cs: number }>();
    mergeAtMap = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
    mergeStartAt = new Map<string, { r: number; c: number }>();
    for (const m of sheet.merges ?? []) {
      // Span the lines that are DRAWN. A hidden column inside a merge is not rendered, so counting
      // it pushes the merge one column too wide and shunts the rest of the row along with it.
      let rs = 0, cs = 0;
      for (let r = m.r1; r <= m.r2; r++) if (rowShown(sheet, r)) rs++;
      for (let c = m.c1; c <= m.c2; c++) if (!sheet.hiddenCols?.has(c)) cs++;
      // Where the merge is DRAWN: its first visible cell, which is not always its top-left one.
      // A merge whose top-left is in a hidden column still shows over the columns that are not
      // hidden - and used to vanish entirely, because the only cell that renders it was skipped.
      let vr = -1, vc = -1;
      for (let r = m.r1; r <= m.r2 && vr < 0; r++) if (rowShown(sheet, r)) vr = r;
      for (let c = m.c1; c <= m.c2 && vc < 0; c++) if (!sheet.hiddenCols?.has(c)) vc = c;
      if (vr < 0 || vc < 0) continue; // every line of it is hidden: nothing to draw
      // The value and the style stay the top-left cell's, so the td is still keyed to it.
      spanAtMap.set(key(m.r1, m.c1), { rs: Math.max(1, rs), cs: Math.max(1, cs) });
      mergeAtMap.set(key(m.r1, m.c1), m);
      mergeStartAt.set(key(vr, vc), { r: m.r1, c: m.c1 });
      for (let r = m.r1; r <= m.r2; r++)
        for (let c = m.c1; c <= m.c2; c++) coveredSet.add(key(r, c));
    }

    const table = document.createElement("table");
    table.className = "sheetedit-table";
    mainPane.tableEl = table;
    gridScroll.appendChild(table);
    layoutPanes(sheet);
    // Every active pane past the main one gets its own table.
    for (const p of panes) {
      if (p === mainPane) continue;
      p.scrollEl.innerHTML = "";
      const t = document.createElement("table");
      t.className = "sheetedit-table";
      p.tableEl = t;
      p.scrollEl.appendChild(t);
    }

    for (const p of panes) { p.winR1 = 1; p.winR2 = 0; p.winC1 = 1; p.winC2 = 0; }
    // A trailing band opens just past its boundary unless the user already scrolled it.
    const splitTop = splitScroll.scrollTop || yOfRow((sheet.freeze?.rows ?? 0) + 1);
    const splitLeft = rightPane.scrollEl.scrollLeft || xOfCol((sheet.freeze?.cols ?? 0) + 1);
    cur = mainPane;
    renderWindow(true, keepTop, keepLeft); // build the window for the kept position first
    gridScroll.scrollTop = keepTop; // now the spacers exist, so the browser keeps it
    gridScroll.scrollLeft = keepLeft;
    for (const p of panes) {
      if (p === mainPane || !p.tableEl) continue;
      const y = p.band.r === 1 ? splitTop : keepTop;
      const x = p.band.c === 1 ? splitLeft : keepLeft;
      cur = p;
      renderWindowInner(true, y, x);
      p.scrollEl.scrollTop = y;
      p.scrollEl.scrollLeft = x;
    }
    cur = mainPane;
    if (pin && pin.sheet === sheet) restorePending(pin);
    if (panes.length > 1) fitSplitSizes(); // the lines exist now, so the boundaries can be measured
    chartLayer.refresh();
    imageLayer.refresh();
    shapeLayer.refresh();
    slicerLayer.refresh();
    if (caps.formControls) controlLayer.refresh();
    timelineLayer.refresh();
    outlineLayer.refresh();
    paneDividers.refresh();
    pivotLayer.refresh();
    fillScreen();
  };
  const onWindowResize = (): void => {
    // A rotated phone or a closed keyboard can leave room below, and a host may have been sized since.
    rowsUnbounded = false;
    colsUnbounded = false;
    fillScreen();
    setStripRange(gridScroll); // a taller or narrower viewport changes the scroll range
  };
  window.addEventListener("resize", onWindowResize);

  const switchSheet = (i: number): void => {
    if (i === active || !wb.sheets[i]) return;
    active = i;
    extraRows = 0; // each sheet starts at its own extent
    extraCols = 0;
    sel = null;
    anchor = null;
    renderTabs();
    renderGrid();
  };

  // Sheet management (xlsx/ods): add, inline-rename, delete and reorder. Structural, so it
  // marks the workbook dirty; there is no undo step (close without saving to discard).
  const canManageSheets = sheetsEditable(wb);

  /** Workbook structure protection blocks the whole add / delete / rename / reorder set. */
  const allowSheetOps = (): boolean => allow(!isStructureLocked(wb), "protectedStructure");

  const doAddSheet = (): void => {
    if (!allowSheetOps()) return;
    try {
      const i = addSheet(wb);
      mark();
      switchSheet(i); // renders tabs + grid
      beginRenameTab(tabs.children[i] as HTMLElement, i); // let the user name it immediately
    } catch { /* unsupported file type */ }
  };
  const doDeleteSheet = (i: number): void => {
    if (wb.sheets.length <= 1) return;
    if (!allowSheetOps()) return;
    deleteSheet(wb, i);
    if (active === i) active = Math.min(i, wb.sheets.length - 1);
    else if (active > i) active -= 1;
    recalc(wb); // a 3D span may have lost a sheet
    mark();
    renderTabs();
    renderGrid();
  };
  const doMoveSheet = (from: number, to: number): void => {
    if (to < 0 || to >= wb.sheets.length || from === to) return;
    if (!allowSheetOps()) return;
    const cur = wb.sheets[active];
    moveSheet(wb, from, to);
    active = wb.sheets.indexOf(cur);
    recalc(wb); // a 3D span covers whatever sits between its ends
    mark();
    renderTabs();
    renderGrid();
  };
  function beginRenameTab(tab: HTMLElement, i: number): void {
    const input = document.createElement("input");
    input.className = "sheetedit-tab-rename";
    input.value = wb.sheets[i]?.name ?? "";
    tab.textContent = "";
    tab.appendChild(input);
    input.focus();
    input.select();
    let done = false;
    const finish = (commit: boolean): void => {
      if (done) return;
      done = true;
      const v = input.value.trim();
      if (commit && v && v !== wb.sheets[i]?.name && allowSheetOps()) {
        renameSheet(wb, i, v); // rewrites the formulas naming it
        recalc(wb);
        mark();
        renderGrid();
      }
      renderTabs();
    };
    input.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Enter") { e.preventDefault(); finish(true); }
      else if (e.key === "Escape") { e.preventDefault(); finish(false); }
    });
    input.addEventListener("blur", () => finish(true));
  }
  function showTabMenu(i: number, x: number, tabEl: HTMLElement): void {
    const menu = document.createElement("div");
    menu.className = "sheetedit-pop sheetedit-tabmenu";
    const add = (label: string, fn: () => void, disabled = false): void => {
      const it = document.createElement("button");
      it.type = "button";
      it.className = "sheetedit-pop-item";
      it.textContent = label;
      it.disabled = disabled;
      it.addEventListener("click", () => { menu.remove(); fn(); });
      menu.appendChild(it);
    };
    add(t("sheetRename"), () => beginRenameTab(tabEl, i));
    add(t("sheetMoveLeft"), () => doMoveSheet(i, i - 1), i === 0);
    add(t("sheetMoveRight"), () => doMoveSheet(i, i + 1), i === wb.sheets.length - 1);
    add(t("sheetDelete"), () => doDeleteSheet(i), wb.sheets.length <= 1);
    // A workbook has to keep one tab the user can reach, so the last visible sheet cannot hide.
    add(t("sheetHide"), () => doSetVisibility(i, "hidden"), visibleSheetCount(wb) <= 1);
    // "Very hidden" is Excel's macro-only state, so a sheet in it is not offered here either.
    const hidden = wb.sheets.map((s, k) => ({ s, k })).filter(({ s }) => s.visibility === "hidden");
    if (hidden.length) {
      const sep = document.createElement("div");
      sep.className = "sheetedit-pop-sep";
      menu.appendChild(sep);
      for (const { s: h, k } of hidden) add(`${t("sheetUnhide")}: ${h.name}`, () => doSetVisibility(k, undefined));
    }
    wrap.appendChild(menu);
    menu.style.left = `${Math.min(x, wrap.getBoundingClientRect().width - menu.offsetWidth - 6)}px`;
    menu.style.bottom = "40px";
    const close = (e: MouseEvent): void => { if (!menu.contains(e.target as Node)) { menu.remove(); document.removeEventListener("mousedown", close); } };
    setTimeout(() => document.addEventListener("mousedown", close), 0);
  }

  /** Hide or show a sheet, as one undo step. Hiding the active sheet moves off it first. */
  const doSetVisibility = (index: number, visibility: Sheet["visibility"]): void => {
    if (!allow(!isStructureLocked(wb), "protectedStructure")) return;
    const before = wb.sheets[index]?.visibility;
    const apply = (v: Sheet["visibility"]): void => {
      setSheetVisibility(wb, index, v);
      if (v && active === index) {
        const to = wb.sheets.findIndex((s) => !s.visibility);
        if (to >= 0) switchSheet(to);
      }
      renderTabs();
    };
    try {
      recordWorkbook(() => apply(visibility), () => apply(before));
    } catch (e) {
      showNotice((e as Error).message);
      return;
    }
    mark();
  };

  const renderTabs = () => {
    tabs.innerHTML = "";
    // A hidden sheet draws no tab, so the DOM order stops matching the sheet order and the
    // keyboard walk has to move through the visible ones rather than through the indices.
    const shown = wb.sheets.map((s, i) => ({ s, i })).filter(({ s }) => !s.visibility);
    shown.forEach(({ s: sheet, i }, pos) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "sheetedit-tab";
      b.textContent = sheet.name;
      // A coloured tab is how a workbook singles a sheet out. Excel fills the tab with the colour
      // and drops to a band along its edge once the tab is current; do the same, so the active
      // tab still reads as active and the colour is never lost. The text colour is picked against
      // the fill: a file is free to choose a yellow no default foreground survives.
      if (sheet.tabColor) {
        b.style.setProperty("--sheetedit-tabcolor", sheet.tabColor);
        b.style.setProperty("--sheetedit-tabcolor-fg", readableOn(sheet.tabColor));
      }
      b.setAttribute("role", "tab");
      b.setAttribute("aria-selected", String(i === active));
      b.tabIndex = i === active ? 0 : -1; // roving tabindex for the tablist
      b.addEventListener("click", () => switchSheet(i));
      if (canManageSheets) {
        b.addEventListener("dblclick", (e) => { e.preventDefault(); beginRenameTab(b, i); });
        b.addEventListener("contextmenu", (e) => { e.preventDefault(); showTabMenu(i, b.offsetLeft, b); });
      }
      // Left/Right (Home/End) move between sheet tabs, activating and focusing each.
      b.addEventListener("keydown", (e) => {
        const n = shown.length;
        let to = -1;
        if (e.key === "ArrowRight") to = (pos + 1) % n;
        else if (e.key === "ArrowLeft") to = (pos - 1 + n) % n;
        else if (e.key === "Home") to = 0;
        else if (e.key === "End") to = n - 1;
        if (to < 0) return;
        e.preventDefault();
        switchSheet(shown[to]!.i);
        (tabs.children[to] as HTMLElement | undefined)?.focus();
      });
      tabs.appendChild(b);
    });
    if (canManageSheets) {
      const addBtn = document.createElement("button");
      addBtn.type = "button";
      addBtn.className = "sheetedit-tab-add";
      addBtn.title = t("sheetAdd");
      addBtn.setAttribute("aria-label", t("sheetAdd"));
      addBtn.innerHTML = `<svg viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true"><path d="M8 3.5v9M3.5 8h9"/></svg>`;
      addBtn.addEventListener("click", doAddSheet);
      tabs.appendChild(addBtn);
    }
  };

  // Floating style bar near the selection (approach-triggered, like richdoc).
  const selRectNow = (): DOMRect | null => {
    if (!sel || pickCb || dragActive) return null;
    const tl = tdAt(key(sel.r1, sel.c1));
    const br = tdAt(key(sel.r2, sel.c2));
    if (!tl || !br) return null;
    const a = tl.getBoundingClientRect();
    const b = br.getBoundingClientRect();
    return new DOMRect(a.left, a.top, b.right - a.left, b.bottom - a.top);
  };
  const floatBar = wb.kind === "xlsx" || wb.kind === "ods"
    ? setupFloatBar({
        wrap,
        bounds: () => gridScroll.getBoundingClientRect(),
        selRect: selRectNow,
        curStyle,
        applyStyle,
        spark: caps.sparklines ? { has: () => !!focusedSparkline(), edit: () => openSparkDialog(), remove: () => deleteFocusedSparkline() } : undefined,
      })
    : { teardown: () => undefined, setSuppressed: () => undefined };

  renderTabs();
  renderGrid();

  // Parse the remaining sheets one per idle slot after the first paint, so a tab switch or a
  // workbook-wide search later does not stall on them.
  let idleStopped = false;
  // Results a producer left out are filled in once their sheet is parsed, by the idle loader or by
  // a tab switch. Deferred, because a sheet can be parsed from inside a render.
  let calcQueued = false;
  onSheetLoaded(wb, () => toolbarHandle.fontMenu?.setDocFonts(workbookFonts(wb)));
  onSheetLoaded(wb, (sheet) => {
    if (calcQueued || !sheetNeedsCalc(sheet)) return;
    calcQueued = true;
    setTimeout(() => {
      if (!idleStopped) {
        recalc(wb, { keepCached: true });
        renderGrid();
      }
      calcQueued = false;
    });
  });
  const whenIdle = (fn: () => void): void => {
    if (typeof requestIdleCallback === "function") requestIdleCallback(fn, { timeout: 2000 });
    else setTimeout(fn, 50);
  };
  const loadNextSheet = (): void => {
    if (idleStopped) return;
    const next = wb.sheets.find((s) => !isSheetLoaded(s));
    if (next) whenIdle(() => { if (!idleStopped) { loadSheet(next); loadNextSheet(); } });
  };
  setTimeout(loadNextSheet, 500);

  return {
    isDirty() {
      return dirty || !!uncommitted();
    },
    markClean() {
      dirty = false;
    },
    setReadingMode,
    getCellValue(ref: string) {
      const p = parseA1Ref(ref);
      const sheet = wb.sheets[active];
      return p && sheet ? (getCell(sheet, p.row, p.col)?.value ?? "") : "";
    },
    setCellValue(ref: string, value: string) {
      const p = parseA1Ref(ref);
      if (p) commitValue(p.row, p.col, String(value));
    },
    sheets() {
      return sheetInfos();
    },
    queries() {
      return currentSectionM();
    },
    setQueriesReporter(handler) {
      queriesReporter = handler;
      if (!handler) {
        lastQueriesM = null;
        return;
      }
      void currentSectionM().then((m) => {
        lastQueriesM = m;
      });
    },
    async applyRemoteQueries(sectionM) {
      applyingRemoteQueries = true;
      try {
        const { writeWorkbookSectionM } = await import("mlang/qdeff");
        wb.files = writeWorkbookSectionM(wb.files, sectionM, newQueryGuid());
        dirty = true;
        // Through the same path a local change takes, so the baseline advances by the same
        // rule; the flag is what stops it going back to the peer who sent it.
        await reportQueries();
      } catch {
        /* this file type carries no query part */
      } finally {
        applyingRemoteQueries = false;
      }
    },
    tables() {
      return (wb.tables ?? []).map((t) => ({ ...t }));
    },
    setTablesReporter(handler) {
      tablesReporter = handler;
      lastTablesSig = handler ? JSON.stringify(wb.tables ?? []) : null;
    },
    applyRemoteTables(next) {
      applyingRemoteTables = true;
      try {
        let touched = false;
        const wanted = new Map(next.map((t) => [t.cid, t]));

        for (const mine of [...(wb.tables ?? [])]) {
          if (wanted.has(mine.cid)) continue;
          const sheet = sheetById(wb, mine.sheet);
          if (sheet && deleteTable(wb, sheet, mine.cid)) touched = true;
        }
        for (const theirs of next) {
          const sheet = sheetById(wb, theirs.sheet);
          if (!sheet) continue; // a table on a sheet we do not have
          const mine = (wb.tables ?? []).find((t) => t.cid === theirs.cid);
          if (!mine) {
            // Only the box: createTable takes a range, and spreading a whole definition
            // into it would carry the peer's id in by accident rather than on purpose.
            const box = { r1: theirs.r1, c1: theirs.c1, r2: theirs.r2, c2: theirs.c2 };
            const made = createTable(wb, sheet, box, { name: theirs.name, headerRow: theirs.headerRow });
            if (made) {
              // Their id, so both peers name it the same thing from here on.
              made.cid = theirs.cid;
              made.columns = theirs.columns;
              touched = true;
            }
          } else if (JSON.stringify(mine) !== JSON.stringify(theirs)) {
            if (updateTable(wb, sheet, mine.cid, theirs)) touched = true;
          }
        }
        if (touched) {
          dirty = true;
          reportTables();
          renderGrid();
        }
      } finally {
        applyingRemoteTables = false;
      }
    },
    vbaModules() {
      return vbaObject();
    },
    setVbaReporter(handler) {
      vbaReporter = handler;
      lastVbaSig = handler ? JSON.stringify(vbaObject()) : null;
    },
    applyRemoteVba(modules) {
      applyingRemoteVba = true;
      try {
        let touched = false;
        for (const [name, source] of Object.entries(modules)) {
          const mod = wb.vba?.modules.find((m) => m.name === name);
          if (!mod || mod.source === source) continue;
          // Through the same editor a person uses, which parses before it stores: a peer's
          // module that will not parse is refused here rather than breaking the file later.
          if (editModuleSource(wb, name, source).ok) touched = true;
        }
        if (touched) {
          dirty = true;
          reportVba();
        }
      } finally {
        applyingRemoteVba = false;
      }
    },
    definedNames() {
      return namesObject();
    },
    setDefinedNamesReporter(handler) {
      namesReporter = handler;
      lastNamesSig = handler ? JSON.stringify(namesObject()) : null;
    },
    applyRemoteDefinedNames(names) {
      applyingRemoteNames = true;
      try {
        const next = new Map(Object.entries(names));
        if (JSON.stringify(Object.fromEntries(next)) === JSON.stringify(namesObject())) return;
        wb.definedNames = next;
        wb.namesDirty = true;
        dirty = true;
        reportDefinedNames();
        recalc(wb); // a name a formula refers to may have just appeared or moved
        renderGrid();
      } finally {
        applyingRemoteNames = false;
      }
    },
    sheetSettings() {
      return settingInfos();
    },
    setSheetSettingsReporter(handler) {
      settingsReporter = handler;
      lastSettingsSig = handler ? JSON.stringify(settingInfos()) : null;
    },
    applyRemoteSheetSettings(next) {
      applyingRemoteSettings = true;
      try {
        let touched = false;
        for (const info of next) {
          const sheet = sheetById(wb, info.sheet);
          if (!sheet) continue;
          if (!(SETTINGS_GROUPS as readonly string[]).includes(info.group)) continue;
          const mine = readGroup(sheet, info.group as SettingsGroup);
          const theirs = info.value === "" ? "" : info.value;
          if ((mine === undefined ? "" : JSON.stringify(mine)) === theirs) continue;
          let value: unknown;
          try {
            value = info.value === "" ? undefined : JSON.parse(info.value);
          } catch {
            continue; // unreadable; leave what is there rather than clear it
          }
          writeGroup(sheet, info.group as SettingsGroup, value);
          touched = true;
        }
        if (touched) {
          dirty = true;
          reportSheetSettings();
          renderGrid();
        }
      } finally {
        applyingRemoteSettings = false;
      }
    },
    drawings() {
      return drawingInfos();
    },
    setDrawingsReporter(handler) {
      drawingsReporter = handler;
      lastDrawingsSig = handler ? JSON.stringify(drawingInfos()) : null;
    },
    applyRemoteDrawings(next) {
      applyingRemoteDrawings = true;
      try {
        const wanted = new Map(next.map((d) => [d.id, d]));
        for (const sh of wb.sheets) {
          if (sh.shapes) {
            const keep = sh.shapes.filter((sp) => !sp.cid || wanted.has(sp.cid));
            if (keep.length !== sh.shapes.length) sh.shapes = keep;
          }
          if (sh.controls) {
            const keep = sh.controls.filter((ct) => !ct.cid || wanted.has(ct.cid));
            if (keep.length !== sh.controls.length) sh.controls = keep;
          }
        }
        for (const info of next) {
          const sheet = sheetById(wb, info.sheet);
          if (!sheet) continue;
          let model: { cid?: string };
          try {
            model = JSON.parse(info.model) as { cid?: string };
          } catch {
            continue; // not something we can read; leave what is there rather than guess
          }
          model.cid = info.id;
          if (info.kind === "shape") {
            const list = (sheet.shapes ??= []);
            const at = list.findIndex((sp) => sp.cid === info.id);
            const shape = model as unknown as import("./model").SheetShape;
            shape.dirty = true;
            if (at >= 0) list[at] = shape;
            else list.push(shape);
          } else {
            const list = (sheet.controls ??= []);
            const at = list.findIndex((ct) => ct.cid === info.id);
            const control = model as unknown as import("./model").SheetControl;
            if (at >= 0) list[at] = control;
            else list.push(control);
          }
        }
        dirty = true;
        reportDrawings();
        shapeLayer.refresh();
        controlLayer.refresh();
      } finally {
        applyingRemoteDrawings = false;
      }
    },
    pivots() {
      return pivotInfos();
    },
    setPivotsReporter(handler) {
      pivotsReporter = handler;
      lastPivotsSig = handler ? JSON.stringify(pivotInfos()) : null;
    },
    applyRemotePivots(next) {
      applyingRemotePivots = true;
      try {
        const wanted = new Map(next.map((pv) => [pv.id, pv]));
        for (const sh of wb.sheets) {
          if (!sh.pivotTables) continue;
          const keep = sh.pivotTables.filter((pv) => !pv.cid || wanted.has(pv.cid));
          if (keep.length !== sh.pivotTables.length) sh.pivotTables = keep;
        }
        for (const info of next) {
          const sheet = sheetById(wb, info.sheet);
          if (!sheet) continue;
          let model: import("./model").PivotTableInfo;
          try {
            model = JSON.parse(info.model) as import("./model").PivotTableInfo;
          } catch {
            continue;
          }
          const list = (sheet.pivotTables ??= []);
          const at = list.findIndex((pv) => pv.cid === info.id);
          if (at >= 0) list[at] = model;
          else list.push(model);
        }
        dirty = true;
        reportPivots();
        renderGrid();
      } finally {
        applyingRemotePivots = false;
      }
    },
    charts() {
      return chartInfos();
    },
    setChartsReporter(handler) {
      chartsReporter = handler;
      lastChartsSig = handler ? JSON.stringify(chartInfos()) : null;
    },
    applyRemoteCharts(next) {
      applyingRemoteCharts = true;
      try {
        const wanted = new Map(next.map((c) => [c.id, c]));

        // Gone on their side.
        for (const sh of wb.sheets) {
          if (!sh.charts) continue;
          const keep = sh.charts.filter((ch) => wanted.has(ch.id));
          if (keep.length !== sh.charts.length) sh.charts = keep;
        }

        for (const info of next) {
          const sheet = wb.sheets.find((s2) => (s2.cid ?? s2.name) === info.sheet);
          if (!sheet) continue; // a chart on a sheet we do not have: nothing to attach it to
          let model: import("./chart-model").ChartModel;
          try {
            model = JSON.parse(info.model) as import("./chart-model").ChartModel;
          } catch {
            continue; // not a chart we can read; leave what we have rather than guess
          }
          model.dirty = true;
          const charts = (sheet.charts ??= []);
          const at = charts.findIndex((ch) => ch.id === info.id);
          if (at >= 0) charts[at] = model;
          else charts.push(model);
        }

        dirty = true;
        reportCharts();
        chartLayer.refresh();
      } finally {
        applyingRemoteCharts = false;
      }
    },
    images() {
      return imageInfos();
    },
    setImagesReporter(handler) {
      imagesReporter = handler;
      lastImagesSig = handler ? JSON.stringify(imageInfos()) : null;
    },
    applyRemoteImages(next) {
      applyingRemoteImages = true;
      try {
        const byId = new Map(next.map((im) => [im.id, im]));
        let touched = false;

        // Gone on their side. Pictures can be removed now, so an id we hold and they do
        // not is a deletion rather than a peer that simply has not caught up.
        for (const sh of wb.sheets) {
          for (const im of [...(sh.images ?? [])]) {
            if (im.cid && !byId.has(im.cid)) {
              deleteImage(wb, sh, im);
              touched = true;
            }
          }
        }

        // New on their side, with the bytes they sent rather than a fetch of our own.
        for (const info of next) {
          if (wb.sheets.some((sh) => sh.images?.some((im) => im.cid === info.id))) continue;
          const sheet = sheetById(wb, info.sheet);
          if (!sheet) continue; // a picture on a sheet we do not have
          const comma = info.dataUri.indexOf(",");
          if (comma < 0) continue;
          const ext = (info.dataUri.slice(5, comma).split(/[/;]/)[1] ?? "png").toLowerCase();
          const binary = atob(info.dataUri.slice(comma + 1));
          const bytes = new Uint8Array(binary.length);
          for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
          const made = insertImage(wb, sheet, bytes, ext, info.anchor);
          if (!made) continue;
          made.cid = info.id; // theirs, so both peers name it the same thing from now on
          made.dirty = true;
          touched = true;
        }

        for (const sh of wb.sheets) {
          for (const im of sh.images ?? []) {
            const want = im.cid ? byId.get(im.cid) : undefined;
            if (!want) continue;
            const moved = JSON.stringify(im.anchor) !== JSON.stringify(want.anchor);
            const replaced = im.dataUri !== want.dataUri;
            if (!moved && !replaced) continue;
            im.anchor = { ...want.anchor };
            // The payload changed, so the saved file must carry the new bytes rather than
            // the ones still sitting in the media part.
            if (replaced) {
              im.dataUri = want.dataUri;
              const comma = want.dataUri.indexOf(",");
              const meta = want.dataUri.slice(0, comma);
              const binary = atob(want.dataUri.slice(comma + 1));
              const bytes = new Uint8Array(binary.length);
              for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
              im.replaceBytes = bytes;
              im.replaceExt = (meta.split("/")[1] ?? "png").split(";")[0].toLowerCase();
            }
            im.dirty = true;
            touched = true;
          }
        }
        if (touched) {
          dirty = true;
          reportImages();
          imageLayer.refresh();
        }
      } finally {
        applyingRemoteImages = false;
      }
    },
    setSheetsReporter(handler) {
      sheetsReporter = handler;
      // The baseline is what the workbook looks like now: subscribing is not a change,
      // and the first report after it must describe one.
      lastSheetsSig = handler ? JSON.stringify(sheetInfos()) : null;
    },
    applyRemoteSheets(next) {
      applyingRemoteSheets = true;
      try {
        const wanted = new Map(next.map((sh) => [sh.id, sh]));

        // Gone on their side. Never the last one: a workbook with no sheets is not a
        // thing, and the file writers assume at least one.
        for (const sheet of [...wb.sheets]) {
          const id = sheet.cid ?? sheet.name;
          if (wanted.has(id) || wb.sheets.length <= 1) continue;
          const i = wb.sheets.indexOf(sheet);
          deleteSheet(wb, i);
          if (active >= wb.sheets.length) active = wb.sheets.length - 1;
        }

        // New on their side. Created here, then given THEIR id, so both peers name it the
        // same thing from now on.
        for (const sh of next) {
          if (wb.sheets.some((s2) => (s2.cid ?? s2.name) === sh.id)) continue;
          try {
            const i = addSheet(wb, sh.name);
            wb.sheets[i].cid = sh.id;
          } catch {
            /* this file type has no sheets */
          }
        }

        // Renames and visibility, by id rather than position.
        for (const sh of next) {
          const i = wb.sheets.findIndex((s2) => (s2.cid ?? s2.name) === sh.id);
          if (i < 0) continue;
          if (wb.sheets[i].name !== sh.name) renameSheet(wb, i, sh.name);
          if ((wb.sheets[i].visibility ?? undefined) !== sh.visibility) {
            setSheetVisibility(wb, i, sh.visibility);
          }
        }

        // And the order they are in.
        next.forEach((sh, target) => {
          const from = wb.sheets.findIndex((s2) => (s2.cid ?? s2.name) === sh.id);
          if (from >= 0 && from !== target && target < wb.sheets.length) moveSheet(wb, from, target);
        });

        dirty = true;
        recalc(wb);
        // Through the same path a local change takes, so the baseline advances by the same
        // rule. The applyingRemoteSheets flag is the single thing that stops a peer's
        // change being announced straight back to them.
        reportSheets();
        renderTabs();
        renderGrid();
      } finally {
        applyingRemoteSheets = false;
      }
    },
    sheetNames() {
      return wb.sheets.map((s2) => s2.name);
    },
    setPrintHandler(handler) {
      printHandler = handler;
    },
    printPages() {
      return buildPrintPages();
    },
    selectedCell() {
      const sheet = wb.sheets[active];
      if (!sheet || !sel) return null;
      return { sheet: sheet.cid ?? sheet.name, r: sel.r1, c: sel.c1 };
    },
    applyRemoteStructural(op) {
      const si = wb.sheets.findIndex((s2) => (s2.cid ?? s2.name) === op.sheet);
      if (si < 0) return; // a sheet this workbook does not have
      applyLineOp(wb, si, { axis: op.axis, kind: op.kind, at: op.at, count: op.count });
      history.clear(); // see the doc comment: those snapshots describe addresses that moved
      sel = null;
      anchor = null;
      activeCell = null;
      recalc(wb);
      dirty = true;
      renderGrid();
    },
    setPeerCells(peers: PeerCell[]) {
      peerCells = new Map();
      for (const peer of peers) {
        const k = peerKey(peer.sheet, peer.r, peer.c);
        const at = peerCells.get(k);
        if (at) at.push(peer);
        else peerCells.set(k, [peer]);
      }
      renderGrid();
    },
    cellInputs() {
      const out: CellInput[] = [];
      for (const sheet of wb.sheets) {
        const cid = sheet.cid ?? sheet.name;
        for (const cell of sheet.cells.values()) {
          const input = cell.formula != null ? `=${cell.formula}` : cell.value;
          const fmt = formatOf(sheet, cell.row, cell.col);
          // A cell with only formatting still counts: someone made it bold on purpose, and
          // an empty value is not a reason to leave that behind.
          if (input !== "" || fmt !== "") out.push({ sheet: cid, r: cell.row, c: cell.col, input, fmt });
        }
      }
      return out;
    },
    applyRemoteCells(changes: CellInput[]) {
      if (!changes.length) return;
      // Writes the model directly rather than through the local commit path, which is what
      // keeps it silent: recordCells (undo, onCellsChanged) and mark (onChange) are simply
      // never entered. The full re-render below is what picks up wrap heights, validation
      // marks and conditional formats that the commit path would otherwise have handled.
      for (const ch of changes) {
        const sheet = sheetById(wb, ch.sheet);
        if (!sheet) continue;
        setCellInput(sheet, ch.r, ch.c, ch.input);
        if (ch.fmt !== undefined) applyFormatTo(sheet, ch.r, ch.c, ch.fmt);
      }
      recalc(wb);
      dirty = true; // the document really did change, even though it was not this person
      renderGrid();
    },
    getText() {
      flushEdit();
      // No recalc needed: the model is recalculated after every edit, and CSV
      // stores formula text, never computed results.
      return wb.kind === "csv" ? writeCsv(wb) : null;
    },
    async getBytes() {
      flushEdit(); // a host saving mid-edit (autosave, app switch) keeps what is typed
      // An imported export is never handed back as it came: it is saved in its save format.
      return dirty || wb.importedFrom ? writeWorkbookAsync(wb) : original.slice();
    },
    saveWarnings,
    importedFrom: () => wb.importedFrom ?? null,
    setSaveFormat: (format) => setWorkbookSaveFormat(wb, format),
    importNotice: () => importedSaveNotice(wb),
    destroy() {
      idleStopped = true;
      gridObserver?.disconnect();
      window.removeEventListener("resize", onWindowResize);
      document.removeEventListener("copy", onDocCopy);
      document.removeEventListener("paste", onDocPaste);
      document.removeEventListener("keydown", onDocKeyDown);
      window.removeEventListener("pointerup", endDrag);
      window.removeEventListener("pointercancel", endDrag);
      window.removeEventListener("pointerup", dropPointer);
      window.removeEventListener("pointercancel", dropPointer);
      if (typeof document !== "undefined") document.fonts?.removeEventListener?.("loadingdone", onFontsLoaded);
      for (const teardown of partTeardowns.splice(0)) teardown();
      chartLayer.teardown();
      imageLayer.teardown();
      shapeLayer.teardown();
      slicerLayer.teardown();
      controlLayer.teardown();
      timelineLayer.teardown();
      outlineLayer.teardown();
      paneDividers.teardown();
      pivotLayer.teardown();
      closePivotMenu();
      chartUi.teardown();
      closeLineMenu();
      borderPop?.remove();
      borderPop = null;
      furiPop?.remove();
      furiPop = null;
      toolbarHandle.teardown();
      floatBar.teardown();
      fxbar.teardown();
      formulaAssist?.teardown();
      wrap.remove();
    },
  };
}

// Same as createSheetEditor, but a zip-based workbook (.xlsx/.ods) is inflated off the main
// thread first, so opening a large workbook does not freeze the UI on the unzip. CSV/TSV and
// CFB (.xls / encrypted) inputs are not zips: they skip the inflate and parse synchronously.
// The DOM-bound sheet/model parse still runs on the main thread once the map is ready.
export async function createSheetEditorAsync(
  container: HTMLElement,
  bytes: Uint8Array,
  options: SheetEditorOptions = {},
): Promise<SheetEditor> {
  // An encrypted .xls: get its password first, from the host or from a prompt of our own.
  if (looksLikeXls(bytes) && options.password == null && xlsPasswordState(bytes) === "required") {
    let wrong = false;
    for (;;) {
      const pw = options.requestPassword ? await options.requestPassword(wrong) : await promptPassword(container, wrong);
      if (pw == null) break;
      if (xlsPasswordState(bytes, pw) === "ok") { options = { ...options, password: pw }; break; }
      wrong = true;
    }
  }
  let files: Record<string, Uint8Array> | undefined;
  const isZip = bytes.length > 3 && bytes[0] === 0x50 && bytes[1] === 0x4b; // "PK"
  if (isZip && options.formatHint !== "csv" && options.formatHint !== "tsv") {
    try {
      files = await unzipAsync(bytes);
    } catch {
      /* let createSheetEditor's own read handle the failure (error banner + original bytes) */
    }
  }
  return createSheetEditor(container, bytes, options, files);
}

/** The editor's own password prompt for an encrypted .xls, shown in the container. */
function promptPassword(container: HTMLElement, wrong: boolean): Promise<string | null> {
  injectStyles();
  return new Promise((resolve) => {
    const wrap = document.createElement("div");
    wrap.className = "sheetedit-wrap";
    const form = document.createElement("form");
    form.className = "sheetedit-password";
    const title = document.createElement("p");
    title.textContent = t("xlsPasswordTitle");
    const id = "sheetedit-pw-" + Math.random().toString(36).slice(2);
    const label = document.createElement("label");
    label.htmlFor = id;
    label.textContent = t("xlsPasswordLabel");
    const input = document.createElement("input");
    input.type = "password";
    input.id = id;
    input.autocomplete = "current-password";
    const err = document.createElement("p");
    err.className = "err";
    err.setAttribute("aria-live", "polite");
    err.textContent = wrong ? t("xlsPasswordWrong") : "";
    const ok = document.createElement("button");
    ok.type = "submit";
    ok.textContent = t("xlsPasswordOpen");
    form.append(title, label, input, err, ok);
    form.addEventListener("submit", (ev) => {
      ev.preventDefault();
      wrap.remove();
      resolve(input.value);
    });
    wrap.appendChild(form);
    container.appendChild(wrap);
    input.focus();
  });
}
