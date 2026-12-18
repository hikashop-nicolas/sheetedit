import { colToLetters, getCell, parseA1Ref, type CfRule, type ShapeGeom, type Sheet, type Workbook } from "../model";
import { isDateFmt } from "../dates";
import { capabilitiesOf } from "../capabilities";
import { formulaFromLocal, listFromLocal, listToLocal, operandFromLocal, operandToLocal, type OperandKind } from "../formula-locale";
import { regional } from "../regional";
import { t } from "../i18n";
import { newDrawingId } from "../sheet-ops";
import { formDialog, type FormField } from "./form-dialog";
import { setOdsComment, setOdsComments, setOdsCondFormat, setOdsDataValidation, setOdsHyperlink, setOdsSparklineGroup } from "../../adapters/ods";
import { setXlsxComment, setXlsxCondFormat, setXlsxDataValidation, setXlsxHyperlink, setXlsxSparklineGroup } from "../../adapters/xlsx";
import type { CfSpec } from "../../adapters/xlsx/write";

// The single-cell / selection authoring dialogs (hyperlink, data validation, conditional formatting,
// sparkline, shape, note). Extracted from the editor god-closure; each is a plain function of a small
// context. formDialog is the shared modal builder.

type Rect = { r1: number; c1: number; r2: number; c2: number };
type SparkSpec = { type: "line" | "column" | "stacked"; color: string; negColor?: string; dataRef: string } | null;

export interface DialogCtx {
  wb: Workbook;
  active: () => number;
  wrap: HTMLElement;
  getSelRect: () => Rect;
  mark: () => void;
  renderGrid: () => void;
  refreshShapes: () => void;
  /** An anchor for a w x h box in the middle of the part of the sheet on screen, so a new shape is
      sized in pixels rather than in cells: three columns of a wide sheet is a very different shape
      from three of a narrow one, and a cloud stretched over 900px does not look like a cloud. */
  viewBox: (w: number, h: number) => import("../chart-model").ChartAnchor;
  applySparkline: (sheet: Sheet, host: { r: number; c: number }, spec: SparkSpec) => void;
}

/** The rule (validation, conditional format) that already holds the whole selection, if any. */
function ruleAt<T extends { ranges: Rect[] }>(rules: T[] | undefined, s: Rect): T | undefined {
  return rules?.find((x) => x.ranges.some((g) => s.r1 >= g.r1 && s.r2 <= g.r2 && s.c1 >= g.c1 && s.c2 <= g.c2));
}

/** A formula field as the user types it in their language ("=ET(A1>0;A1<10)" -> "AND(A1>0,A1<10)"). */
const formulaIn = (text: string): string => formulaFromLocal(text.trim().replace(/^=/, "").trim());
const formulaOut = (stored: string | undefined): string => (stored ? operandToLocal(stored) : "");

/** Parse an A1 range ("B2:F5") or single cell ("G2") into a normalised rect, or null. */
function parseRange(raw: string): Rect | null {
  const body = raw.trim().replace(/\$/g, "");
  const parts = body.split(":");
  const a = parseA1Ref(parts[0] ?? "");
  if (!a) return null;
  const b = parts[1] ? parseA1Ref(parts[1]) : a;
  if (!b) return null;
  return { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
}

export function setupDialogs(ctx: DialogCtx): {
  openLinkDialog: () => void;
  openDvDialog: () => void;
  openCfDialog: () => void;
  openSparkDialog: () => void;
  insertShape: (geom: ShapeGeom, colours?: { text: string; fill: string }) => void;
  openNoteDialog: () => void;
} {
  const { wb } = ctx;
  const dialog = (title: string, fields: FormField[], onOk: (vals: Record<string, string | boolean>) => void): void => formDialog(ctx.wrap, title, fields, onOk);
  const sheetNow = (): Sheet => wb.sheets[ctx.active()]!;

  const openLinkDialog = (): void => {
    const s = ctx.getSelRect(); const r = s.r1, c = s.c1; const sheet = sheetNow();
    const cur = getCell(sheet, r, c)?.link;
    dialog(t("linkEdit"), [
      { key: "href", label: t("linkTarget"), type: "text", value: cur?.href ?? "" },
      { key: "tip", label: t("linkTip"), type: "text", value: cur?.tip ?? "" },
      { key: "internal", label: t("linkInternal"), type: "checkbox", value: !!cur?.internal },
    ], (v) => {
      const href = String(v.href).trim();
      const link = href ? { href, internal: !!v.internal, tip: String(v.tip).trim() || undefined } : null;
      if (wb.kind === "ods") setOdsHyperlink(sheet, r, c, link);
      else setXlsxHyperlink(wb, sheet, r, c, link);
      ctx.mark(); ctx.renderGrid();
    });
  };

  const openDvDialog = (): void => {
    const s = ctx.getSelRect(); const sheet = sheetNow();
    // A selection inside an existing rule edits that rule, shown in the user's conventions.
    const cur = ruleAt(sheet.validations, s);
    const ranges = cur ? cur.ranges : [{ r1: s.r1, c1: s.c1, r2: s.r2, c2: s.c2 }];
    const curType = cur?.type ?? "list";
    const kindOf = (type: string): OperandKind => ({ date: type === "date", time: type === "time" });
    const typeOpts = [
      { value: "list", label: t("dvKindList") },
      { value: "whole", label: t("dvKindWhole") },
      { value: "decimal", label: t("dvKindDecimal") },
      { value: "date", label: t("dvKindDate") },
      { value: "time", label: t("dvKindTime") },
      { value: "textLength", label: t("dvKindTextLen") },
      { value: "custom", label: t("dvKindCustom") },
    ];
    const compared = ["whole", "decimal", "date", "time", "textLength"]; // types that take an operator + operands
    const opOpts = [["between", t("dvOpBetween")], ["notBetween", t("dvOpNotBetween")], ["greaterThanOrEqual", "≥"], ["lessThanOrEqual", "≤"], ["greaterThan", ">"], ["lessThan", "<"], ["equal", "="], ["notEqual", "≠"]];
    dialog(t("dvEdit"), [
      { key: "type", label: t("dvType"), type: "select", value: curType, options: typeOpts },
      { key: "values", label: t(regional().argSep === ";" ? "dvListSemi" : "dvList"), type: "text", value: cur?.values ? listToLocal(cur.values) : "", showFor: { key: "type", values: ["list"] } },
      { key: "range", label: t("dvRange"), type: "text", value: cur?.rangeRef ?? "", showFor: { key: "type", values: ["list"] } },
      { key: "op", label: t("dvOp"), type: "select", value: cur?.operator ?? "between", options: opOpts.map(([v2, l]) => ({ value: v2!, label: l! })), showFor: { key: "type", values: compared } },
      { key: "v1", label: t("dvValue1"), type: "text", value: compared.includes(curType) ? operandToLocal(cur?.formula1, kindOf(curType)) : "", showFor: { key: "type", values: compared } },
      { key: "v2", label: t("dvValue2"), type: "text", value: compared.includes(curType) ? operandToLocal(cur?.formula2, kindOf(curType)) : "", showFor: { key: "op", values: ["between", "notBetween"] } },
      { key: "formula", label: t("dvFormula"), type: "text", value: curType === "custom" ? formulaOut(cur?.formula1) : "", showFor: { key: "type", values: ["custom"] } },
      { key: "blank", label: t("dvAllowBlank"), type: "checkbox", value: cur?.allowBlank ?? true },
      { key: "prompt", label: t("dvPrompt"), type: "text", value: cur?.promptMessage ?? "" },
      { key: "error", label: t("dvError"), type: "text", value: cur?.errorMessage ?? "" },
    ], (v) => {
      const type = String(v.type) as NonNullable<import("../model").DataValidation["type"]>;
      const allowBlank = !!v.blank;
      let spec: import("../model").DvSpec | null;
      if (type === "list") {
        const values = listFromLocal(String(v.values)); // "oui;non" in French, stored "oui,non"
        const range = String(v.range).trim();
        // A rule kept as written is not removed by confirming the dialog untouched.
        if (cur?.raw && !values.length && !range) return;
        spec = !values.length && !range ? null : { type: "list", values: range ? undefined : values, rangeRef: range || undefined, allowBlank };
      } else if (type === "custom") {
        const f = formulaIn(String(v.formula));
        spec = f ? { type: "custom", formula1: f, allowBlank } : null;
      } else {
        const op = String(v.op) as NonNullable<import("../model").DataValidation["operator"]>;
        const f1 = operandFromLocal(String(v.v1), kindOf(type));
        const f2 = operandFromLocal(String(v.v2), kindOf(type));
        spec = f1 || f2 ? { type, operator: op, formula1: f1 || undefined, formula2: (op === "between" || op === "notBetween") ? (f2 || undefined) : undefined, allowBlank } : null;
      }
      // The rule's own words travel with it, whichever kind it turned out to be.
      const promptMessage = String(v.prompt ?? "").trim();
      const errorMessage = String(v.error ?? "").trim();
      if (spec && cur) { spec.errorTitle = cur.errorTitle; spec.errorStyle = cur.errorStyle; spec.promptTitle = cur.promptTitle; }
      if (spec && (promptMessage || errorMessage)) {
        if (promptMessage) spec.promptMessage = promptMessage;
        if (errorMessage) spec.errorMessage = errorMessage;
      }
      if (wb.kind === "ods") setOdsDataValidation(wb, sheet, ranges, spec);
      else setXlsxDataValidation(sheet, ranges, spec);
      ctx.mark(); ctx.renderGrid();
    });
  };

  const openCfDialog = (): void => {
    const s = ctx.getSelRect(); const sheet = sheetNow();
    // A selection inside a single-rule format edits it; a group of several rules is left alone.
    const group = ruleAt(sheet.condFormats, s);
    const rule: CfRule | undefined = group?.rules.length === 1 ? group.rules[0] : undefined;
    const ranges = rule ? group!.ranges : [{ r1: s.r1, c1: s.c1, r2: s.r2, c2: s.c2 }];
    // A highlight over date cells shows its bounds as dates.
    const g0 = ranges[0]!;
    const valueKind: OperandKind = { text: true, date: isDateFmt(getCell(sheet, g0.r1, g0.c1)?.numFmt) };
    const curKind = !rule ? "cellIs"
      : rule.type === "top10" ? "top" : rule.type === "aboveAverage" ? "average"
      : rule.type === "duplicateValues" || rule.type === "uniqueValues" ? "dupUnique"
      : ["containsText", "notContainsText", "beginsWith", "endsWith"].includes(rule.type) ? "text" : rule.type;
    // The graphical rules (colour scale / data bar / icon set) and the text / rank / formula rules
    // have no interoperable ODF form (calcext is dropped by LibreOffice on external author), so ODS
    // offers only the standard highlight (cellIs, incl. between).
    const ods = wb.kind === "ods";
    // A .xls stores only value and formula rules, so the kinds it cannot hold are not offered.
    const advanced = capabilitiesOf(wb).conditionalFormatAdvanced;
    const kindOpts = [
      { value: "cellIs", label: t("cfHighlight") },
      ...(ods ? [] : [
        { value: "text", label: t("cfTextRule") },
        ...(advanced ? [
          { value: "top", label: t("cfTopBottom") },
          { value: "average", label: t("cfAverageRule") },
          { value: "dupUnique", label: t("cfDupUnique") },
        ] : []),
        { value: "expression", label: t("cfFormulaRule") },
        { value: "timePeriod", label: t("cfTimePeriodRule") },
        ...(advanced ? [
          { value: "colorScale", label: t("cfColorScale") },
          { value: "dataBar", label: t("cfDataBar") },
          { value: "iconSet", label: t("cfIconSet") },
        ] : []),
      ]),
    ];
    const periodOpts = ["today", "yesterday", "tomorrow", "last7Days", "thisWeek", "lastWeek", "nextWeek", "thisMonth", "lastMonth", "nextMonth"]
      .map((p) => ({ value: p, label: t(("cfPeriod_" + p) as Parameters<typeof t>[0]) }));
    const opOpts = [["greaterThan", "> "], ["lessThan", "< "], ["equal", "= "], ["notEqual", "≠ "], ["greaterThanOrEqual", "≥ "], ["lessThanOrEqual", "≤ "], ["between", t("cfBetween")], ["notBetween", t("cfNotBetween")]];
    const textOps = [["containsText", t("cfContains")], ["notContainsText", t("cfNotContains")], ["beginsWith", t("cfBegins")], ["endsWith", t("cfEnds")]];
    const iconSets = ["3TrafficLights1", "3Arrows", "3Symbols", "3Flags", "4Arrows", "4Rating", "5Arrows", "5Quarters", "5Rating"];
    const hasFill = ["cellIs", "text", "top", "average", "dupUnique", "expression", "timePeriod"];
    dialog(t("cfEdit"), [
      { key: "kind", label: t("cfKind"), type: "select", value: kindOpts.some((o) => o.value === curKind) ? curKind : "cellIs", options: kindOpts },
      { key: "operator", label: t("cfOperator"), type: "select", value: rule?.type === "cellIs" ? rule.operator ?? "greaterThan" : "greaterThan", options: opOpts.map(([v, l]) => ({ value: v!, label: l! })), showFor: { key: "kind", values: ["cellIs"] } },
      { key: "value", label: t("cfValue"), type: "text", value: rule?.type === "cellIs" ? operandToLocal(rule.formulas?.[0], valueKind) : "", showFor: { key: "kind", values: ["cellIs"] } },
      { key: "value2", label: t("cfValue2"), type: "text", value: rule?.type === "cellIs" ? operandToLocal(rule.formulas?.[1], valueKind) : "", showFor: { key: "operator", values: ["between", "notBetween"] } },
      { key: "textOp", label: t("cfOperator"), type: "select", value: curKind === "text" ? rule!.type : "containsText", options: textOps.map(([v, l]) => ({ value: v!, label: l! })), showFor: { key: "kind", values: ["text"] } },
      { key: "text", label: t("cfText"), type: "text", value: curKind === "text" ? rule!.text ?? "" : "", showFor: { key: "kind", values: ["text"] } },
      { key: "rank", label: t("cfRank"), type: "text", value: String(rule?.rank ?? 10), showFor: { key: "kind", values: ["top"] } },
      { key: "bottom", label: t("cfBottom"), type: "checkbox", value: !!rule?.bottom, showFor: { key: "kind", values: ["top"] } },
      { key: "percent", label: t("cfPercent"), type: "checkbox", value: !!rule?.percent, showFor: { key: "kind", values: ["top"] } },
      { key: "below", label: t("cfBelow"), type: "checkbox", value: rule?.aboveAverage === false, showFor: { key: "kind", values: ["average"] } },
      { key: "equal", label: t("cfEqualAvg"), type: "checkbox", value: !!rule?.equalAverage, showFor: { key: "kind", values: ["average"] } },
      { key: "unique", label: t("cfUnique"), type: "checkbox", value: rule?.type === "uniqueValues", showFor: { key: "kind", values: ["dupUnique"] } },
      { key: "formula", label: t("cfFormula"), type: "text", value: rule?.type === "expression" ? formulaOut(rule.formulas?.[0]) : "", showFor: { key: "kind", values: ["expression"] } },
      { key: "period", label: t("cfPeriod"), type: "select", value: rule?.timePeriod ?? "today", options: periodOpts, showFor: { key: "kind", values: ["timePeriod"] } },
      { key: "iconset", label: t("cfIconSet"), type: "select", value: rule?.iconSet?.set ?? "3TrafficLights1", options: iconSets.map((v) => ({ value: v, label: v })), showFor: { key: "kind", values: ["iconSet"] } },
      { key: "color", label: t("cfColour"), type: "color", value: rule?.dxf?.bg ?? rule?.dataBar?.color ?? "#ffc7ce", showFor: { key: "kind", values: [...hasFill, "dataBar"] } },
    ], (v) => {
      const kind = String(v.kind), color = String(v.color);
      const fill = color || "#ffc7ce";
      let spec: CfSpec;
      if (kind === "colorScale") spec = { kind: "colorScale", colors: ["#f8696b", "#ffeb84", "#63be7b"] };
      else if (kind === "dataBar") spec = { kind: "dataBar", color: color || "#638ec6" };
      else if (kind === "iconSet") { const set = String(v.iconset); spec = { kind: "iconSet", set, count: Number(set[0]) || 3 }; }
      else if (kind === "text") spec = { kind: "text", operator: String(v.textOp) as "containsText", text: String(v.text), fill };
      else if (kind === "top") spec = { kind: "top", rank: Math.max(1, Math.round(Number(operandFromLocal(String(v.rank)))) || 10), percent: !!v.percent, bottom: !!v.bottom, fill };
      else if (kind === "average") spec = { kind: "average", below: !!v.below, equal: !!v.equal, fill };
      else if (kind === "dupUnique") spec = { kind: "dupUnique", unique: !!v.unique, fill };
      else if (kind === "expression") spec = { kind: "expression", formula: formulaIn(String(v.formula)), fill };
      else if (kind === "timePeriod") spec = { kind: "timePeriod", period: String(v.period), fill };
      else { const op = String(v.operator); spec = { kind: "cellIs", operator: op, value: operandFromLocal(String(v.value), valueKind), value2: op === "between" || op === "notBetween" ? operandFromLocal(String(v.value2), valueKind) : undefined, fill }; }
      if (wb.kind === "ods") setOdsCondFormat(wb, sheet, ranges, spec);
      else setXlsxCondFormat(wb, sheet, ranges, spec);
      ctx.mark(); ctx.renderGrid();
    });
  };

  const openSparkDialog = (): void => {
    const s = ctx.getSelRect(); const sheet = sheetNow();
    // Editing: the single focused cell already hosts a sparkline -> prefill from it.
    const single = s.r1 === s.r2 && s.c1 === s.c2;
    const cur = single ? sheet.sparklines?.find((sp) => sp.host.r === s.r1 && sp.host.c === s.c1) : undefined;
    // Creating: default location is one cell past the selection (right of a row, below a column).
    // A 2-D selection defaults to a group: a column of hosts to the right, one per data row.
    const wide = s.c2 - s.c1 >= s.r2 - s.r1;
    const twoD = s.r2 > s.r1 && s.c2 > s.c1;
    const dataRange = cur ? cur.dataRef : `${colToLetters(s.c1)}${s.r1}:${colToLetters(s.c2)}${s.r2}`;
    const locRange = cur
      ? `${colToLetters(cur.host.c)}${cur.host.r}`
      : twoD
        ? `${colToLetters(s.c2 + 1)}${s.r1}:${colToLetters(s.c2 + 1)}${s.r2}`
        : (() => { const h = wide ? { r: s.r1, c: s.c2 + 1 } : { r: s.r2 + 1, c: s.c1 }; return `${colToLetters(h.c)}${h.r}`; })();
    dialog(t("sparkEdit"), [
      { key: "data", label: t("sparkData"), type: "text", value: dataRange },
      { key: "loc", label: t("sparkLoc"), type: "text", value: locRange },
      { key: "type", label: t("sparkType"), type: "select", value: cur?.type ?? "line", options: [{ value: "line", label: t("sparkLine") }, { value: "column", label: t("sparkColumn") }, { value: "stacked", label: t("sparkWinLoss") }] },
      { key: "color", label: t("sparkColour"), type: "color", value: cur?.color ?? "#376092" },
      // The negative-point colour only applies to column / win-loss, so it is gated on the type.
      { key: "negColor", label: t("sparkNegColour"), type: "color", value: cur?.negColor ?? "#d00000", showFor: { key: "type", values: ["column", "stacked"] } },
    ], (v) => {
      const data = String(v.data).trim();
      const loc = parseRange(String(v.loc));
      if (!loc || !data) return;
      const type = String(v.type) as "line" | "column" | "stacked";
      const style = { type, color: String(v.color), negColor: type === "line" ? undefined : String(v.negColor) };
      const sheetName = data.includes("!") ? data.split("!")[0] : sheet.name;
      const dataBody = data.includes("!") ? data.split("!")[1]! : data;
      const dr = parseRange(dataBody);
      const locCells = (loc.r2 - loc.r1 + 1) * (loc.c2 - loc.c1 + 1);
      if (locCells > 1 && dr) {
        // Group: map each location cell to a data row (column of hosts) or column (row of hosts).
        const items: { host: { r: number; c: number }; dataRef: string }[] = [];
        if (loc.c1 === loc.c2) {
          for (let i = 0; loc.r1 + i <= loc.r2 && dr.r1 + i <= dr.r2; i++)
            items.push({ host: { r: loc.r1 + i, c: loc.c1 }, dataRef: `${sheetName}!${colToLetters(dr.c1)}${dr.r1 + i}:${colToLetters(dr.c2)}${dr.r1 + i}` });
        } else {
          for (let j = 0; loc.c1 + j <= loc.c2 && dr.c1 + j <= dr.c2; j++)
            items.push({ host: { r: loc.r1, c: loc.c1 + j }, dataRef: `${sheetName}!${colToLetters(dr.c1 + j)}${dr.r1}:${colToLetters(dr.c1 + j)}${dr.r2}` });
        }
        if (wb.kind === "ods") setOdsSparklineGroup(sheet, style, items);
        else setXlsxSparklineGroup(sheet, style, items);
      } else {
        const dataRef = data.includes("!") ? data : `${sheet.name}!${data}`;
        ctx.applySparkline(sheet, { r: loc.r1, c: loc.c1 }, { ...style, dataRef });
      }
      ctx.mark(); ctx.renderGrid();
    });
  };

  // Insert a new shape (no argument) or edit an existing one's geometry/fill/outline/text.
  /** Put a shape of this geometry on the sheet: over the selection, or a box of its own in the
      middle of what is on screen. `colours` are the toolbar's current swatches, so picking a
      colour then a shape does what it looks like it should. */
  const insertShape = (geom: ShapeGeom, colours?: { text: string; fill: string }): void => {
    const sheet = sheetNow();
    const s = ctx.getSelRect();
    const twoD = s.r2 > s.r1 || s.c2 > s.c1;
    // A range selection says where AND how big. A single cell says neither: the shape goes where
    // the user is looking, about 160x110 px of it, rather than at whatever cell last had focus.
    const anchor = twoD
      ? { fromCol: s.c1, fromRow: s.r1, fromColOff: 0, fromRowOff: 0, toCol: s.c2 + 1, toRow: s.r2 + 1, toColOff: 0, toRowOff: 0 }
      : ctx.viewBox(160, 110);
    const line = geom === "line" || geom === "elbow" || geom === "curve" || geom === "arc";
    (sheet.shapes ??= []).push({
      cid: newDrawingId(), geom, anchor,
      fill: line ? undefined : colours?.fill ?? "#4c8bf5",
      stroke: colours?.text ?? "#1f3a5f", strokeWidth: 1, created: true, dirty: true,
    });
    ctx.mark();
    ctx.refreshShapes();
  };

  const openNoteDialog = (): void => {
    const s = ctx.getSelRect(); const r = s.r1, c = s.c1; const sheet = sheetNow();
    const notes = getCell(sheet, r, c)?.comments ?? [];
    // An ODF cell can carry several annotations: each gets its own field, plus one to add another.
    if (wb.kind === "ods" && notes.length) {
      const fields: FormField[] = notes.map((cm, i) => ({
        key: `n${i}`, type: "text" as const, value: cm.text,
        label: t("noteNth", { n: i + 1 }) + (cm.author ? ` (${cm.author})` : ""),
      }));
      fields.push({ key: "add", type: "text", value: "", label: t("noteNew") });
      dialog(t("noteEdit"), fields, (v) => {
        setOdsComments(sheet, r, c, [...notes.map((_, i) => String(v[`n${i}`] ?? "")), String(v.add ?? "")]);
        ctx.mark(); ctx.renderGrid();
      });
      return;
    }
    const cur = notes.map((cm) => cm.text).join("\n");
    dialog(t("noteEdit"), [{ key: "text", label: t("noteText"), type: "text", value: cur }], (v) => {
      const text = String(v.text).trim();
      if (wb.kind === "ods") setOdsComment(sheet, r, c, text || null);
      else setXlsxComment(wb, sheet, r, c, text || null);
      ctx.mark(); ctx.renderGrid();
    });
  };

  return { openLinkDialog, openDvDialog, openCfDialog, openSparkDialog, insertShape, openNoteDialog };
}
