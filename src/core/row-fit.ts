import { fontPx } from "./spill";
import type { Cell, Sheet } from "./model";

// Rows nobody sized by hand grow to fit large text, as Excel's do.

/** The height one line of this cell's largest text needs, in px. */
export function textRowHeight(cell: Cell | undefined): number {
  if (!cell || cell.value === "") return 0;
  const pt = Math.max(cell.cellStyle?.fontSize ?? 0, ...(cell.richRuns ?? []).map((run) => run.size ?? 0));
  return pt ? Math.round(fontPx(pt) * 1.28) : 0;
}

/** Whether the row's height follows its content: none recorded, or one the writer fitted itself. */
export const isAutoRow = (sheet: Sheet, r: number): boolean => !sheet.rowHeights?.has(r) || !!sheet.autoRows?.has(r);

/** New heights for the rows a file fitted to their content, once the size of their text changed. A wrapped row is left as it is. */
export function refitRows(sheet: Sheet, rows: Set<number>, base: number): { r: number; from: number; to: number }[] {
  const need = new Map<number, number>();
  for (const r of rows) if (sheet.autoRows?.has(r) && sheet.rowHeights?.has(r)) need.set(r, base);
  if (!need.size) return [];
  for (const cell of sheet.cells.values()) {
    const h = need.get(cell.row);
    if (h === undefined) continue;
    if (cell.cellStyle?.wrap) need.delete(cell.row);
    else need.set(cell.row, Math.max(h, textRowHeight(cell)));
  }
  return [...need].map(([r, to]) => ({ r, from: sheet.rowHeights!.get(r)!, to })).filter((x) => Math.abs(x.to - x.from) > 2);
}

/** Rows whose text is taller than the row, with the height they need. A merge over several rows has their room. */
export function fittedRows(sheet: Sheet, base: number): Map<number, number> {
  const out = new Map<number, number>();
  let tall: Set<string> | null = null;
  for (const cell of sheet.cells.values()) {
    const h = textRowHeight(cell);
    // The margin leaves a file's own fitted rows alone when their writer rounds differently.
    if (!h || h <= (sheet.rowHeights?.get(cell.row) ?? base) + 2 || h <= (out.get(cell.row) ?? 0)) continue;
    if (!isAutoRow(sheet, cell.row)) continue;
    tall ??= new Set((sheet.merges ?? []).filter((m) => m.r2 > m.r1).map((m) => `${m.r1}:${m.c1}`));
    if (!tall.has(`${cell.row}:${cell.col}`)) out.set(cell.row, h);
  }
  return out;
}
