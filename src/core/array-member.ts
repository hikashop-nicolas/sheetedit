// Legacy array formulas fill a whole range from one anchor; Excel refuses to change one part of
// that range ("You can't change part of an array"), so the editor asks the same.

import type { Cell, Sheet } from "./model";
import { parseRangeRef, type Rect } from "./names";

/** Every legacy multi-cell array formula on the sheet: its anchor and the range it fills. */
export function arrayRanges(sheet: Sheet): { anchor: Cell; rect: Rect }[] {
  const out: { anchor: Cell; rect: Rect }[] = [];
  for (const c of sheet.cells.values()) {
    if (!c.arrayRef || c.formula == null) continue;
    const rect = parseRangeRef(c.arrayRef)?.rect;
    if (rect && (rect.r1 !== rect.r2 || rect.c1 !== rect.c2)) out.push({ anchor: c, rect });
  }
  return out;
}

const inside = (g: Rect, r: number, c: number): boolean => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;

/** True for a cell of a multi-cell array formula's range other than its anchor. */
export function isArrayMember(sheet: Sheet, row: number, col: number): boolean {
  return arrayRanges(sheet).some(({ anchor, rect }) => inside(rect, row, col) && !(anchor.row === row && anchor.col === col));
}

/** True when a range edit would change part of an array: it touches one without covering all of it.
 * A formula typed into the anchor alone re-enters the array, as in Excel and LibreOffice. */
export function splitsArray(sheet: Sheet | undefined, g: Rect, formulaAtAnchor = false): boolean {
  if (!sheet) return false;
  return arrayRanges(sheet).some(({ anchor, rect: a }) => {
    const touches = a.r1 <= g.r2 && a.r2 >= g.r1 && a.c1 <= g.c2 && a.c2 >= g.c1;
    const covers = g.r1 <= a.r1 && g.r2 >= a.r2 && g.c1 <= a.c1 && g.c2 >= a.c2;
    const reEnter = formulaAtAnchor && g.r1 === g.r2 && g.c1 === g.c2 && g.r1 === anchor.row && g.c1 === anchor.col;
    return touches && !covers && !reEnter;
  });
}
