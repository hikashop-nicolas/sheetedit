import { setupOverlayHosts } from "./overlay-hosts";
import type { Sheet } from "../model";
import { t as tr } from "../i18n";
import type { ChartGeom } from "./chart-overlay";

// A read-only overlay that outlines each pivot table / data-pilot output range on the grid and
// labels it, so a user can tell the region is a live pivot (not hand-editable cells) and that
// editing its source refreshes it. Pivots themselves render as the cells they materialise; this
// only draws the frame. Same glued-to-the-grid layer pattern as the image overlay.

export interface PivotLayerDeps {
  wrap: HTMLElement;
  /** The grid's viewports: the element plus whether it draws the header / row numbers. */
  panes: () => { el: HTMLElement; header: boolean; rowHeader: boolean }[];
  getSheet: () => Sheet | undefined;
  geom: () => ChartGeom;
  label: (name: string) => string; // localised tooltip/label text
  /** Clicking a pivot's tag opens its actions (refresh / edit) at the given viewport point. */
  onTag?: (pivot: NonNullable<Sheet["pivotTables"]>[number], x: number, y: number) => void;
}


export function setupPivotLayer(deps: PivotLayerDeps): { refresh(): void; teardown(): void } {
  const hosts = setupOverlayHosts({
    wrap: deps.wrap,
    panes: deps.panes,
    geom: () => { const g = deps.geom(); return { rnW: g.rnW, headerH: g.headerH, yOfRow: g.yOfRow }; },
    className: "sheetedit-pivotlayer",
    innerClassName: "sheetedit-pivotlayer-inner",
  });

  const refresh = (): void => {
    hosts.clear();
    const sheet = deps.getSheet();
    const pivots = (sheet?.pivotTables ?? []).filter((p) => p.targetRange);
    const conns = sheet?.dataConnections ?? [];
    hosts.setVisible(pivots.length + conns.length > 0);
    if (!pivots.length && !conns.length) return;
    const g = deps.geom();
    // An external data range is framed the same way, so its cells read as fed from outside.
    for (const c of conns) {
      const r = c.range;
      const x = g.xOfCol(r.c1), y = g.yOfRow(r.r1);
      const box = document.createElement("div");
      box.className = "sheetedit-pivotbox sheetedit-connbox";
      box.style.left = `${x}px`;
      box.style.top = `${y}px`;
      box.style.width = `${Math.max(1, g.xOfCol(r.c2 + 1) - x)}px`;
      box.style.height = `${Math.max(1, g.yOfRow(r.r2 + 1) - y)}px`;
      const tag = document.createElement("div");
      tag.className = "sheetedit-pivottag";
      if (y < 16) { tag.style.transform = "none"; tag.style.borderRadius = "0 3px 3px 0"; }
      tag.textContent = c.name;
      tag.title = [tr("dataConnectionTip", { name: c.name, kind: c.kind ?? "?" }), c.description].filter(Boolean).join("\n");
      box.appendChild(tag);
      hosts.hostFor(r.r1).appendChild(box);
    }
    for (const p of pivots) {
      const t = p.targetRange!;
      const x = g.xOfCol(t.c1);
      const y = g.yOfRow(t.r1);
      const x2 = g.xOfCol(t.c2 + 1);
      const y2 = g.yOfRow(t.r2 + 1);
      const box = document.createElement("div");
      box.className = "sheetedit-pivotbox";
      box.style.left = `${x}px`;
      box.style.top = `${y}px`;
      box.style.width = `${Math.max(1, x2 - x)}px`;
      box.style.height = `${Math.max(1, y2 - y)}px`;
      const tag = document.createElement("div");
      tag.className = "sheetedit-pivottag";
      // Normally the tag sits just above the frame; when the pivot starts at the top row the frame
      // is flush with the layer edge and an above-tag would be clipped, so tuck it inside instead.
      if (y < 16) { tag.style.transform = "none"; tag.style.borderRadius = "0 3px 3px 0"; }
      tag.textContent = p.name;
      const parts: string[] = [];
      if (p.rowFields.length) parts.push(`Rows: ${p.rowFields.join(", ")}`);
      if (p.colFields.length) parts.push(`Columns: ${p.colFields.join(", ")}`);
      if (p.dataFields.length) parts.push(`Values: ${p.dataFields.map((d) => d.name).join(", ")}`);
      if (p.sourceSheet) parts.push(`Source: ${p.sourceSheet}`);
      tag.title = `${deps.label(p.name)}\n${parts.join("\n")}`;
      if (deps.onTag) { tag.style.cursor = "pointer"; tag.addEventListener("click", (e) => { e.stopPropagation(); deps.onTag!(p, (e as MouseEvent).clientX, (e as MouseEvent).clientY); }); }
      box.appendChild(tag);
      hosts.hostFor(t.r1).appendChild(box);
    }
    hosts.layout();
  };

  return { refresh, teardown() { hosts.teardown(); } };
}
