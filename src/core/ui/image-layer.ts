import { setupOverlayHosts } from "./overlay-hosts";
import { t } from "../i18n";
import { metafileFromDataUri, metafileToPng } from "../metafile";
import type { Sheet, SheetImage, SheetOleObject } from "../model";
import type { ChartGeom } from "./chart-overlay";

// An overlay that floats a sheet's embedded pictures over the grid, anchored to cells and glued
// while scrolling (the same layer pattern the chart overlay uses). xlsx images can be moved (drag
// the box) and resized (drag the corner handle); the new cell anchor is committed back to the model
// and the host persists it. ods images are render-only (no drawing write-back yet).

export interface ImageLayerDeps {
  wrap: HTMLElement;
  /** The grid's viewports: the element plus whether it draws the header / row numbers. */
  panes: () => { el: HTMLElement; header: boolean; rowHeader: boolean }[];
  getSheet: () => Sheet | undefined;
  geom: () => ChartGeom;
  /** After a move/resize: the image's anchor was updated + dirty set; the host marks + persists. */
  onEdit?: (im: SheetImage | SheetOleObject) => void;
  /** Double-click on an editable image: the host prompts for a replacement file. */
  onReplace?: (im: SheetImage) => void;
  /** Remove a picture. Absent when the open format has no drawings to remove it from. */
  onDelete?: (im: SheetImage) => void;
  /** True when the active sheet's images can be written back; gates the drag handles + replace. */
  editable?: () => boolean;
}


/** A picture, or an embedded object drawn as its preview: both sit on cells the same way. */
type Placed = SheetImage | SheetOleObject;

export function setupImageLayer(deps: ImageLayerDeps): { refresh(): void; teardown(): void } {
  const hosts = setupOverlayHosts({
    wrap: deps.wrap,
    panes: deps.panes,
    geom: () => { const g = deps.geom(); return { rnW: g.rnW, headerH: g.headerH, yOfRow: g.yOfRow }; },
    className: "sheetedit-imagelayer",
    innerClassName: "sheetedit-imagelayer-inner",
  });

  let selected: Placed | null = null;


  // Commit a dragged/resized pixel rect (content coords) back to the image's cell anchor. For ods,
  // also record the frame's pixel offset from its (unchanged) anchor cell + its size, which the ods
  // writer applies without re-parenting the frame.
  const rectToAnchor = (im: Placed, x: number, y: number, w: number, h: number): void => {
    const g = deps.geom();
    const set = (px: number, at: (p: number) => number, of: (i: number) => number): [number, number] => { const i = Math.max(1, at(px)); return [i, Math.max(0, px - of(i))]; };
    const [fc, fco] = set(x, g.colAt, g.xOfCol);
    const [fr, fro] = set(y, g.rowAt, g.yOfRow);
    const [tc, tco] = set(x + w, g.colAt, g.xOfCol);
    const [tr, tro] = set(y + h, g.rowAt, g.yOfRow);
    im.anchor = { fromCol: fc, fromRow: fr, fromColOff: fco, fromRowOff: fro, toCol: tc, toRow: tr, toColOff: tco, toRowOff: tro };
    if (im.odsFrameEl && im.odsAnchorCol != null && im.odsAnchorRow != null) {
      im.odsFrame = { x: x - g.xOfCol(im.odsAnchorCol), y: y - g.yOfRow(im.odsAnchorRow), w, h };
    }
    im.dirty = true;
  };

  const attachDrag = (box: HTMLElement, handle: HTMLElement, im: Placed): void => {
    const start = (e: PointerEvent, mode: "move" | "resize"): void => {
      e.preventDefault();
      e.stopPropagation();
      select(im);
      const sx = e.clientX, sy = e.clientY;
      const x0 = parseFloat(box.style.left) || 0, y0 = parseFloat(box.style.top) || 0;
      const w0 = box.offsetWidth, h0 = box.offsetHeight;
      const onMove = (ev: PointerEvent): void => {
        const dx = ev.clientX - sx, dy = ev.clientY - sy;
        if (mode === "move") { box.style.left = `${Math.max(0, x0 + dx)}px`; box.style.top = `${Math.max(0, y0 + dy)}px`; }
        else { box.style.width = `${Math.max(12, w0 + dx)}px`; box.style.height = `${Math.max(12, h0 + dy)}px`; }
      };
      const onUp = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        const x = parseFloat(box.style.left) || 0, y = parseFloat(box.style.top) || 0;
        if (x === x0 && y === y0 && box.offsetWidth === w0 && box.offsetHeight === h0) return; // a plain click, not a drag
        rectToAnchor(im, x, y, box.offsetWidth, box.offsetHeight);
        deps.onEdit?.(im);
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
    };
    box.addEventListener("pointerdown", (e) => { if (e.target !== handle) start(e, "move"); });
    handle.addEventListener("pointerdown", (e) => start(e, "resize"));
  };

  const boxes = new Map<Placed, HTMLElement>();
  const select = (im: Placed | null): void => {
    selected = im;
    for (const [i, b] of boxes) b.classList.toggle("selected", i === im);
  };

  const refresh = (): void => {
    hosts.clear();
    boxes.clear();
    const sheet = deps.getSheet();
    const images = sheet?.images ?? [];
    const oles = new Set<Placed>(sheet?.oleObjects ?? []);
    const items: Placed[] = [...images, ...oles];
    hosts.setVisible(items.length > 0);
    if (!items.length) { selected = null; return; }
    const editable = deps.editable?.() ?? false;
    const g = deps.geom();
    for (const im of items) {
      const ole = oles.has(im) ? (im as SheetOleObject) : undefined;
      // An object moves only where its placement can be written back; it is never replaced or deleted.
      const movable = editable && (!ole || !!ole.shapeId || !!ole.odsFrameEl);
      const a = im.anchor;
      const x = g.xOfCol(a.fromCol) + a.fromColOff;
      const y = g.yOfRow(a.fromRow) + a.fromRowOff;
      const x2 = g.xOfCol(a.toCol) + a.toColOff;
      const y2 = g.yOfRow(a.toRow) + a.toRowOff;
      const box = document.createElement("div");
      box.className = "sheetedit-imagebox" + (movable ? " editable" : "") + (ole ? " ole" : "") + (im === selected ? " selected" : "");
      box.style.left = `${x}px`;
      box.style.top = `${y}px`;
      box.style.width = `${Math.max(1, x2 - x)}px`;
      box.style.height = `${Math.max(1, y2 - y)}px`;
      const label = ole ? t("oleObject", { name: ole.name || ole.progId || "?" }) : "";
      // An object with no preview a page can draw is still shown, as a labelled frame.
      const placeholder = (): void => {
        if (box.querySelector(".sheetedit-oleph")) return;
        const ph = document.createElement("div");
        ph.className = "sheetedit-oleph";
        ph.textContent = ole?.name || ole?.progId || label;
        box.appendChild(ph);
      };
      if (im.dataUri) {
        const img = document.createElement("img");
        img.alt = label;
        // A metafile is a list of drawing calls rather than an image, so it is replayed onto a canvas
        // first; everything else is set straight away. The replay is async and lazy-loaded, so the
        // element goes in now and gains its source when the picture is ready.
        const meta = metafileFromDataUri(im.dataUri);
        if (!meta) img.src = im.dataUri;
        else void metafileToPng(meta.bytes, meta.kind).then((png) => { if (png) img.src = png; else if (ole) placeholder(); });
        box.appendChild(img);
      } else if (ole) placeholder();
      if (ole) { box.title = label; box.setAttribute("role", "img"); box.setAttribute("aria-label", label); }
      if (movable) {
        const handle = document.createElement("div");
        handle.className = "sheetedit-image-resize";
        box.appendChild(handle);
        attachDrag(box, handle, im);
      }
      if (movable && !ole) {
        const pic = im as SheetImage;
        box.title = deps.onReplace ? "Double-click to replace" : "";
        box.addEventListener("dblclick", (e) => { e.preventDefault(); e.stopPropagation(); deps.onReplace?.(pic); });
        if (deps.onDelete) {
          const del = document.createElement("button");
          del.type = "button";
          del.className = "sheetedit-image-del";
          del.textContent = "\u00d7";
          del.title = t("imageDelete");
          del.setAttribute("aria-label", t("imageDelete"));
          del.addEventListener("pointerdown", (e) => e.stopPropagation());
          del.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); deps.onDelete?.(pic); });
          box.appendChild(del);
          // Delete removes the selected picture, for anyone not reaching for the mouse.
          box.tabIndex = 0;
          box.addEventListener("keydown", (e) => {
            if (e.key !== "Delete" && e.key !== "Backspace") return;
            e.preventDefault();
            deps.onDelete?.(pic);
          });
        }
      }
      hosts.hostFor(im.anchor.fromRow).appendChild(box);
      boxes.set(im, box);
    }
    hosts.layout();
  };


  // Tap on empty grid deselects.
  const onGridDown = (): void => { if (selected) select(null); };
  hosts.onPanes("pointerdown", onGridDown as (e: Event) => void);
  return {
    refresh,
    teardown() { hosts.teardown(); },
  };
}
