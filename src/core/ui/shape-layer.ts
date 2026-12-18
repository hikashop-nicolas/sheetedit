import { setupOverlayHosts } from "./overlay-hosts";
import type { Sheet, SheetShape } from "../model";
import type { ChartGeom } from "./chart-overlay";
import { shapeFilledPath, shapeOutlinePath, shapePoints } from "../shape-geom";

// An overlay that floats a sheet's drawing shapes over the grid as SVG, anchored to cells and glued
// while scrolling (the same layer pattern as the image / chart overlays). Shapes can be selected,
// moved (drag the box) and resized (drag the corner handle); the new cell anchor is committed to the
// model and the host persists it. Double-click opens a property editor (fill / outline / text).

export interface ShapeLayerDeps {
  wrap: HTMLElement;
  /** The grid's viewports: the element plus whether it draws the header / row numbers. */
  panes: () => { el: HTMLElement; header: boolean; rowHeader: boolean }[];
  getSheet: () => Sheet | undefined;
  geom: () => ChartGeom;
  onEdit?: (sh: SheetShape) => void;      // after a move/resize/restyle
  onDelete?: (sh: SheetShape) => void;    // the selected shape's delete handle
  editable?: () => boolean;
  /** Run the macro a shape names. Absent when the workbook carries no macros at all. */
  runMacro?: (name: string) => void;
  /** Tooltip prefix for a shape that has a macro assigned. */
  macroTitle?: string;
  /** Tooltip for the rotation grip. */
  rotateTitle?: string;
  /** The selection changed: the host shows or hides the shape bar. */
  onSelect?: (sh: SheetShape | null) => void;
}


// SVG gradient ids have to be unique in the document, since a fill refers to one by id and the
// first match wins across every overlay on the page.
let gradSeq = 0;

/** A <linearGradient> def for a shape's gradient fill, plus the url() that names it. */
function gradientDef(g: NonNullable<SheetShape["fillGradient"]>): { def: string; url: string } {
  const id = `sheetedit-grad-${++gradSeq}`;
  // DrawingML measures the angle clockwise from east, which is the direction SVG's y-down user
  // space already runs, so the vector goes straight across the bounding box through its centre.
  const rad = (g.angle * Math.PI) / 180;
  const dx = Math.cos(rad), dy = Math.sin(rad);
  const [x1, y1, x2, y2] = [0.5 - dx / 2, 0.5 - dy / 2, 0.5 + dx / 2, 0.5 + dy / 2];
  const stops = g.stops
    .map((s) => `<stop offset="${Math.max(0, Math.min(1, s.pos))}" stop-color="${s.color}"/>`)
    .join("");
  return {
    def: `<defs><linearGradient id="${id}" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}">${stops}</linearGradient></defs>`,
    url: `url(#${id})`,
  };
}

// Line ends. DrawingML names a shape (triangle, stealth, ...) and the renderer draws it at the
// line's end, in the line's colour, scaled to its width. A connector with no marker reads as a
// plain rule, which is the wrong statement entirely: an arrow points at something.
const MARKER_PATHS: Record<string, string> = {
  triangle: "M0,0 L6,3 L0,6 z",
  arrow: "M0,0 L6,3 L0,6 z",
  stealth: "M0,0 L6,3 L0,6 L1.6,3 z",
  diamond: "M0,3 L3,0 L6,3 L3,6 z",
  oval: "M0,3 a3,3 0 1,0 6,0 a3,3 0 1,0 -6,0",
};

/** A <marker> def for one line end, plus the url() that names it, or null for "none". */
function markerDef(type: string | undefined, color: string): { def: string; url: string } | null {
  const path = type ? MARKER_PATHS[type] : undefined;
  if (!path) return null;
  const id = `sheetedit-marker-${++gradSeq}`;
  return {
    def: `<marker id="${id}" viewBox="0 0 6 6" refX="5.4" refY="3" markerWidth="4" markerHeight="4" markerUnits="strokeWidth" orient="auto"><path d="${path}" fill="${color}"/></marker>`,
    url: `url(#${id})`,
  };
}

// A dashed outline is a statement (planned, provisional, not yet), so the pattern has to survive.
// Multiples of the stroke width, as DrawingML defines them.
const DASH_PATTERNS: Record<string, number[]> = {
  dash: [4, 3], sysDash: [3, 3], lgDash: [8, 3],
  dot: [1, 3], sysDot: [1, 1],
  dashDot: [4, 3, 1, 3], sysDashDot: [3, 3, 1, 3], lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 3, 1, 3, 1, 3],
};

/** ` stroke-dasharray="..."` for a shape's dash style, or "" for a solid line. */
function dashAttr(dash: string | undefined, sw: number): string {
  const pattern = dash ? DASH_PATTERNS[dash] : undefined;
  return pattern ? ` stroke-dasharray="${pattern.map((n) => n * sw).join(" ")}"` : "";
}

/** A CSS font-family list for a shape's own typeface, falling back to the grid's sans-serif. */
function cssFamily(face: string | undefined): string {
  return face ? `'${face.replace(/['"\\;<>&]/g, "")}',sans-serif` : "sans-serif";
}

/** WordArt's text paint as CSS: a gradient clipped to the glyphs, an outline, a shadow. */
function wordArtCss(sh: SheetShape): string[] {
  const fx = sh.wordArt;
  if (!fx) return [];
  const out: string[] = [];
  if (fx.gradient?.stops.length) {
    // CSS measures a gradient's angle clockwise from north, DrawingML from east.
    const stops = fx.gradient.stops.map((s) => `${s.color} ${Math.round(s.pos * 100)}%`).join(",");
    out.push(`background:linear-gradient(${fx.gradient.angle + 90}deg,${stops})`, "-webkit-background-clip:text", "background-clip:text", "color:transparent");
  } else if (fx.noFill) out.push("color:transparent");
  if (fx.outline) out.push(`-webkit-text-stroke:${fx.outlineWidth ?? 1}px ${fx.outline}`, "paint-order:stroke fill");
  if (fx.shadow) out.push(`text-shadow:2px 2px 2px ${fx.shadow}`);
  return out;
}

/**
 * The path an arched WordArt warp lays its text along, or undefined for a warp drawn plain.
 * The arch family is approximated by an elliptical arc; waves, bulges and slants stay flat.
 */
function warpArc(warp: string, w: number, h: number, fs: number): string | undefined {
  // The glyphs sit above the path (or hang below an inverted arch), so the arc leaves them room.
  const px = w * 0.05;
  if (warp === "textArchUp" || warp === "textArchUpPour") {
    const y = h * 0.95, ry = Math.max(4, y - fs);
    return `M${px},${y} A${w / 2 - px},${ry} 0 0 1 ${w - px},${y}`;
  }
  if (warp === "textArchDown" || warp === "textArchDownPour") {
    const y = fs, ry = Math.max(4, h * 0.95 - fs);
    return `M${px},${y} A${w / 2 - px},${ry} 0 0 0 ${w - px},${y}`;
  }
  if (warp === "textCircle" || warp === "textCirclePour") {
    const rx = Math.max(4, w / 2 - fs), ry = Math.max(4, h / 2 - fs);
    return `M${w / 2},${h / 2 + ry} A${rx},${ry} 0 1 1 ${w / 2 + 0.01},${h / 2 + ry}`;
  }
  return undefined;
}

/** Build the SVG markup for one shape at the given pixel size. */
export function shapeSvg(sh: SheetShape, w: number, h: number): string {
  const grad = sh.fillGradient?.stops.length ? gradientDef(sh.fillGradient) : undefined;
  const fill = grad?.url ?? sh.fill ?? "none";
  const fillOp = sh.fillOpacity != null ? ` fill-opacity="${sh.fillOpacity}"` : "";
  // WordArt is text on an invisible box: no fill and no outline means none, not a default border.
  const stroke = sh.stroke ?? (sh.fill || sh.wordArt ? "none" : "#000000");
  const sw = sh.strokeWidth ?? 1;
  const dash = dashAttr(sh.dash, sw);
  const inset = sw / 2; // keep the stroke inside the box
  const iw = Math.max(0, w - sw), ih = Math.max(0, h - sw);
  let body: string;
  let markerDefs = "";
  switch (sh.geom) {
    case "ellipse":
      body = `<ellipse cx="${w / 2}" cy="${h / 2}" rx="${iw / 2}" ry="${ih / 2}" fill="${fill}"${fillOp} stroke="${stroke}" stroke-width="${sw}"${dash}/>`;
      break;
    case "roundRect": {
      const r = Math.min(w, h) * 0.15;
      body = `<rect x="${inset}" y="${inset}" width="${iw}" height="${ih}" rx="${r}" ry="${r}" fill="${fill}"${fillOp} stroke="${stroke}" stroke-width="${sw}"${dash}/>`;
      break;
    }
    case "line": {
      // A line is the diagonal of its box; flipH/flipV say which diagonal, so a flipped connector
      // runs from the other corner instead of doubling back on itself.
      const colour = stroke === "none" ? "#000000" : stroke;
      const [x1, x2] = sh.flipH ? [w - inset, inset] : [inset, w - inset];
      const [y1, y2] = sh.flipV ? [h - inset, inset] : [inset, h - inset];
      const head = markerDef(sh.headEnd, colour);
      const tail = markerDef(sh.tailEnd, colour);
      const ends = [head, tail].filter(Boolean).map((m) => m!.def).join("");
      if (ends) markerDefs = `<defs>${ends}</defs>`;
      const attrs = `${head ? ` marker-start="${head.url}"` : ""}${tail ? ` marker-end="${tail.url}"` : ""}`;
      body = `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${colour}" stroke-width="${sw}"${dash}${attrs}/>`;
      break;
    }
    default: {
      // Braces, brackets and elbow connectors: an open stroked outline, never filled. An elbow
      // carries the line ends a straight connector does, so its arrowhead comes along too.
      const path = shapeOutlinePath(sh.geom, iw, ih, sh.adjust);
      if (path) {
        const colour = stroke === "none" ? "#000000" : stroke;
        const head = markerDef(sh.headEnd, colour);
        const tail = markerDef(sh.tailEnd, colour);
        const ends = [head, tail].filter(Boolean).map((m) => m!.def).join("");
        if (ends) markerDefs = `<defs>${ends}</defs>`;
        const marks = `${head ? ` marker-start="${head.url}"` : ""}${tail ? ` marker-end="${tail.url}"` : ""}`;
        body = `<path d="${path}" transform="translate(${inset},${inset})" fill="none" stroke="${colour}" stroke-width="${sw}"${dash} stroke-linecap="round" stroke-linejoin="round"${marks}/>`;
        break;
      }
      // Curved / hollow shapes and callouts: a closed path. evenodd so a frame or a donut keeps
      // its hole, and the path is NOT inset - a callout's tail deliberately hangs outside the box.
      const filled = shapeFilledPath(sh.geom, iw, ih);
      if (filled) {
        const shift = `transform="translate(${inset},${inset})"`;
        const edges = filled.lines ? `<path d="${filled.lines}" ${shift} fill="none" stroke="${stroke}" stroke-width="${sw}"${dash}/>` : "";
        body = `<path d="${filled.d}" ${shift} fill-rule="evenodd" fill="${fill}"${fillOp} stroke="${stroke}" stroke-width="${sw}"${dash} stroke-linejoin="round"/>${edges}`;
        break;
      }
      // Polygon shapes (triangle / diamond / hexagon / pentagon / star / arrow / parallelogram),
      // inset a touch so the stroke stays inside the box; else a plain rectangle.
      const pts = shapePoints(sh.geom, iw, ih);
      if (pts) body = `<polygon points="${pts.map(([x, y]) => `${x + inset},${y + inset}`).join(" ")}" fill="${fill}"${fillOp} stroke="${stroke}" stroke-width="${sw}"${dash} stroke-linejoin="round"/>`;
      else body = `<rect x="${inset}" y="${inset}" width="${iw}" height="${ih}" fill="${fill}"${fillOp} stroke="${stroke}" stroke-width="${sw}"${dash}/>`;
    }
  }
  let label = "";
  const size = Math.max(6, Math.min(h * 0.45, (sh.textSize ?? 18) * 1.333));
  const arc = sh.text && sh.wordArt?.warp ? warpArc(sh.wordArt.warp, w, h, size) : undefined;
  if (sh.text && sh.geom !== "line" && arc) {
    // An arched WordArt: the text runs along the arc its warp names, centred on it.
    const fx = sh.wordArt!;
    const id = `sheetedit-warp-${++gradSeq}`;
    const tg = fx.gradient ? gradientDef(fx.gradient) : undefined;
    const paint = fx.noFill ? "none" : tg?.url ?? sh.textColor ?? "#000000";
    const outline = fx.outline ? ` stroke="${fx.outline}" stroke-width="${fx.outlineWidth ?? 1}" paint-order="stroke"` : "";
    const esc = sh.text.replace(/\n/g, " ").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const font = `${sh.textItalic ? "italic " : ""}${sh.textBold ? "bold " : ""}${size}px ${cssFamily(sh.textFont)}`;
    label = `${tg?.def ?? ""}<defs><path id="${id}" d="${arc}"/></defs><text class="sheetedit-shapetext" style="font:${font}" fill="${paint}"${outline}><textPath href="#${id}" startOffset="50%" text-anchor="middle">${esc}</textPath></text>`;
  } else if (sh.text && sh.geom !== "line") {
    // The text goes in a foreignObject rather than an <svg:text>: a single text node cannot wrap
    // and cannot hold the shape's paragraphs, so a label longer than its box was drawn as one
    // line running out of both sides of it. HTML in the box wraps, keeps the line breaks, and
    // can be selected and copied like any other text on the page.
    const esc = sh.text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const justify = sh.textValign === "top" ? "flex-start" : sh.textValign === "bottom" ? "flex-end" : "center";
    const style = [
      "width:100%", "height:100%", "box-sizing:border-box", "padding:2px 5px",
      "display:flex", "flex-direction:column", `justify-content:${justify}`,
      `text-align:${sh.textAlign ?? "center"}`, "white-space:pre-wrap", "overflow-wrap:break-word",
      `font:${sh.textItalic ? "italic " : ""}${sh.textBold ? "bold " : ""}${sh.textSize ?? 9.75}pt ${cssFamily(sh.textFont)}`, "line-height:1.25", `color:${sh.textColor ?? "#000000"}`,
      ...wordArtCss(sh),
    ].join(";");
    label = `<foreignObject x="0" y="0" width="${w}" height="${h}"><div xmlns="http://www.w3.org/1999/xhtml" class="sheetedit-shapetext" style="${style}">${esc}</div></foreignObject>`;
  }
  // flipH / flipV mirror the whole drawing. The line case bakes the flip into its endpoints (so
  // its markers stay at the right ends); everything else is mirrored here as one.
  if (sh.geom !== "line" && (sh.flipH || sh.flipV)) {
    const sx = sh.flipH ? -1 : 1, sy = sh.flipV ? -1 : 1;
    const tx = sh.flipH ? -w : 0, ty = sh.flipV ? -h : 0;
    body = `<g transform="scale(${sx},${sy}) translate(${tx},${ty})">${body}</g>`;
  }
  return `<svg viewBox="0 0 ${w} ${h}" preserveAspectRatio="none">${grad?.def ?? ""}${markerDefs}${body}${label}</svg>`;
}

/**
 * Where a rotated shape actually sits inside its anchor box: the bounds of its own drawing once
 * turned, centred on the box. The handles hang off these, so they stay ON the shape instead of
 * at the corners of a rectangle it no longer fills.
 */
function drawnBounds(sh: SheetShape, w: number, h: number): { left: number; top: number; right: number; bottom: number } {
  const rot = sh.rotation ?? 0;
  const quarter = Math.abs((((rot % 180) + 180) % 180) - 90) < 1;
  const [dw, dh] = sh.extent ? [sh.extent.w, sh.extent.h] : quarter ? [h, w] : [w, h];
  const rad = (rot * Math.PI) / 180;
  const ca = Math.abs(Math.cos(rad)), sa = Math.abs(Math.sin(rad));
  const bw = dw * ca + dh * sa, bh = dw * sa + dh * ca;
  return { left: (w - bw) / 2, top: (h - bh) / 2, right: (w + bw) / 2, bottom: (h + bh) / 2 };
}

/**
 * Draw a shape into its box at the given size.
 *
 * A rotated shape's anchor is its bounding box AFTER the turn, so the shape itself is drawn in a
 * box with the two axes swapped for a quarter turn and rotated back into the anchor. Without this
 * a brace turned on its side to bracket a run of columns was drawn upright and tall, across the
 * rows it was meant to sit under.
 */
function paintShape(box: HTMLElement, sh: SheetShape, w: number, h: number): void {
  const rot = sh.rotation ?? 0;
  if (!rot) {
    box.innerHTML = shapeSvg(sh, w, h);
    return;
  }
  // Draw the shape at its OWN size and turn it about the centre of the anchor. The file states
  // that size in <a:ext>; without one, fall back to swapping the axes for a quarter turn, which
  // is the case where the anchor and the shape differ most.
  const quarter = Math.abs((((rot % 180) + 180) % 180) - 90) < 1;
  const [dw, dh] = sh.extent ? [sh.extent.w, sh.extent.h] : quarter ? [h, w] : [w, h];
  box.innerHTML = shapeSvg(sh, dw, dh);
  const svg = box.firstElementChild as HTMLElement | null;
  if (!svg) return;
  svg.style.position = "absolute";
  svg.style.left = "50%";
  svg.style.top = "50%";
  svg.style.width = `${dw}px`;
  svg.style.height = `${dh}px`;
  svg.style.transform = `translate(-50%, -50%) rotate(${rot}deg)`;
}

export function setupShapeLayer(deps: ShapeLayerDeps): {
  refresh(): void;
  selected(): SheetShape | null;
  selectedRect(): DOMRect | null;
  teardown(): void;
} {
  const hosts = setupOverlayHosts({
    wrap: deps.wrap,
    panes: deps.panes,
    geom: () => { const g = deps.geom(); return { rnW: g.rnW, headerH: g.headerH, yOfRow: g.yOfRow }; },
    className: "sheetedit-shapelayer",
    innerClassName: "sheetedit-shapelayer-inner",
  });

  let selected: SheetShape | null = null;
  const boxes = new Map<SheetShape, HTMLElement>();


  const rectToAnchor = (sh: SheetShape, x: number, y: number, w: number, h: number): void => {
    const g = deps.geom();
    const set = (px: number, at: (p: number) => number, of: (i: number) => number): [number, number] => { const i = Math.max(1, at(px)); return [i, Math.max(0, px - of(i))]; };
    const [fc, fco] = set(x, g.colAt, g.xOfCol);
    const [fr, fro] = set(y, g.rowAt, g.yOfRow);
    const [tc, tco] = set(x + w, g.colAt, g.xOfCol);
    const [tr, tro] = set(y + h, g.rowAt, g.yOfRow);
    sh.anchor = { fromCol: fc, fromRow: fr, fromColOff: fco, fromRowOff: fro, toCol: tc, toRow: tr, toColOff: tco, toRowOff: tro };
    if (sh.odsShapeEl && sh.odsAnchorCol != null && sh.odsAnchorRow != null) {
      sh.odsFrame = { x: x - g.xOfCol(sh.odsAnchorCol), y: y - g.yOfRow(sh.odsAnchorRow), w, h };
    }
    sh.dirty = true;
  };

  const select = (sh: SheetShape | null): void => {
    selected = sh;
    for (const [s, b] of boxes) b.classList.toggle("selected", s === sh);
    deps.onSelect?.(sh);
  };

  /**
   * The rotation handle: the round grip above a selected shape, as Excel and LibreOffice both put
   * it. Dragging it turns the shape about its own centre, live, and Shift snaps to 15 degrees. A
   * number in a dialog can say 43 degrees but it cannot show you 43 degrees.
   */
  const attachRotate = (box: HTMLElement, grip: HTMLElement, sh: SheetShape): void => {
    grip.addEventListener("pointerdown", (e) => {
      if (e.button !== 0) return;
      e.preventDefault();
      e.stopPropagation();
      select(sh);
      const r = box.getBoundingClientRect();
      const [cx, cy] = [r.left + r.width / 2, r.top + r.height / 2];
      const was = sh.rotation ?? 0;
      const from = Math.atan2(e.clientY - cy, e.clientX - cx);
      let now = was;
      const onMove = (ev: PointerEvent): void => {
        const turned = Math.atan2(ev.clientY - cy, ev.clientX - cx) - from;
        const deg = was + (turned * 180) / Math.PI;
        now = ev.shiftKey ? Math.round(deg / 15) * 15 : Math.round(deg);
        now = ((now % 360) + 360) % 360;
        sh.rotation = now || undefined;
        paintShape(box, sh, box.offsetWidth, box.offsetHeight);
      };
      const onUp = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        window.removeEventListener("pointercancel", onUp);
        if (now === was) return;
        // Only the turn changed, so the paint is left exactly as the file wrote it.
        sh.xfrmDirty = true;
        deps.onEdit?.(sh);
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
      window.addEventListener("pointercancel", onUp);
    });
  };

  const attachDrag = (box: HTMLElement, handle: HTMLElement, sh: SheetShape): void => {
    const start = (e: PointerEvent, mode: "move" | "resize"): void => {
      // Only the primary button drags. A right-click has its own job (the context menu), and
      // starting a move on it leaves the shape following the pointer with no button held down.
      if (e.button !== 0) return;
      // A finger landing on a shape while panning the sheet must still pan: the first touch only
      // picks the shape up. Once selected it stops the browser panning (touch-action), so the next
      // drag moves it.
      if (e.pointerType === "touch" && mode === "move" && sh !== selected) {
        e.stopPropagation(); // the grid under it would take the touch as a tap away and deselect
        select(sh);
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      select(sh);
      const sx = e.clientX, sy = e.clientY;
      const x0 = parseFloat(box.style.left) || 0, y0 = parseFloat(box.style.top) || 0;
      const w0 = box.offsetWidth, h0 = box.offsetHeight;
      const onMove = (ev: PointerEvent): void => {
        const dx = ev.clientX - sx, dy = ev.clientY - sy;
        if (mode === "move") { box.style.left = `${Math.max(0, x0 + dx)}px`; box.style.top = `${Math.max(0, y0 + dy)}px`; }
        else {
          const w = Math.max(8, w0 + dx), h = Math.max(8, h0 + dy);
          box.style.width = `${w}px`; box.style.height = `${h}px`;
          paintShape(box, sh, w, h); // redraw so geometry tracks the new size
        }
      };
      const onUp = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        window.removeEventListener("pointercancel", onUp);
        const x = parseFloat(box.style.left) || 0, y = parseFloat(box.style.top) || 0;
        // A plain click (no drag) must not commit or refresh, or a double-click's box is replaced
        // between its two clicks and never fires.
        if (x === x0 && y === y0 && box.offsetWidth === w0 && box.offsetHeight === h0) {
          // Not a drag but a click: a shape with a macro is a button, so run it.
          if (sh.macro && deps.runMacro) deps.runMacro(sh.macro);
          return;
        }
        rectToAnchor(sh, x, y, box.offsetWidth, box.offsetHeight);
        deps.onEdit?.(sh);
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
      window.addEventListener("pointercancel", onUp); // a gesture the browser took over ends the drag too
    };
    // Dragging from the text of a shape that is already selected selects the text instead, the
    // way clicking into a shape twice does elsewhere: the first click picks the shape up, the
    // second one gets at what it says. Otherwise a text box could never be read out of.
    const onText = (e: PointerEvent): boolean =>
      sh === selected && e.target instanceof Element && !!e.target.closest(".sheetedit-shapetext");
    box.addEventListener("pointerdown", (e) => { if (e.target !== handle && !onText(e)) start(e, "move"); });
    handle.addEventListener("pointerdown", (e) => start(e, "resize"));
  };

  const refresh = (): void => {
    hosts.clear();
    boxes.clear();
    const sheet = deps.getSheet();
    const shapes = sheet?.shapes ?? [];
    hosts.setVisible(shapes.length > 0);
    if (!shapes.length) { selected = null; return; }
    const editable = deps.editable?.() ?? false;
    const g = deps.geom();
    for (const sh of shapes) {
      const a = sh.anchor;
      let x = g.xOfCol(a.fromCol) + a.fromColOff;
      let y = g.yOfRow(a.fromRow) + a.fromRowOff;
      let w = Math.max(1, g.xOfCol(a.toCol) + a.toColOff - x);
      let h = Math.max(1, g.yOfRow(a.toRow) + a.toRowOff - y);
      // A grouped shape shares its group's anchor, and takes its place inside it by proportion.
      if (sh.within) {
        const [bw, bh] = [w, h];
        x += sh.within.x * bw;
        y += sh.within.y * bh;
        w = Math.max(1, sh.within.w * bw);
        h = Math.max(1, sh.within.h * bh);
      }
      // A SmartArt part is laid out in the diagram's own frame, at the size the diagram drew it.
      if (sh.inFrame) {
        x += sh.inFrame.x;
        y += sh.inFrame.y;
        w = Math.max(1, sh.inFrame.w);
        h = Math.max(1, sh.inFrame.h);
      }
      const box = document.createElement("div");
      box.className = "sheetedit-shapebox" + (editable && !sh.readOnly ? " editable" : "") + (sh === selected ? " selected" : "");
      box.style.left = `${x}px`;
      box.style.top = `${y}px`;
      box.style.width = `${w}px`;
      box.style.height = `${h}px`;
      paintShape(box, sh, w, h);
      // A turned shape is not where its anchor box is. Tell the handles where it ended up.
      if (sh.rotation) {
        const b = drawnBounds(sh, w, h);
        box.style.setProperty("--shape-left", `${Math.round(b.left)}px`);
        box.style.setProperty("--shape-top", `${Math.round(b.top)}px`);
        box.style.setProperty("--shape-right", `${Math.round(w - b.right)}px`);
        box.style.setProperty("--shape-bottom", `${Math.round(h - b.bottom)}px`);
      }
      if (sh.macro && deps.runMacro) {
        box.classList.add("macro");
        box.title = `${deps.macroTitle ?? ""} ${sh.macro}`.trim();
      }
      if (editable && !sh.readOnly) {
        const handle = document.createElement("div");
        handle.className = "sheetedit-shape-resize";
        box.appendChild(handle);
        attachDrag(box, handle, sh);
        // Lines have no inside to turn; their two ends already say which way they run.
        if (sh.geom !== "line") {
          const grip = document.createElement("div");
          grip.className = "sheetedit-shape-rotate";
          grip.title = deps.rotateTitle ?? "";
          box.appendChild(grip);
          attachRotate(box, grip, sh);
        }
        // No double-click handler: the properties live on the bar that appears with the
        // selection. A dialog nobody knows to open is a dialog nobody opens.
        if (deps.onDelete) {
          const del = document.createElement("button");
          del.className = "sheetedit-shape-del";
          del.type = "button";
          del.textContent = "×";
          del.title = "Delete shape";
          del.addEventListener("pointerdown", (e) => e.stopPropagation());
          del.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); deps.onDelete!(sh); });
          box.appendChild(del);
        }
      }
      if (!editable && sh.macro && deps.runMacro) {
        box.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); deps.runMacro!(sh.macro!); });
      }
      hosts.hostFor(sh.anchor.fromRow).appendChild(box);
      boxes.set(sh, box);
    }
    hosts.layout();
  };


  const onGridDown = (): void => { if (selected) select(null); };
  hosts.onPanes("scroll", () => deps.onSelect?.(selected), { passive: true });
  hosts.onPanes("pointerdown", onGridDown as (e: Event) => void);
  return {
    refresh,
    /** The shape the user has selected, if any. */
    selected: () => selected,
    /** Where that shape is on screen, taking its turn into account, or null. */
    selectedRect: () => {
      if (!selected) return null;
      const box = boxes.get(selected);
      if (!box) return null;
      const r = box.getBoundingClientRect();
      const b = drawnBounds(selected, box.offsetWidth, box.offsetHeight);
      return new DOMRect(r.left + b.left, r.top + b.top, b.right - b.left, b.bottom - b.top);
    },
    teardown() { hosts.teardown(); },
  };
}
