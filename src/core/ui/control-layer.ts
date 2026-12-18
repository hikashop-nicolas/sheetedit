import { setupOverlayHosts } from "./overlay-hosts";
import { metafileFromDataUri, metafileToPng } from "../metafile";
import { t } from "../i18n";
import type { Sheet, SheetControl } from "../model";
import type { ChartGeom } from "./chart-overlay";

// Form controls drawn over the grid and made to work. The point of a control is its linked cell:
// a checkbox writes TRUE/FALSE there, a dropdown the 1-based index of the chosen item, a spinner
// its number. Formulas read that cell, so these are inputs to the sheet, not decoration.
//
// A control can also have a macro assigned, which is what a button is for. That runs through the
// same path the macro viewer uses, after the linked cell is written, as it does in Excel. A button
// with no macro assigned stays inert with a tooltip saying so, as do labels and group boxes.

export interface ControlLayerDeps {
  wrap: HTMLElement;
  panes: () => { el: HTMLElement; header: boolean; rowHeader: boolean }[];
  getSheet: () => Sheet | undefined;
  geom: () => ChartGeom;
  /** The items a list control offers, resolved from its source range. */
  itemsFor: (control: SheetControl) => string[];
  /** The same source as rows of columns, for a list whose file gives it more than one column. */
  itemRowsFor?: (control: SheetControl) => string[][];
  /**
   * The state changed: the models are already updated and dirty set. The first is the control the
   * user touched; any others are the radios its group had to clear, which belong in the same undo
   * step rather than one of their own.
   */
  onChange: (controls: SheetControl[]) => void;
  /** After a drag: the control's anchor was updated and dirty set; the host persists it. */
  onPlace?: (control: SheetControl) => void;
  /** True when this sheet's controls can be written back, which gates the drag handles. */
  editable?: () => boolean;
  /** Text for the tooltip on a button with no macro to run. */
  inertTitle: string;
  /** Tooltip for an ActiveX control whose state is shown but cannot be changed here. */
  activeXTitle: string;
  /** Run a control's assigned macro. Absent when the workbook carries no macros at all. */
  runMacro?: (name: string) => void;
  /** Tooltip prefix for a control that does have a macro. */
  macroTitle: string;
  /** Double-clicked a control whose text is its own (a button, a label, a checkbox): the host
      offers to change the caption. Absent where captions cannot be written back. */
  onEditCaption?: (control: SheetControl) => void;
  /** Whether THIS control's caption can be written; the affordance is offered only where it can. */
  canEditCaption?: (control: SheetControl) => boolean;
  /** Tooltip for the caption edit, shown on a control that offers one. */
  editCaptionTitle?: string;
  /** A control INSIDE a container changed: the host writes it into the container's storage.
      Absent where containers cannot be written back, which leaves the children inert. */
  onContainerChild?: (control: SheetControl, siteIndex: number, value: string) => void;
}

/** Controls whose caption is theirs to state, so changing it means rewriting the control. */
const CAPTION_KINDS = new Set(["button", "label", "checkbox", "radio", "groupBox"]);

/** The rectangle a control occupies, in cells. Absent for a control the file never placed. */
const rectOf = (c: SheetControl): { r1: number; c1: number; r2: number; c2: number } | undefined => {
  const a = c.anchor;
  return a ? { r1: a.fromRow, c1: a.fromCol, r2: a.toRow, c2: a.toCol } : undefined;
};

/** Whether `inner`'s top-left sits inside `outer`, which is how Excel decides group membership. */
function inside(outer: SheetControl, inner: SheetControl): boolean {
  const o = rectOf(outer), i = rectOf(inner);
  if (!o || !i) return false;
  return i.r1 >= o.r1 && i.r1 <= o.r2 && i.c1 >= o.c1 && i.c1 <= o.c2;
}

/**
 * The radios a newly checked one has to turn off: the other checked radios of its group. A group is
 * the group box drawn around them, and every radio outside all of them shares one group, which is
 * how Excel decides it too.
 */
export function radioPeersToClear(controls: SheetControl[], ctl: SheetControl): SheetControl[] {
  const groupOf = (c: SheetControl): SheetControl | undefined =>
    controls.find((g) => g.kind === "groupBox" && inside(g, c));
  const box = groupOf(ctl);
  return controls.filter((other) => other !== ctl && other.kind === "radio" && other.checked && groupOf(other) === box);
}

export function setupControlLayer(deps: ControlLayerDeps): { refresh(): void; teardown(): void } {
  /** Turn off every other radio in the control's group, and report which ones changed. */
  const clearGroup = (ctl: SheetControl): SheetControl[] => {
    const cleared = radioPeersToClear(deps.getSheet()?.controls ?? [], ctl);
    for (const other of cleared) other.checked = false;
    return cleared;
  };

  const hosts = setupOverlayHosts({
    wrap: deps.wrap,
    panes: deps.panes,
    geom: () => { const g = deps.geom(); return { rnW: g.rnW, headerH: g.headerH, yOfRow: g.yOfRow }; },
    className: "sheetedit-ctrllayer",
    innerClassName: "sheetedit-ctrllayer-inner",
  });

  /** The control's body, by kind. Returns null for a kind with nothing to draw. */
  /**
   * An ActiveX control's state lives in a persisted binary sheetedit reads but does not write, so
   * everything except a button is shown and left alone: a control that took an edit and then lost
   * it on save would be worse than one that plainly does not take edits.
   */
  const readOnlyActiveX = (ctl: SheetControl): boolean =>
    !!ctl.activeX && ctl.kind !== "button" && !ctl.linkedCell
    // Writable once its persisted value was understood well enough to put back.
    && !(ctl.activeXBinPath && ctl.activeXValue !== undefined);

  /** Put the file's own look on a control: its colours, its font, and whether it is live. */
  const paintVisuals = (el: HTMLElement, ctl: SheetControl): void => {
    const v = ctl.visuals;
    if (!v) return;
    if (v.color) el.style.color = v.color;
    if (v.background) el.style.background = v.background;
    if (v.borderColor) { el.style.borderColor = v.borderColor; el.style.borderStyle = "solid"; }
    const f = v.font;
    // Quote the family and keep a generic behind it: a font the file names may not be installed,
    // and the browser's default serif is a worse answer than the page's own sans.
    if (f?.name) el.style.fontFamily = `"${f.name.replace(/"/g, "")}", sans-serif`;
    if (f?.sizePt) el.style.fontSize = `${f.sizePt}pt`;
    if (f?.bold) el.style.fontWeight = "700";
    if (f?.italic) el.style.fontStyle = "italic";
    const deco = `${f?.underline ? "underline " : ""}${f?.strike ? "line-through" : ""}`.trim();
    if (deco) el.style.textDecoration = deco;
    if (f?.align) el.style.textAlign = f.align;
    if (v.cursor) el.style.cursor = v.cursor;
    // The Accelerator is the key that reaches the control, which is what accesskey is for.
    if (v.accelerator) el.accessKey = v.accelerator;
    // Enabled is the control's own; a disabled one must look and behave disabled.
    if (v.enabled === false) {
      el.classList.add("disabled");
      for (const input of [el, ...Array.from(el.querySelectorAll("input,select,button,textarea"))])
        if ("disabled" in input) (input as HTMLInputElement).disabled = true;
    }
  };

  /**
   * Draw a container control and what it holds.
   *
   * The children are shown as they are recorded, not driven: a container's state lives in the
   * storage this reads and does not write, so a child that took an edit and then lost it on save
   * would be worse than one that plainly does not take edits. The same rule the leaf controls
   * follow when their part is one the writer will not vouch for.
   */
  const buildContainer = (ctl: SheetControl, box: NonNullable<SheetControl["container"]>): HTMLElement => {
    const wrap = document.createElement("div");
    wrap.className = `sheetedit-ctrl-container kind-${box.kind}`;
    if (!deps.onContainerChild) wrap.title = deps.activeXTitle;
    const legend = document.createElement("div");
    legend.className = "sheetedit-ctrl-legend";
    legend.textContent = ctl.label ?? ctl.name;
    wrap.appendChild(legend);
    // The tabs, with the one the FILE says is selected drawn as such: a TabStrip records it as
    // ListIndex, and defaulting to the first would show a different tab than the file does.
    if (box.pages?.length) {
      const chosen = box.selected ?? 0;
      const tabs = document.createElement("div");
      tabs.className = "sheetedit-ctrl-tabs";
      box.pages.forEach((pg, i) => {
        const tab = document.createElement("span");
        tab.className = i === chosen ? "sheetedit-ctrl-tab chosen" : "sheetedit-ctrl-tab";
        tab.textContent = pg.caption || pg.name;
        tabs.appendChild(tab);
      });
      wrap.appendChild(tabs);
    }
    const inner = document.createElement("div");
    inner.className = "sheetedit-ctrl-inner";
    for (const child of box.children) {
      const el = document.createElement("div");
      el.className = `sheetedit-ctrl-child kind-${child.kind}`;
      if (child.tooltip) el.title = child.tooltip;
      // Position is in HIMETRIC inside the container, so it only means anything against its size.
      if (child.position && box.size?.cx && box.size?.cy) {
        el.style.position = "absolute";
        el.style.left = `${Math.max(0, Math.min(100, (child.position.left / box.size.cx) * 100))}%`;
        el.style.top = `${Math.max(0, Math.min(100, (child.position.top / box.size.cy) * 100))}%`;
      }
      const text = child.label ?? child.name ?? "";
      if (child.kind === "checkbox" || child.kind === "radio") {
        const mark = document.createElement("input");
        mark.type = child.kind === "radio" ? "radio" : "checkbox";
        mark.checked = !!child.checked;
        // The option buttons in one container are one group, which is how Excel groups them: the
        // frame IS the group. A shared name makes the browser treat them as one.
        if (child.kind === "radio") mark.name = `sheetedit-ctrlgroup-${ctl.name}`;
        // Live only where the host can write it back; otherwise shown as recorded and left alone.
        mark.disabled = !deps.onContainerChild;
        mark.addEventListener("change", () => {
          child.checked = mark.checked;
          child.value = mark.checked ? "1" : "0";
          deps.onContainerChild?.(ctl, child.siteIndex, child.value);
          // Choosing one option button clears the rest of its group, and each of those is its own
          // write: the state lives per control in the storage, not as one "which is selected".
          if (child.kind === "radio" && mark.checked) {
            for (const other of box.children) {
              if (other === child || other.kind !== "radio" || !other.checked) continue;
              other.checked = false;
              other.value = "0";
              deps.onContainerChild?.(ctl, other.siteIndex, "0");
            }
          }
        });
        el.append(mark, document.createTextNode(text));
      } else if (child.kind === "button" || child.kind === "toggle") {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-ctrl-button";
        b.disabled = true;
        b.textContent = text;
        el.appendChild(b);
      } else if (child.kind === "textbox" || child.kind === "dropdown" || child.kind === "list") {
        const f = document.createElement("input");
        f.className = "sheetedit-ctrl-text";
        f.readOnly = !deps.onContainerChild;
        f.value = child.value ?? "";
        f.addEventListener("change", () => {
          child.value = f.value;
          deps.onContainerChild?.(ctl, child.siteIndex, f.value);
        });
        el.appendChild(f);
      } else {
        el.textContent = text;
      }
      inner.appendChild(el);
    }
    wrap.appendChild(inner);
    return wrap;
  };

  const build = (ctl: SheetControl): HTMLElement => {
    // Excel runs a control's macro after its linked cell is written, so a macro that reads that
    // cell sees the new state. Same order here.
    const fire = (): void => { if (ctl.macro && deps.runMacro) deps.runMacro(ctl.macro); };
    const commit = (also: SheetControl[] = []): void => {
      ctl.dirty = true;
      for (const o of also) o.dirty = true;
      deps.onChange([ctl, ...also]);
      fire();
    };
    // A vendor ActiveX control: its snapshot if the file has one, else a frame naming it.
    if (ctl.foreign) {
      const ph = document.createElement("div");
      ph.className = "sheetedit-ctrl-foreign";
      const label = t("activeXForeign", { name: ctl.name, clsid: ctl.foreign.clsid });
      ph.title = label;
      ph.setAttribute("role", "img");
      ph.setAttribute("aria-label", label);
      if (ctl.foreign.picture) {
        const img = document.createElement("img");
        img.alt = "";
        const meta = metafileFromDataUri(ctl.foreign.picture);
        if (!meta) img.src = ctl.foreign.picture;
        else void metafileToPng(meta.bytes, meta.kind).then((png) => { if (png) img.src = png; });
        ph.appendChild(img);
      }
      const name = document.createElement("span");
      name.textContent = ctl.name;
      ph.appendChild(name);
      return ph;
    }
    switch (ctl.kind) {
      case "checkbox":
      case "radio": {
        const label = document.createElement("label");
        label.className = "sheetedit-ctrl-check";
        const input = document.createElement("input");
        input.type = ctl.kind === "radio" ? "radio" : "checkbox";
        input.checked = !!ctl.checked;
        if (readOnlyActiveX(ctl)) { input.disabled = true; label.title = deps.activeXTitle; }
        input.addEventListener("change", () => {
          ctl.checked = input.checked;
          // An ActiveX checkbox persists "1" or "0" as text, which is what goes back in its part.
          if (ctl.activeX) ctl.activeXValue = input.checked ? "1" : "0";
          // One radio on means the rest of its group off, which is the only thing that makes a
          // radio a radio. Its group is the group box drawn around it, or the sheet when none is.
          const cleared = ctl.kind === "radio" && input.checked ? clearGroup(ctl) : [];
          commit(cleared);
        });
        const span = document.createElement("span");
        span.textContent = ctl.label ?? ctl.name;
        label.append(input, span);
        return label;
      }
      case "dropdown":
      case "list": {
        // A multi-column list is a GRID in Excel, and a <select> cannot be one. The columns come
        // from the source range, which is where the items come from anyway, and their widths from
        // the file's rgColumnInfo. A column the file gives no width for is the application's own
        // choice, so it shares out what the stated ones leave.
        const columns = ctl.visuals?.columnCount ?? 1;
        const widths = ctl.visuals?.columnWidths;
        const template = Array.from({ length: columns }, (_, i) => {
          const w = widths?.[i];
          return w !== undefined && w > 0 ? `${w}px` : "1fr";
        }).join(" ");
        if (columns > 1 && deps.itemRowsFor && ctl.activeX) {
          const rows = deps.itemRowsFor(ctl).filter((r) => r.some((cell) => cell !== ""));
          const grid = document.createElement("div");
          grid.className = "sheetedit-ctrl-grid";
          grid.setAttribute("role", "listbox");
          // BoundColumn is 1-based and names the column whose value the control reports; 0 means
          // the row number, which is what Excel does when no column is bound.
          const bound = ctl.visuals?.boundColumn ?? 1;
          const valueOf = (row: string[], i: number): string => (bound === 0 ? String(i + 1) : row[bound - 1] ?? "");
          rows.forEach((row, i) => {
            const line = document.createElement("div");
            line.className = "sheetedit-ctrl-gridrow";
            line.setAttribute("role", "option");
            line.style.gridTemplateColumns = template;
            for (let c = 0; c < columns; c++) {
              const cell = document.createElement("span");
              cell.textContent = row[c] ?? "";
              line.appendChild(cell);
            }
            const mine = valueOf(row, i);
            const select = (): void => {
              ctl.activeXValue = mine;
              for (const other of Array.from(grid.children)) other.classList.remove("chosen");
              line.classList.add("chosen");
              line.setAttribute("aria-selected", "true");
              commit();
            };
            if (mine === ctl.activeXValue) { line.classList.add("chosen"); line.setAttribute("aria-selected", "true"); }
            line.addEventListener("click", select);
            grid.appendChild(line);
          });
          return grid;
        }
        const select = document.createElement("select");
        select.className = "sheetedit-ctrl-select";
        // A list control's linked cell holds the 1-based index, so index 0 means "nothing chosen".
        if (ctl.kind === "dropdown") {
          const blank = document.createElement("option");
          blank.value = "0";
          blank.textContent = "";
          select.appendChild(blank);
        }
        // An ActiveX combo lists from a range sheetedit does not read, so its persisted value is
        // shown rather than an empty list that would look like the file had lost it.
        if (readOnlyActiveX(ctl) && ctl.activeXValue) {
          // No linked cell and no item source: the persisted value is all there is to show.
          const only = document.createElement("option");
          only.textContent = ctl.activeXValue;
          select.appendChild(only);
          select.disabled = true;
          select.title = deps.activeXTitle;
          return select;
        }
        deps.itemsFor(ctl).forEach((text, i) => {
          const opt = document.createElement("option");
          opt.value = ctl.activeX ? text : String(i + 1);
          opt.textContent = text;
          select.appendChild(opt);
        });
        // ListRows is how many the file asks to show; a list box always shows more than one.
        const rows = ctl.visuals?.listRows;
        if (ctl.kind === "list") select.size = Math.max(2, Math.min(rows ?? 8, select.options.length));
        if (ctl.visuals?.multiSelect) select.multiple = true;
        if (ctl.activeX) {
          // Its options are values, not positions: the file records which TEXT is chosen.
          select.value = ctl.activeXValue ?? "";
          select.addEventListener("change", () => { ctl.activeXValue = select.value; commit(); });
          return select;
        }
        select.value = String(ctl.selected ?? 0);
        select.addEventListener("change", () => { ctl.selected = Number(select.value) || 0; commit(); });
        return select;
      }
      case "spin":
      case "scroll": {
        const input = document.createElement("input");
        input.type = ctl.kind === "scroll" ? "range" : "number";
        input.className = "sheetedit-ctrl-num";
        input.min = String(ctl.min ?? 0);
        input.max = String(ctl.max ?? 100);
        input.step = String(ctl.inc || 1);
        input.value = String(ctl.value ?? ctl.min ?? 0);
        if (readOnlyActiveX(ctl)) { input.disabled = true; input.title = deps.activeXTitle; }
        input.addEventListener("change", () => { ctl.value = Number(input.value) || 0; commit(); });
        return input;
      }
      case "textbox": {
        // A text box is an editor, so it gets one: a textarea when the file says MultiLine, and a
        // password box when it names a PasswordChar. Its text is the control's persisted value.
        const v = ctl.visuals;
        const el = v?.multiLine ? document.createElement("textarea") : document.createElement("input");
        el.className = "sheetedit-ctrl-text";
        el.value = ctl.activeXValue ?? "";
        if (el instanceof HTMLInputElement) el.type = v?.passwordChar ? "password" : "text";
        if (v?.maxLength) el.maxLength = v.maxLength;
        if (v?.enabled === false) el.disabled = true;
        else if (v?.locked) el.readOnly = true;
        if (readOnlyActiveX(ctl)) { el.readOnly = true; el.title = deps.activeXTitle; }
        el.addEventListener("change", () => { ctl.activeXValue = el.value; commit(); });
        return el;
      }
      case "toggle": {
        // A toggle button is a checkbox that looks like a button, which is what aria-pressed says.
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-ctrl-button sheetedit-ctrl-toggle";
        b.textContent = ctl.label ?? ctl.name;
        const paint = (): void => {
          b.setAttribute("aria-pressed", ctl.checked ? "true" : "false");
          b.classList.toggle("pressed", !!ctl.checked);
        };
        paint();
        if (ctl.visuals?.enabled === false) b.disabled = true;
        b.addEventListener("click", () => {
          ctl.checked = !ctl.checked;
          ctl.activeXValue = ctl.checked ? "1" : "0";
          paint();
          commit();
        });
        return b;
      }
      case "image": {
        // The picture is embedded in the control's own binary; a format a page cannot decode (a
        // metafile) leaves the frame empty rather than showing something invented.
        const src = ctl.visuals?.picture;
        if (!src) {
          const empty = document.createElement("span");
          empty.className = "sheetedit-ctrl-label";
          empty.textContent = ctl.label ?? ctl.name;
          return empty;
        }
        const img = document.createElement("img");
        img.className = "sheetedit-ctrl-image";
        img.alt = ctl.label ?? ctl.name;
        // A metafile picture is replayed onto a canvas first, the same as a sheet image.
        const meta = metafileFromDataUri(src);
        if (!meta) img.src = src;
        else void metafileToPng(meta.bytes, meta.kind).then((png) => { if (png) img.src = png; });
        return img;
      }
      case "button": {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "sheetedit-ctrl-button";
        b.textContent = ctl.label ?? ctl.name;
        // A button's only job is running its macro. With none assigned there is nothing to do, so
        // say so rather than presenting a control that looks live and silently does nothing.
        if (ctl.macro && deps.runMacro) {
          b.title = `${deps.macroTitle} ${ctl.macro}`;
          b.addEventListener("click", fire);
        } else {
          b.disabled = true;
          b.title = deps.inertTitle;
        }
        return b;
      }
      default: {
        // A container (Frame / MultiPage / TabStrip) is a captioned box holding other controls.
        // Its children have no anchor of their own, only a position INSIDE it, so they are placed
        // as a fraction of the box rather than through the grid's geometry.
        if (ctl.container) return buildContainer(ctl, ctl.container);
        const span = document.createElement("span");
        span.className = ctl.kind === "groupBox" ? "sheetedit-ctrl-group" : "sheetedit-ctrl-label";
        span.textContent = ctl.label ?? ctl.name;
        return span;
      }
    }
  };

  /**
   * Move / resize a control by dragging. The body keeps its own clicks, so the grip strip down the
   * left edge is what moves it and the corner handle is what resizes it; a control whose whole
   * face were draggable could not be ticked.
   */
  const attachDrag = (box: HTMLElement, grip: HTMLElement, handle: HTMLElement, ctl: SheetControl): void => {
    const start = (e: PointerEvent, mode: "move" | "resize"): void => {
      e.preventDefault();
      e.stopPropagation();
      const sx = e.clientX, sy = e.clientY;
      const x0 = parseFloat(box.style.left) || 0, y0 = parseFloat(box.style.top) || 0;
      const w0 = box.offsetWidth, h0 = box.offsetHeight;
      const onMove = (ev: PointerEvent): void => {
        const dx = ev.clientX - sx, dy = ev.clientY - sy;
        if (mode === "move") { box.style.left = `${Math.max(0, x0 + dx)}px`; box.style.top = `${Math.max(0, y0 + dy)}px`; }
        else { box.style.width = `${Math.max(24, w0 + dx)}px`; box.style.height = `${Math.max(16, h0 + dy)}px`; }
      };
      const onUp = (): void => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        const x = parseFloat(box.style.left) || 0, y = parseFloat(box.style.top) || 0;
        if (x === x0 && y === y0 && box.offsetWidth === w0 && box.offsetHeight === h0) return; // a click, not a drag
        const g = deps.geom();
        const at = (px: number, cell: (p: number) => number, of: (i: number) => number): [number, number] => {
          const i = Math.max(1, cell(px));
          return [i, Math.max(0, Math.round(px - of(i)))];
        };
        const [fc, fco] = at(x, g.colAt, g.xOfCol);
        const [fr, fro] = at(y, g.rowAt, g.yOfRow);
        const [tc, tco] = at(x + box.offsetWidth, g.colAt, g.xOfCol);
        const [tr, tro] = at(y + box.offsetHeight, g.rowAt, g.yOfRow);
        ctl.anchor = { fromCol: fc, fromRow: fr, fromColOff: fco, fromRowOff: fro, toCol: tc, toRow: tr, toColOff: tco, toRowOff: tro };
        ctl.dirty = true;
        deps.onPlace?.(ctl);
      };
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
    };
    grip.addEventListener("pointerdown", (e) => start(e, "move"));
    handle.addEventListener("pointerdown", (e) => start(e, "resize"));
  };

  const refresh = (): void => {
    hosts.clear();
    const sheet = deps.getSheet();
    const controls = sheet?.controls ?? [];
    hosts.setVisible(controls.length > 0);
    if (!controls.length) return;
    const g = deps.geom();
    for (const ctl of controls) {
      const a = ctl.anchor;
      const x = a ? g.xOfCol(a.fromCol) + a.fromColOff : 20;
      const y = a ? g.yOfRow(a.fromRow) + a.fromRowOff : 20;
      const w = a ? Math.max(24, g.xOfCol(a.toCol) + a.toColOff - x) : 120;
      const h = a ? Math.max(18, g.yOfRow(a.toRow) + a.toRowOff - y) : 22;
      const box = document.createElement("div");
      box.className = `sheetedit-ctrlbox kind-${ctl.kind}`;
      box.dataset.control = ctl.name;
      Object.assign(box.style, { left: `${x}px`, top: `${y}px`, width: `${w}px`, height: `${h}px` });
      if (ctl.linkedCell) box.title = `${ctl.label ?? ctl.name} -> ${ctl.linkedCell.replace(/\$/g, "")}`;
      const el = build(ctl);
      paintVisuals(el, ctl);
      box.appendChild(el);
      // Double-click to name it, the way a shape is edited. An ActiveX control keeps its caption
      // in its own binary, so this is a real rewrite rather than a label on the model.
      if (deps.onEditCaption && CAPTION_KINDS.has(ctl.kind) && deps.canEditCaption?.(ctl) !== false) {
        box.classList.add("captioned");
        if (deps.editCaptionTitle && !box.title) box.title = deps.editCaptionTitle;
        box.addEventListener("dblclick", (e) => {
          e.preventDefault();
          e.stopPropagation();
          deps.onEditCaption!(ctl);
        });
      }
      if (deps.editable?.()) {
        box.classList.add("editable");
        const grip = document.createElement("div");
        grip.className = "sheetedit-ctrl-grip";
        const handle = document.createElement("div");
        handle.className = "sheetedit-ctrl-resize";
        box.append(grip, handle);
        attachDrag(box, grip, handle, ctl);
      }
      hosts.hostFor(a?.fromRow ?? 1, a?.fromCol).appendChild(box);
    }
    hosts.layout();
  };

  return { refresh, teardown: hosts.teardown };
}
