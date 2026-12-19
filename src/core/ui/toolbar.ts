import { localeCode, t } from "../i18n";
import { numFmtPresets } from "../dates";
import type { CellStyle, StyleChange } from "../model";
import type { FontOptions } from "../fonts";
import { createFontMenu, type FontMenu } from "./font-menu";
import { anchorRect, placePopup, scrollToChecked, type Box } from "./place";

// The style toolbar, split out of the editor. The styling controls form one
// collapsible cluster (richdoc's toolbar pattern): inline while there is room,
// folded into a single "Aa" dropdown when the toolbar runs out of width.

export const tbBtn = (label: string, title: string, onClick: () => void): HTMLButtonElement => {
  const b = document.createElement("button");
  b.type = "button";
  b.className = "sheetedit-btn";
  b.textContent = label;
  b.title = title;
  b.setAttribute("aria-label", title);
  b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the edited cell's focus + text selection
  b.addEventListener("click", onClick);
  return b;
};
export const tbIcon = (svg: string, title: string, onClick: () => void): HTMLButtonElement => {
  const b = document.createElement("button");
  b.type = "button";
  b.className = "sheetedit-btn";
  b.innerHTML = svg;
  b.title = title;
  b.setAttribute("aria-label", title);
  b.addEventListener("click", onClick);
  return b;
};

export const ICON = {
  find: `<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true"><circle cx="7" cy="7" r="4.2"/><path d="m10.2 10.2 3.3 3.3"/></svg>`,
  undo: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3 3 6l3 3"/><path d="M3 6h6a4 4 0 0 1 0 8H7"/></svg>`,
  redo: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="m10 3 3 3-3 3"/><path d="M13 6H7a4 4 0 0 0 0 8h2"/></svg>`,
  left: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M2 4h12M2 8h7M2 12h10"/></svg>`,
  center: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M2 4h12M4.5 8h7M3 12h10"/></svg>`,
  right: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M2 4h12M7 8h7M4 12h10"/></svg>`,
  borders: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="2" y="2" width="12" height="12"/><path d="M8 2v12M2 8h12"/></svg>`,
  merge: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><rect x="1.5" y="4" width="13" height="8"/><path d="M5 6 7.5 8 5 10M11 6 8.5 8 11 10"/></svg>`,
  valignTop: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M2 2.5h12M8 6v8M5.5 8.5 8 6l2.5 2.5"/></svg>`,
  valignMiddle: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M2 8h12M8 1.5v4M6 3.5 8 5.5l2-2M8 14.5v-4M6 12.5l2 2 2-2"/></svg>`,
  valignBottom: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M2 13.5h12M8 2v8M5.5 7.5 8 10l2.5-2.5"/></svg>`,
  wrap: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4h12M2 8h8.5a2.25 2.25 0 0 1 0 4.5H8"/><path d="m9.5 10.5-2 2 2 2"/><path d="M2 12h3"/></svg>`,
};

export interface ToolbarHandle {
  relayout(): void;
  teardown(): void;
  /** Place trailing (authoring) controls the editor adds; they fold into a "⋯" menu when tight. */
  setTrailing(elements: HTMLElement[]): void;
  /** Reflect the active cell's style as pressed states on the toggle buttons (bold, align, ...). */
  syncActive(): void;
  /** The colours the toolbar's two swatches are currently showing. */
  colours(): { text: string; fill: string };
  /** The font picker (null without a style model). */
  fontMenu: FontMenu | null;
}

export function buildToolbar(ctx: {
  toolbar: HTMLElement;
  wrap: HTMLElement;
  /** xlsx/ods: the style model is known, so the styling cluster is shown. */
  styled: boolean;
  /** csv mode: shown as a "Convert to XLSX" button; null hides it. */
  convert?: (() => void) | null;
  findReplace(): void;
  onUndo(): void;
  onRedo(): void;
  applyStyle(change: StyleChange): void;
  applyNumFmt(fmt: string | number | undefined, currency?: string): void;
  curStyle(): CellStyle | undefined;
  openBorderPopover(anchor: HTMLElement): void;
  toggleMerge(): void;
  /** Open the furigana (phonetic reading) editor for the active cell, anchored at `btn`. */
  editFurigana(btn: HTMLElement): void;
  /** A toolbar menu opened or closed. The host uses it to keep the cell float bar out of the way:
      it offers the same controls, and two stacks of buttons over each other is just noise. */
  onMenuToggle?(open: boolean): void;
  /** Fonts the workbook names, for the picker's "In this document" group. */
  docFonts?: readonly string[];
  /** The workbook's Normal font: what an unstyled cell shows. */
  defaultFont?: string;
  fontOptions?: FontOptions;
  /** Keep the cell editor's text selection across a font dialog. */
  captureSel?(): void;
  restoreSel?(): void;
  notify?(text: string): void;
}): ToolbarHandle {
  const { toolbar, wrap } = ctx;
  toolbar.innerHTML = "";
  const sep = () => {
    const d = document.createElement("div");
    d.className = "sheetedit-tb-sep";
    return d;
  };
  // The two colour swatches, kept to hand: a new shape is drawn in the colours the toolbar is
  // currently showing, which is what picking a colour and then a shape looks like it should do.
  let textColour = "#000000", fillColour = "#ffff00";
  const colorInput = (title: string, def: string, apply: (v: string) => void, keep?: (v: string) => void) => {
    const i = document.createElement("input");
    i.type = "color";
    i.title = title;
    i.setAttribute("aria-label", title);
    i.className = "sheetedit-color";
    i.value = def;
    i.addEventListener("change", () => { keep?.(i.value); apply(i.value); });
    return i;
  };
  const undoBtn = tbIcon(ICON.undo, t("undo"), ctx.onUndo);
  const redoBtn = tbIcon(ICON.redo, t("redo"), ctx.onRedo);
  // Keep the grid's focus (and pending selection) when clicking undo/redo.
  undoBtn.addEventListener("mousedown", (e) => e.preventDefault());
  redoBtn.addEventListener("mousedown", (e) => e.preventDefault());
  toolbar.append(
    undoBtn,
    redoBtn,
    // No "+ row" / "+ column" buttons: the grid grows on its own when the scroll reaches its edge.
    // Find is in the bottom bar.
  );
  if (ctx.convert) toolbar.append(sep(), tbBtn(t("convertXlsx"), t("convertXlsxTitle"), ctx.convert));
  // Ends the menus' document listeners in teardown(): they hold the toolbar, and through it the grid.
  const outside = new AbortController();
  if (!ctx.styled) return { relayout: () => undefined, teardown: () => undefined, setTrailing: () => undefined, syncActive: () => undefined, colours: () => ({ text: "#000000", fill: "#ffff00" }), fontMenu: null };

  const bold = tbBtn("B", t("bold"), () => ctx.applyStyle({ bold: !ctx.curStyle()?.bold }));
  bold.style.fontWeight = "700";
  const italic = tbBtn("I", t("italic"), () => ctx.applyStyle({ italic: !ctx.curStyle()?.italic }));
  italic.style.fontStyle = "italic";
  const underline = tbBtn("U", t("underline"), () => ctx.applyStyle({ underline: !ctx.curStyle()?.underline }));
  underline.style.textDecoration = "underline";
  const strike = tbBtn("S", t("strikethrough"), () => ctx.applyStyle({ strike: !ctx.curStyle()?.strike }));
  strike.style.textDecoration = "line-through";
  const borderBtn = tbIcon(ICON.borders, t("borders"), () => ctx.openBorderPopover(borderBtn));
  // Furigana editor: a compact "ふ" button (the feature is inherently Japanese; the title explains).
  const furiBtn = tbBtn("ふ", t("furiganaTitle"), () => ctx.editFurigana(furiBtn));

  // Every dropdown in the toolbar is one of these: a button and a menu of our own. The font and
  // size pickers used to be native <select>s, whose list the browser draws in its own layer - so
  // they looked nothing like the rest and were the only two that never collided with anything.
  const menus: HTMLElement[] = [];
  const anchors = new Map<HTMLElement, Box>();
  const placeMenu = (menuEl: HTMLElement, anchor: Box): void => {
    anchors.set(menuEl, anchor);
    placePopup(menuEl, anchor, { container: wrap, floor: wrap, marginRight: 4 });
  };
  // The keyboard coming up or going away resizes the visual viewport: refit what is open.
  const refit = (): void => {
    for (const m of menus) {
      const a = anchors.get(m);
      if (!m.hidden && a) placeMenu(m, a);
    }
  };
  window.visualViewport?.addEventListener("resize", refit);
  /** Wire a button to its menu: position under the button, toggle, and tell the host it is open. */
  const bindMenu = (btn: HTMLElement, menuEl: HTMLElement): void => {
    menus.push(menuEl);
    btn.addEventListener("mousedown", (e) => e.preventDefault());
    btn.addEventListener("click", () => {
      const open = menuEl.hidden;
      // Measured before the other menus close: a button inside the folded "Aa" menu is 0x0 after.
      const handed = btn as HTMLElement & { openAt?: DOMRect };
      let anchor = open ? anchorRect(btn, handed.openAt) : null;
      handed.openAt = undefined;
      const parent = menus.find((m) => m !== menuEl && !m.hidden && m.contains(btn));
      if (anchor && parent) {
        // Take the closing menu's place, under its own button.
        const top = parent.getBoundingClientRect().top - 2;
        anchor = { left: anchor.left, right: anchor.right, top, bottom: top };
      }
      for (const m of menus) if (m !== menuEl) m.hidden = true;
      if (open) {
        menuEl.style.top = "0px";
        menuEl.style.left = "0px"; // measured at the left edge, where it has the whole width to wrap in
      }
      menuEl.hidden = !open;
      if (open) {
        // Then under its button, inside what the screen shows (a wide menu wraps its rows, see the CSS).
        placeMenu(menuEl, anchor ?? toolbar.getBoundingClientRect());
        scrollToChecked(menuEl);
      }
      ctx.onMenuToggle?.(menus.some((m) => !m.hidden));
    });
    document.addEventListener("click", (e) => {
      if (menuEl.hidden || menuEl.contains(e.target as Node) || btn.contains(e.target as Node)) return;
      menuEl.hidden = true;
      ctx.onMenuToggle?.(menus.some((m) => !m.hidden));
    }, { signal: outside.signal });
  };
  const closeMenus = (): void => {
    for (const m of menus) m.hidden = true;
    ctx.onMenuToggle?.(false);
  };

  const picker = (title: string, placeholder: string, options: [string, string][], apply: (v: string) => void) => {
    const btn = tbBtn(`${placeholder} ▾`, title, () => {});
    const menuEl = document.createElement("div");
    menuEl.className = "sheetedit-tb-groupmenu sheetedit-tb-listmenu";
    menuEl.hidden = true;
    menuEl.setAttribute("role", "menu");
    for (const [v, label] of options) {
      const item = document.createElement("button");
      item.type = "button";
      item.className = "sheetedit-btn sheetedit-more-item";
      item.setAttribute("role", "menuitem");
      item.textContent = label;
      item.addEventListener("mousedown", (e) => e.preventDefault());
      item.addEventListener("click", () => { closeMenus(); apply(v); });
      menuEl.appendChild(item);
    }
    wrap.append(menuEl);
    bindMenu(btn, menuEl);
    return btn;
  };
  // Font family: fontshelf decides what is offered (drawable, the workbook's own, added ones).
  const famSel = tbBtn("Aa ▾", t("fontFamily"), () => {});
  const fontMenu = createFontMenu({
    wrap,
    button: famSel,
    docFonts: ctx.docFonts ?? [],
    fontOptions: ctx.fontOptions,
    current: () => ctx.curStyle()?.fontFamily ?? ctx.defaultFont,
    apply: (family) => ctx.applyStyle({ fontFamily: family }),
    bindMenu,
    closeMenus,
    captureSel: ctx.captureSel,
    restoreSel: ctx.restoreSel,
    notify: ctx.notify,
  });
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];
  const sizeSel = picker(t("fontSize"), "pt", SIZES.map((n) => [String(n), String(n)]), (v) => ctx.applyStyle({ fontSize: Number(v) }));

  // Number-format picker: a button opening a preset menu (General, number,
  // percent, currency, date, time), shapes localized via numFmtPresets.
  const fmtBtn = tbBtn("123 ▾", t("numFormat"), () => {});
  const fmtMenu = document.createElement("div");
  fmtMenu.className = "sheetedit-tb-groupmenu sheetedit-fmtmenu";
  fmtMenu.hidden = true;
  for (const preset of numFmtPresets(localeCode())) {
    const item = document.createElement("button");
    item.type = "button";
    item.className = "sheetedit-btn";
    item.textContent = t(preset.key);
    item.addEventListener("mousedown", (e) => e.preventDefault());
    item.addEventListener("click", () => {
      closeMenus();
      ctx.applyNumFmt(preset.fmt, preset.currency);
    });
    fmtMenu.appendChild(item);
  }
  wrap.append(fmtMenu);
  bindMenu(fmtBtn, fmtMenu);

  const alignL = tbIcon(ICON.left, t("alignLeft"), () => ctx.applyStyle({ align: "left" }));
  const alignC = tbIcon(ICON.center, t("alignCentre"), () => ctx.applyStyle({ align: "center" }));
  const alignR = tbIcon(ICON.right, t("alignRight"), () => ctx.applyStyle({ align: "right" }));
  const valignT = tbIcon(ICON.valignTop, t("valignTop"), () => ctx.applyStyle({ valign: "top" }));
  const valignM = tbIcon(ICON.valignMiddle, t("valignMiddle"), () => ctx.applyStyle({ valign: "middle" }));
  const valignB = tbIcon(ICON.valignBottom, t("valignBottom"), () => ctx.applyStyle({ valign: "bottom" }));
  const wrapBtn = tbIcon(ICON.wrap, t("wrapText"), () => ctx.applyStyle({ wrap: !ctx.curStyle()?.wrap }));

  const styleControls: HTMLElement[] = [
    fmtBtn,
    famSel,
    sizeSel,
    sep(),
    bold,
    italic,
    underline,
    strike,
    colorInput(t("textColour"), textColour, (v) => ctx.applyStyle({ color: v }), (v) => { textColour = v; }),
    colorInput(t("fillColour"), fillColour, (v) => ctx.applyStyle({ bg: v }), (v) => { fillColour = v; }),
    sep(),
    alignL, alignC, alignR,
    valignT, valignM, valignB,
    wrapBtn,
    sep(),
    borderBtn,
    tbIcon(ICON.merge, t("merge"), ctx.toggleMerge),
    furiBtn,
  ];

  // Reflect the active cell's style as pressed toggle buttons. A stateless button (fmt/font pickers)
  // reads nothing back; only the on/off + mutually-exclusive controls surface a current value.
  const setPressed = (btn: HTMLElement, on: boolean) => { btn.classList.toggle("is-active", on); btn.setAttribute("aria-pressed", on ? "true" : "false"); };
  const syncActive = () => {
    const st = ctx.curStyle();
    setPressed(bold, !!st?.bold);
    setPressed(italic, !!st?.italic);
    setPressed(underline, !!st?.underline);
    setPressed(strike, !!st?.strike);
    setPressed(alignL, st?.align === "left");
    setPressed(alignC, st?.align === "center");
    setPressed(alignR, st?.align === "right");
    setPressed(valignT, st?.valign === "top");
    setPressed(valignM, st?.valign === "middle");
    setPressed(valignB, st?.valign === "bottom");
    setPressed(wrapBtn, !!st?.wrap);
  };

  // Collapsible cluster: inline when it fits, otherwise one "Aa" button + popover.
  const slot = document.createElement("span");
  slot.className = "sheetedit-tb-slot";
  const groupBtn = tbBtn("Aa ▾", t("formatting"), () => {});
  const menu = document.createElement("div");
  menu.className = "sheetedit-tb-groupmenu";
  menu.hidden = true;
  let collapsed = false;
  const expand = () => {
    if (!collapsed) return;
    slot.replaceChildren(...styleControls);
    menu.hidden = true;
    collapsed = false;
  };
  const collapse = () => {
    if (collapsed) return;
    menu.replaceChildren(...styleControls);
    slot.replaceChildren(groupBtn);
    collapsed = true;
  };
  slot.replaceChildren(...styleControls);
  toolbar.append(sep(), slot);
  wrap.append(menu);
  bindMenu(groupBtn, menu);

  // Overflow "⋯" menu: trailing authoring controls (added by the editor) that don't fit fold into a
  // dropdown, each shown as an icon + label row that forwards to the original (hidden) button.
  let trailing: HTMLElement[] = [];
  const moreBtn = tbBtn("⋯", t("more"), () => {});
  moreBtn.style.display = "none";
  const moreMenu = document.createElement("div");
  moreMenu.className = "sheetedit-tb-groupmenu sheetedit-tb-moremenu";
  moreMenu.hidden = true;
  wrap.append(moreMenu);
  const moreItem = (btn: HTMLElement): HTMLElement => {
    const row = document.createElement("button");
    row.type = "button";
    row.className = "sheetedit-btn sheetedit-more-item";
    row.innerHTML = `${btn.innerHTML}<span>${btn.getAttribute("aria-label") ?? btn.title ?? ""}</span>`;
    row.addEventListener("mousedown", (e) => e.preventDefault());
    // The folded button is hidden, so anything that positions itself against its own rectangle
    // would land at 0,0. Hand it the row's place on screen to open against instead.
    row.addEventListener("click", () => {
      closeMenus();
      (btn as HTMLElement & { openAt?: DOMRect }).openAt = row.getBoundingClientRect();
      (btn as HTMLElement).click();
    });
    return row;
  };
  bindMenu(moreBtn, moreMenu);
  const setTrailing = (els: HTMLElement[]) => {
    for (const el of trailing) el.remove();
    trailing = els;
    for (const el of trailing) toolbar.insertBefore(el, moreBtn);
    relayout();
  };
  toolbar.append(moreBtn);

  const fits = () => toolbar.scrollWidth <= toolbar.clientWidth + 1;
  const relayout = () => {
    // Reset to the fully-expanded state, then fold only as much as needed.
    expand();
    for (const el of trailing) el.style.display = "";
    moreMenu.replaceChildren();
    moreBtn.style.display = "none";
    if (fits()) return;
    // Fold the trailing authoring controls into the "⋯" menu first (from the end).
    moreBtn.style.display = "";
    for (let i = trailing.length - 1; i >= 0; i--) {
      if (fits()) break;
      trailing[i]!.style.display = "none";
      moreMenu.prepend(moreItem(trailing[i]!));
    }
    if (!moreMenu.children.length) moreBtn.style.display = "none";
    // Only when every authoring control has folded and it still overflows, collapse the style
    // cluster into its "Aa" menu as a last resort.
    if (!fits()) {
      collapse();
      // Collapsing frees most of the row, but the authoring controls folded before it happened
      // stayed folded: on a phone every one of them sat in "⋯" beside empty space. Bring them back
      // in order, as long as they fit. Folded rows sit in the menu in toolbar order.
      for (const el of trailing) {
        if (el.style.display !== "none") continue;
        const row = moreMenu.firstElementChild as HTMLElement | null;
        el.style.display = "";
        row?.remove();
        if (!moreMenu.children.length) moreBtn.style.display = "none";
        if (!fits()) {
          el.style.display = "none";
          if (row) moreMenu.prepend(row);
          moreBtn.style.display = "";
          break;
        }
      }
    }
  };
  relayout();
  requestAnimationFrame(relayout);
  const observer = new ResizeObserver(relayout);
  observer.observe(toolbar);
  return {
    relayout,
    setTrailing,
    syncActive,
    colours: () => ({ text: textColour, fill: fillColour }),
    fontMenu,
    teardown() {
      outside.abort();
      observer.disconnect();
      window.visualViewport?.removeEventListener("resize", refit);
      fontMenu.teardown();
      for (const m of menus) m.remove();
    },
  };
}
