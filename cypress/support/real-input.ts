/// <reference types="cypress" />

// Trusted input through the Chrome DevTools protocol: real clicks, taps, keys and IME
// composition, which reach the page as a user's would (focus, blur and default actions included).

type Params = Record<string, unknown>;

export function cdp(command: string, params: Params = {}): Cypress.Chainable<unknown> {
  // Sent when the command runs, not when it is queued.
  return cy.wrap(null, { log: false }).then({ timeout: 30000 }, () => Cypress.automation("remote:debugger:protocol", { command, params }));
}

/** An element's centre in the top-level page, where CDP input lands (the app runs in a scaled iframe). */
function topPoint(el: Element): { x: number; y: number } {
  const r = el.getBoundingClientRect();
  const frame = window.top!.document.querySelector("iframe.aut-iframe") as HTMLIFrameElement;
  const fr = frame.getBoundingClientRect();
  const scale = fr.width / frame.offsetWidth || 1;
  return { x: fr.left + (r.left + r.width / 2) * scale, y: fr.top + (r.top + r.height / 2) * scale };
}

export const cellInput = (ref: string) => cy.get(`input[aria-label="${ref}"]`);

/** The copy of a cell a click at its centre really reaches (frozen panes can hold two). */
export function hitInput(els: ArrayLike<HTMLElement>): HTMLElement | null {
  for (const el of Array.from(els)) {
    const r = el.getBoundingClientRect();
    if (r.width < 2 || r.height < 2) continue;
    const hit = el.ownerDocument.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2);
    if (hit === el || (hit && el.closest("td")?.contains(hit) && !hit.closest("button"))) return el;
  }
  return null;
}

/** Keys go to the focused frame: make that the app's, and keep the page focused while headless. */
export function focusApp(): void {
  cdp("Emulation.setFocusEmulationEnabled", { enabled: true });
  cy.window({ log: false }).then((w) => {
    const frame = window.top!.document.querySelector("iframe.aut-iframe") as HTMLIFrameElement;
    frame.focus();
    w.focus();
  });
}

export function clickEl(el: Element): void {
  const p = topPoint(el);
  cdp("Input.dispatchMouseEvent", { type: "mouseMoved", ...p });
  cdp("Input.dispatchMouseEvent", { type: "mousePressed", ...p, button: "left", buttons: 1, clickCount: 1 });
  cdp("Input.dispatchMouseEvent", { type: "mouseReleased", ...p, button: "left", buttons: 0, clickCount: 1 });
}

export function tapEl(el: Element): void {
  // Two taps closer than a double-tap's window make Chrome's emulation select a word under the
  // first and send the next IME text there; a person typing never taps that fast.
  cy.wait(400, { log: false });
  tapAt(el);
}
function tapAt(el: Element): void {
  cy.wrap(null, { log: false }).then(() => {
    // A re-render during the wait may have replaced the cell: tap its successor.
    const rc = el.closest("td")?.getAttribute("data-rc");
    const now = el.isConnected || !rc ? el : el.ownerDocument.querySelector(`td[data-rc="${rc}"] > input`) ?? el;
    const p = topPoint(now);
    cdp("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [{ ...p, id: 1, radiusX: 4, radiusY: 4, force: 1 }] });
    cdp("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
  });
  cy.wait(60, { log: false }); // the synthesized mouse events and focus follow the touchend
}

/** A real left click at the centre of the cell. */
export function realClick(ref: string): void {
  cellInput(ref).then(($els) => clickEl(hitInput($els.toArray()) ?? $els[0]!));
}

/** A real finger tap (touch emulation must be on). */
export function realTap(ref: string): void {
  cellInput(ref).then(($els) => tapEl(hitInput($els.toArray()) ?? $els[0]!));
}

export function setTouch(on: boolean): void {
  cdp("Emulation.setTouchEmulationEnabled", { enabled: on, maxTouchPoints: on ? 5 : 1 });
  cdp("Emulation.setEmitTouchEventsForMouse", { enabled: false });
}

const KEYS: Record<string, { code: string; keyCode: number; text?: string }> = {
  Enter: { code: "Enter", keyCode: 13, text: "\r" },
  Tab: { code: "Tab", keyCode: 9 },
  Escape: { code: "Escape", keyCode: 27 },
};

/** A real key press: Enter, Tab or Escape. */
export function pressKey(key: keyof typeof KEYS): void {
  const k = KEYS[key]!;
  const base = { key, code: k.code, windowsVirtualKeyCode: k.keyCode, nativeVirtualKeyCode: k.keyCode };
  cdp("Input.dispatchKeyEvent", { type: k.text ? "keyDown" : "rawKeyDown", ...base, ...(k.text ? { text: k.text, unmodifiedText: k.text } : {}) });
  cdp("Input.dispatchKeyEvent", { type: "keyUp", ...base });
}

/** Types characters one key at a time, as a hardware keyboard does. */
export function typeKeys(text: string): void {
  for (const ch of text) {
    const upper = ch.toUpperCase();
    const vk = /[A-Z0-9]/.test(upper) ? upper.charCodeAt(0) : 0;
    cdp("Input.dispatchKeyEvent", { type: "keyDown", key: ch, text: ch, unmodifiedText: ch, windowsVirtualKeyCode: vk });
    cdp("Input.dispatchKeyEvent", { type: "keyUp", key: ch, windowsVirtualKeyCode: vk });
  }
}

/** Text from a soft keyboard's suggestion strip or a paste: no key events, only input. */
export function insertText(text: string): void {
  cdp("Input.insertText", { text });
}

/**
 * An IME composition, as Gboard or a Cyrillic phonetic keyboard sends it: each step updates the
 * composing text (with the Android "Unidentified" keydown first), then the final text commits.
 */
export function compose(steps: string[], commit: string): void {
  for (const s of steps) {
    cdp("Input.dispatchKeyEvent", { type: "rawKeyDown", key: "Unidentified", windowsVirtualKeyCode: 229 });
    cdp("Input.imeSetComposition", { text: s, selectionStart: s.length, selectionEnd: s.length });
    cdp("Input.dispatchKeyEvent", { type: "keyUp", key: "Unidentified", windowsVirtualKeyCode: 229 });
  }
  cdp("Input.insertText", { text: commit });
}
