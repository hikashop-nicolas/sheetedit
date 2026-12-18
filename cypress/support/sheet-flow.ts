/// <reference types="cypress" />

import { focusApp } from "./real-input";

// Opening a workbook in the demo, saving it the way a host does (getBytes) and reopening the bytes.

type Handle = {
  getBytes(): Promise<Uint8Array>;
  getCellValue(ref: string): string;
  cellInputs(): { sheet: string; r: number; c: number; input: string; fmt: string }[];
  sheetNames(): string[];
};
type Win = Window & { seHandle?: Handle | null };

export const LOAD_TIMEOUT = 40000;

/** Waits for the demo's editor; resolves "loaded", "failed" or "password". */
export function waitLoaded(): Cypress.Chainable<string> {
  return cy.window({ log: false, timeout: LOAD_TIMEOUT }).should((w: Win) => {
    const st = w.document.getElementById("status")?.textContent ?? "";
    const pw = !!w.document.querySelector(".sheetedit-password, input[type=password]");
    expect(!!w.seHandle && st === "loaded" || /could not/.test(st) || pw, "editor ready").to.equal(true);
  }).then((w: Win) => {
    const st = w.document.getElementById("status")?.textContent ?? "";
    // An unreadable file opens as a banner, not a grid: nothing to edit.
    if (w.seHandle && st === "loaded") return w.document.querySelector(".sheetedit-table") ? "loaded" : "failed";
    return /could not/.test(st) ? "failed" : "password";
  });
}

export function openFile(file: string | { contents: Uint8Array; fileName: string }, lang = "en"): Cypress.Chainable<string> {
  cy.visit(`/?lang=${lang}`);
  const sel = typeof file === "string" ? file : { contents: Cypress.Buffer.from(file.contents), fileName: file.fileName };
  cy.get("#file").selectFile(sel, { force: true });
  focusApp();
  return waitLoaded();
}

export const handle = (): Cypress.Chainable<Handle> => cy.window({ log: false }).its("seHandle").should("exist") as unknown as Cypress.Chainable<Handle>;

/** Opens saved bytes in a fresh editor on the same page. */
export function reopenBytes(bytes: Uint8Array, fileName: string): Cypress.Chainable<string> {
  cy.window({ log: false }).then((w: Win) => {
    w.seHandle = null;
    w.document.getElementById("status")!.textContent = "";
  });
  cy.get("#file").selectFile({ contents: Cypress.Buffer.from(bytes), fileName }, { force: true });
  return waitLoaded();
}

/** Saves as a host does (getBytes, no blur first) and opens the saved bytes in a fresh editor. */
export function saveAndReopen(fileName: string): Cypress.Chainable<string> {
  return handle()
    .then((h) => cy.wrap(h.getBytes(), { log: false, timeout: LOAD_TIMEOUT }))
    .then((bytes) => reopenBytes(bytes as Uint8Array, fileName));
}
