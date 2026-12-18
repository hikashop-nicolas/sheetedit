/// <reference types="cypress" />

// The editing UI against real-world workbooks (a sample of the gitignored local corpus; nothing
// runs without it). Each file is clicked around, edited with real input, saved and reopened.
// Files rotate through desktop English, desktop Russian, and a Russian phone with touch.

import { clickEl, compose, hitInput, insertText, pressKey, setTouch, tapEl, typeKeys } from "../support/real-input";
import { handle, LOAD_TIMEOUT, openFile, reopenBytes } from "../support/sheet-flow";

type Pick = { path: string; kind: string; why: string };
type Mode = { name: string; lang: string; touch: boolean; w: number; h: number };
const MODES: Mode[] = [
  { name: "desktop-en", lang: "en", touch: false, w: 1600, h: 900 },
  { name: "desktop-ru", lang: "ru", touch: false, w: 1600, h: 900 },
  { name: "phone-ru", lang: "ru", touch: true, w: 390, h: 844 },
];
// --env uiCorpusOnly=name1+name2 runs only the files whose name contains one of these.
const only = String(Cypress.env("uiCorpusOnly") ?? "").split("+").filter(Boolean);
const files = ((Cypress.env("uiCorpusFiles") ?? []) as Pick[]).map((f, i) => ({ ...f, i }))
  .filter((f) => !only.length || only.some((o) => f.path.includes(o)));

type Snap = Map<string, string>; // "sheetName!r:c" -> input
const snap = (): Cypress.Chainable<Snap> =>
  handle().then((h) => {
    const names = new Map((h as unknown as { sheets(): { id: string; name: string }[] }).sheets().map((s) => [s.id, s.name]));
    return new Map(h.cellInputs().map((ci) => [`${names.get(ci.sheet) ?? ci.sheet}!${ci.r}:${ci.c}`, ci.input]));
  });

/** The active sheet's name as the workbook has it (a tab trims nothing, but its text may differ). */
const activeSheet = (): Cypress.Chainable<string> =>
  cy.get('.sheetedit-tab[aria-selected="true"]').invoke("text").then((t) =>
    handle().then((h) => h.sheetNames().find((n) => n.trim() === String(t).trim()) ?? String(t)));

/** Grid cells a pointer really reaches, inside the visible grid. */
function reachable(doc: Document): HTMLInputElement[] {
  const grid = doc.querySelector(".sheetedit-grid, .sheetedit-scroll") ?? doc.body;
  const box = grid.getBoundingClientRect();
  const out: HTMLInputElement[] = [];
  for (const el of Array.from(doc.querySelectorAll<HTMLInputElement>("td[data-rc] > input"))) {
    const r = el.getBoundingClientRect();
    if (r.top < box.top + 2 || r.bottom > Math.min(box.bottom, doc.defaultView!.innerHeight) - 2) continue;
    if (r.left < box.left + 2 || r.right > Math.min(box.right, doc.defaultView!.innerWidth) - 2) continue;
    if (r.width < 24 || r.height < 12) continue;
    if (hitInput([el]) === el) out.push(el);
  }
  return out;
}

const rcOf = (el: Element) => el.closest("td")!.getAttribute("data-rc")!;
const refOf = (el: Element) => el.getAttribute("aria-label")!;

describe("editing real-world workbooks", () => {
  if (!files.length) {
    it("needs test/corpus/local (absent: skipped)", () => cy.log("no local corpus"));
    return;
  }
  afterEach(() => setTouch(false));

  files.forEach((f) => {
    const mode = MODES[f.i % MODES.length]!;
    const name = f.path.split("/").pop()!;
    it(`${f.kind} ${name} [${f.why}, ${mode.name}]`, () => {
      cy.viewport(mode.w, mode.h);
      setTouch(mode.touch);
      openFile(f.path, mode.lang).then((state) => {
        if (state !== "loaded") {
          cy.log(`not opened (${state}): left to the corpus sweeps`);
          return;
        }
        cy.wait(700); // the idle calc and the next sheets' parsing settle
        exercise(name, mode);
      });
    });
  });
});

function exercise(name: string, mode: Mode): void {
  const point = (el: Element) => (mode.touch ? tapEl(el) : clickEl(el));
  const num = mode.lang === "ru" ? "1,5" : "1.5";
  let sheet = "";
  let before: Snap;
  const edits: { ref: string; rc: string; want: string }[] = [];
  // What the pointer and focus did, to explain a failure.
  const trail: string[] = [];
  cy.document().then((doc) => {
    const label = (t: EventTarget | null) => {
      const el = t as Element | null;
      return el?.getAttribute?.("aria-label") ?? (el?.className ? `.${String(el.className).split(" ")[0]}` : el?.nodeName ?? "?");
    };
    for (const type of ["pointerdown", "focusin", "compositionstart", "keydown"])
      doc.addEventListener(type, (e) => trail.push(`${type}:${label(e.target)}`), true);
  });
  activeSheet().then((s) => (sheet = s));
  snap().then((s) => (before = s));
  cy.document().then((doc) => {
    const cells = reachable(doc).filter((el) => !el.readOnly && !el.closest("td")!.matches(".has-dv, .has-filter, .has-link"));
    const filled = cells.filter((el) => el.value.trim() !== "");
    const empty = cells.filter((el) => el.value === "");
    // 1. Clicking around changes nothing: each value is still there, and comes back unchanged.
    const shownBefore = filled.slice(0, 6).map((el) => ({ ref: refOf(el), rc: rcOf(el), text: el.value }));
    for (const c of shownBefore) {
      cy.document().then((d) => {
        const el = d.querySelector<HTMLInputElement>(`td[data-rc="${c.rc}"] > input`);
        if (!el || hitInput([el]) !== el) return; // scrolled off by a previous step
        point(el);
        cy.document({ log: false }).should((d2) => {
          expect(d2.activeElement === el, `${c.ref} focused`).to.equal(true);
          expect(el.value, `${c.ref} raw value while selected`).not.to.equal("");
        });
      });
    }
    // Selecting cells is not editing them: the model is exactly as opened.
    snap().then((now) => expect(diff(before, now, sheet, new Set(), "after clicking"), `${name}: clicks`).to.deep.equal([]));
    if (empty.length < 4) return;
    // A cell away from the edits takes the closing clicks and taps.
    const away = empty[empty.length - 1]!;
    const [e1, e2, e3, e4] = empty.slice(0, 4);
    const lit = filled.find((el) => !el.value.startsWith("=") && !before.get(`${sheet}!${rcOf(el)}`)?.startsWith("="));
    edits.push({ ref: refOf(e1!), rc: rcOf(e1!), want: "Abc1" });
    edits.push({ ref: refOf(e2!), rc: rcOf(e2!), want: "Привет, мир" });
    edits.push({ ref: refOf(e3!), rc: rcOf(e3!), want: "1.5" });
    edits.push({ ref: refOf(e4!), rc: rcOf(e4!), want: "Тест" });
    const live = (rc: string) => doc.querySelector<HTMLInputElement>(`td[data-rc="${rc}"] > input`)!;
    const at = (rc: string) => cy.document().then((d) => point(hitInput(Array.from(d.querySelectorAll<HTMLElement>(`td[data-rc="${rc}"] > input`))) ?? live(rc)));
    // 2. Each way of committing.
    at(edits[0]!.rc); typeKeys("Abc1"); pressKey("Enter");
    at(edits[1]!.rc); insertText("Привет, мир");
    if (mode.touch) at(away.closest("td")!.getAttribute("data-rc")!); else pressKey("Tab");
    at(edits[2]!.rc); typeKeys(num);
    at(edits[3]!.rc); // commits the number by moving on
    compose(["Т", "Те", "Тес"], "Тест");
    if (mode.touch) at(rcOf(away)); else pressKey("Enter");
    // 3. The edit a host saves while it is still being typed.
    if (lit) {
      edits.push({ ref: refOf(lit), rc: rcOf(lit), want: "Ω-42" });
      at(rcOf(lit)); insertText("Ω-42");
    }
  });
  // The committed edits show, in the grid and in the model.
  cy.document().then((doc) => {
    cy.window({ log: false }).its("seHandle").then((h) => {
      const bad: string[] = [];
      for (const e of edits.slice(0, 4)) {
        const el = doc.querySelector<HTMLInputElement>(`td[data-rc="${e.rc}"] > input`);
        const got = (h as unknown as { getCellValue(r: string): string }).getCellValue(e.ref);
        if (got !== e.want || (el && doc.activeElement !== el && el.value === ""))
          bad.push(`${e.ref}: typed ${JSON.stringify(e.want)}, model ${JSON.stringify(got)}, shows ${JSON.stringify(el?.value)}`);
      }
      if (bad.length) bad.push(`trail: ${trail.slice(-40).join(" ")}`);
      expect(bad, `${name}: after editing`).to.deep.equal([]);
    });
  });
  // What was saved is what the editor held, edits included, and it reopens as such.
  let saved: Snap;
  let bytes: Uint8Array;
  handle().then((h) => cy.wrap(h.getBytes(), { log: false, timeout: LOAD_TIMEOUT })).then((b) => (bytes = b as Uint8Array));
  snap().then((s) => (saved = s));
  cy.wrap(null, { log: false }).then(() => reopenBytes(bytes, name)).should("eq", "loaded");
  cy.wait(700);
  snap().then((after) => {
    const problems: string[] = [];
    for (const e of edits) {
      const got = after.get(`${sheet}!${e.rc}`) ?? "";
      if (got !== e.want) problems.push(`${e.ref}: typed ${JSON.stringify(e.want)}, reopened as ${JSON.stringify(got)}`);
    }
    problems.push(...diff(saved, after, sheet, new Set(edits.map((e) => `${sheet}!${e.rc}`)), "reopened as"));
    expect(problems, `${name}: reopened`).to.deep.equal([]);
  });
}

/** Cells of one sheet whose input differs (other sheets load lazily, so they are left out). */
function diff(a: Snap, b: Snap, sheet: string, skip: Set<string>, where: string): string[] {
  const out: string[] = [];
  for (const k of new Set([...a.keys(), ...b.keys()])) {
    if (skip.has(k) || !k.startsWith(`${sheet}!`)) continue;
    const [was, now] = [a.get(k) ?? "", b.get(k) ?? ""];
    if (was !== now) out.push(`${k} ${where} ${JSON.stringify(now)} (was ${JSON.stringify(was)})`);
    if (out.length > 12) break;
  }
  return out;
}
