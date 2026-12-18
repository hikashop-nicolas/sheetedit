/// <reference types="cypress" />

// Typing into cells with real input (CDP): every way of committing an edit, Cyrillic text, IME
// composition, a ru-RU decimal comma, a phone with touch, then saving and reopening the bytes.

import { cellInput, compose, insertText, pressKey, realClick, realTap, setTouch, typeKeys } from "../support/real-input";
import { handle, openFile, saveAndReopen } from "../support/sheet-flow";

const shown = (ref: string) => cellInput(ref).invoke("val");
const model = (ref: string) => handle().then((h) => h.getCellValue(ref));

describe("editing with real input", () => {
  afterEach(() => setTouch(false));

  it("commits by Enter, Tab and a click elsewhere, and saves every edit (xlsx, en)", () => {
    openFile("cypress/fixtures/sample.xlsx");
    realClick("A6");
    typeKeys("Hello");
    pressKey("Enter");
    cellInput("A7").should("have.focus"); // Enter moves down
    insertText("Привет мир");
    pressKey("Tab");
    realClick("B6");
    typeKeys("42");
    realClick("C6"); // committing by clicking another cell
    compose(["П", "Пр", "При"], "Привет");
    pressKey("Enter");
    shown("A6").should("eq", "Hello");
    shown("A7").should("eq", "Привет мир");
    shown("B6").should("eq", "42");
    shown("C6").should("eq", "Привет");
    saveAndReopen("sample.xlsx").should("eq", "loaded");
    model("A6").should("eq", "Hello");
    model("A7").should("eq", "Привет мир");
    model("B6").should("eq", "42");
    model("C6").should("eq", "Привет");
    model("A2").should("eq", "apples");
  });

  it("takes a decimal comma in Russian and keeps it through a save (ods, ru)", () => {
    openFile("cypress/fixtures/sample.ods", "ru");
    realClick("B6");
    typeKeys("1,5");
    pressKey("Enter");
    shown("B6").should("eq", "1,5");
    model("B6").should("eq", "1.5");
    saveAndReopen("sample.ods").should("eq", "loaded");
    model("B6").should("eq", "1.5");
  });

  it("commits a tapped-away edit on a phone (xlsx, ru, touch)", () => {
    cy.viewport(390, 844);
    setTouch(true);
    openFile("cypress/fixtures/sample.xlsx", "ru");
    realTap("A6");
    compose(["Д", "Да"], "Данные");
    realTap("B6");
    insertText("2,25");
    realTap("A2");
    shown("A6").should("eq", "Данные");
    shown("B6").should("eq", "2,25");
    saveAndReopen("sample.xlsx").should("eq", "loaded");
    model("A6").should("eq", "Данные");
    model("B6").should("eq", "2.25");
  });

  it("keeps a pending edit when the phone keyboard closes and the grid grows", () => {
    cy.viewport(390, 420); // the keyboard is up
    setTouch(true);
    openFile("cypress/fixtures/sample.xlsx", "ru");
    realTap("A3");
    insertText("Груши");
    cy.viewport(390, 844); // the keyboard goes down: the window grows, the grid fills it
    cy.wait(300);
    shown("A3").should("eq", "Груши");
    realTap("B2");
    model("A3").should("eq", "Груши");
  });

  // A1 wraps, so committing it re-renders the grid under the click that left it.
  for (const touch of [false, true]) {
    it(`types into the next cell after a commit that re-renders the grid (${touch ? "touch" : "mouse"})`, () => {
      if (touch) setTouch(true);
      openFile("cypress/fixtures/wrap.xlsx", "ru");
      const go = touch ? realTap : realClick;
      go("A1");
      insertText("Короткий текст");
      go("B1");
      typeKeys("5");
      pressKey("Enter");
      model("A1").should("eq", "Короткий текст");
      model("B1").should("eq", "5");
    });
  }

  it("saves the edit still in progress when the host saves", () => {
    openFile("cypress/fixtures/sample.xlsx");
    realClick("A6");
    typeKeys("pending");
    saveAndReopen("sample.xlsx").should("eq", "loaded");
    model("A6").should("eq", "pending");
  });
});
