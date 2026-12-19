/// <reference types="cypress" />

const TIMEOUT = 15000;

function open(fixture: string) {
  cy.visit("/");
  cy.get("#file").selectFile(fixture, { force: true });
  cy.get(".sheetedit-table", { timeout: TIMEOUT }).should("exist");
}

describe("sheetedit", () => {
  it("renders an .xlsx as a grid with computed formula values", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('.sheetedit-tab[aria-selected="true"]').should("contain.text", "Budget");
    cy.get('input[aria-label="A1"]').should("have.value", "item");
    cy.get('input[aria-label="C2"]').should("have.value", "6"); // B2*2
    cy.get('input[aria-label="C4"]').should("have.value", "14"); // SUM(C2:C3)
  });

  it("shows formatted numbers but edits the raw value", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="D2"]').should("have.value", "$3.50"); // currency format applied
    cy.get('input[aria-label="D2"]').focus().should("have.value", "3.5"); // raw value when editing
    cy.get('input[aria-label="D2"]').clear().type("9.9").blur();
    cy.get('input[aria-label="D2"]').should("have.value", "$9.90"); // typed value keeps the format
  });

  it("recalculates formulas when a dependency changes", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="B2"]').clear().type("5").blur();
    cy.get('input[aria-label="C2"]').should("have.value", "10"); // 5*2
    cy.get('input[aria-label="C4"]').should("have.value", "18"); // 10 + 8
  });

  it("shows the formula when a formula cell is focused", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="C2"]').focus().should("have.value", "=B2*2");
  });

  it("navigates cells with arrow keys", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="A1"]').focus();
    cy.focused().type("{downArrow}");
    cy.focused().should("have.attr", "aria-label", "A2");
    cy.focused().type("{upArrow}");
    cy.focused().should("have.attr", "aria-label", "A1");
  });

  // Note: TSV paste is verified manually in a real browser; Cypress's synthetic
  // ClipboardEvent does not reach the page's paste listener with usable data.

  it("clears a multi-cell selection with Delete", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="A2"]').focus(); // anchor
    cy.get('input[aria-label="B3"]').trigger("mousedown", { shiftKey: true }); // extend A2:B3
    cy.focused().trigger("keydown", { key: "Delete" });
    cy.get('input[aria-label="A2"]').should("have.value", "");
    cy.get('input[aria-label="B2"]').should("have.value", "");
    cy.get('input[aria-label="A3"]').should("have.value", "");
    cy.get('input[aria-label="B3"]').should("have.value", "");
  });

  it("inserts =SUM(range) after a selected column run", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="B2"]').focus(); // anchor
    cy.get('input[aria-label="B3"]').trigger("mousedown", { shiftKey: true }); // extend B2:B3
    cy.get(".sheetedit-fxsum").click();
    // The result cell is focused for review, showing the editable formula.
    cy.focused().should("have.attr", "aria-label", "B4");
    cy.focused().should("have.value", "=SUM(B2:B3)");
    cy.focused().blur();
    cy.get('input[aria-label="B4"]').should("have.value", "7"); // 3 + 4
  });

  it("picks a range for a pending formula while editing", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="E1"]').focus();
    cy.get(".sheetedit-fxsum").click(); // editing a single cell: enter pick mode
    cy.get(".sheetedit-fxbar").should("have.class", "is-picking");
    cy.get('input[aria-label="B2"]').closest("td").trigger("pointerdown", { pointerType: "mouse", buttons: 1 });
    cy.get('input[aria-label="B3"]').closest("td").trigger("pointermove", { pointerType: "mouse", buttons: 1 });
    cy.window().then((win) => win.dispatchEvent(new win.PointerEvent("pointerup", { pointerType: "mouse" })));
    cy.get('input[aria-label="E1"]').should("have.value", "=SUM(B2:B3)");
    cy.get(".sheetedit-fxbar").should("not.have.class", "is-picking");
    cy.focused().type("{enter}");
    cy.get('input[aria-label="E1"]').should("have.value", "7");
  });

  // Moving a block had no gesture at all: the selection's border is what a spreadsheet gives
  // you to drag, so the grid draws one and a drag from it moves the cells. force: true on the
  // triggers because scrolling a virtualized grid between two of them invalidates the
  // coordinates the drag is made of.
  it("moves a selected block by dragging its border", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="A1"]').closest("td").trigger("pointerdown", { pointerType: "mouse", buttons: 1, force: true });
    cy.get('input[aria-label="B2"]').closest("td").trigger("pointermove", { pointerType: "mouse", buttons: 1, force: true });
    cy.window().then((win) => win.dispatchEvent(new win.PointerEvent("pointerup", { pointerType: "mouse" })));
    cy.get(".sheetedit-selframe").should("exist");
    cy.get('input[aria-label="A1"]').should("have.value", "item");

    cy.document().then((doc) => {
      const rect = (ref: string) => doc.querySelector(`input[aria-label="${ref}"]`)!.getBoundingClientRect();
      const from = rect("A1");
      const to = rect("E5");
      const fire = (type: string, x: number, y: number) =>
        doc.querySelector(`input[aria-label="${type === "pointerdown" ? "A1" : "E5"}"]`)!
          .dispatchEvent(new (doc.defaultView as Window & typeof globalThis).PointerEvent(type, {
            pointerType: "mouse", buttons: 1, bubbles: true, cancelable: true, clientX: x, clientY: y,
          }));
      fire("pointerdown", from.left + from.width / 2, from.top + 2); // the frame's top edge
      fire("pointermove", to.left + to.width / 2, to.top + to.height / 2);
      expect(doc.querySelectorAll("td.sheetedit-movedrop").length, "drop preview").to.equal(4);
      (doc.defaultView as Window).dispatchEvent(new (doc.defaultView as Window & typeof globalThis).PointerEvent("pointerup", { pointerType: "mouse" }));
    });
    cy.get('input[aria-label="E5"]').should("have.value", "item");
    cy.get('input[aria-label="A1"]').should("have.value", "");
    // and it comes back in one step
    cy.get("body").type("{meta}z");
    cy.get('input[aria-label="A1"]').should("have.value", "item");
    cy.get('input[aria-label="E5"]').should("have.value", "");
  });

  it("edits through the formula bar", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="C2"]').focus();
    cy.get(".sheetedit-fxref").should("have.value", "C2");
    cy.get(".sheetedit-fxinput").should("have.value", "=B2*2");
    cy.get(".sheetedit-fxinput").clear().type("=B2*3{enter}");
    cy.get('input[aria-label="C2"]').should("have.value", "9");
  });

  it("collapses the style cluster into a group button when narrow", () => {
    cy.viewport(340, 600);
    open("cypress/fixtures/sample.xlsx");
    cy.get(".sheetedit-tb-slot").contains("button", "Aa"); // collapsed to the group button
    cy.get(".sheetedit-tb-slot button").contains("Aa").click();
    cy.get(".sheetedit-tb-groupmenu").should("be.visible").find("button").should("have.length.greaterThan", 4);
  });

  it("undoes and redoes a cell edit", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="B2"]').clear().type("42").blur();
    cy.get('input[aria-label="C2"]').should("have.value", "84"); // B2*2 recalculated
    cy.get('input[aria-label="A1"]').focus().type("{cmd+z}");
    cy.get('input[aria-label="B2"]').should("have.value", "3"); // original restored
    cy.get('input[aria-label="C2"]').should("have.value", "6");
    cy.get('input[aria-label="A1"]').focus().type("{cmd+shift+z}");
    cy.get('input[aria-label="B2"]').should("have.value", "42");
    cy.get('input[aria-label="C2"]').should("have.value", "84");
  });

  it("undoes a range clear via the toolbar button", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="A2"]').focus(); // anchor
    cy.get('input[aria-label="B3"]').trigger("mousedown", { shiftKey: true }); // extend A2:B3
    cy.focused().trigger("keydown", { key: "Delete" });
    cy.get('input[aria-label="B2"]').should("have.value", "");
    cy.get('button[aria-label="Undo (Ctrl+Z)"]').click();
    cy.get('input[aria-label="B2"]').should("have.value", "3");
    cy.get('input[aria-label="A2"]').should("have.value", "apples");
  });

  it("Escape cancels an edit without committing the display text", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="C2"]').focus().clear().type("=B2*99").type("{esc}");
    cy.get('input[aria-label="C2"]').should("have.value", "6"); // display restored
    cy.get('input[aria-label="C2"]').focus().should("have.value", "=B2*2"); // formula intact
    // Escape on a formatted cell must not commit the "$3.50" display as a string.
    cy.get('input[aria-label="D2"]').focus().type("{esc}");
    cy.get('input[aria-label="D2"]').should("have.value", "$3.50");
    cy.get('input[aria-label="D2"]').focus().should("have.value", "3.5");
  });

  it("edits, exports a valid .xlsx, and round-trips with recalculated values", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.window().then((win) => {
      (win as unknown as { __exported: Uint8Array | null }).__exported = null;
      const orig = win.URL.createObjectURL.bind(win.URL);
      win.URL.createObjectURL = (b: Blob) => {
        if (b instanceof win.Blob)
          void b.arrayBuffer().then((ab) => ((win as unknown as { __exported: Uint8Array }).__exported = new Uint8Array(ab)));
        return orig(b);
      };
    });
    cy.get('input[aria-label="B2"]').clear().type("5").blur();
    cy.get("#save").click();
    cy.window().its("__exported").should("exist");
    cy.window().then((win) => {
      const bytes = (win as unknown as { __exported: Uint8Array }).__exported;
      const file = new win.File([bytes as BlobPart], "x.xlsx", {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const dt = new win.DataTransfer();
      dt.items.add(file);
      const inp = win.document.getElementById("file") as HTMLInputElement;
      inp.files = dt.files;
      inp.dispatchEvent(new win.Event("change", { bubbles: true }));
    });
    cy.get('input[aria-label="B2"]', { timeout: TIMEOUT }).should("have.value", "5");
    cy.get('input[aria-label="C2"]').should("have.value", "10");
    cy.get('input[aria-label="C4"]').should("have.value", "18");
  });

  it("renders and edits an .ods workbook", () => {
    open("cypress/fixtures/sample.ods");
    cy.get('input[aria-label="C2"]').should("have.value", "6"); // B2*2
    cy.get('input[aria-label="B2"]').clear().type("10").blur();
    cy.get('input[aria-label="C2"]').should("have.value", "20");
  });

  it("replaces a selected cell's content when typing, as Excel does", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="B2"]').click();
    cy.get('input[aria-label="B2"]').type("7{enter}");
    cy.get('input[aria-label="B2"]').should("have.value", "7");
    cy.get('input[aria-label="C2"]').should("have.value", "14");
  });

  // Browser-level key events (CDP), with the caret left at the start as a click can leave it.
  const realKey = (key: string, text = key, code = 0) =>
    cy.wrap(null).then(() =>
      Cypress.automation("remote:debugger:protocol", {
        command: "Input.dispatchKeyEvent",
        params: { type: "keyDown", key, text, unmodifiedText: text, windowsVirtualKeyCode: code || key.toUpperCase().charCodeAt(0) },
      }).then(() => Cypress.automation("remote:debugger:protocol", { command: "Input.dispatchKeyEvent", params: { type: "keyUp", key } })),
    );
  const realType = (s: string) => [...s].forEach((ch) => realKey(ch));

  it("replaces on real key presses and appends once editing", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="B2"]').click().then(($i) => ($i[0] as HTMLInputElement).setSelectionRange(0, 0));
    realType("100");
    realKey("Enter", "\r", 13);
    cy.get('input[aria-label="B2"]').should("have.value", "100");
    cy.get('input[aria-label="C2"]').should("have.value", "200");
    // A second click places a caret: that is editing, and typing goes where the caret is.
    cy.get('input[aria-label="B2"]').click();
    cy.get('input[aria-label="B2"]').click().then(($i) => ($i[0] as HTMLInputElement).setSelectionRange(3, 3));
    realType("5");
    realKey("Enter", "\r", 13);
    cy.get('input[aria-label="B2"]').should("have.value", "1005");
  });

  // Phone keyboards insert text without a usable keydown: CDP insertText fires only beforeinput.
  it("replaces on text inserted without key presses", () => {
    open("cypress/fixtures/sample.xlsx");
    cy.get('input[aria-label="B2"]').click().then(($i) => ($i[0] as HTMLInputElement).setSelectionRange(0, 0));
    cy.wrap(null).then(() => Cypress.automation("remote:debugger:protocol", { command: "Input.insertText", params: { text: "100" } }));
    realKey("Enter", "\r", 13);
    cy.get('input[aria-label="B2"]').should("have.value", "100");
    cy.get('input[aria-label="C2"]').should("have.value", "200");
  });
  // A scroll patches the drawn rows instead of redrawing every cell: rows still in view stay the
  // same elements, rows coming in show their own values, and a cell reached that way still edits.
  it("keeps the rows in view while scrolling a long sheet", () => {
    const rows = Array.from({ length: 300 }, (_, i) => `<tr><td>Row ${i + 1}</td><td>${(i + 1) * 2}</td></tr>`).join("");
    cy.visit("/");
    cy.get("#file").selectFile({ contents: Cypress.Buffer.from(`<html><body><table>${rows}</table></body></html>`), fileName: "rows.xls" }, { force: true });
    cy.get('input[aria-label="A1"]', { timeout: TIMEOUT }).should("have.value", "Row 1");
    const scrollTo = (y: number) => cy.get(".sheetedit-grid").first().then(($g) => { $g[0]!.scrollTop = y; $g[0]!.dispatchEvent(new Event("scroll")); }).wait(150);
    const rowH = () => cy.get('input[aria-label="A2"]').then(($i) => $i[0]!.closest("tr")!.getBoundingClientRect().height);
    rowH().then((h) => {
      let kept: HTMLElement;
      scrollTo(h * 10);
      cy.get('input[aria-label="A30"]').then(($i) => { kept = $i[0]!.closest("tr")!; });
      scrollTo(h * 25); // past the redraw margin: the window moves
      cy.get('input[aria-label="A30"]').should(($i) => expect($i[0]!.closest("tr"), "the same row element").to.equal(kept));
      cy.get('input[aria-label="A60"]').should("have.value", "Row 60");
      cy.get('input[aria-label="B61"]').should("have.value", "122");
      cy.get('input[aria-label="A5"]').should("not.exist"); // scrolled out and removed
      cy.document().then((doc) => {
        const nums = [...doc.querySelectorAll(".sheetedit-grid th.rownum")].map((th) => Number((th as HTMLElement).dataset.r));
        expect(nums, "rows once each, in order").to.deep.equal([...nums].sort((a, b) => a - b).filter((n, i, a) => a.indexOf(n) === i));
      });
      cy.get('input[aria-label="B50"]').focus().clear().type("7{enter}");
      scrollTo(0);
      cy.get('input[aria-label="A1"]').should("have.value", "Row 1");
      scrollTo(h * 30);
      cy.get('input[aria-label="B50"]').should("have.value", "7");
      cy.window().its("seChangeCount").should("be.greaterThan", 0);
    });
  });

  it("keeps the header strips beside their cells while scrolling", () => {
    const rows = Array.from({ length: 300 }, (_, i) => `<tr><td>Row ${i + 1}</td><td>${i + 1}</td><td>x</td></tr>`).join("");
    cy.visit("/");
    cy.get("#file").selectFile({ contents: Cypress.Buffer.from(`<html><body><table>${rows}</table></body></html>`), fileName: "rows.xls" }, { force: true });
    cy.get('input[aria-label="A1"]', { timeout: TIMEOUT }).should("have.value", "Row 1");
    cy.get(".sheetedit-colstrip th.colhead").should("exist"); // Chrome draws the headers in strips
    cy.get(".sheetedit-table:not(.sheetedit-striptable) th.rownum").should("not.exist");
    const aligned = () => cy.get(".sheetedit-grid").first().should(($g) => {
      const box = $g[0]!.getBoundingClientRect();
      for (const th of $g[0]!.querySelectorAll<HTMLElement>(".sheetedit-rowstrip th.rownum")) {
        const input = $g[0]!.querySelector(`input[aria-label="A${th.dataset.r}"]`);
        if (!input) continue;
        const a = th.getBoundingClientRect(), b = input.closest("td")!.getBoundingClientRect();
        expect(Math.abs(a.top - b.top), `row ${th.dataset.r} beside its cells`).to.be.lessThan(1.5);
        expect(Math.abs(a.left - box.left), `row ${th.dataset.r} at the left edge`).to.be.lessThan(1.5);
      }
      const b = $g[0]!.querySelector<HTMLElement>('.sheetedit-colstrip th.colhead[data-c="2"]')!.getBoundingClientRect();
      const cell = $g[0]!.querySelector('input[aria-label^="B"]')!.closest("td")!.getBoundingClientRect();
      expect(Math.abs(b.left - cell.left), "column B above its cells").to.be.lessThan(1.5);
      expect(Math.abs(b.top - box.top), "header at the top edge").to.be.lessThan(1.5);
    });
    aligned();
    cy.get(".sheetedit-grid").first().then(($g) => { $g[0]!.scrollTo(120, 2500); }).wait(300);
    aligned();
    cy.get('.sheetedit-rowstrip th.rownum[data-r="130"]').click();
    cy.get('input[aria-label="C130"]').closest("td").should("have.class", "sheetedit-sel");
  });
});
