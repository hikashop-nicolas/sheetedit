/// <reference types="cypress" />

// Authoring a shape, and the grid it goes on.
//
// A new shape used to be anchored at the selection, which on a sheet nobody had clicked in yet is
// A1: scroll down a hundred rows, insert a shape, and it lands somewhere off screen. And the grid
// itself used to stop at the last row the file mentions, with a "+ rows" button as the only way
// past it, so a picture anchored below the data hung past the end of the sheet.

const TIMEOUT = 15000;

function open(fixture: string) {
  cy.visit("/");
  cy.get("#file").selectFile(fixture, { force: true });
  cy.get(".sheetedit-table", { timeout: TIMEOUT }).should("exist");
}

/** The scroller that holds the cells. */
const grid = () => cy.get(".sheetedit-grid").first();

describe("a new shape", () => {
  it("lands in the middle of what is on screen, not at the top of the sheet", () => {
    cy.viewport(1900, 420); // wide enough for the whole toolbar, short enough that the grid scrolls
    open("cypress/fixtures/sample.xlsx");
    // Somewhere well down the sheet, so "where the user is looking" and "A1" are far apart.
    grid().scrollTo(0, 200);
    cy.get('.sheetedit-toolbar [aria-label="Insert shape"]').click();
    cy.get(".sheetedit-shapegallery").should("be.visible");
    cy.get('.sheetedit-shapegallery [aria-label="Rectangle"]').first().click();
    cy.get(".sheetedit-shapebox").should("have.length", 1);
    // On screen: inside the grid's own rectangle, not above it or below it.
    cy.get(".sheetedit-shapebox").then(($box) => {
      const box = $box[0].getBoundingClientRect();
      cy.get(".sheetedit-grid").first().then(($g) => {
        const view = $g[0].getBoundingClientRect();
        expect(box.top, "below the top of the grid").to.be.greaterThan(view.top);
        expect(box.bottom, "above the bottom of it").to.be.lessThan(view.bottom);
        expect(box.left).to.be.greaterThan(view.left);
        expect(box.right).to.be.lessThan(view.right);
      });
    });
  });

  it("keeps its rotation grip clear of the float bar", () => {
    cy.viewport(1900, 800); // room above the shape for both the grip and the bar
    open("cypress/fixtures/sample.xlsx");
    cy.get('.sheetedit-toolbar [aria-label="Insert shape"]').click();
    cy.get('.sheetedit-shapegallery [aria-label="Rectangle"]').first().click();
    // Cypress scrolls a target to the top edge before clicking, which would push the grip above it out of view.
    cy.get(".sheetedit-shapebox").click({ scrollBehavior: "center" });
    cy.get(".sheetedit-shapebar").should("be.visible");
    cy.get(".sheetedit-shape-rotate").should("be.visible");
    // The grip hangs above the shape and the bar sits above the grip: a bar drawn right on top of
    // the shape covered it, and a handle under a toolbar cannot be grabbed.
    cy.get(".sheetedit-shape-rotate").then(($g) => {
      const grip = $g[0].getBoundingClientRect();
      cy.get(".sheetedit-shapebar").then(($b) => {
        const bar = $b[0].getBoundingClientRect();
        expect(bar.bottom, `the bar clears the grip (bar ${Math.round(bar.bottom)}, grip ${Math.round(grip.top)})`)
          .to.be.at.most(grip.top);
      });
    });
  });

  // On a phone the bar was wider than the screen and its last buttons could not be reached.
  it("folds the controls that do not fit the screen under a ⋯ menu", () => {
    cy.viewport(1900, 800);
    open("cypress/fixtures/sample.xlsx");
    cy.get('.sheetedit-toolbar [aria-label="Insert shape"]').click();
    cy.get('.sheetedit-shapegallery [aria-label="Rectangle"]').first().click();
    cy.get(".sheetedit-shapebox").click({ scrollBehavior: "center" });
    cy.get(".sheetedit-shapebar").should("be.visible");
    cy.get(".sheetedit-shapebar-more").should("not.be.visible");
    cy.viewport(420, 800);
    cy.get(".sheetedit-shapebox").click({ scrollBehavior: "center", force: true });
    cy.get(".sheetedit-shapebar").should("be.visible").should(($b) => {
      expect($b[0].getBoundingClientRect().right, "inside the screen").to.be.at.most(420);
    });
    cy.get(".sheetedit-shapebar-more").should("be.visible").click();
    cy.get(".sheetedit-tb-moremenu .sheetedit-shapebar-moreitem").should("have.length.greaterThan", 0);
  });
});

describe("the end of the grid", () => {
  it("moves down as the scroll reaches it", () => {
    cy.viewport(1900, 420);
    open("cypress/fixtures/sample.xlsx");
    grid().then(($g) => {
      const before = $g[0].scrollHeight;
      grid().scrollTo("bottom");
      // Arriving at the bottom added a chunk of rows, so there is further to scroll than there was.
      grid().should(($after) => expect($after[0].scrollHeight, "the sheet got longer").to.be.greaterThan(before));
      // And the rows themselves run past where the file stopped.
      grid().scrollTo("bottom");
      cy.get(".sheetedit-table th.rownum", { timeout: TIMEOUT }).last().invoke("attr", "data-r").then(Number)
        .should("be.greaterThan", 24);
    });
  });

  // Rows added at the bottom lengthen the spacers; a whole redraw per wheel burst cost 40 ms.
  it("grows downward without redrawing the grid, row numbers in step", () => {
    cy.viewport(1900, 420);
    open("cypress/fixtures/sample.xlsx");
    cy.get(".sheetedit-grid .sheetedit-table:not(.sheetedit-striptable)", { timeout: TIMEOUT }).first().then(($t) => {
      const table = $t[0];
      let height = 0;
      for (let i = 0; i < 4; i++) {
        grid().then(($g) => { height = $g[0].scrollHeight; });
        grid().scrollTo("bottom");
        grid().should(($g) => expect($g[0].scrollHeight, `longer after scroll ${i + 1}`).to.be.greaterThan(height));
      }
      cy.wrap(null).should(() => expect(table.isConnected, "the same table, patched").to.equal(true));
      grid().then(($g) => {
        const lastRow = [...$g[0].querySelectorAll<HTMLElement>(".sheetedit-table:not(.sheetedit-striptable) td[data-rc]")].at(-1)!;
        const r = lastRow.getAttribute("data-rc")!.split(":")[0];
        const num = $g[0].querySelector<HTMLElement>(`.sheetedit-striptable th.rownum[data-r="${r}"]`);
        expect(num, `row number ${r} drawn`).to.not.equal(null);
        expect(Math.abs(num!.getBoundingClientRect().top - lastRow.getBoundingClientRect().top), "beside its row").to.be.lessThan(2);
      });
    });
  });

  // A short sheet on a tall screen had no bottom edge to reach: nothing scrolled, so it never grew.
  it("fills a screen taller than the sheet, so it can still scroll and grow", () => {
    cy.viewport(1900, 1600);
    open("cypress/fixtures/sample.xlsx");
    grid().should(($g) => expect($g[0].scrollHeight, "the grid scrolls").to.be.greaterThan($g[0].clientHeight + 60));
    grid().then(($g) => {
      const before = $g[0].scrollHeight;
      grid().scrollTo("bottom");
      grid().should(($after) => expect($after[0].scrollHeight, "the sheet got longer").to.be.greaterThan(before));
    });
  });

  // A host with no height grows with the grid, so the grid can never overflow it: filling the
  // screen there added rows on every render, and a two-editor page grew without end.
  it("does not keep adding rows in a host with no height of its own", () => {
    cy.viewport(1900, 800);
    open("cypress/fixtures/sample.xlsx"); // the demo hands out its factory once a workbook is open
    cy.readFile("cypress/fixtures/sample.xlsx", null).then((buf) => {
      cy.window().then((w) => {
        const win = w as unknown as { createSheetEditor: (el: HTMLElement, bytes: Uint8Array) => unknown };
        const host = w.document.createElement("div");
        host.id = "unsized-host";
        w.document.body.appendChild(host);
        win.createSheetEditor(host, new Uint8Array(buf as ArrayBuffer));
      });
    });
    cy.get("#unsized-host .sheetedit-table", { timeout: TIMEOUT }).should("exist");
    cy.get("#unsized-host").should(($h) => expect($h[0].offsetHeight, "a sheet's height, not thousands of rows").to.be.lessThan(5000));
    cy.window().then((w) => w.dispatchEvent(new Event("resize")));
    cy.get("#unsized-host").should(($h) => expect($h[0].offsetHeight, "still, after a resize").to.be.lessThan(5000));
  });

  it("has no + row / + column buttons left on the toolbar", () => {
    cy.viewport(1900, 420);
    open("cypress/fixtures/sample.xlsx");
    cy.get(".sheetedit-toolbar").should("not.contain.text", "+ Row");
    cy.get(".sheetedit-toolbar").should("not.contain.text", "+ Col");
  });
});

describe("shapes in a .xls", () => {
  it("shows the file's text box and offers only the shapes OfficeArt has", () => {
    open("cypress/fixtures/chart.xls");
    cy.get(".sheetedit-shapebox", { timeout: TIMEOUT }).should("have.length", 1).and("contain.text", "Quarterly note");
    cy.get('.sheetedit-toolbar [aria-label="Insert shape"]').click();
    cy.get(".sheetedit-shapegallery").should("be.visible");
    cy.get('.sheetedit-shapegallery [aria-label="Rectangle"]').should("exist");
    cy.get('.sheetedit-shapegallery [aria-label="Heptagon"]').should("not.exist");
    cy.get('.sheetedit-shapegallery [aria-label="Rectangle"]').first().click();
    cy.get(".sheetedit-shapebox").should("have.length", 2);
  });
});
