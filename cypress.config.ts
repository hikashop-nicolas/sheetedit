import { defineConfig } from "cypress";
import { pickCorpus } from "./cypress/corpus-pick.mjs";

export default defineConfig({
  e2e: {
    baseUrl: "http://localhost:5173",
    supportFile: "cypress/support/e2e.ts",
    video: false,
    defaultCommandTimeout: 8000,
    // Wide enough that the toolbar's authoring controls stay inline (they fold into a "⋯" overflow
    // menu on narrow widths); specs that test narrow layouts set their own cy.viewport().
    viewportWidth: 1600,
    viewportHeight: 900,
    // The headers are strips over the scroller, not sticky cells, so an element scrolled to the
    // very top would sit under them; centre it before acting on it.
    scrollBehavior: "center",
    setupNodeEvents(_on, config) {
      // ui-corpus.cy.ts edits a sample of the local corpus when it is there (it is gitignored).
      // --env uiCorpus=0 skips it; uiCorpus=xlsx:5+xls:2+ods:2 picks fewer.
      const spec = String(config.env.uiCorpus ?? "");
      if (spec === "0") config.env.uiCorpusFiles = [];
      else {
        const counts = Object.fromEntries(spec.split("+").filter(Boolean).map((p) => p.split(":")).map(([k, n]) => [k, Number(n)]));
        config.env.uiCorpusFiles = pickCorpus("test/corpus/local", spec ? counts : undefined);
      }
      return config;
    },
  },
});
