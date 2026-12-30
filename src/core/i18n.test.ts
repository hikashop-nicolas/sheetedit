import { readdirSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { localeCode, setLocale, t } from "./i18n";
import en from "./locales/en";

afterEach(() => setLocale("en"));

const placeholders = (s: string): string[] => (s.match(/\{\w+\}/g) ?? []).sort();

const codes = readdirSync("src/core/locales").map((f) => f.replace(".ts", ""));
const dict = async (code: string): Promise<Record<string, string>> => (await import(`./locales/${code}.ts`)).default;

describe("UI dictionaries", () => {
  it.each(codes)("%s has every English key and its placeholders", async (code) => {
    const d = await dict(code);
    expect(Object.keys(d)).toEqual(Object.keys(en));
    for (const [k, v] of Object.entries(en)) {
      expect(d[k], `${code}.${k}`).toBeTruthy();
      expect(placeholders(d[k]!), `${code}.${k}`).toEqual(placeholders(v));
      if (code !== "ru") expect(d[k]).not.toContain("\u2014"); // proper Russian punctuation
    }
    await setLocale(code);
    expect(t("freezePanes")).toBe(d.freezePanes);
  });

  it("uses the browser's number conventions before any language is loaded", async () => {
    vi.resetModules();
    vi.stubGlobal("navigator", { languages: ["hu-HU"] });
    const fresh = await import("./i18n");
    expect([fresh.localeCode(), fresh.t("freezePanes")]).toEqual(["hu", en.freezePanes]);
    await fresh.initLocale();
    expect(fresh.t("freezePanes")).toBe((await dict("hu")).freezePanes);
    vi.unstubAllGlobals();
  });

  it("switches to the new languages", async () => {
    await setLocale("it-IT");
    expect(localeCode()).toBe("it");
    expect(t("freezePanes")).toBe("Blocca riquadri");
    await setLocale("pl");
    expect(t("nameManager")).toBe("Menedżer nazw");
    await setLocale("ko-KR");
    expect(t("cfEdit")).toBe("조건부 서식");
    await setLocale("tr");
    expect(t("dvEdit")).toBe("Veri doğrulama");
    expect(t("rowsDel", { n: 3 })).toBe("3 satırı sil");
  });
});
