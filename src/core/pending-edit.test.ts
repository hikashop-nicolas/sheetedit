import { beforeAll, describe, expect, it } from "vitest";
import { blankWorkbookBytes } from "./blank";
import { createSheetEditor } from "./editor";
import { getCell } from "./model";
import { readWorkbook } from "./workbook";

// Text typed into a cell lives in its <input> until the edit commits on blur, Enter or Tab. Two
// things lost it: a full grid rebuild (a phone keyboard closing grows the window, a peer's edit,
// the idle recalc) threw the focused input away, and a host saving mid-edit got the old bytes.

beforeAll(() => {
  if (!(globalThis as unknown as { ResizeObserver?: unknown }).ResizeObserver) {
    (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver = class {
      observe() {}
      unobserve() {}
      disconnect() {}
    };
  }
});

const frame = () => new Promise<void>((res) => setTimeout(res, 40));

async function mount() {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const ed = createSheetEditor(host, blankWorkbookBytes("xlsx"));
  await frame();
  return { host, ed };
}

const inputAt = (host: HTMLElement, rc: string) => host.querySelector(`td[data-rc="${rc}"] > input`) as HTMLInputElement;

function type(input: HTMLInputElement, text: string): void {
  input.focus();
  input.value = text;
  input.dispatchEvent(new Event("input", { bubbles: true }));
}

describe("an edit in progress", () => {
  it("survives a full re-render of the grid", async () => {
    const { host, ed } = await mount();
    type(inputAt(host, "3:1"), "Груши");
    ed.applyRemoteCells([{ sheet: ed.sheets()[0]!.id, r: 1, c: 2, input: "peer", fmt: "" }]); // rebuilds the grid
    const now = inputAt(host, "3:1");
    expect(document.activeElement, "the typed-into cell keeps focus").toBe(now);
    expect(now.value).toBe("Груши");
    now.blur();
    expect(ed.getCellValue("A3")).toBe("Груши");
    expect(ed.getCellValue("B1")).toBe("peer");
  });

  it("is in the bytes a host saves, and stays in edit", async () => {
    const { host, ed } = await mount();
    expect(ed.isDirty()).toBe(false);
    type(inputAt(host, "2:1"), "1.5");
    expect(ed.isDirty(), "typed text is an unsaved change").toBe(true);
    const wb = readWorkbook(await ed.getBytes());
    expect(getCell(wb.sheets[0]!, 2, 1)?.value).toBe("1.5");
    const input = inputAt(host, "2:1");
    expect(document.activeElement).toBe(input);
    expect(input.value, "the text being typed is left alone").toBe("1.5");
    type(input, "1.75");
    input.blur();
    expect(ed.getCellValue("A2")).toBe("1.75");
  });

  it("does not count a merely selected cell as a change", async () => {
    const { host, ed } = await mount();
    inputAt(host, "1:1").focus();
    expect(ed.isDirty()).toBe(false);
  });
});
