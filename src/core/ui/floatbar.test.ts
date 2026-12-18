import { describe, expect, it } from "vitest";
import { setupFloatBar } from "./floatbar";

// The style bar opens above the selection when the mouse comes near it, which is right where the
// cell above sits: moving there to click that cell put the bar under the pointer, and the click
// landed on the bar, selecting nothing and leaving the next keystrokes nowhere to go.

function mount() {
  const wrap = document.createElement("div");
  document.body.appendChild(wrap);
  const sel = new DOMRect(100, 200, 100, 24); // the selected cell
  const fb = setupFloatBar({
    wrap,
    bounds: () => new DOMRect(0, 50, 1000, 800),
    selRect: () => sel,
    curStyle: () => undefined,
    applyStyle: () => undefined,
  });
  const bar = wrap.querySelector(".sheetedit-floatbar") as HTMLElement;
  return { wrap, bar, fb };
}
const move = (x: number, y: number) => document.dispatchEvent(new MouseEvent("mousemove", { clientX: x, clientY: y }));

describe("the floating style bar", () => {
  it("opens above the selection when the pointer is clear of it", () => {
    const { bar, fb } = mount();
    move(150, 120);
    expect(bar.hidden).toBe(false);
    expect(bar.style.top).toBe("160px"); // 200 - 32 - 8
    fb.teardown();
  });

  it("does not open under the pointer: it goes below the selection", () => {
    const { bar, fb } = mount();
    move(150, 180); // over the cell above the selection, where the bar would sit
    expect(bar.hidden).toBe(false);
    expect(bar.style.top).toBe("232px"); // 224 + 8
    fb.teardown();
  });

  it("goes away when the keyboard takes over", () => {
    const { bar, fb } = mount();
    move(150, 120);
    expect(bar.hidden).toBe(false);
    document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(bar.hidden).toBe(true);
    fb.teardown();
  });

  it("hands a click between its buttons to the cell beneath", () => {
    const { wrap, bar, fb } = mount();
    move(150, 120);
    const td = document.createElement("td");
    td.dataset.rc = "1:2";
    const cell = document.createElement("input");
    td.appendChild(cell);
    const table = document.createElement("table");
    table.appendChild(document.createElement("tr")).appendChild(td);
    wrap.appendChild(table);
    const doc = document as unknown as { elementFromPoint?: (x: number, y: number) => Element | null };
    doc.elementFromPoint = () => cell; // jsdom does no layout
    const down = new MouseEvent("mousedown", { bubbles: true, cancelable: true, clientX: 150, clientY: 170 });
    bar.dispatchEvent(down);
    expect(down.defaultPrevented).toBe(true);
    expect(bar.hidden).toBe(true);
    expect(document.activeElement).toBe(cell);
    delete doc.elementFromPoint;
    fb.teardown();
  });
});
