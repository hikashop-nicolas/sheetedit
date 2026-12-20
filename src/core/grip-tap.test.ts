import { beforeAll, describe, expect, it } from "vitest";
import { blankWorkbookBytes } from "./blank";
import { createSheetEditor } from "./editor";

// On a phone the selection's corner grips have a 44px target that reaches into the neighbouring
// cells. Tapping the cell below or beside the selection near that corner was taken as a grip
// gesture: the tapped cell was not selected and the touch bar popped up instead.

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

function pointer(type: string, target: EventTarget, x: number, y: number): void {
  const e = new MouseEvent(type, { bubbles: true, cancelable: true, clientX: x, clientY: y, buttons: type === "pointerup" ? 0 : 1 });
  Object.defineProperties(e, { pointerType: { value: "touch" }, pointerId: { value: 3 }, isPrimary: { value: true } });
  target.dispatchEvent(e);
}

describe("a tap on a grip's edge", () => {
  it("selects the cell under the finger", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    createSheetEditor(host, blankWorkbookBytes("xlsx"));
    await frame();
    const td = (rc: string) => host.querySelector(`td[data-rc="${rc}"]`) as HTMLElement;
    const grid = host.querySelector(".sheetedit-grid")!;
    // jsdom has no layout: say what lies under the finger.
    const doc = document as unknown as { elementsFromPoint?: (x: number, y: number) => Element[] };
    let under: Element[] = [td("2:1").querySelector("input")!, td("2:1"), grid];
    doc.elementsFromPoint = () => under;
    pointer("pointerdown", td("2:1"), 10, 10); // a finger: the selection gets grips
    pointer("pointerup", window, 10, 10);
    td("2:1").querySelector("input")!.focus();
    const grip = td("2:1").querySelector(".sheetedit-grip-br");
    expect(grip, "the selected cell has its grip").not.toBeNull();
    under = [grip!, td("3:1").querySelector("input")!, td("3:1"), grid]; // the grip, over the cell below
    pointer("pointerdown", grip!, 50, 50);
    pointer("pointerup", window, 51, 50);
    delete doc.elementsFromPoint;
    expect(document.activeElement).toBe(td("3:1").querySelector("input"));
    expect(host.querySelector(".sheetedit-touchbar"), "no touch bar for a tap").toBeNull();
  });

  it("steps aside while the cell is typed into", async () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    createSheetEditor(host, blankWorkbookBytes("xlsx"));
    await frame();
    const td = host.querySelector('td[data-rc="2:1"]') as HTMLElement;
    const doc = document as unknown as { elementsFromPoint?: (x: number, y: number) => Element[] };
    doc.elementsFromPoint = () => [td.querySelector("input")!, td];
    pointer("pointerdown", td, 10, 10);
    pointer("pointerup", window, 10, 10);
    delete doc.elementsFromPoint;
    const wrap = host.querySelector(".sheetedit-wrap")!;
    expect(wrap.classList.contains("sheetedit-cell-editing")).toBe(false);
    td.querySelector("input")!.focus();
    td.querySelector("input")!.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
    expect(wrap.classList.contains("sheetedit-cell-editing"), "typing: grips hidden").toBe(true);
    td.querySelector("input")!.blur(); // the finger moves on
    await frame();
    expect(wrap.classList.contains("sheetedit-cell-editing"), "done: grips back").toBe(false);
  });
});
