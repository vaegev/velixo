import { describe, expect, it, vi } from "vitest";
import { loadOrientation, saveOrientation } from "./workbookSettings";

/** Stubs Excel.run with a workbook whose settings live in the returned map. */
function mockWorkbookSettings() {
  const settings = new Map<string, unknown>();
  const context = {
    workbook: {
      settings: {
        add: (key: string, value: unknown) => settings.set(key, value),
        getItemOrNullObject: (key: string) => ({
          load: vi.fn(),
          isNullObject: !settings.has(key),
          value: settings.get(key),
        }),
      },
    },
    sync: vi.fn(async () => {}),
  };
  vi.stubGlobal("Excel", {
    run: async (batch: (ctx: typeof context) => Promise<unknown>) => batch(context),
  });
  return settings;
}

describe("workbook settings", () => {
  it("loads the default orientation when none is saved", async () => {
    mockWorkbookSettings();

    await expect(loadOrientation()).resolves.toBe("row");
  });

  it("loads the orientation that was saved", async () => {
    const settings = mockWorkbookSettings();

    await saveOrientation("column");

    expect([...settings.values()]).toEqual(["column"]);
    await expect(loadOrientation()).resolves.toBe("column");
  });

  it("loads the default when the saved value is not an orientation", async () => {
    const settings = mockWorkbookSettings();
    await saveOrientation("column");
    const [key] = settings.keys();
    settings.set(key, "diagonal");

    await expect(loadOrientation()).resolves.toBe("row");
  });
});
