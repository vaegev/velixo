import { describe, expect, it, vi } from "vitest";
import { loadOrientation, saveOrientation } from "./workbookSettings";

/**
 * Stubs Excel.run with a minimal model of Office.js batching: a setting's value can only be read
 * after load() and sync(), and add() only takes effect on sync(). Returns the stored settings.
 */
function mockWorkbookSettings() {
  const stored = new Map<string, unknown>();
  vi.stubGlobal("Excel", {
    run: async (batch: (context: unknown) => Promise<unknown>) => {
      const queued: (() => void)[] = [];
      const context = {
        workbook: {
          settings: {
            add: (key: string, value: unknown) => queued.push(() => stored.set(key, value)),
            getItemOrNullObject: (key: string) => {
              let loaded = false;
              const whenLoaded = <T>(read: () => T) => {
                if (!loaded) throw new Error("PropertyNotLoaded: call load() and sync() first.");
                return read();
              };
              return {
                load: (property: string) => queued.push(() => (loaded = property === "value")),
                get isNullObject() {
                  return whenLoaded(() => !stored.has(key));
                },
                get value() {
                  return whenLoaded(() => stored.get(key));
                },
              };
            },
          },
        },
        sync: async () => queued.splice(0).forEach((apply) => apply()),
      };
      return batch(context);
    },
  });
  return stored;
}

describe("workbook settings", () => {
  it("loads the default orientation when none is saved", async () => {
    mockWorkbookSettings();

    await expect(loadOrientation()).resolves.toBe("row");
  });

  it("loads the orientation that was saved", async () => {
    const stored = mockWorkbookSettings();

    await saveOrientation("column");

    expect([...stored.values()]).toEqual(["column"]);
    await expect(loadOrientation()).resolves.toBe("column");
  });

  it("overwrites a previously saved orientation", async () => {
    const stored = mockWorkbookSettings();

    await saveOrientation("column");
    await saveOrientation("row");

    expect([...stored.values()]).toEqual(["row"]);
    await expect(loadOrientation()).resolves.toBe("row");
  });

  it("loads the default when the saved value is not an orientation", async () => {
    const stored = mockWorkbookSettings();
    await saveOrientation("column");
    const [key] = stored.keys();
    stored.set(key, "diagonal");

    await expect(loadOrientation()).resolves.toBe("row");
  });

  it("passes on errors from Excel", async () => {
    vi.stubGlobal("Excel", { run: () => Promise.reject(new Error("Excel is busy.")) });

    await expect(loadOrientation()).rejects.toThrow("Excel is busy.");
    await expect(saveOrientation("column")).rejects.toThrow("Excel is busy.");
  });
});
