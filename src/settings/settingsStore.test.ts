import { beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("../office/workbookSettings", () => ({
  loadOrientation: vi.fn(),
  saveOrientation: vi.fn(),
}));
vi.mock("../office/recalculation", () => ({ recalculateWorkbook: vi.fn() }));

/** Fresh module instances per test, because the store and loadSettings() are runtime singletons. */
async function importModules() {
  const { settingsStore, loadSettings } = await import("./settingsStore");
  const { loadOrientation, saveOrientation } = await import("../office/workbookSettings");
  const { recalculateWorkbook } = await import("../office/recalculation");
  return {
    settingsStore,
    loadSettings,
    loadOrientation: vi.mocked(loadOrientation),
    saveOrientation: vi.mocked(saveOrientation),
    recalculateWorkbook: vi.mocked(recalculateWorkbook),
  };
}

beforeEach(() => {
  vi.resetModules();
  vi.stubGlobal("Office", { onReady: vi.fn(async () => ({})) });
});

describe("settingsStore", () => {
  it("starts with the row orientation", async () => {
    const { settingsStore } = await importModules();

    expect(settingsStore.getState().orientation).toBe("row");
  });

  it("applies a new orientation: updates the state, saves it and recalculates", async () => {
    const { settingsStore, saveOrientation, recalculateWorkbook } = await importModules();

    await settingsStore.getState().setOrientation("column");

    expect(settingsStore.getState().orientation).toBe("column");
    expect(saveOrientation).toHaveBeenCalledWith("column");
    expect(recalculateWorkbook).toHaveBeenCalledOnce();
  });

  it("still recalculates, but reports the error, when saving fails", async () => {
    const { settingsStore, saveOrientation, recalculateWorkbook } = await importModules();
    saveOrientation.mockRejectedValue(new Error("The workbook is read-only."));

    await expect(settingsStore.getState().setOrientation("column")).rejects.toThrow(
      "The workbook is read-only."
    );
    expect(recalculateWorkbook).toHaveBeenCalledOnce();
  });
});

describe("loadSettings", () => {
  it("loads the saved orientation once Office is ready", async () => {
    const { settingsStore, loadSettings, loadOrientation } = await importModules();
    loadOrientation.mockResolvedValue("column");

    await loadSettings();

    expect(Office.onReady).toHaveBeenCalled();
    expect(settingsStore.getState().orientation).toBe("column");
  });

  it("loads only once, however often it is awaited", async () => {
    const { loadSettings, loadOrientation } = await importModules();
    loadOrientation.mockResolvedValue("column");

    await Promise.all([loadSettings(), loadSettings()]);
    await loadSettings();

    expect(loadOrientation).toHaveBeenCalledOnce();
  });

  it("keeps the default orientation when loading fails", async () => {
    const { settingsStore, loadSettings, loadOrientation } = await importModules();
    loadOrientation.mockRejectedValue(new Error("Excel is busy."));
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});

    await expect(loadSettings()).resolves.toBeUndefined();

    expect(settingsStore.getState().orientation).toBe("row");
    expect(warn).toHaveBeenCalled();
  });
});
