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

  it("applies a new orientation: saves it first, then updates the state and recalculates", async () => {
    const { settingsStore, saveOrientation, recalculateWorkbook } = await importModules();

    await settingsStore.getState().setOrientation("column");

    expect(settingsStore.getState().orientation).toBe("column");
    expect(saveOrientation).toHaveBeenCalledWith("column");
    expect(recalculateWorkbook).toHaveBeenCalledOnce();
    expect(saveOrientation.mock.invocationCallOrder[0]).toBeLessThan(
      recalculateWorkbook.mock.invocationCallOrder[0]
    );
  });

  it("keeps the previous orientation and does not recalculate when saving fails", async () => {
    const { settingsStore, saveOrientation, recalculateWorkbook } = await importModules();
    saveOrientation.mockRejectedValue(new Error("The workbook is read-only."));

    await expect(settingsStore.getState().setOrientation("column")).rejects.toThrow(
      "The workbook is read-only."
    );
    expect(settingsStore.getState().orientation).toBe("row");
    expect(recalculateWorkbook).not.toHaveBeenCalled();
  });

  it("keeps the saved orientation but reports the error when recalculation fails", async () => {
    const { settingsStore, recalculateWorkbook } = await importModules();
    recalculateWorkbook.mockRejectedValue(new Error("Excel is busy."));

    await expect(settingsStore.getState().setOrientation("column")).rejects.toThrow(
      "Excel is busy."
    );
    expect(settingsStore.getState().orientation).toBe("column");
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

  it("keeps the default orientation when Office never becomes ready", async () => {
    const { settingsStore, loadSettings, loadOrientation } = await importModules();
    vi.mocked(Office.onReady).mockRejectedValue(new Error("Office.js failed to load."));
    vi.spyOn(console, "warn").mockImplementation(() => {});

    await expect(loadSettings()).resolves.toBeUndefined();

    expect(settingsStore.getState().orientation).toBe("row");
    expect(loadOrientation).not.toHaveBeenCalled();
  });

  it("retries on the next call after a failed load", async () => {
    const { settingsStore, loadSettings, loadOrientation } = await importModules();
    loadOrientation.mockRejectedValueOnce(new Error("Excel is busy.")).mockResolvedValue("column");
    vi.spyOn(console, "warn").mockImplementation(() => {});

    await loadSettings();
    await loadSettings();

    expect(loadOrientation).toHaveBeenCalledTimes(2);
    expect(settingsStore.getState().orientation).toBe("column");
  });
});
