import { beforeEach, describe, expect, it, vi } from "vitest";
import type { Orientation } from "../domain/orientation";
import { factorialRow, MAX_N } from "./functions";

const { factorials, loadSettings, settings } = vi.hoisted(() => ({
  factorials: vi.fn(),
  loadSettings: vi.fn(),
  settings: { orientation: "row" as Orientation },
}));
vi.mock("../worker/factorialWorker", () => ({ getFactorialWorker: () => ({ factorials }) }));
vi.mock("../settings/settingsStore", () => ({
  loadSettings,
  settingsStore: { getState: () => settings },
}));

class CustomFunctionError extends Error {
  constructor(
    readonly code: string,
    message?: string
  ) {
    super(message);
  }
}

beforeEach(() => {
  vi.stubGlobal("CustomFunctions", {
    Error: CustomFunctionError,
    ErrorCode: { invalidNumber: "#NUM!" },
  });
  settings.orientation = "row";
  loadSettings.mockResolvedValue(undefined);
  factorials.mockReset();
  factorials.mockImplementation(async (n: number) => Array.from({ length: n + 1 }, (_, i) => i));
});

describe("FACTORIALROW", () => {
  it("spills 0! through N! into a row", async () => {
    factorials.mockResolvedValue([1, 1, 2, 6]);

    await expect(factorialRow(3)).resolves.toEqual([[1, 1, 2, 6]]);
    expect(factorials).toHaveBeenCalledWith(3);
  });

  it("spills into a column when that orientation is selected", async () => {
    factorials.mockResolvedValue([1, 1, 2, 6]);
    settings.orientation = "column";

    await expect(factorialRow(3)).resolves.toEqual([[1], [1], [2], [6]]);
  });

  it("uses the saved orientation even when called before the settings have loaded", async () => {
    factorials.mockResolvedValue([1, 1]);
    loadSettings.mockImplementation(async () => {
      settings.orientation = "column";
    });

    await expect(factorialRow(1)).resolves.toEqual([[1], [1]]);
  });

  it.each([
    [3.9, 3],
    [MAX_N + 0.5, MAX_N],
  ])("truncates N = %d to %d, like Excel's FACT", async (n, truncated) => {
    await factorialRow(n);

    expect(factorials).toHaveBeenCalledWith(truncated);
  });

  it.each([0, MAX_N])("returns N + 1 values at the bound N = %d", async (n) => {
    const [row] = await factorialRow(n);

    expect(row).toHaveLength(n + 1);
  });

  it.each([-1, -0.5, MAX_N + 1, NaN, Infinity])("returns #NUM! for N = %d", async (n) => {
    await expect(factorialRow(n)).rejects.toMatchObject({
      code: "#NUM!",
      message: `N must be a number from 0 to ${MAX_N}.`,
    });
    expect(factorials).not.toHaveBeenCalled();
  });
});
