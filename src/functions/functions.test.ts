import { beforeEach, describe, expect, it, vi } from "vitest";
import { factorialRow, MAX_N } from "./functions";

const factorials = vi.hoisted(() => vi.fn());
vi.mock("../worker/factorialWorker", () => ({ getFactorialWorker: () => ({ factorials }) }));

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
  factorials.mockReset();
  factorials.mockImplementation(async (n: number) => Array.from({ length: n + 1 }, (_, i) => i));
});

describe("FACTORIALROW", () => {
  it("spills 0! through N! into a row", async () => {
    factorials.mockResolvedValue([1, 1, 2, 6]);

    await expect(factorialRow(3)).resolves.toEqual([[1, 1, 2, 6]]);
    expect(factorials).toHaveBeenCalledWith(3);
  });

  it("truncates decimals, like Excel's FACT", async () => {
    await factorialRow(3.9);

    expect(factorials).toHaveBeenCalledWith(3);
  });

  it.each([0, MAX_N])("accepts the bound N = %d", async (n) => {
    await expect(factorialRow(n)).resolves.toBeDefined();
  });

  it.each([-1, -0.5, MAX_N + 0.5, NaN, Infinity])("returns #NUM! for N = %d", async (n) => {
    await expect(factorialRow(n)).rejects.toMatchObject({
      code: "#NUM!",
      message: `N must be a number from 0 to ${MAX_N}.`,
    });
    expect(factorials).not.toHaveBeenCalled();
  });
});
