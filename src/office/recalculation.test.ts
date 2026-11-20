import { describe, expect, it, vi } from "vitest";
import { recalculateWorkbook } from "./recalculation";

describe("recalculateWorkbook", () => {
  it("runs a full calculation, which re-evaluates custom functions", async () => {
    const calculate = vi.fn();
    const sync = vi.fn(async () => {});
    vi.stubGlobal("Excel", {
      CalculationType: { full: "Full", recalculate: "Recalculate" },
      run: async (batch: (context: unknown) => Promise<void>) =>
        batch({ workbook: { application: { calculate } }, sync }),
    });

    await recalculateWorkbook();

    expect(calculate).toHaveBeenCalledWith("Full");
    expect(sync).toHaveBeenCalled();
  });
});
