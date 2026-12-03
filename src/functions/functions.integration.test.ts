import { beforeEach, describe, expect, it, vi } from "vitest";
import { settingsStore } from "../settings/settingsStore";
import { factorialRow } from "./functions";

// Only the Excel adapters and the worker *thread* are replaced: the worker's real API runs behind a
// real MessageChannel, so values make the same structured-clone round trip as in the add-in.
vi.mock("../office/workbookSettings", () => ({
  loadOrientation: vi.fn(async () => "row"),
  saveOrientation: vi.fn(async () => {}),
}));
vi.mock("../office/recalculation", () => ({ recalculateWorkbook: vi.fn(async () => {}) }));
vi.mock("../worker/factorialWorker", async () => {
  const { expose, wrap } = await vi.importActual<typeof import("comlink")>("comlink");
  const { factorialWorkerApi } = await import("../worker/factorial.worker");
  const { port1, port2 } = new MessageChannel();
  expose(factorialWorkerApi, port1);
  const worker = wrap<typeof factorialWorkerApi>(port2);
  return { getFactorialWorker: () => worker };
});

beforeEach(() => {
  vi.stubGlobal("Office", { onReady: async () => ({}) });
  vi.stubGlobal("CustomFunctions", { Error, ErrorCode: { invalidNumber: "#NUM!" } });
});

describe("FACTORIALROW through the store and the worker API", () => {
  it("returns exact factorials: numbers up to 18!, text beyond", async () => {
    const [row] = await factorialRow(20);

    expect(row).toHaveLength(21);
    expect(row.slice(0, 6)).toEqual([1, 1, 2, 6, 24, 120]);
    expect(row[18]).toBe(6402373705728000);
    expect(row.slice(19)).toEqual(["121645100408832000", "2432902008176640000"]);
  });

  it("returns 501 values for N = 500, ending with all 1,135 digits of 500!", async () => {
    const [row] = await factorialRow(500);

    expect(row).toHaveLength(501);
    expect(String(row[500])).toHaveLength(1135);
  });

  it("spills into a column once that orientation is chosen", async () => {
    await settingsStore.getState().setOrientation("column");

    await expect(factorialRow(3)).resolves.toEqual([[1], [1], [2], [6]]);
  });
});
