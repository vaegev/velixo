import { describe, expect, it, vi } from "vitest";
import { wrap } from "comlink";
import { getFactorialWorker } from "./factorialWorker";

vi.mock("comlink", () => ({ wrap: vi.fn((worker: unknown) => ({ worker })) }));

class FakeWorker {
  constructor(readonly url: URL) {}
}

describe("getFactorialWorker", () => {
  it("starts the worker on first use and reuses it afterwards", () => {
    vi.stubGlobal("Worker", FakeWorker);

    const first = getFactorialWorker();
    const second = getFactorialWorker();

    expect(second).toBe(first);
    expect(wrap).toHaveBeenCalledOnce();
    expect(vi.mocked(wrap).mock.calls[0][0]).toBeInstanceOf(FakeWorker);
  });
});
