import { beforeEach, describe, expect, it, vi } from "vitest";

// A worker that never answers, like one whose script failed to load.
vi.mock("comlink", () => ({ wrap: vi.fn(() => ({ factorials: () => new Promise(() => {}) })) }));

class FakeWorker extends EventTarget {
  terminate = vi.fn();
}

/** Fresh module instances per test, because the worker is a runtime singleton. */
async function importModules() {
  const { getFactorialWorker } = await import("./factorialWorker");
  const { wrap } = await import("comlink");
  return { getFactorialWorker, wrap: vi.mocked(wrap) };
}

beforeEach(() => {
  vi.resetModules();
  vi.stubGlobal("Worker", FakeWorker);
});

describe("getFactorialWorker", () => {
  it("starts the worker on first use and reuses it afterwards", async () => {
    const { getFactorialWorker, wrap } = await importModules();

    expect(getFactorialWorker()).toBe(getFactorialWorker());
    expect(wrap).toHaveBeenCalledOnce();
    expect(wrap.mock.calls[0][0]).toBeInstanceOf(FakeWorker);
  });

  it.each([
    [new ErrorEvent("error", { message: "Script failed to load" }), "Script failed to load"],
    [new Event("error"), "it did not start"],
  ])(
    "rejects pending calls and starts a fresh worker when the worker fails",
    async (event, reason) => {
      const { getFactorialWorker, wrap } = await importModules();
      const failing = getFactorialWorker();
      const pending = failing.factorials(5);
      const thread = wrap.mock.calls[0][0] as unknown as FakeWorker;

      thread.dispatchEvent(event);

      await expect(pending).rejects.toThrow(`The factorial worker failed: ${reason}`);
      expect(thread.terminate).toHaveBeenCalled();
      expect(getFactorialWorker()).not.toBe(failing);
    }
  );
});
