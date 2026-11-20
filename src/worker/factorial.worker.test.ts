import { describe, expect, it, vi } from "vitest";
import { factorialWorkerApi } from "./factorial.worker";

const exposed = vi.hoisted(() => ({ api: undefined as unknown }));
vi.mock("comlink", () => ({
  expose: (api: unknown) => {
    exposed.api = api;
  },
}));

describe("factorial worker", () => {
  it("exposes its API to the main thread", () => {
    expect(exposed.api).toBe(factorialWorkerApi);
  });

  it("returns 0! through n! as numbers up to 18! and as exact text from 19!", () => {
    const values = factorialWorkerApi.factorials(20);

    expect(values).toHaveLength(21);
    expect(values.slice(0, 6)).toEqual([1, 1, 2, 6, 24, 120]);
    expect(values[18]).toBe(6402373705728000);
    expect(values[19]).toBe("121645100408832000");
    expect(values[20]).toBe("2432902008176640000");
  });
});
