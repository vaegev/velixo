import { describe, expect, it } from "vitest";
import { FactorialSequence } from "./factorial";

describe("FactorialSequence", () => {
  it("returns 0! through n!", () => {
    expect(new FactorialSequence().upTo(5)).toEqual([1n, 1n, 2n, 6n, 24n, 120n]);
  });

  it("returns just 0! for n = 0", () => {
    expect(new FactorialSequence().upTo(0)).toEqual([1n]);
  });

  it("computes large factorials exactly", () => {
    const factorials = new FactorialSequence().upTo(500);

    expect(factorials[20]).toBe(2432902008176640000n);
    expect(factorials[25]).toBe(15511210043330985984000000n);

    const fiveHundred = factorials[500].toString();
    expect(fiveHundred).toHaveLength(1135);
    expect(fiveHundred.startsWith("1220136825991110068701238785423046926253")).toBe(true);
    expect(fiveHundred).toMatch(/[1-9]0{124}$/); // exactly 124 trailing zeros
  });

  it("computes each factorial only once", () => {
    const sequence = new FactorialSequence();

    sequence.upTo(10);
    expect(sequence.size).toBe(11);

    sequence.upTo(4);
    expect(sequence.size).toBe(11);

    sequence.upTo(12);
    expect(sequence.size).toBe(13);
  });

  it("returns a copy, so callers cannot corrupt the cache", () => {
    const sequence = new FactorialSequence();

    sequence.upTo(3).fill(0n);

    expect(sequence.upTo(3)).toEqual([1n, 1n, 2n, 6n]);
  });

  it.each([-1, 1.5, NaN, Infinity])("rejects n = %d instead of computing", (n) => {
    const sequence = new FactorialSequence();

    expect(() => sequence.upTo(n)).toThrow(RangeError);
    expect(sequence.size).toBe(1);
  });
});
