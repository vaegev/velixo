import { describe, expect, it } from "vitest";
import { toExcelValue } from "./excelValue";

describe("toExcelValue", () => {
  it("returns numbers within the safe integer range", () => {
    expect(toExcelValue(0n)).toBe(0);
    expect(toExcelValue(120n)).toBe(120);
    expect(toExcelValue(BigInt(Number.MAX_SAFE_INTEGER))).toBe(Number.MAX_SAFE_INTEGER);
  });

  it("returns exact decimal text beyond the safe integer range", () => {
    expect(toExcelValue(BigInt(Number.MAX_SAFE_INTEGER) + 1n)).toBe("9007199254740992");
  });

  it("keeps 18! as a number and returns 19! as text", () => {
    expect(toExcelValue(6402373705728000n)).toBe(6402373705728000);
    expect(toExcelValue(121645100408832000n)).toBe("121645100408832000");
  });
});
