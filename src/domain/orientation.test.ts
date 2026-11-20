import { describe, expect, it } from "vitest";
import { isOrientation, toSpill } from "./orientation";

describe("toSpill", () => {
  it("shapes values as a single row", () => {
    expect(toSpill([1, 2, 3], "row")).toEqual([[1, 2, 3]]);
  });

  it("shapes values as a single column", () => {
    expect(toSpill([1, 2, 3], "column")).toEqual([[1], [2], [3]]);
  });
});

describe("isOrientation", () => {
  it.each(["row", "column"])("accepts %j", (value) => {
    expect(isOrientation(value)).toBe(true);
  });

  it.each(["Row", "", null, undefined, 1])("rejects %j", (value) => {
    expect(isOrientation(value)).toBe(false);
  });
});
