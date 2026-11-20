export type Orientation = "row" | "column";

export const DEFAULT_ORIENTATION: Orientation = "row";

export function isOrientation(value: unknown): value is Orientation {
  return value === "row" || value === "column";
}

/** Shapes values as a 2-D array that Excel spills to the right ("row") or downwards ("column"). */
export function toSpill<T>(values: readonly T[], orientation: Orientation): T[][] {
  return orientation === "row" ? [[...values]] : values.map((value) => [value]);
}
