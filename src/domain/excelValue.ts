const MAX_EXACT_NUMBER = BigInt(Number.MAX_SAFE_INTEGER);

/**
 * Converts an integer to an Excel cell value without losing precision.
 * Excel stores numbers as doubles, which hold integers exactly only up to Number.MAX_SAFE_INTEGER,
 * so anything larger is returned as decimal text. For factorials, 18! is the last number and
 * 19! the first text.
 */
export function toExcelValue(value: bigint): number | string {
  return value <= MAX_EXACT_NUMBER ? Number(value) : value.toString();
}
