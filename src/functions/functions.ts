import { toSpill } from "../domain/orientation";
import { getFactorialWorker } from "../worker/factorialWorker";

/** Largest supported N. 500! already has 1,135 digits. */
export const MAX_N = 500;

// The return type is spelled out inline on purpose: the custom functions metadata generator reads
// it syntactically, so a type alias or `(number | string)[][]` would break functions.json.

/**
 * Returns the factorials 0!, 1!, …, N! as a dynamic array that spills into a row.
 * @customfunction FACTORIALROW
 * @param n The last factorial to return, from 0 to 500. Decimals are truncated.
 * @returns The factorials 0! to N!. Values too large to be stored exactly as numbers are returned as text.
 */
export async function factorialRow(n: number): Promise<Array<Array<number | string>>> {
  if (!(n >= 0 && n <= MAX_N)) {
    throw new CustomFunctions.Error(
      CustomFunctions.ErrorCode.invalidNumber,
      `N must be a number from 0 to ${MAX_N}.`
    );
  }

  const values = await getFactorialWorker().factorials(Math.trunc(n));
  return toSpill(values, "row");
}
