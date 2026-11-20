import { expose } from "comlink";
import { toExcelValue } from "../domain/excelValue";
import { FactorialSequence } from "../domain/factorial";

// Lives as long as the worker, which lives as long as the add-in's shared runtime.
const sequence = new FactorialSequence();

export const factorialWorkerApi = {
  /** Returns 0!, 1!, …, n! as Excel cell values. */
  factorials(n: number): (number | string)[] {
    return sequence.upTo(n).map(toExcelValue);
  },
};

export type FactorialWorkerApi = typeof factorialWorkerApi;

expose(factorialWorkerApi);
