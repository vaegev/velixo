import { wrap, type Remote } from "comlink";
import type { FactorialWorkerApi } from "./factorial.worker";

let worker: Remote<FactorialWorkerApi> | undefined;

/**
 * Returns the factorial web worker. It is started on first use and then reused,
 * so its factorial cache survives across custom function calls.
 */
export function getFactorialWorker(): Remote<FactorialWorkerApi> {
  worker ??= wrap<FactorialWorkerApi>(
    new Worker(new URL("./factorial.worker.ts", import.meta.url), { name: "factorial-worker" })
  );
  return worker;
}
