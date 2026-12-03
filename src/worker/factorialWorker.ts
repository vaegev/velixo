import { wrap } from "comlink";
import type { FactorialWorkerApi } from "./factorial.worker";

export interface FactorialWorker {
  factorials(n: number): Promise<ReturnType<FactorialWorkerApi["factorials"]>>;
}

let worker: FactorialWorker | undefined;

/**
 * Returns the factorial web worker. It is started on first use and then reused, so its factorial
 * cache survives across custom function calls.
 */
export function getFactorialWorker(): FactorialWorker {
  worker ??= startWorker();
  return worker;
}

/**
 * If the worker fails (e.g. its script can't load), calls in flight are rejected instead of
 * hanging, which Excel would show as #BUSY! forever, and the next call starts a fresh worker.
 */
function startWorker(): FactorialWorker {
  const thread = new Worker(new URL("./factorial.worker.ts", import.meta.url), {
    name: "factorial-worker",
  });
  const api = wrap<FactorialWorkerApi>(thread);
  const failure = new Promise<never>((_, reject) => {
    thread.addEventListener(
      "error",
      (event) => {
        worker = undefined;
        thread.terminate();
        reject(new Error(`The factorial worker failed: ${event.message || "it did not start"}`));
      },
      { once: true }
    );
  });
  failure.catch(() => {}); // Only calls in flight at that moment need to see the failure.

  return { factorials: (n) => Promise.race([api.factorials(n), failure]) };
}
