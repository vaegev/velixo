# TESTVELIXO.FACTORIALROW: Excel add-in

An Excel add-in built with Office.js, TypeScript and the **shared runtime**. It adds the custom function `=TESTVELIXO.FACTORIALROW(N)`, which returns the factorials **0!, 1!, …, N!** as a dynamic array. The array spills into a row, or into a column if you choose that in the add-in's task pane.

## What is implemented

| Requirement                                                      | Where                                                                                         |
| ---------------------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| `FACTORIALROW` in the `TESTVELIXO` namespace, spill range        | [`src/functions/functions.ts`](src/functions/functions.ts), [`manifest.xml`](manifest.xml)    |
| Office.js, shared runtime, TypeScript                            | [`manifest.xml`](manifest.xml) (`SharedRuntime 1.1`, `<Runtime lifetime="long">`)             |
| Optional 1: task pane with a row/column toggle that recalculates | [`src/taskpane/`](src/taskpane), [`src/office/recalculation.ts`](src/office/recalculation.ts) |
| Optional 2: setting survives a page reload                       | [`src/office/workbookSettings.ts`](src/office/workbookSettings.ts)                            |
| Optional 3: each n! is calculated only once                      | [`src/domain/factorial.ts`](src/domain/factorial.ts)                                          |
| Optional 4: N up to 500 without losing precision                 | [`src/domain/excelValue.ts`](src/domain/excelValue.ts)                                        |
| Optional 5: computation runs in a web worker                     | [`src/worker/`](src/worker)                                                                   |

## Getting started

Prerequisites: Node.js 22.15 or later, and a Microsoft account to use [Excel on the web](https://www.microsoft.com/microsoft-365/free-office-online-for-the-web) (free).

```sh
npm install
npx office-addin-dev-certs install   # once: trusts a localhost HTTPS certificate (macOS asks for your password)
npm run dev-server                   # serves the add-in at https://localhost:3000
```

Then sideload the add-in into Excel on the web:

1. Open a workbook in Excel on the web.
2. Go to **Home → Add-ins → More Settings → Upload My Add-in**, then upload [`manifest.xml`](manifest.xml).
   Alternatively, run `npm start -- web --document "<workbook URL>"`, which sideloads the add-in through the URL.
3. Type `=TESTVELIXO.FACTORIALROW(5)` in a cell.
4. Open **Home → Factorial Settings** to switch between row and column output.

## Usage

| Formula                         | Result                                                                                         |
| ------------------------------- | ---------------------------------------------------------------------------------------------- |
| `=TESTVELIXO.FACTORIALROW(5)`   | `1  1  2  6  24  120`, spilled into 6 cells                                                    |
| `=TESTVELIXO.FACTORIALROW(20)`  | Numbers up to 18!, then 19! and 20! as exact text: `121645100408832000`, `2432902008176640000` |
| `=TESTVELIXO.FACTORIALROW(500)` | 501 cells; 500! is 1,135 digits of exact text                                                  |
| `=TESTVELIXO.FACTORIALROW(5.7)` | Same as `5`: decimals are truncated, as in Excel's `FACT`                                      |
| `=TESTVELIXO.FACTORIALROW(-1)`  | `#NUM!`, as for any N outside 0–500                                                            |

The task describes the result as "a spill range of N cells" but lists `[0!, 1!, …, N!]`, which is **N + 1** values. The function follows the explicit list.

## Scripts

| Command                                 | What it does                                                     |
| --------------------------------------- | ---------------------------------------------------------------- |
| `npm run dev-server`                    | HTTPS dev server on port 3000                                    |
| `npm start` / `npm stop`                | Sideload into desktop Excel (or `npm start -- web --document …`) |
| `npm test` / `npm run test:coverage`    | Unit and component tests (Vitest)                                |
| `npm run lint` / `npm run format:check` | ESLint (Office add-in rules) / Prettier                          |
| `npm run typecheck`                     | `tsc --noEmit`                                                   |
| `npm run build`                         | Production build into `dist/`                                    |
| `npm run validate`                      | Validate `manifest.xml` with Microsoft's validation service      |

## Architecture

```text
            Excel                                       Task pane (React + Fluent UI)
              │ =TESTVELIXO.FACTORIALROW(N)                │ user picks Row / Column
              ▼                                            ▼
   functions/functions.ts                        taskpane/OrientationPicker.tsx
   validate N, shape the spill                              │ setOrientation()
        │                 │ reads orientation               ▼
        │                 └──────────────────▶ settings/settingsStore.ts   (Zustand)
        │ Comlink                                  │ save              │ recalculate
        ▼                                          ▼                   ▼
   worker/factorial.worker.ts          office/workbookSettings.ts   office/recalculation.ts
   FactorialSequence cache             Excel.Workbook.settings      calculate(full) ─▶ Excel re-runs
   → toExcelValue()                                                                     FACTORIALROW
```

| Folder          | Responsibility                                                       | Depends on                     |
| --------------- | -------------------------------------------------------------------- | ------------------------------ |
| `src/domain`    | Pure logic: factorial cache, precision-safe cell values, spill shape | nothing                        |
| `src/worker`    | The web worker and the main-thread client that starts it             | `domain`, Comlink              |
| `src/office`    | Thin adapters over the Excel API: settings storage, recalculation    | Office.js                      |
| `src/settings`  | The settings store shared by the function and the task pane          | `domain`, `office`             |
| `src/functions` | Custom function entry point (metadata comes from its JSDoc)          | `domain`, `worker`, `settings` |
| `src/taskpane`  | Task pane entry point and React components                           | `settings`                     |

In a shared runtime the task pane and the custom functions run in **one** JavaScript context: the page `taskpane.html`, which loads both webpack entries. That is what lets a single store serve both of them.

## Design decisions

- **Shared state without globals.**
  - By default, webpack gives each entry on a page its own copy of every module. The task pane and the functions would then see two different stores. Microsoft's [shared-runtime state sample](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-shared-runtime-global-state) works around this with `globalThis`.
  - This project uses webpack's [`optimization.runtimeChunk: "single"`](https://webpack.js.org/configuration/optimization/#optimizationruntimechunk) instead, so the store is an ordinary module singleton.
- **Recalculation.**
  - Toggling runs `application.calculate(Excel.CalculationType.full)`. A regular recalculation (F9) only re-evaluates dirty cells, and FACTORIALROW is deliberately not volatile, so it would not run again.
  - A full calculation recalculates every formula in all open workbooks. That's fine for an explicit settings change.
  - If that ever became too expensive, two alternatives are a streaming function that pushes the re-shaped result, or `Range.calculate()` on tracked cells.
- **Persistence per workbook.**
  - The orientation is stored with [`Excel.Workbook.settings`](https://learn.microsoft.com/javascript/api/excel/excel.settingcollection). Microsoft [recommends](https://learn.microsoft.com/office/dev/add-ins/develop/persisting-add-in-state-and-settings) this over the older Common API settings and over `localStorage`.
  - Excel also stores the spilled results in the workbook, so a per-workbook setting always matches them. A per-browser setting could disagree with the saved results, and coauthors would see different shapes.
  - A change is saved first, and only then applied and recalculated. If saving fails (for example, in a read-only workbook), nothing changes, so the results never disagree with the saved setting.
  - The task pane disables the options while a change is being applied, so two changes can't interleave and an old error can't replace a newer result.
- **Startup timing.**
  - Either a formula calculation or opening the task pane can start the runtime. `loadSettings()` loads the saved orientation once, after `Office.onReady`.
  - The function and the task pane both await it, so a formula evaluated at startup still uses the saved orientation. The task pane shows a spinner until then.
  - If loading fails, the current orientation is kept, a warning is logged, and the next call tries again.
- **Precision (optional 4).**
  - Factorials are computed as `BigInt`.
  - A cell is returned as a **number** while the value fits a double exactly (≤ `Number.MAX_SAFE_INTEGER`, i.e. up to 18!). Beyond that it's returned as **exact text**.
  - Small results therefore stay usable in arithmetic, and no digit is ever lost. 18! has only 13 significant digits, so Excel's 15-digit display shows every value exactly too.
  - N is capped at 500, as the task specifies. That also keeps the spill and the text sizes reasonable; 500! has 1,135 characters, far below Excel's 32,767 limit.
- **Caching (optional 3).**
  - `FactorialSequence` is an append-only memo: n! is computed from (n−1)! only the first time any call needs it.
  - The cache lives in the worker, and the worker is started lazily and reused for the life of the runtime, so the cache persists across calls and recalculations.
  - Converting a cached value to a number or text is cheap and is redone per call.
- **Web worker (optional 5).**
  - The worker is bundled by webpack 5 from `new Worker(new URL(…, import.meta.url))`.
  - [Comlink](https://github.com/GoogleChromeLabs/comlink) gives a typed `await worker.factorials(n)`, instead of a hand-written message/job-id protocol like the one in [Microsoft's sample](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Excel-custom-functions/web-worker).
  - If the worker fails (for example, its script can't load), calls in flight are rejected, so Excel shows an error instead of `#BUSY!` forever, and the next call starts a fresh worker.
- **Input handling.**
  - Like `FACT`, negative N is invalid and decimals are truncated, so `500.9` means 500.
  - Anything outside 0–500 after truncation, including `NaN`, returns `#NUM!` with an explanatory message (`CustomFunctions.Error`).
  - Excel itself turns non-numeric text into `#VALUE!` before the function is called, because the parameter is declared as `number` in `functions.json`.
- **Metadata quirk.**
  - `functions.json` is generated from the JSDoc of `factorialRow` by `custom-functions-metadata-plugin`, which also adds the `CustomFunctions.associate` call.
  - The generator reads the signature as text: the return type must be written inline as `Promise<Array<Array<number | string>>>` to get a `matrix` result. A type alias or `(number | string)[][]` fails the build.

### Changes to Microsoft's template

The project started from [OfficeDev/Excel-Custom-Functions-Shared](https://github.com/OfficeDev/Excel-Custom-Functions-Shared), the template that `yo office` generates. The first commit is the untouched template, so `git diff` against it shows exactly what changed. Microsoft's MIT license notice for the parts adapted from the template is in [`THIRD-PARTY-NOTICES.txt`](THIRD-PARTY-NOTICES.txt).

- **Removed:**
  - the sample functions, the Outlook command code and the unified `manifest.json`;
  - the template's `.npmrc`, which points to a private Microsoft registry and breaks `npm install`;
  - Babel, core-js and the IE11 polyfills (BigInt cannot run on IE11 anyway);
  - mocha.
- **Switched:**
  - `ts-loader` replaces Babel, so the build type-checks;
  - **Vitest** replaces mocha; the code is ESM with `import.meta`, which Vitest supports natively;
  - ESLint uses a flat config, run through `office-addin-lint`.
- **Fixed:** the production build only replaced the _first_ `localhost` URL in the manifest. It now uses `replaceAll`.
- **Stack:**
  - React 19 + Fluent UI v9, Microsoft's design system for Office add-ins;
  - Zustand, whose vanilla store works outside React, which the custom function needs;
  - Comlink.

## Testing

`npm test` runs 64 tests (Vitest, jsdom, Testing Library). `npm run test:coverage` reports 100% line coverage; `src/taskpane/index.tsx` is excluded because it only bootstraps the task pane.

- **Domain:** 0!–5!, 20!, 25!, and 500! (1,135 digits, known leading digits, exactly 124 trailing zeros). Also cache reuse (`size` grows only as needed), defensive copies, rejected invalid input, the 2^53 and 18!/19! number/text boundary, and spill shapes.
- **Worker:** the exposed API, the lazy, reused worker instance that the cache depends on, and recovery when the worker fails.
- **Custom function:** row and column output, waiting for saved settings, truncation (also just above 500), N + 1 values at the 0 and 500 bounds, and `#NUM!` for invalid N (with the worker never called).
- **Integration:** the real custom function, store and worker API, with the worker API behind a real `MessageChannel`, so values make the same structured-clone round trip as in the add-in. Only the Excel adapters and the worker thread itself are replaced.
- **Office adapters:** load, save, overwrite, Excel errors, and the fallback for missing or invalid settings. They run against a small `Excel.run` fake that models Office.js batching: values can only be read after `load()` and `sync()`, and writes apply on `sync()`, so dropping either call fails the tests. `office-addin-mock` was tried and dropped, because it doesn't model `*OrNullObject` results.
- **Settings store:** a change is saved before it's applied and recalculated; a failed save changes nothing; a failed recalculation keeps the saved change and reports the error; settings load exactly once, fall back on errors (including `Office.onReady` failing) and retry after a failure.
- **Task pane:** renders the current orientation, applies the user's choice, disables the options while applying, keeps the previous choice when saving fails, and shows (and clears) errors.

Manual end-to-end check in Excel on the web:

1. `=TESTVELIXO.FACTORIALROW(5)` spills `1 1 2 6 24 120` to the right.
2. Choosing **Column** in the task pane re-spills it downwards.
3. After reloading the page, **Column** is still selected and the result is still vertical.
4. `=TESTVELIXO.FACTORIALROW(500)` returns 501 cells.
5. `=TESTVELIXO.FACTORIALROW(-1)` returns `#NUM!`.
6. The results come from the web worker: it is the only code path that computes factorials, and a failed worker returns an error instead of falling back to the main thread. (DevTools → Sources → Threads also lists `factorial-worker`.)

## Limitations and next steps

- **Coauthoring:** a toggle made by another coauthor isn't picked up live. It applies after a reload. Listening to `Workbook.onSettingsChanged` would fix that.
- **Recalculation scope:** a full calculation recalculates all open workbooks (see Design decisions).
- **Text values:** values from 19! up are text, so Excel left-aligns them and they can't be used in arithmetic. That's the trade-off for exact digits.
- **Theme:** the task pane always uses Fluent UI's light theme; it doesn't follow a dark Office theme.
- **Manifest validation in CI:** `npm run validate` calls Microsoft's online validation service, so it's run locally rather than in CI, which would then depend on an external service.
- **Production deployment:** replace `https://www.contoso.com/` in [`webpack.config.js`](webpack.config.js) and the `SupportUrl` in the manifest.
- **`npm audit` warnings:** they come from Microsoft's dev tooling behind `npm start`: `office-addin-debugging` → `@microsoft/m365agentstoolkit-cli`, which pins vulnerable major versions of `@azure/msal-node` and `glob`. Even the latest releases pin them, so `npm audit fix` can't resolve them. None of it ends up in the add-in bundle.

## AI assistance disclosure

I used an **AI coding agent** (an LLM-based assistant that reads the repository, runs commands and edits files) throughout this task. This is how I worked with it:

1. **Planning.**
   - I gave it the task text and asked for a plan first.
   - It read Microsoft's docs and template, and the source of the custom-functions metadata generator. That's where it found the "inline return type" quirk and the per-entry module duplication.
   - It proposed the architecture and the decisions above: per-workbook persistence, per-cell number/text precision, N + 1 cells, Vitest. I reviewed and approved them, and cut the research phase short when it took longer than needed.
2. **Implementation.**
   - It scaffolded from the official template and built the add-in in milestones. After each one it ran lint, type-check, tests and build, and it committed each milestone.
3. **Problems found and fixed along the way:**
   - `npm install` failed with a 401 because of the template's private-registry `.npmrc`, so the file was removed.
   - `office-addin-lint` (ESLint 10) crashed on `eslint-plugin-react`'s React version detection, so the React version is pinned in the config.
   - Vitest 5 clears mock call history before each test, which broke a test that checked the worker's `expose` call. The test was rewritten.
   - `office-addin-mock` copies its input and treats `isNullObject` as a property that must be loaded, so the Office adapter tests use small hand-written fakes instead.
   - Removing the placeholder `SupportUrl` made Microsoft's manifest validation fail, so it was restored.
   - The AI wrote a meaningless assertion in the 500! test. It was caught and replaced before the first test run.
4. **Review.**
   - Before submitting, I asked it to check the repository for malicious code and to review it against the task's requirements and evaluation criteria. It found nothing malicious.
   - Based on the review, it restored Microsoft's license notice for the template code (`THIRD-PARTY-NOTICES.txt`) and changed `eslint.config.mjs` so it no longer imports `eslint`, which isn't a dependency of this project.
   - It first suggested `npm audit fix` for the reported vulnerabilities. That fixed nothing, because Microsoft's latest dev tooling pins the vulnerable versions, so they're documented under Limitations instead.
   - A second review pass produced a list of findings. It fixed these:
     - a failed save no longer leaves an unsaved orientation applied;
     - the task pane can't start a second change while one is in flight;
     - a failed settings load is retried instead of being kept for the rest of the session;
     - a failed worker no longer leaves calls hanging;
     - N is now truncated before the 500 check;
     - the adapter tests' fake now enforces `load()`/`sync()`, and an integration test was added.
   - It declined two findings and documented its reasons above: a `typeof` check on N (Excel already enforces the `number` type) and dark-theme support.
5. **My part.**
   - I approved the plan and its design decisions.
   - The end-to-end check in Excel on the web (see Testing) was driven by the AI in my own Chrome browser, through a browser-automation extension. I signed in, uploaded `manifest.xml` through the file picker and trusted the local HTTPS certificate myself; it typed the formulas, toggled the task pane, reloaded the page and read the results.
   - That check found one setup problem: `office-addin-dev-certs install` reported the certificate as trusted when its CA was only present in the keychain, without a trust setting, so Chrome blocked `https://localhost:3000`. Marking the CA as trusted in Keychain Access fixed it.
