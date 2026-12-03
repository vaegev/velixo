import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    environment: "jsdom",
    setupFiles: ["src/setupTests.ts"],
    mockReset: true,
    restoreMocks: true,
    unstubGlobals: true,
    coverage: {
      include: ["src/**/*.{ts,tsx}"],
      // index.tsx only bootstraps the task pane; it is covered by the manual test in Excel.
      exclude: ["src/**/*.test.{ts,tsx}", "src/setupTests.ts", "src/taskpane/index.tsx"],
    },
  },
});
