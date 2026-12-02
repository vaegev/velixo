import officeAddins from "eslint-plugin-office-addins";
import reactHooks from "eslint-plugin-react-hooks";
import tseslint from "typescript-eslint";

// A plain array, not defineConfig(): eslint isn't a direct dependency (office-addin-lint brings
// its own), so importing "eslint/config" would load whatever version npm happens to hoist.
export default [
  { ignores: ["dist/", "coverage/"] },
  ...officeAddins.configs.react,
  ...tseslint.configs.recommended,
  reactHooks.configs.flat["recommended-latest"],
  {
    // Explicit, because eslint-plugin-react's version detection uses an API that ESLint 10 removed.
    settings: { react: { version: "19.3" } },
    rules: {
      // Not needed with the automatic JSX runtime ("jsx": "react-jsx").
      "react/react-in-jsx-scope": "off",
    },
  },
];
