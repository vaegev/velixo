import { FluentProvider, Spinner, webLightTheme } from "@fluentui/react-components";
import { StrictMode, type ReactNode } from "react";
import { createRoot } from "react-dom/client";
import { loadSettings } from "../settings/settingsStore";
import { App } from "./App";

const root = createRoot(document.getElementById("container")!);

function render(content: ReactNode) {
  root.render(
    <StrictMode>
      <FluentProvider theme={webLightTheme}>{content}</FluentProvider>
    </StrictMode>
  );
}

// Show the settings only once the saved ones are loaded (which includes waiting for
// Office.onReady), so the task pane never briefly shows the default orientation.
render(<Spinner label="Loading settings…" />);
void loadSettings().then(() => render(<App />));
