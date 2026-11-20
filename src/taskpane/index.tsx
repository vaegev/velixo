import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { loadSettings } from "../settings/settingsStore";
import { App } from "./App";

// Render once the saved settings are loaded (which includes waiting for Office.onReady),
// so the task pane never briefly shows the default orientation.
void loadSettings().then(() => {
  createRoot(document.getElementById("container")!).render(
    <StrictMode>
      <FluentProvider theme={webLightTheme}>
        <App />
      </FluentProvider>
    </StrictMode>
  );
});
