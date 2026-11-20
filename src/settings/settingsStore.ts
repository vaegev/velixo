import { createStore } from "zustand/vanilla";
import { DEFAULT_ORIENTATION, type Orientation } from "../domain/orientation";
import { recalculateWorkbook } from "../office/recalculation";
import { loadOrientation, saveOrientation } from "../office/workbookSettings";

export interface SettingsState {
  orientation: Orientation;
  /** Switches the orientation, saves it in the workbook and recalculates so results re-spill. */
  setOrientation: (orientation: Orientation) => Promise<void>;
}

/**
 * Add-in settings, shared by the task pane and the custom function: they run in the same
 * JavaScript runtime, so this one store is the single source of truth for both.
 */
export const settingsStore = createStore<SettingsState>()((set) => ({
  orientation: DEFAULT_ORIENTATION,
  setOrientation: async (orientation) => {
    set({ orientation });
    await Promise.all([saveOrientation(orientation), recalculateWorkbook()]);
  },
}));

let loading: Promise<void> | undefined;

/**
 * Loads the settings saved in the workbook into the store, once per runtime. The custom function
 * and the task pane both await this, because either one may start the runtime.
 */
export function loadSettings(): Promise<void> {
  loading ??= Office.onReady()
    .then(() => loadOrientation())
    .then((orientation) => settingsStore.setState({ orientation }))
    .catch((error: unknown) => {
      console.warn("Could not load the saved orientation, using the default.", error);
    });
  return loading;
}
