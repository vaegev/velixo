import { createStore } from "zustand/vanilla";
import { DEFAULT_ORIENTATION, type Orientation } from "../domain/orientation";
import { recalculateWorkbook } from "../office/recalculation";
import { loadOrientation, saveOrientation } from "../office/workbookSettings";

export interface SettingsState {
  orientation: Orientation;
  /**
   * Saves the orientation in the workbook, then applies it and recalculates so results re-spill.
   * If saving fails, nothing changes: the results never disagree with the saved setting.
   */
  setOrientation: (orientation: Orientation) => Promise<void>;
}

/**
 * Add-in settings, shared by the task pane and the custom function: they run in the same
 * JavaScript runtime, so this one store is the single source of truth for both.
 */
export const settingsStore = createStore<SettingsState>()((set) => ({
  orientation: DEFAULT_ORIENTATION,
  setOrientation: async (orientation) => {
    await saveOrientation(orientation);
    set({ orientation });
    await recalculateWorkbook();
  },
}));

let loading: Promise<void> | undefined;

/**
 * Loads the settings saved in the workbook into the store, once per runtime. The custom function
 * and the task pane both await this, because either one may start the runtime. A failed load
 * keeps the current orientation for now and is retried on the next call.
 */
export function loadSettings(): Promise<void> {
  loading ??= Office.onReady()
    .then(() => loadOrientation())
    .then((orientation) => settingsStore.setState({ orientation }))
    .catch((error: unknown) => {
      loading = undefined;
      console.warn("Could not load the saved orientation, keeping the current one.", error);
    });
  return loading;
}
