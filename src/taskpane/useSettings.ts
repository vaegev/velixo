import { useStore } from "zustand";
import { settingsStore, type SettingsState } from "../settings/settingsStore";

/** React binding for the settings store: re-renders when the selected part of the state changes. */
export function useSettings<T>(selector: (state: SettingsState) => T): T {
  return useStore(settingsStore, selector);
}
