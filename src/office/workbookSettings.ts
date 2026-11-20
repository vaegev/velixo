import { DEFAULT_ORIENTATION, isOrientation, type Orientation } from "../domain/orientation";

const ORIENTATION_KEY = "FACTORIALROW.orientation";

/** Reads the orientation saved in this workbook, or the default if none (or an invalid one) is saved. */
export async function loadOrientation(): Promise<Orientation> {
  return Excel.run(async (context) => {
    const setting = context.workbook.settings.getItemOrNullObject(ORIENTATION_KEY);
    setting.load("value");
    await context.sync();

    return !setting.isNullObject && isOrientation(setting.value)
      ? setting.value
      : DEFAULT_ORIENTATION;
  });
}

/** Saves the orientation in this workbook, so it survives reloads and travels with the file. */
export async function saveOrientation(orientation: Orientation): Promise<void> {
  await Excel.run(async (context) => {
    context.workbook.settings.add(ORIENTATION_KEY, orientation);
    await context.sync();
  });
}
