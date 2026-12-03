import { Field, Radio, RadioGroup, type RadioGroupOnChangeData } from "@fluentui/react-components";
import { useState } from "react";
import { isOrientation } from "../domain/orientation";
import { useSettings } from "./useSettings";

export function OrientationPicker() {
  const orientation = useSettings((state) => state.orientation);
  const setOrientation = useSettings((state) => state.setOrientation);
  const [applying, setApplying] = useState(false);
  const [error, setError] = useState<string>();

  // One change at a time: the options are disabled until the previous change has been saved and
  // recalculated, so changes can't interleave and an old error can't replace a newer result.
  const handleChange = async (_event: unknown, { value }: RadioGroupOnChangeData) => {
    if (!isOrientation(value)) return;

    setApplying(true);
    setError(undefined);
    try {
      await setOrientation(value);
    } catch (reason) {
      const message = reason instanceof Error ? reason.message : String(reason);
      setError(`The setting could not be applied: ${message}`);
    } finally {
      setApplying(false);
    }
  };

  return (
    <Field
      label="Spill the results into a"
      hint={applying ? "Applying…" : undefined}
      validationMessage={error}
    >
      <RadioGroup value={orientation} onChange={handleChange} disabled={applying}>
        <Radio value="row" label="Row" />
        <Radio value="column" label="Column" />
      </RadioGroup>
    </Field>
  );
}
