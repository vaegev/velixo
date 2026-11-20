import { Field, Radio, RadioGroup, type RadioGroupOnChangeData } from "@fluentui/react-components";
import { useState } from "react";
import { isOrientation } from "../domain/orientation";
import { useSettings } from "./useSettings";

export function OrientationPicker() {
  const orientation = useSettings((state) => state.orientation);
  const setOrientation = useSettings((state) => state.setOrientation);
  const [error, setError] = useState<string>();

  const handleChange = (_event: unknown, { value }: RadioGroupOnChangeData) => {
    if (!isOrientation(value)) return;

    setError(undefined);
    setOrientation(value).catch((reason: unknown) => {
      const message = reason instanceof Error ? reason.message : String(reason);
      setError(`The setting could not be applied: ${message}`);
    });
  };

  return (
    <Field label="Spill the results into a" validationMessage={error}>
      <RadioGroup value={orientation} onChange={handleChange}>
        <Radio value="row" label="Row" />
        <Radio value="column" label="Column" />
      </RadioGroup>
    </Field>
  );
}
