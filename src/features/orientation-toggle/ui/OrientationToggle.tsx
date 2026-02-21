import { useSettingsStore } from '@entities/settings';
import { ORIENTATION } from '@shared/types';
import type { Orientation } from '@shared/types';
import { recalculateWorkbook } from '@features/recalculate-sheet';

export function OrientationToggle(): JSX.Element {
  const orientation = useSettingsStore((s) => s.orientation);
  const setOrientation = useSettingsStore((s) => s.setOrientation);

  const handleChange = async (value: Orientation) => {
    setOrientation(value);
    await recalculateWorkbook();
  };

  return (
    <fieldset>
      <legend>Output orientation</legend>
      <label>
        <input
          type="radio"
          name="orientation"
          value={ORIENTATION.ROW}
          checked={orientation === ORIENTATION.ROW}
          onChange={() => handleChange(ORIENTATION.ROW)}
        />
        Row
      </label>
      <label>
        <input
          type="radio"
          name="orientation"
          value={ORIENTATION.COLUMN}
          checked={orientation === ORIENTATION.COLUMN}
          onChange={() => handleChange(ORIENTATION.COLUMN)}
        />
        Column
      </label>
    </fieldset>
  );
}
