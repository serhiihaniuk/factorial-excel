import { create } from 'zustand';
import { persist, createJSONStorage } from 'zustand/middleware';
import { ORIENTATION, isOrientation } from '@shared/types';
import type { Orientation } from '@shared/types';
import { officeStorage } from './office-storage';

interface SettingsState {
  orientation: Orientation;
  setOrientation: (orientation: Orientation) => void;
}

function isPersistedSettings(
  value: unknown,
): value is Partial<SettingsState> {
  if (typeof value !== 'object' || value === null) return false;
  const obj = value as Record<string, unknown>;
  return !('orientation' in obj) || isOrientation(obj.orientation);
}

export const useSettingsStore = create<SettingsState>()(
  persist(
    (set) => ({
      orientation: ORIENTATION.ROW,
      setOrientation: (orientation: Orientation) => set({ orientation }),
    }),
    {
      name: 'settings',
      storage: createJSONStorage(() => officeStorage),
      merge: (persisted, current) => {
        if (!isPersistedSettings(persisted)) return current;
        return {
          ...current,
          orientation: persisted.orientation ?? current.orientation,
        };
      },
    },
  ),
);
