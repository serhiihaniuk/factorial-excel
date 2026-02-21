/* global Office */

import { useSettingsStore, markHydrated } from '@entities/settings';

export function officeInit(): void {
  Office.onReady(async () => {
    try {
      await useSettingsStore.persist.rehydrate();
    } catch (err) {
      console.warn('Settings rehydration failed:', err);
    }
    markHydrated();
  });
}
