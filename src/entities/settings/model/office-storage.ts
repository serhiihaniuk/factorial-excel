import type { StateStorage } from 'zustand/middleware';

/* global Office */

const SETTINGS_KEY = 'factorial-row-settings';

// Office.context.document.settings is per-document, not per-browser origin.
// This ensures the orientation preference travels with the .xlsx file —
// different workbooks can have different settings.
export const officeStorage: StateStorage = {
  getItem(name: string): string | null {
    try {
      const raw: unknown = Office.context.document.settings.get(
        `${SETTINGS_KEY}:${name}`,
      );
      return typeof raw === 'string' ? raw : null;
    } catch (err) {
      console.warn('Settings read failed:', err);
      return null;
    }
  },

  setItem(name: string, value: string): void {
    try {
      Office.context.document.settings.set(
        `${SETTINGS_KEY}:${name}`,
        value,
      );
      Office.context.document.settings.saveAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          console.warn('Settings save failed:', result.error?.message);
        }
      });
    } catch (err) {
      console.warn('Settings write failed:', err);
    }
  },

  removeItem(name: string): void {
    try {
      Office.context.document.settings.remove(
        `${SETTINGS_KEY}:${name}`,
      );
      Office.context.document.settings.saveAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          console.warn('Settings save failed:', result.error?.message);
        }
      });
    } catch (err) {
      console.warn('Settings remove failed:', err);
    }
  },
};
