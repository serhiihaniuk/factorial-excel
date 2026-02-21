import { describe, it, expect, beforeEach } from 'vitest';
import { ORIENTATION } from '@shared/types';

// ─── Office mock ─────────────────────────────────────────────
const mockSettings: Record<string, unknown> = {};

const mockOffice = {
  onReady: (cb?: () => void) => {
    if (cb) cb();
    return Promise.resolve();
  },
  context: {
    document: {
      settings: {
        get: (key: string) => mockSettings[key],
        set: (key: string, value: unknown) => {
          mockSettings[key] = value;
        },
        saveAsync: () => {},
        remove: (key: string) => {
          delete mockSettings[key];
        },
      },
    },
  },
};
(globalThis as Record<string, unknown>).Office = mockOffice;

// Import store AFTER Office mock is in place
import { useSettingsStore } from './store';

beforeEach(() => {
  // Clear Office.Settings mock
  for (const key of Object.keys(mockSettings)) {
    delete mockSettings[key];
  }
  // Reset Zustand store to defaults
  useSettingsStore.setState({ orientation: ORIENTATION.ROW });
});

// ─── Defaults ────────────────────────────────────────────────
describe('useSettingsStore — defaults', () => {
  it('default orientation is ROW', () => {
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });
});

// ─── setOrientation ──────────────────────────────────────────
describe('useSettingsStore — setOrientation', () => {
  it('toggles to COLUMN', () => {
    useSettingsStore.getState().setOrientation(ORIENTATION.COLUMN);
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.COLUMN);
  });

  it('toggles back to ROW', () => {
    useSettingsStore.getState().setOrientation(ORIENTATION.COLUMN);
    useSettingsStore.getState().setOrientation(ORIENTATION.ROW);
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });
});

// ─── getState outside React ──────────────────────────────────
describe('useSettingsStore — getState outside React', () => {
  it('is accessible via getState()', () => {
    const state = useSettingsStore.getState();
    expect(state).toHaveProperty('orientation');
    expect(state).toHaveProperty('setOrientation');
  });
});

// ─── Persist adapter ─────────────────────────────────────────
describe('useSettingsStore — Office.Settings persistence', () => {
  it('writes to Office.Settings on setOrientation', () => {
    useSettingsStore.getState().setOrientation(ORIENTATION.COLUMN);
    // The persist middleware writes serialized state to our adapter
    const key = 'factorial-row-settings:settings';
    const raw = mockSettings[key];
    expect(typeof raw).toBe('string');
    const parsed = JSON.parse(raw as string);
    expect(parsed.state.orientation).toBe(ORIENTATION.COLUMN);
  });

  it('reads persisted value on rehydrate', async () => {
    // Pre-populate Office.Settings with COLUMN
    const key = 'factorial-row-settings:settings';
    mockSettings[key] = JSON.stringify({
      state: { orientation: ORIENTATION.COLUMN },
      version: 0,
    });

    await useSettingsStore.persist.rehydrate();
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.COLUMN);
  });

  it('falls back to ROW on invalid persisted orientation', async () => {
    const key = 'factorial-row-settings:settings';
    mockSettings[key] = JSON.stringify({
      state: { orientation: 'INVALID' },
      version: 0,
    });

    await useSettingsStore.persist.rehydrate();
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });

  it('falls back to ROW on null persisted data', async () => {
    // No data in Office.Settings
    useSettingsStore.setState({ orientation: ORIENTATION.ROW });
    await useSettingsStore.persist.rehydrate();
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });

  it('falls back to ROW when persisted state has missing orientation field', async () => {
    const key = 'factorial-row-settings:settings';
    mockSettings[key] = JSON.stringify({
      state: {},
      version: 0,
    });
    await useSettingsStore.persist.rehydrate();
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });

  it('falls back to ROW when persisted state has numeric orientation', async () => {
    const key = 'factorial-row-settings:settings';
    mockSettings[key] = JSON.stringify({
      state: { orientation: 42 },
      version: 0,
    });
    await useSettingsStore.persist.rehydrate();
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });

  it('falls back to ROW when persisted data is malformed JSON', async () => {
    const key = 'factorial-row-settings:settings';
    mockSettings[key] = 'not-valid-json{{{';
    // Reset to known state first
    useSettingsStore.setState({ orientation: ORIENTATION.ROW });
    await useSettingsStore.persist.rehydrate();
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
  });
});
