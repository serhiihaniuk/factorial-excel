import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent } from '@testing-library/react';
import { ORIENTATION } from '@shared/types';

// ─── Mock Office global ──────────────────────────────────────
const mockSettings: Record<string, unknown> = {};
(globalThis as Record<string, unknown>).Office = {
  onReady: (cb?: () => void) => { if (cb) cb(); return Promise.resolve(); },
  context: {
    document: {
      settings: {
        get: (key: string) => mockSettings[key],
        set: (key: string, value: unknown) => { mockSettings[key] = value; },
        saveAsync: () => {},
        remove: (key: string) => { delete mockSettings[key]; },
      },
    },
  },
};

// ─── Mock recalculateWorkbook ────────────────────────────────
const mockRecalculate = vi.fn(async () => {});
vi.mock('@features/recalculate-sheet', () => ({
  recalculateWorkbook: () => mockRecalculate(),
}));

import { OrientationToggle } from './OrientationToggle';
import { useSettingsStore } from '@entities/settings';

beforeEach(() => {
  useSettingsStore.setState({ orientation: ORIENTATION.ROW });
  mockRecalculate.mockClear();
});

// ─── Rendering ───────────────────────────────────────────────
describe('OrientationToggle — rendering', () => {
  it('renders Row and Column radio buttons', () => {
    render(<OrientationToggle />);
    expect(screen.getByLabelText('Row')).toBeInTheDocument();
    expect(screen.getByLabelText('Column')).toBeInTheDocument();
  });

  it('Row is checked by default', () => {
    render(<OrientationToggle />);
    expect(screen.getByLabelText('Row')).toBeChecked();
    expect(screen.getByLabelText('Column')).not.toBeChecked();
  });

  it('Column is checked when store is COLUMN', () => {
    useSettingsStore.setState({ orientation: ORIENTATION.COLUMN });
    render(<OrientationToggle />);
    expect(screen.getByLabelText('Column')).toBeChecked();
    expect(screen.getByLabelText('Row')).not.toBeChecked();
  });
});

// ─── Interaction ─────────────────────────────────────────────
describe('OrientationToggle — interaction', () => {
  it('clicking Column calls setOrientation(COLUMN)', () => {
    render(<OrientationToggle />);
    fireEvent.click(screen.getByLabelText('Column'));
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.COLUMN);
  });

  it('clicking Column triggers recalculateWorkbook', () => {
    render(<OrientationToggle />);
    fireEvent.click(screen.getByLabelText('Column'));
    expect(mockRecalculate).toHaveBeenCalledOnce();
  });

  it('clicking Row after Column switches back', () => {
    useSettingsStore.setState({ orientation: ORIENTATION.COLUMN });
    render(<OrientationToggle />);
    fireEvent.click(screen.getByLabelText('Row'));
    expect(useSettingsStore.getState().orientation).toBe(ORIENTATION.ROW);
    expect(mockRecalculate).toHaveBeenCalledOnce();
  });

  it('clicking the already-selected radio does NOT fire onChange', () => {
    // HTML radio: clicking an already-checked radio does not fire onChange
    render(<OrientationToggle />);
    fireEvent.click(screen.getByLabelText('Row'));
    expect(mockRecalculate).not.toHaveBeenCalled();
  });

  it('radio buttons have correct name attribute', () => {
    render(<OrientationToggle />);
    const row = screen.getByLabelText('Row') as HTMLInputElement;
    const col = screen.getByLabelText('Column') as HTMLInputElement;
    expect(row.name).toBe('orientation');
    expect(col.name).toBe('orientation');
  });

  it('has a fieldset with legend "Output orientation"', () => {
    render(<OrientationToggle />);
    expect(screen.getByText('Output orientation')).toBeInTheDocument();
  });
});
