import { describe, it, expect } from 'vitest';
import { ORIENTATION, isOrientation } from './orientation';

describe('isOrientation', () => {
  it('accepts ROW', () => {
    expect(isOrientation(ORIENTATION.ROW)).toBe(true);
  });

  it('accepts COLUMN', () => {
    expect(isOrientation(ORIENTATION.COLUMN)).toBe(true);
  });

  it('rejects lowercase variants', () => {
    expect(isOrientation('row')).toBe(false);
    expect(isOrientation('column')).toBe(false);
  });

  it('rejects non-string values', () => {
    expect(isOrientation(0)).toBe(false);
    expect(isOrientation(null)).toBe(false);
    expect(isOrientation(undefined)).toBe(false);
    expect(isOrientation({})).toBe(false);
  });

  it('rejects arbitrary strings', () => {
    expect(isOrientation('DIAGONAL')).toBe(false);
    expect(isOrientation('')).toBe(false);
  });
});
