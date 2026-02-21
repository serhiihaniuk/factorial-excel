import { describe, it, expect } from 'vitest';
import { validateInput, type ValidFactorialInput } from './factorial-input';

describe('validateInput', () => {
  it('returns branded type for valid integer 0', () => {
    const result: ValidFactorialInput = validateInput(0);
    expect(result).toBe(0);
  });

  it('returns branded type for valid integer 500', () => {
    const result: ValidFactorialInput = validateInput(500);
    expect(result).toBe(500);
  });

  it('returns branded type for typical value', () => {
    const result: ValidFactorialInput = validateInput(10);
    expect(result).toBe(10);
  });

  it('throws for negative numbers', () => {
    expect(() => validateInput(-1)).toThrow(RangeError);
    expect(() => validateInput(-100)).toThrow(RangeError);
  });

  it('throws for floats', () => {
    expect(() => validateInput(3.7)).toThrow(RangeError);
    expect(() => validateInput(0.5)).toThrow(RangeError);
  });

  it('throws for values above 500', () => {
    expect(() => validateInput(501)).toThrow(RangeError);
    expect(() => validateInput(1000)).toThrow(RangeError);
  });

  it('throws for NaN', () => {
    expect(() => validateInput(NaN)).toThrow(RangeError);
  });

  it('throws for Infinity', () => {
    expect(() => validateInput(Infinity)).toThrow(RangeError);
    expect(() => validateInput(-Infinity)).toThrow(RangeError);
  });

  it('accepts float-like integers (1.0, 5.0)', () => {
    expect(validateInput(1.0)).toBe(1);
    expect(validateInput(5.0)).toBe(5);
  });

  it('handles -0 (treated as valid by Number.isInteger)', () => {
    expect(() => validateInput(-0)).not.toThrow();
  });

  it('boundary: 499 is valid', () => {
    expect(validateInput(499)).toBe(499);
  });

  it('boundary: 1 is valid', () => {
    expect(validateInput(1)).toBe(1);
  });
});
