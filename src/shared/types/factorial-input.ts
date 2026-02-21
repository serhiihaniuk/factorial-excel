declare const __brand: unique symbol;
export type ValidFactorialInput = number & { readonly [__brand]: 'ValidFactorialInput' };

export const MAX_N = 500;

export function validateInput(n: number): ValidFactorialInput {
  if (!Number.isInteger(n) || n < 0 || n > MAX_N) {
    throw new RangeError(
      `Expected integer 0–${MAX_N}, got ${n}`,
    );
  }
  return n as ValidFactorialInput;
}
