import { describe, it, expect } from 'vitest';
import {
  WORKER_MESSAGE,
  isWorkerRequest,
  isWorkerResponse,
  isFactorialEntry,
} from './types';

describe('isWorkerRequest', () => {
  it('accepts valid COMPUTE_FACTORIAL_RANGE', () => {
    expect(
      isWorkerRequest({ type: WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE, id: 'abc', n: 5 }),
    ).toBe(true);
  });

  it('rejects missing id', () => {
    expect(
      isWorkerRequest({ type: WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE, n: 5 }),
    ).toBe(false);
  });

  it('rejects missing n', () => {
    expect(
      isWorkerRequest({ type: WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE, id: 'abc' }),
    ).toBe(false);
  });

  it('rejects wrong type', () => {
    expect(
      isWorkerRequest({ type: 'OTHER', id: 'abc', n: 5 }),
    ).toBe(false);
  });

  it('rejects null', () => {
    expect(isWorkerRequest(null)).toBe(false);
  });

  it('rejects primitives', () => {
    expect(isWorkerRequest(42)).toBe(false);
    expect(isWorkerRequest('string')).toBe(false);
  });

  it('rejects n as string', () => {
    expect(
      isWorkerRequest({ type: WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE, id: 'abc', n: '5' }),
    ).toBe(false);
  });
});

describe('isWorkerResponse', () => {
  it('accepts valid FACTORIAL_RESULT', () => {
    expect(
      isWorkerResponse({
        type: WORKER_MESSAGE.FACTORIAL_RESULT,
        id: 'abc',
        results: ['1', '1', '2', '6'],
      }),
    ).toBe(true);
  });

  it('accepts FACTORIAL_RESULT with empty results', () => {
    expect(
      isWorkerResponse({ type: WORKER_MESSAGE.FACTORIAL_RESULT, id: 'abc', results: [] }),
    ).toBe(true);
  });

  it('rejects FACTORIAL_RESULT with non-string array elements', () => {
    expect(
      isWorkerResponse({
        type: WORKER_MESSAGE.FACTORIAL_RESULT,
        id: 'abc',
        results: [1, 2, 3],
      }),
    ).toBe(false);
  });

  it('rejects FACTORIAL_RESULT without results', () => {
    expect(
      isWorkerResponse({ type: WORKER_MESSAGE.FACTORIAL_RESULT, id: 'abc' }),
    ).toBe(false);
  });

  it('accepts valid WORKER_ERROR', () => {
    expect(
      isWorkerResponse({
        type: WORKER_MESSAGE.WORKER_ERROR,
        id: 'abc',
        message: 'something failed',
      }),
    ).toBe(true);
  });

  it('rejects WORKER_ERROR without message', () => {
    expect(
      isWorkerResponse({ type: WORKER_MESSAGE.WORKER_ERROR, id: 'abc' }),
    ).toBe(false);
  });

  it('rejects unknown type', () => {
    expect(
      isWorkerResponse({ type: 'UNKNOWN', id: 'abc' }),
    ).toBe(false);
  });

  it('rejects missing id', () => {
    expect(
      isWorkerResponse({ type: WORKER_MESSAGE.FACTORIAL_RESULT, results: ['1'] }),
    ).toBe(false);
  });

  it('rejects null and primitives', () => {
    expect(isWorkerResponse(null)).toBe(false);
    expect(isWorkerResponse(undefined)).toBe(false);
    expect(isWorkerResponse(42)).toBe(false);
  });
});

describe('isFactorialEntry', () => {
  it('accepts valid entry', () => {
    expect(isFactorialEntry({ n: 5, value: '120' })).toBe(true);
  });

  it('accepts n=0', () => {
    expect(isFactorialEntry({ n: 0, value: '1' })).toBe(true);
  });

  it('rejects missing n', () => {
    expect(isFactorialEntry({ value: '120' })).toBe(false);
  });

  it('rejects missing value', () => {
    expect(isFactorialEntry({ n: 5 })).toBe(false);
  });

  it('rejects n as string', () => {
    expect(isFactorialEntry({ n: '5', value: '120' })).toBe(false);
  });

  it('rejects value as number', () => {
    expect(isFactorialEntry({ n: 5, value: 120 })).toBe(false);
  });

  it('rejects null and primitives', () => {
    expect(isFactorialEntry(null)).toBe(false);
    expect(isFactorialEntry(undefined)).toBe(false);
    expect(isFactorialEntry('string')).toBe(false);
  });

  it('rejects entry with extra properties but valid shape', () => {
    expect(isFactorialEntry({ n: 5, value: '120', extra: true })).toBe(true);
  });

  it('rejects empty object', () => {
    expect(isFactorialEntry({})).toBe(false);
  });

  it('rejects array', () => {
    expect(isFactorialEntry([5, '120'])).toBe(false);
  });
});

describe('isWorkerRequest — edge cases', () => {
  it('rejects id as number', () => {
    expect(
      isWorkerRequest({ type: WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE, id: 123, n: 5 }),
    ).toBe(false);
  });

  it('rejects empty object', () => {
    expect(isWorkerRequest({})).toBe(false);
  });

  it('rejects undefined', () => {
    expect(isWorkerRequest(undefined)).toBe(false);
  });
});

describe('isWorkerResponse — edge cases', () => {
  it('rejects WORKER_ERROR with message as number', () => {
    expect(
      isWorkerResponse({ type: WORKER_MESSAGE.WORKER_ERROR, id: 'abc', message: 123 }),
    ).toBe(false);
  });

  it('rejects FACTORIAL_RESULT with results as string', () => {
    expect(
      isWorkerResponse({
        type: WORKER_MESSAGE.FACTORIAL_RESULT,
        id: 'abc',
        results: '1,2,3',
      }),
    ).toBe(false);
  });

  it('accepts WORKER_ERROR with empty message', () => {
    expect(
      isWorkerResponse({ type: WORKER_MESSAGE.WORKER_ERROR, id: 'abc', message: '' }),
    ).toBe(true);
  });
});
