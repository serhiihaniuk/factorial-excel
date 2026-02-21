import { describe, it, expect, beforeEach } from 'vitest';
import {
  computeFactorialRange,
  hydrateCache,
  _getCacheSize,
  _clearCache,
} from './factorial';

function seedWarmUp(): void {
  computeFactorialRange(49);
}

beforeEach(() => {
  _clearCache();
  seedWarmUp();
});

describe('computeFactorialRange — correctness', () => {
  it('0! = 1', () => {
    const { results } = computeFactorialRange(0);
    expect(results).toEqual(['1']);
  });

  it('5! = 120, returns [0!..5!]', () => {
    const { results } = computeFactorialRange(5);
    expect(results).toEqual(['1', '1', '2', '6', '24', '120']);
  });

  it('1! = 1', () => {
    const { results } = computeFactorialRange(1);
    expect(results).toEqual(['1', '1']);
  });

  it('10! = 3628800', () => {
    const { results } = computeFactorialRange(10);
    expect(results).toHaveLength(11);
    expect(results[10]).toBe('3628800');
  });

  it('170! matches known value (first/last digits)', () => {
    const { results } = computeFactorialRange(170);
    const val = results[170]!;
    expect(val.startsWith('725')).toBe(true);
    expect(val.endsWith('000')).toBe(true);
    expect(val).toHaveLength(307);
  });

  it('500! has 1135 digits', () => {
    const { results } = computeFactorialRange(500);
    expect(results[500]!).toHaveLength(1135);
  });
});

describe('computeFactorialRange — incremental cache', () => {
  it('compute 52, then 55 only computes 53–55', () => {
    computeFactorialRange(52);
    const { newEntries } = computeFactorialRange(55);
    const computedNs = newEntries.map((e) => e.n);
    expect(computedNs).toEqual([53, 54, 55]);
  });

  it('compute 5, then 7 — no new entries (covered by warm-up)', () => {
    computeFactorialRange(5);
    const { newEntries } = computeFactorialRange(7);
    expect(newEntries).toEqual([]);
  });

  it('requesting same range twice produces no new entries', () => {
    computeFactorialRange(10);
    const { newEntries } = computeFactorialRange(10);
    expect(newEntries).toEqual([]);
  });

  it('requesting smaller range after larger produces no new entries', () => {
    computeFactorialRange(20);
    const { newEntries } = computeFactorialRange(5);
    expect(newEntries).toEqual([]);
  });
});

describe('hydrateCache', () => {
  it('pre-populated entries prevent recomputation', () => {
    _clearCache();
    hydrateCache([
      { n: 0, value: '1' },
      { n: 1, value: '1' },
      { n: 2, value: '2' },
      { n: 3, value: '6' },
      { n: 4, value: '24' },
      { n: 5, value: '120' },
    ]);
    const { results, newEntries } = computeFactorialRange(5);
    expect(results).toEqual(['1', '1', '2', '6', '24', '120']);
    expect(newEntries).toEqual([]);
  });

  it('does not overwrite existing warm-up values', () => {
    const before = computeFactorialRange(5).results;
    hydrateCache([{ n: 3, value: '999' }]);
    const after = computeFactorialRange(5).results;
    expect(after).toEqual(before);
  });

  it('fills gaps in cache', () => {
    _clearCache();
    hydrateCache([
      { n: 0, value: '1' },
      { n: 1, value: '1' },
      { n: 2, value: '2' },
    ]);
    const { newEntries } = computeFactorialRange(4);
    expect(newEntries.map((e) => e.n)).toEqual([3, 4]);
  });
});

describe('computeFactorialRange — newEntries', () => {
  it('returns only freshly computed values', () => {
    const { newEntries } = computeFactorialRange(49);
    expect(newEntries).toEqual([]);
  });

  it('returns entries for values above warm-up limit', () => {
    const { newEntries } = computeFactorialRange(52);
    expect(newEntries.map((e) => e.n)).toEqual([50, 51, 52]);
  });

  it('newEntries values are string representations', () => {
    const { newEntries } = computeFactorialRange(51);
    for (const entry of newEntries) {
      expect(typeof entry.value).toBe('string');
      expect(entry.value.length).toBeGreaterThan(0);
    }
  });
});

describe('computeFactorialRange — edge cases', () => {
  it('N=0 returns ["1"]', () => {
    const { results } = computeFactorialRange(0);
    expect(results).toEqual(['1']);
  });

  it('results length is always N+1', () => {
    for (const n of [0, 1, 5, 10, 49, 50]) {
      const { results } = computeFactorialRange(n);
      expect(results).toHaveLength(n + 1);
    }
  });

  it('works after cache clear + re-seed', () => {
    computeFactorialRange(100);
    _clearCache();
    seedWarmUp();
    const { results } = computeFactorialRange(5);
    expect(results).toEqual(['1', '1', '2', '6', '24', '120']);
  });
});

describe('warm-up', () => {
  it('pre-computes 0–49 (50 entries)', () => {
    expect(_getCacheSize()).toBe(50);
  });

  it('warm-up values are correct for known factorials', () => {
    const { results } = computeFactorialRange(10);
    expect(results[0]).toBe('1');
    expect(results[1]).toBe('1');
    expect(results[5]).toBe('120');
    expect(results[10]).toBe('3628800');
  });

  it('boundary: N=48 produces no new entries', () => {
    const { newEntries } = computeFactorialRange(48);
    expect(newEntries).toEqual([]);
  });

  it('boundary: N=49 (warm-up limit) produces no new entries', () => {
    const { newEntries } = computeFactorialRange(49);
    expect(newEntries).toEqual([]);
  });

  it('boundary: N=50 (first above warm-up) produces exactly one new entry', () => {
    const { newEntries } = computeFactorialRange(50);
    expect(newEntries).toHaveLength(1);
    expect(newEntries[0]!.n).toBe(50);
  });

  it('49! is correct (warm-up boundary)', () => {
    const { results } = computeFactorialRange(49);
    expect(results[49]!).toHaveLength(63);
  });
});

describe('computeFactorialRange — large values', () => {
  it('results are always string type', () => {
    const { results } = computeFactorialRange(100);
    for (const r of results) {
      expect(typeof r).toBe('string');
    }
  });

  it('no result contains scientific notation (e/E)', () => {
    const { results } = computeFactorialRange(200);
    for (const r of results) {
      expect(r).not.toMatch(/[eE]/);
    }
  });
});
