const cache = new Map<number, bigint>();

const WARM_UP_LIMIT = 49;

setTimeout(() => {
  let acc = 1n;
  cache.set(0, acc);
  for (let i = 1; i <= WARM_UP_LIMIT; i++) {
    acc *= BigInt(i);
    cache.set(i, acc);
  }
}, 0);

export function hydrateCache(entries: Array<{ n: number; value: string }>): void {
  for (const entry of entries) {
    if (!cache.has(entry.n)) {
      cache.set(entry.n, BigInt(entry.value));
    }
  }
}

export interface ComputeResult {
  results: string[];
  newEntries: Array<{ n: number; value: string }>;
}

export function computeFactorialRange(n: number): ComputeResult {
  const results: string[] = [];
  const newEntries: Array<{ n: number; value: string }> = [];
  let acc = 1n;

  for (let i = 0; i <= n; i++) {
    const cached = cache.get(i);
    if (cached !== undefined) {
      acc = cached;
    } else {
      acc = i === 0 ? 1n : acc * BigInt(i);
      cache.set(i, acc);
      newEntries.push({ n: i, value: acc.toString() });
    }
    results.push(acc.toString());
  }

  return { results, newEntries };
}

export function _getCacheSize(): number { return cache.size; }
export function _clearCache(): void { cache.clear(); }
