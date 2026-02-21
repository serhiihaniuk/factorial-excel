// @vitest-environment node
import 'fake-indexeddb/auto';
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { FactorialDB } from './indexeddb';

let db: FactorialDB;

beforeEach(async () => {
  db = new FactorialDB();
  await db.open();
});

afterEach(async () => {
  db.close();
  await new Promise<void>((resolve, reject) => {
    const req = indexedDB.deleteDatabase('factorial-row');
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  });
});

// ─── Write + read round-trip ─────────────────────────────────
describe('FactorialDB — round-trip', () => {
  it('writes entries and reads them back', async () => {
    const entries = [
      { n: 0, value: '1' },
      { n: 1, value: '1' },
      { n: 5, value: '120' },
    ];
    await db.putMany(entries);
    const result = await db.getAll();
    expect(result).toEqual(entries);
  });

  it('getAll returns empty array on fresh DB', async () => {
    const result = await db.getAll();
    expect(result).toEqual([]);
  });

  it('putMany with empty array is a no-op', async () => {
    await db.putMany([]);
    const result = await db.getAll();
    expect(result).toEqual([]);
  });

  it('overwrites entries with same key (n)', async () => {
    await db.putMany([{ n: 5, value: '120' }]);
    await db.putMany([{ n: 5, value: '999' }]);
    const result = await db.getAll();
    expect(result).toEqual([{ n: 5, value: '999' }]);
  });
});

// ─── Hydration flow ──────────────────────────────────────────
describe('FactorialDB — hydration flow', () => {
  it('data persists across new DB instance (same name)', async () => {
    await db.putMany([
      { n: 0, value: '1' },
      { n: 10, value: '3628800' },
    ]);

    // Open a second instance pointing at the same database
    const db2 = new FactorialDB();
    await db2.open();
    const result = await db2.getAll();
    expect(result).toEqual([
      { n: 0, value: '1' },
      { n: 10, value: '3628800' },
    ]);
    db2.close();
  });
});

// ─── Error handling ──────────────────────────────────────────
describe('FactorialDB — errors', () => {
  it('throws if getAll called before open', async () => {
    const unopened = new FactorialDB();
    await expect(unopened.getAll()).rejects.toThrow('not opened');
  });

  it('throws if putMany called before open', async () => {
    const unopened = new FactorialDB();
    await expect(
      unopened.putMany([{ n: 1, value: '1' }]),
    ).rejects.toThrow('not opened');
  });
});

// ─── close safety ───────────────────────────────────────────
describe('FactorialDB — close', () => {
  it('close on already-closed DB is a no-op (no throw)', () => {
    db.close();
    expect(() => db.close()).not.toThrow();
  });

  it('close on never-opened DB is a no-op (no throw)', () => {
    const fresh = new FactorialDB();
    expect(() => fresh.close()).not.toThrow();
  });

  it('open can be called again after close', async () => {
    db.close();
    await db.open();
    const result = await db.getAll();
    expect(result).toEqual([]);
  });
});

// ─── Concurrent writes ─────────────────────────────────────
describe('FactorialDB — concurrent operations', () => {
  it('multiple putMany calls in sequence work correctly', async () => {
    await db.putMany([{ n: 1, value: '1' }]);
    await db.putMany([{ n: 2, value: '2' }]);
    await db.putMany([{ n: 3, value: '6' }]);
    const result = await db.getAll();
    expect(result).toHaveLength(3);
    expect(result.map((e) => e.n)).toEqual([1, 2, 3]);
  });

  it('large batch putMany works', async () => {
    const entries = Array.from({ length: 100 }, (_, i) => ({
      n: i,
      value: `${i}!`,
    }));
    await db.putMany(entries);
    const result = await db.getAll();
    expect(result).toHaveLength(100);
  });
});

// ─── getAll filters malformed entries ────────────────────────
describe('FactorialDB — type guard filtering', () => {
  it('filters out entries that fail isFactorialEntry', async () => {
    await db.putMany([{ n: 0, value: '1' }]);

    // Directly insert a malformed entry via raw IDB access
    // We need to close our managed connection first, then use raw
    db.close();

    await new Promise<void>((resolve, reject) => {
      const req = indexedDB.open('factorial-row', 1);
      req.onsuccess = () => {
        const rawDb = req.result;
        const tx = rawDb.transaction('factorials', 'readwrite');
        const store = tx.objectStore('factorials');
        store.put({ n: 99, value: 999 }); // malformed: value is number
        tx.oncomplete = () => {
          rawDb.close();
          resolve();
        };
        tx.onerror = () => reject(tx.error);
      };
      req.onerror = () => reject(req.error);
    });

    // Re-open managed connection
    db = new FactorialDB();
    await db.open();
    const result = await db.getAll();
    expect(result).toEqual([{ n: 0, value: '1' }]);
  });
});
