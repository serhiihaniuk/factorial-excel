import type { FactorialEntry } from './types';
import { isFactorialEntry } from './types';

const DB_NAME = 'factorial-row';
const STORE_NAME = 'factorials';
const DB_VERSION = 1;

export class FactorialDB {
  private db: IDBDatabase | null = null;

  async open(): Promise<void> {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(DB_NAME, DB_VERSION);

      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME, { keyPath: 'n' });
        }
      };

      request.onsuccess = () => {
        this.db = request.result;
        resolve();
      };

      request.onerror = () => {
        reject(request.error);
      };
    });
  }

  async getAll(): Promise<FactorialEntry[]> {
    const db = this.requireDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const request = store.getAll();

      request.onsuccess = () => {
        const raw = request.result as unknown[];
        const entries = raw.filter(isFactorialEntry);
        resolve(entries);
      };

      request.onerror = () => {
        reject(request.error);
      };
    });
  }

  async putMany(entries: FactorialEntry[]): Promise<void> {
    if (entries.length === 0) return;
    const db = this.requireDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);

      for (const entry of entries) {
        store.put(entry);
      }

      tx.oncomplete = () => {
        resolve();
      };

      tx.onerror = () => {
        reject(tx.error);
      };
    });
  }

  close(): void {
    this.db?.close();
    this.db = null;
  }

  private requireDb(): IDBDatabase {
    if (!this.db) {
      throw new Error('FactorialDB not opened. Call open() first.');
    }
    return this.db;
  }
}
