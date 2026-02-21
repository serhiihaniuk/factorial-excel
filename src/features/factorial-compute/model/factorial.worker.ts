import { computeFactorialRange, hydrateCache } from '@shared/math';
import { FactorialDB, isWorkerRequest, WORKER_MESSAGE } from '@shared/worker';
import type { WorkerResponse } from '@shared/worker';

const db = new FactorialDB();

async function init(): Promise<void> {
  try {
    await db.open();
    const entries = await db.getAll();
    hydrateCache(entries);
  } catch (err) {
    console.warn('IndexedDB hydration failed:', err);
  }
}

const ready = init();

self.onmessage = async (e: MessageEvent) => {
  await ready;

  const data: unknown = e.data;
  if (!isWorkerRequest(data)) return;

  try {
    const { results, newEntries } = computeFactorialRange(data.n);

    if (newEntries.length > 0) {
      db.putMany(newEntries).catch((err) => {
        console.warn('IndexedDB write failed:', err);
      });
    }

    const response: WorkerResponse = {
      type: WORKER_MESSAGE.FACTORIAL_RESULT,
      id: data.id,
      results,
    };
    self.postMessage(response);
  } catch (err) {
    const response: WorkerResponse = {
      type: WORKER_MESSAGE.WORKER_ERROR,
      id: data.id,
      message: err instanceof Error ? err.message : 'Unknown error',
    };
    self.postMessage(response);
  }
};
