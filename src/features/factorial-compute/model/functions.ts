/* global CustomFunctions */

import { validateInput, ORIENTATION } from '@shared/types';
import { useSettingsStore, settingsHydrated } from '@entities/settings';
import { computeFactorialRange } from '@shared/math';
import { WorkerClient } from './client';

let workerClient: WorkerClient | null = null;
let workerFailed = false;

export function _setWorkerClient(client: WorkerClient): void {
  workerClient = client;
  workerFailed = false;
}

function getWorkerClient(): WorkerClient | null {
  if (workerFailed) return null;
  if (!workerClient) {
    try {
      const worker = new Worker(
        new URL('./factorial.worker.ts', import.meta.url),
      );
      workerClient = new WorkerClient(worker);
    } catch (err) {
      console.warn('Worker creation failed:', err);
      workerFailed = true;
      return null;
    }
  }
  return workerClient;
}

/**
 * Returns a spill range of factorials from 0! to N!.
 * @customfunction FACTORIALROW
 * @param n The upper bound (0–500).
 * @returns A 2D array of factorial values.
 */
export async function factorialRow(
  n: number,
): Promise<string[][]> {
  try {
    validateInput(n);
  } catch (err) {
    throw new CustomFunctions.Error(
      CustomFunctions.ErrorCode.invalidValue,
      err instanceof Error ? err.message : 'Invalid input',
    );
  }

  await settingsHydrated;

  const client = getWorkerClient();
  let results: string[];
  if (client) {
    results = await client.computeFactorialRange(n);
  } else {
    results = computeFactorialRange(n).results;
  }

  const orientation = useSettingsStore.getState().orientation;
  if (orientation === ORIENTATION.COLUMN) {
    return results.map((v) => [v]);
  }
  return [results];
}

if (typeof CustomFunctions !== 'undefined') {
  CustomFunctions.associate('FACTORIALROW', factorialRow);
}
