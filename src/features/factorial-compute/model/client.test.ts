import { describe, it, expect, vi } from 'vitest';
import { WorkerClient } from './client';
import { computeFactorialRange } from '@shared/math';
import type { WorkerRequest, WorkerResponse } from '@shared/worker';
import { isWorkerRequest, WORKER_MESSAGE } from '@shared/worker';

class FakeWorker {
  onmessage: ((e: MessageEvent) => void) | null = null;

  postMessage(data: unknown): void {
    if (!isWorkerRequest(data)) return;
    const req = data as WorkerRequest;

    queueMicrotask(() => {
      try {
        const { results } = computeFactorialRange(req.n);
        const response: WorkerResponse = {
          type: WORKER_MESSAGE.FACTORIAL_RESULT,
          id: req.id,
          results,
        };
        this.onmessage?.({ data: response } as MessageEvent);
      } catch (err) {
        const response: WorkerResponse = {
          type: WORKER_MESSAGE.WORKER_ERROR,
          id: req.id,
          message: err instanceof Error ? err.message : 'Unknown error',
        };
        this.onmessage?.({ data: response } as MessageEvent);
      }
    });
  }
}

function createClient(): WorkerClient {
  const fake = new FakeWorker();
  return new WorkerClient(fake as unknown as Worker);
}

describe('WorkerClient', () => {
  it('resolves with correct results for N=5', async () => {
    const client = createClient();
    const results = await client.computeFactorialRange(5);
    expect(results).toEqual(['1', '1', '2', '6', '24', '120']);
  });

  it('resolves with single element for N=0', async () => {
    const client = createClient();
    const results = await client.computeFactorialRange(0);
    expect(results).toEqual(['1']);
  });

  it('concurrent requests resolve independently', async () => {
    const client = createClient();
    const [r5, r3, r10] = await Promise.all([
      client.computeFactorialRange(5),
      client.computeFactorialRange(3),
      client.computeFactorialRange(10),
    ]);
    expect(r5).toHaveLength(6);
    expect(r3).toHaveLength(4);
    expect(r10).toHaveLength(11);
    expect(r5[5]).toBe('120');
    expect(r3[3]).toBe('6');
    expect(r10[10]).toBe('3628800');
  });

  it('propagates errors from worker', async () => {
    const errorWorker = {
      onmessage: null as ((e: MessageEvent) => void) | null,
      postMessage(data: unknown) {
        if (!isWorkerRequest(data)) return;
        const req = data as WorkerRequest;
        queueMicrotask(() => {
          const response: WorkerResponse = {
            type: WORKER_MESSAGE.WORKER_ERROR,
            id: req.id,
            message: 'computation failed',
          };
          this.onmessage?.({ data: response } as MessageEvent);
        });
      },
    };
    const client = new WorkerClient(errorWorker as unknown as Worker);
    await expect(client.computeFactorialRange(5)).rejects.toThrow(
      'computation failed',
    );
  });

  it('ignores messages with unknown correlation IDs', async () => {
    const fake = new FakeWorker();
    const client = new WorkerClient(fake as unknown as Worker);

    fake.onmessage?.({
      data: { type: WORKER_MESSAGE.FACTORIAL_RESULT, id: 'unknown-id', results: ['999'] },
    } as MessageEvent);

    const results = await client.computeFactorialRange(3);
    expect(results).toEqual(['1', '1', '2', '6']);
  });

  it('ignores non-WorkerResponse messages', async () => {
    const fake = new FakeWorker();
    const client = new WorkerClient(fake as unknown as Worker);

    fake.onmessage?.({ data: 'not a response' } as MessageEvent);
    fake.onmessage?.({ data: null } as MessageEvent);
    fake.onmessage?.({ data: { type: 'UNKNOWN' } } as MessageEvent);

    const results = await client.computeFactorialRange(2);
    expect(results).toEqual(['1', '1', '2']);
  });

  it('uses crypto.randomUUID for correlation IDs', async () => {
    const uuidSpy = vi.spyOn(crypto, 'randomUUID');
    const client = createClient();
    await client.computeFactorialRange(1);
    expect(uuidSpy).toHaveBeenCalledOnce();
    uuidSpy.mockRestore();
  });

  it('mixed concurrent: some succeed, some fail', async () => {
    let callCount = 0;
    const mixedWorker = {
      onmessage: null as ((e: MessageEvent) => void) | null,
      postMessage(data: unknown) {
        if (!isWorkerRequest(data)) return;
        const req = data as WorkerRequest;
        callCount++;
        const shouldFail = callCount % 2 === 0;
        queueMicrotask(() => {
          if (shouldFail) {
            this.onmessage?.({
              data: { type: WORKER_MESSAGE.WORKER_ERROR, id: req.id, message: 'fail' },
            } as MessageEvent);
          } else {
            const { results } = computeFactorialRange(req.n);
            this.onmessage?.({
              data: { type: WORKER_MESSAGE.FACTORIAL_RESULT, id: req.id, results },
            } as MessageEvent);
          }
        });
      },
    };
    const client = new WorkerClient(mixedWorker as unknown as Worker);

    const results = await Promise.allSettled([
      client.computeFactorialRange(3),
      client.computeFactorialRange(5),
      client.computeFactorialRange(2),
    ]);

    expect(results[0]!.status).toBe('fulfilled');
    expect(results[1]!.status).toBe('rejected');
    expect(results[2]!.status).toBe('fulfilled');
  });

  it('each request gets a unique correlation ID', async () => {
    const ids: string[] = [];
    const spyWorker = {
      onmessage: null as ((e: MessageEvent) => void) | null,
      postMessage(data: unknown) {
        if (!isWorkerRequest(data)) return;
        const req = data as WorkerRequest;
        ids.push(req.id);
        queueMicrotask(() => {
          this.onmessage?.({
            data: { type: WORKER_MESSAGE.FACTORIAL_RESULT, id: req.id, results: ['1'] },
          } as MessageEvent);
        });
      },
    };
    const client = new WorkerClient(spyWorker as unknown as Worker);
    await Promise.all([
      client.computeFactorialRange(0),
      client.computeFactorialRange(0),
      client.computeFactorialRange(0),
    ]);
    expect(new Set(ids).size).toBe(3);
  });
});
