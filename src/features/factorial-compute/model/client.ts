import { isWorkerResponse, WORKER_MESSAGE } from '@shared/worker';
import type { WorkerRequest } from '@shared/worker';

interface PendingRequest {
  resolve: (results: string[]) => void;
  reject: (error: Error) => void;
}

export class WorkerClient {
  private worker: Worker;
  private pending = new Map<string, PendingRequest>();

  constructor(worker: Worker) {
    this.worker = worker;
    this.worker.onmessage = (e: MessageEvent) => {
      this.handleMessage(e.data);
    };
  }

  computeFactorialRange(n: number): Promise<string[]> {
    const id = crypto.randomUUID();
    const message: WorkerRequest = {
      type: WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE,
      id,
      n,
    };

    return new Promise<string[]>((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.worker.postMessage(message);
    });
  }

  private handleMessage(data: unknown): void {
    if (!isWorkerResponse(data)) return;

    const pending = this.pending.get(data.id);
    if (!pending) return;
    this.pending.delete(data.id);

    switch (data.type) {
      case WORKER_MESSAGE.FACTORIAL_RESULT:
        pending.resolve(data.results);
        break;
      case WORKER_MESSAGE.WORKER_ERROR:
        pending.reject(new Error(data.message));
        break;
    }
  }
}
