export const WORKER_MESSAGE = {
  COMPUTE_FACTORIAL_RANGE: 'COMPUTE_FACTORIAL_RANGE',
  FACTORIAL_RESULT: 'FACTORIAL_RESULT',
  WORKER_ERROR: 'WORKER_ERROR',
} as const;

export type WorkerRequest = {
  type: typeof WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE;
  id: string;
  n: number;
};

export type WorkerResponse =
  | { type: typeof WORKER_MESSAGE.FACTORIAL_RESULT; id: string; results: string[] }
  | { type: typeof WORKER_MESSAGE.WORKER_ERROR; id: string; message: string };

export function isWorkerRequest(value: unknown): value is WorkerRequest {
  if (typeof value !== 'object' || value === null) return false;
  const obj = value as Record<string, unknown>;
  return (
    obj.type === WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE &&
    typeof obj.id === 'string' &&
    typeof obj.n === 'number'
  );
}

export function isWorkerResponse(value: unknown): value is WorkerResponse {
  if (typeof value !== 'object' || value === null) return false;
  const obj = value as Record<string, unknown>;
  if (typeof obj.id !== 'string') return false;

  if (obj.type === WORKER_MESSAGE.FACTORIAL_RESULT) {
    return (
      Array.isArray(obj.results) &&
      obj.results.every((r: unknown) => typeof r === 'string')
    );
  }
  if (obj.type === WORKER_MESSAGE.WORKER_ERROR) {
    return typeof obj.message === 'string';
  }
  return false;
}

export interface FactorialEntry {
  n: number;
  value: string;
}

export function isFactorialEntry(value: unknown): value is FactorialEntry {
  if (typeof value !== 'object' || value === null) return false;
  const obj = value as Record<string, unknown>;
  return typeof obj.n === 'number' && typeof obj.value === 'string';
}
