import { describe, it, expect, vi, beforeEach } from 'vitest';
import { ORIENTATION } from '@shared/types';

const mockSettings: Record<string, unknown> = {};
(globalThis as Record<string, unknown>).Office = {
  onReady: (cb?: () => void) => {
    if (cb) cb();
    return Promise.resolve();
  },
  context: {
    document: {
      settings: {
        get: (key: string) => mockSettings[key],
        set: (key: string, value: unknown) => { mockSettings[key] = value; },
        saveAsync: () => {},
        remove: (key: string) => { delete mockSettings[key]; },
      },
    },
  },
};

class MockCFError extends Error {
  code: number;
  constructor(code: number, message: string) {
    super(message);
    this.code = code;
  }
}

(globalThis as Record<string, unknown>).CustomFunctions = {
  associate: vi.fn(),
  ErrorCode: { invalidValue: -2 },
  Error: MockCFError,
};

vi.mock('@entities/settings/model/hydration', () => ({
  settingsHydrated: Promise.resolve(),
  markHydrated: vi.fn(),
}));

import { factorialRow, _setWorkerClient } from './functions';
import { useSettingsStore } from '@entities/settings';
import type { WorkerClient } from './client';

function createFakeClient(): WorkerClient {
  return {
    computeFactorialRange: vi.fn(async (n: number) => {
      const facts = [1n];
      for (let i = 1; i <= n; i++) {
        facts.push(facts[i - 1]! * BigInt(i));
      }
      return facts.map((f) => f.toString());
    }),
  } as unknown as WorkerClient;
}

beforeEach(() => {
  useSettingsStore.setState({ orientation: ORIENTATION.ROW });
  _setWorkerClient(createFakeClient());
});

describe('factorialRow — output shaping', () => {
  it('ROW mode → 1×(N+1) shape', async () => {
    const result = await factorialRow(5);
    expect(result).toEqual([['1', '1', '2', '6', '24', '120']]);
    expect(result).toHaveLength(1);
    expect(result[0]).toHaveLength(6);
  });

  it('COLUMN mode → (N+1)×1 shape', async () => {
    useSettingsStore.setState({ orientation: ORIENTATION.COLUMN });
    const result = await factorialRow(5);
    expect(result).toEqual([['1'], ['1'], ['2'], ['6'], ['24'], ['120']]);
    expect(result).toHaveLength(6);
    expect(result[0]).toHaveLength(1);
  });

  it('N=0 → single cell in ROW mode', async () => {
    const result = await factorialRow(0);
    expect(result).toEqual([['1']]);
  });

  it('N=0 → single cell in COLUMN mode', async () => {
    useSettingsStore.setState({ orientation: ORIENTATION.COLUMN });
    const result = await factorialRow(0);
    expect(result).toEqual([['1']]);
  });
});

describe('factorialRow — validation', () => {
  it('N < 0 throws CustomFunctions.Error', async () => {
    await expect(factorialRow(-1)).rejects.toBeInstanceOf(MockCFError);
  });

  it('N > 500 throws CustomFunctions.Error', async () => {
    await expect(factorialRow(501)).rejects.toBeInstanceOf(MockCFError);
  });

  it('N = 3.7 (float) throws CustomFunctions.Error', async () => {
    await expect(factorialRow(3.7)).rejects.toBeInstanceOf(MockCFError);
  });

  it('N = 0 does not throw', async () => {
    await expect(factorialRow(0)).resolves.toBeDefined();
  });

  it('N = 500 does not throw', async () => {
    await expect(factorialRow(500)).resolves.toBeDefined();
  });

  it('N = 499 (boundary) does not throw', async () => {
    await expect(factorialRow(499)).resolves.toBeDefined();
  });

  it('N = 1 does not throw', async () => {
    const result = await factorialRow(1);
    expect(result).toEqual([['1', '1']]);
  });

  it('N = NaN throws CustomFunctions.Error', async () => {
    await expect(factorialRow(NaN)).rejects.toBeInstanceOf(MockCFError);
  });

  it('N = Infinity throws CustomFunctions.Error', async () => {
    await expect(factorialRow(Infinity)).rejects.toBeInstanceOf(MockCFError);
  });

  it('error code is invalidValue for negative N', async () => {
    try {
      await factorialRow(-5);
      expect.fail('Should have thrown');
    } catch (err) {
      expect(err).toBeInstanceOf(MockCFError);
      expect((err as MockCFError).code).toBe(-2);
    }
  });

  it('error code is invalidValue for N > 500', async () => {
    try {
      await factorialRow(501);
      expect.fail('Should have thrown');
    } catch (err) {
      expect(err).toBeInstanceOf(MockCFError);
      expect((err as MockCFError).code).toBe(-2);
    }
  });
});

describe('factorialRow — worker delegation', () => {
  it('calls computeFactorialRange with correct N', async () => {
    const fakeClient = createFakeClient();
    _setWorkerClient(fakeClient);
    await factorialRow(7);
    expect(fakeClient.computeFactorialRange).toHaveBeenCalledWith(7);
  });
});
