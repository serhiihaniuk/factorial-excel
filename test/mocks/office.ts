const mockSettings: Record<string, unknown> = {};

export const mockOffice = {
  onReady: (callback?: () => void) => {
    if (callback) callback();
    return Promise.resolve();
  },
  context: {
    document: {
      settings: {
        get: (key: string) => mockSettings[key],
        set: (key: string, value: unknown) => {
          mockSettings[key] = value;
        },
        saveAsync: (callback?: (result: { status: string }) => void) => {
          if (callback) callback({ status: 'succeeded' });
        },
        remove: (key: string) => {
          delete mockSettings[key];
        },
      },
    },
  },
};

// Make it available globally for tests
(globalThis as Record<string, unknown>).Office = mockOffice;
