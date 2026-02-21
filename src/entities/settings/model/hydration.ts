let resolveHydration: () => void;
const hydrationPromise = new Promise<void>((res) => {
  resolveHydration = res;
});

const HYDRATION_TIMEOUT_MS = 5_000;
export const settingsHydrated = Promise.race([
  hydrationPromise,
  new Promise<void>((res) => {
    setTimeout(res, HYDRATION_TIMEOUT_MS);
  }),
]);

export function markHydrated(): void {
  resolveHydration();
}
