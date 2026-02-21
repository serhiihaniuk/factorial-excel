# FactorialRow Excel Add-in - System Design Document

## 1. Overview

A custom Excel Add-in that introduces `=TESTVELIXO.FACTORIALROW(N)` - a custom function that computes factorials from `0!` to `N!` and outputs them as a dynamic spill range. Built with React, TypeScript, Office.js, and the Shared Runtime.

---

## 2. Requirements

### 2.1 Core

| # | Requirement | Acceptance Criteria |
|---|---|---|
| C1 | Office.js framework | All Excel interactions use Office.js APIs |
| C2 | Shared Runtime | Task Pane and Custom Function share the same JS execution context |
| C3 | TypeScript | Strict mode enabled, no `any` leaks |
| C4 | Custom function `TESTVELIXO.FACTORIALROW(N)` | Registered under `TESTVELIXO` namespace, callable from Excel |
| C5 | Returns `[0!, 1!, 2!, ..., N!]` | N=3 -> four cells: `1, 1, 2, 6` |
| C6 | Spill range output | 2D array return, not comma-separated string in one cell |

### 2.2 Optional (all implemented)

| # | Requirement | Acceptance Criteria |
|---|---|---|
| O1 | Task Pane with row/column toggle | Radio buttons switch orientation; toggling triggers full workbook recalculation |
| O2 | Persist orientation setting | Survives page reload in Excel Online. Stored via `Office.context.document.settings` |
| O3 | Factorial cache | Any individual `N!` is computed at most once per session |
| O4 | N up to 500 without precision loss | Uses `BigInt` internally, returns string representation to Excel |
| O5 | Web Worker offloading | Factorial computation runs off the main thread |

---

## 3. TypeScript Strategy - Shift-Left Type Safety

TypeScript is not just a language choice - it's the first guard against regressions during refactoring and the primary mechanism for trusting AI-assisted code generation. When types are strict enough, entire categories of bugs become unrepresentable.

### 3.1 Compiler Configuration

```jsonc
// tsconfig.json
{
  "compilerOptions": {
    "strict": true,                    // enables all strict checks below
    "noUncheckedIndexedAccess": true,  // Map.get() returns T | undefined
    "exactOptionalPropertyTypes": true,// undefined != optional
    "noImplicitReturns": true,
    "noFallthroughCasesInSwitch": true,
    "forceConsistentCasingInFileNames": true
  }
}
```

`strict: true` alone enables `noImplicitAny`, `strictNullChecks`, `strictFunctionTypes`, etc. The additional flags close the remaining gaps that `strict` doesn't cover.

### 3.2 Type Design Principles

**Derive types from constants - single source of truth:**

```typescript
// shared/types/orientation.ts
export const ORIENTATION = { ROW: 'ROW', COLUMN: 'COLUMN' } as const;
export type Orientation = (typeof ORIENTATION)[keyof typeof ORIENTATION];
```

**Const-derived message types for IPC:**

```typescript
// shared/worker/types.ts
export const WORKER_MESSAGE = {
  COMPUTE_FACTORIAL_RANGE: 'COMPUTE_FACTORIAL_RANGE',
  FACTORIAL_RESULT: 'FACTORIAL_RESULT',
  WORKER_ERROR: 'WORKER_ERROR',
} as const;

type WorkerRequest = {
  type: typeof WORKER_MESSAGE.COMPUTE_FACTORIAL_RANGE;
  id: string;
  n: number;
};

type WorkerResponse =
  | { type: typeof WORKER_MESSAGE.FACTORIAL_RESULT; id: string; results: string[] }
  | { type: typeof WORKER_MESSAGE.WORKER_ERROR; id: string; message: string };
```

**Branded types for validated domain values:**

```typescript
// shared/types/factorial-input.ts
declare const __brand: unique symbol;
export type ValidFactorialInput = number & { readonly [__brand]: 'ValidFactorialInput' };

export const MAX_N = 500;

export function validateInput(n: number): ValidFactorialInput {
  if (!Number.isInteger(n) || n < 0 || n > MAX_N) {
    throw new RangeError(`Expected integer 0-${MAX_N}, got ${n}`);
  }
  return n as ValidFactorialInput;
}
```

### 3.3 Runtime Validation at Async Boundaries

TypeScript's type system is compile-time only. At async boundaries - `postMessage`, `IndexedDB`, `Office.Settings.get()` - data arrives as `unknown`. A type assertion like `e.data as WorkerResponse` gives zero runtime safety.

**Every async boundary gets a runtime type guard:**

```typescript
// shared/worker/types.ts
function isWorkerResponse(data: unknown): data is WorkerResponse {
  if (typeof data !== 'object' || data === null) return false;
  const obj = data as Record<string, unknown>;

  if (obj.type === WORKER_MESSAGE.FACTORIAL_RESULT) {
    return typeof obj.id === 'string'
      && Array.isArray(obj.results)
      && obj.results.every((r) => typeof r === 'string');
  }
  if (obj.type === WORKER_MESSAGE.WORKER_ERROR) {
    return typeof obj.id === 'string'
      && typeof obj.message === 'string';
  }
  return false;
}
```

**Boundaries that require runtime guards in this project:**

| Boundary | Data crossing | Guard |
|---|---|---|
| Worker -> Main thread | `WorkerResponse` via `postMessage` | `isWorkerResponse()` |
| Main thread -> Worker | `WorkerRequest` via `postMessage` | `isWorkerRequest()` |
| IndexedDB -> Worker | `{ n, value }[]` via `getAll()` | `isFactorialEntry()` |
| Office.Settings -> Store | `string` via `settings.get()` | `isOrientation()` |

**Alternative: Zod schemas.** For a project this size, hand-written type guards are sufficient and add zero dependencies. In a larger project, Zod schemas co-located with type definitions would be preferable.

### 3.4 No `any` Policy

- `any` is banned across the codebase. ESLint rule `@typescript-eslint/no-explicit-any` set to `error`.
- `unknown` is used when the type is genuinely unknown (e.g., `catch` blocks), followed by explicit narrowing.

---

## 4. Architecture

### 4.1 Project Structure - Trimmed Feature-Sliced Design

```
src/
├── app/                                # App layer - bootstrap & providers
│   ├── index.tsx                       # React root mount
│   ├── office-init.ts                  # Office.onReady, hydration promise
│   └── taskpane.html                   # Task pane HTML entry point
│
├── widgets/                            # Widgets layer - composed UI blocks
│   └── task-pane/
│       ├── ui/
│       │   └── TaskPane.tsx            # Assembles layout + features
│       └── index.ts                    # Public API
│
├── features/                           # Features layer - user interactions & orchestration
│   ├── factorial-compute/              # Orchestration layer: wires pure modules into Excel
│   │   ├── model/
│   │   │   ├── factorial.worker.ts     # Web Worker: connects math engine + persistent storage
│   │   │   ├── client.ts              # Promise-based Worker IPC with correlation IDs
│   │   │   └── functions.ts           # TESTVELIXO.FACTORIALROW - validates, delegates, shapes spill range
│   │   └── index.ts
│   ├── orientation-toggle/             # Row/Column toggle with workbook recalculation
│   │   ├── ui/
│   │   │   └── OrientationToggle.tsx
│   │   └── index.ts
│   └── recalculate-sheet/              # Full workbook recalculation trigger
│       ├── model/
│       │   └── recalculate.ts          # Excel.run -> calculate('Full') - documented why not Recalculate
│       └── index.ts
│
├── entities/                           # Entities layer - business domain state
│   └── settings/                       # Per-document orientation preference
│       ├── model/
│       │   ├── store.ts               # Zustand store with runtime-validated hydration
│       │   └── office-storage.ts      # Custom storage adapter: Office.Settings (per-document, not per-browser)
│       └── index.ts                    # Exports store + settingsHydrated promise
│
└── shared/                             # Shared layer - zero cross-imports, each segment independently packageable
    ├── math/                           # Standalone factorial engine, zero dependencies
    │   ├── factorial.ts
    │   └── index.ts
    ├── worker/                         # Standalone Web Worker infrastructure, framework-agnostic
    │   ├── types.ts                    # WORKER_MESSAGE const, WorkerRequest/Response, type guards
    │   ├── indexeddb.ts                # FactorialDB - typed IndexedDB wrapper
    │   └── index.ts
    └── types/                          # Standalone domain types & validators
        ├── orientation.ts              # ORIENTATION const, Orientation type, isOrientation guard
        ├── factorial-input.ts          # ValidFactorialInput branded type, MAX_N, validateInput
        └── index.ts
```

**Why FSD:** Well-documented methodology with standardized boundaries. Trimmed to only the layers this project actually uses. Enforces separation of concerns, clear dependency direction, and testability by design.

**Key design rule:** No `shared/` segment imports from another `shared/` segment. Each segment (`math/`, `worker/`, `types/`) is independently packageable. Orchestration (combining math + worker + settings) lives in `features/factorial-compute/`.

**Segment naming per FSD convention:**
- `ui/` - React components, styles
- `model/` - stores, business logic, data schemas

### 4.2 Layer Dependency Rule

```
widgets -> features -> entities -> shared
                                     ^ no cross-imports between segments
```

- `shared/math/` has zero imports from any other module. Pure functions only.
- `shared/worker/` has zero imports from other shared segments. Framework-agnostic.
- `shared/types/` has zero imports from other shared segments.
- `features/factorial-compute/` wires everything together: imports from `shared/math`, `shared/worker`, `shared/types`, and `entities/settings`.
- `widgets/` composes features into the task pane layout.

---

## 5. Implementation Details

### 5.1 Custom Function Registration

**File:** `src/features/factorial-compute/model/functions.ts`

```typescript
export async function factorialRow(n: number): Promise<string[][]> {
  // 1. Validate at the boundary - translateRangeError to Excel error format
  try {
    validateInput(n);
  } catch (err) {
    throw new CustomFunctions.Error(
      CustomFunctions.ErrorCode.invalidValue,
      err instanceof Error ? err.message : 'Invalid input',
    );
  }

  // 2. Await hydration guard (prevents race condition on workbook open)
  await settingsHydrated;

  // 3. Delegate to Worker (with main-thread fallback)
  const client = getWorkerClient();
  let results: string[];
  if (client) {
    results = await client.computeFactorialRange(n);
  } else {
    results = computeFactorialRange(n).results;
  }

  // 4. Shape output based on persisted orientation
  const orientation = useSettingsStore.getState().orientation;
  if (orientation === ORIENTATION.COLUMN) {
    return results.map((v) => [v]);
  }
  return [results];
}
```

**Key decisions:**
- Validation happens before any computation or Worker IPC. `validateInput` owns the error message, the catch block just translates to Excel's error format.
- Worker is lazily initialized on first call. If Worker instantiation fails, computation falls back to the main thread.
- Return type is `string[][]` - Excel treats string returns as text, preventing scientific notation coercion on large numbers.

### 5.2 Factorial Computation + Cache

**File:** `src/shared/math/factorial.ts`

```typescript
const cache = new Map<number, bigint>();

// Deferred warm-up: non-blocking, runs on next tick
const WARM_UP_LIMIT = 49;
setTimeout(() => {
  let acc = 1n;
  cache.set(0, acc);
  for (let i = 1; i <= WARM_UP_LIMIT; i++) {
    acc *= BigInt(i);
    cache.set(i, acc);
  }
}, 0);

export function hydrateCache(entries: Array<{ n: number; value: string }>): void {
  for (const entry of entries) {
    if (!cache.has(entry.n)) {
      cache.set(entry.n, BigInt(entry.value));
    }
  }
}

export interface ComputeResult {
  results: string[];
  newEntries: Array<{ n: number; value: string }>;
}

export function computeFactorialRange(n: number): ComputeResult {
  const results: string[] = [];
  const newEntries: Array<{ n: number; value: string }> = [];
  let acc = 1n;

  for (let i = 0; i <= n; i++) {
    const cached = cache.get(i);
    if (cached !== undefined) {
      acc = cached;
    } else {
      acc = i === 0 ? 1n : acc * BigInt(i);
      cache.set(i, acc);
      newEntries.push({ n: i, value: acc.toString() });
    }
    results.push(acc.toString());
  }

  return { results, newEntries };
}
```

**Design notes:**

- **Zero imports from other shared segments.** This module is a standalone factorial engine that can be extracted to npm as-is.
- **Cache stores `bigint`, not `string`.** Strings would require re-parsing for incremental computation. `.toString()` conversion happens only at the output boundary.
- **Single-pass computation.** Safe cache read via `get()` + `undefined` check (no non-null assertions). The `i === 0` guard prevents the `0 * BigInt(0) = 0` bug when cache is empty.
- **Deferred warm-up.** Pre-computes 0!-49! via `setTimeout` so it doesn't block the Worker's message handler registration. If `computeFactorialRange` is called before warm-up fires, it computes from scratch - no issue.
- **Incremental build:** If `5!` is cached and `7!` is requested, only `6!` and `7!` are computed.
- **Two-layer cache** (managed by the Worker, not this module):
  - Hot layer: in-memory `Map<number, bigint>` for instant lookups.
  - Cold layer: IndexedDB for persistence across page reloads.

### 5.3 State Management - Zustand + Office.Settings Persistence

**File:** `src/entities/settings/model/store.ts`

```typescript
export const useSettingsStore = create<SettingsState>()(
  persist(
    (set) => ({
      orientation: ORIENTATION.ROW,
      setOrientation: (orientation: Orientation) => set({ orientation }),
    }),
    {
      name: 'settings',
      storage: createJSONStorage(() => officeStorage),
      merge: (persisted, current) => {
        if (!isPersistedSettings(persisted)) return current;
        return {
          ...current,
          orientation: persisted.orientation ?? current.orientation,
        };
      },
    },
  ),
);
```

The `merge` function uses a runtime type guard (`isPersistedSettings`) instead of an `as` cast. Corrupted Office.Settings data falls back to the current (default) state instead of crashing.

**File:** `src/entities/settings/model/office-storage.ts`

Custom Zustand `persist` storage adapter:

```typescript
// Office.context.document.settings is per-document, not per-browser origin.
// This ensures the orientation preference travels with the .xlsx file -
// different workbooks can have different settings.
export const officeStorage: StateStorage = {
  getItem(name: string): string | null {
    try {
      const raw: unknown = Office.context.document.settings.get(`${SETTINGS_KEY}:${name}`);
      return typeof raw === 'string' ? raw : null;
    } catch {
      return null;
    }
  },
  setItem(name: string, value: string): void {
    try {
      Office.context.document.settings.set(`${SETTINGS_KEY}:${name}`, value);
      Office.context.document.settings.saveAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          console.warn('Settings save failed:', result.error?.message);
        }
      });
    } catch {
      // Office API unavailable
    }
  },
  // ...
};
```

**Why `Office.context.document.settings` over `localStorage`:**
- `localStorage` is tied to the browser origin. If the user opens a different `.xlsx` file, they'd see the same setting.
- `Office.Settings` are per-document. The orientation preference travels with the workbook file.

**Why Zustand:**
- The custom function is not a React component - it can't use `useContext`. Zustand exposes `getState()` for synchronous reads outside the React tree.
- Minimal, no boilerplate. Custom storage adapter allowed seamless sync between Zustand store and Office.Settings.

### 5.4 Hydration Guard (Startup Race Condition)

**Problem:** When a workbook opens, Excel may evaluate `FACTORIALROW(N)` before `Office.onReady()` fires and the Zustand store hydrates from `Office.Settings`. The function would read the default orientation instead of the user's saved preference.

**Solution:** `settingsHydrated` promise exported from `entities/settings/`:

```typescript
let resolveHydration: () => void;
export const settingsHydrated = new Promise<void>((res) => {
  resolveHydration = res;
});

Office.onReady(async () => {
  await useSettingsStore.persist.rehydrate();
  resolveHydration();
});
```

The custom function `await settingsHydrated` before reading orientation. Excel handles the async wait gracefully - the cell shows a loading spinner until the promise resolves.

### 5.5 Web Worker

**File:** `src/features/factorial-compute/model/factorial.worker.ts`

```typescript
import { computeFactorialRange, hydrateCache } from '@shared/math';
import { FactorialDB, isWorkerRequest } from '@shared/worker';
import type { WorkerResponse } from '@shared/worker';

const db = new FactorialDB();

async function init(): Promise<void> {
  try {
    await db.open();
    const entries = await db.getAll();
    hydrateCache(entries);
  } catch {
    // IndexedDB unavailable - continue with in-memory cache only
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
      db.putMany(newEntries).catch(() => {});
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
```

**File:** `src/features/factorial-compute/model/client.ts`

```typescript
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
```

**Design notes:**
- Worker lives in `features/factorial-compute/` because it's orchestration - it wires `shared/math` + `shared/worker/indexeddb`. Shared segments don't import from each other.
- `e.data` typed as `unknown` with runtime type guards at both boundaries.
- Worker injected via constructor for testability.
- Long-lived worker - spawned once, reused for all calls.
- Correlation IDs via `crypto.randomUUID()` support concurrent requests.
- IndexedDB write-through is fire-and-forget with `.catch(() => {})`.

### 5.6 Workbook Recalculation on Toggle

**File:** `src/features/recalculate-sheet/model/recalculate.ts`

```typescript
/**
 * Triggers a full recalculation of the workbook.
 * Must use Full (not Recalculate) because the function signature (N)
 * doesn't change - Excel won't see dirty inputs otherwise.
 */
export async function recalculateWorkbook(): Promise<void> {
  try {
    await Excel.run(async (context) => {
      context.workbook.application.calculate(Excel.CalculationType.full);
      await context.sync();
    });
  } catch (err) {
    console.warn('Workbook recalculation failed:', err instanceof Error ? err.message : err);
  }
}
```

`Full` forces re-evaluation of all formulas regardless of dirty state (equivalent to Ctrl+Alt+F9). `Recalculate` would skip our function because `N` doesn't change when orientation toggles.

### 5.7 Task Pane UI

**File:** `src/features/orientation-toggle/ui/OrientationToggle.tsx`

```tsx
export const OrientationToggle: React.FC = () => {
  const { orientation, setOrientation } = useSettingsStore();

  const handleChange = async (value: Orientation) => {
    setOrientation(value);        // Updates Zustand -> persists to Office.Settings
    await recalculateWorkbook();  // Forces Excel to re-evaluate FACTORIALROW
  };

  return (
    <fieldset>
      <legend>Output orientation</legend>
      <label>
        <input
          type="radio"
          checked={orientation === ORIENTATION.ROW}
          onChange={() => handleChange(ORIENTATION.ROW)}
        />
        Row
      </label>
      <label>
        <input
          type="radio"
          checked={orientation === ORIENTATION.COLUMN}
          onChange={() => handleChange(ORIENTATION.COLUMN)}
        />
        Column
      </label>
    </fieldset>
  );
};
```

---

## 6. Data Flow

```
User enters =TESTVELIXO.FACTORIALROW(5)
  |
  +- Validate: 0 <= N <= 500, integer -- fail -> #VALUE!
  |
  +- await settingsHydrated (guard against startup race)
  |
  +- getWorkerClient()
  |    |
  |    +- Worker available:
  |    |    +- [Worker] await IndexedDB hydration (first call only)
  |    |    +- [Worker] single-pass: cache hit or compute + cache
  |    |    +- [Worker] write new values to IndexedDB (fire-and-forget)
  |    |    +- [Worker] postMessage -> ["1","1","2","6","24","120"]
  |    |
  |    +- Worker unavailable:
  |         +- [Main thread] computeFactorialRange(5) directly
  |
  +- Read orientation from Zustand store
  |
  +- Shape output:
       ROW    -> [["1","1","2","6","24","120"]]           // 1x6
       COLUMN -> [["1"],["1"],["2"],["6"],["24"],["120"]] // 6x1
  |
  +- Excel renders spill range
```

---

## 7. Edge Cases & Validation

| Input | Behavior | Rationale |
|---|---|---|
| `N = 0` | Returns `[["1"]]` (single cell: `0! = 1`) | Valid input, 1 element |
| `N = -1` | `#VALUE!` error | Factorial undefined for negatives |
| `N = 3.7` | `#VALUE!` error | Reject non-integers (no silent truncation) |
| `N = 501` | `#VALUE!` error | Explicit upper bound to prevent memory/perf issues |
| `N = 170` | String `"7257415615307998...000"` | Beyond JS `Number.MAX_SAFE_INTEGER`, string preserves precision |
| `N = 500` | 1,135-digit string | BigInt handles it; <1ms computation |
| Toggle during function evaluation | Hydration guard ensures correct orientation | Promise-based startup synchronization |
| Worker fails to spawn | Main thread fallback | Graceful degradation, no user-visible error |

---

## 8. Testing Strategy

### 8.1 Testing Pyramid

```
         /  E2E  \          Manual sideload in Excel Online
        /----------\         (not automated - Office.js has no headless runtime)
       / Integration \       Worker IPC round-trips, IndexedDB, Store persistence
      /----------------\
     /    Unit Tests     \   Pure math, cache logic, output shaping, validation
    /----------------------\
```

**Unit-heavy by design.** The architecture pushes all business logic into `shared/math/` which has zero external dependencies - pure functions in, deterministic results out.

**No automated E2E.** Office.js custom functions can only be tested inside a running Excel host. There is no headless Excel runtime. Manual sideload testing in Excel Online covers this.

### 8.2 Testability by Design

The architecture is deliberately structured so that the hardest-to-test layer (Office.js) is the thinnest:

```
shared/math/factorial.ts              <- Pure functions, zero mocks
features/factorial-compute/client.ts  <- Mock Worker via FakeWorker
shared/worker/indexeddb.ts            <- Mock via fake-indexeddb
entities/settings/model/store.ts      <- Mock Office.Settings
features/factorial-compute/functions.ts <- Thin adapter, tested via mocked deps
```

**Key principle:** Business logic never imports Office.js. The custom function is a thin adapter that validates, delegates to the worker, reads orientation, and reshapes.

### 8.3 Solving Hard Testing Problems

**Problem 1: Testing Web Worker IPC**

Workers can't be instantiated in Vitest's Node environment. Solution: Worker injected via constructor, tested with FakeWorker that simulates the postMessage/onmessage contract:

```typescript
class FakeWorker {
  onmessage: ((e: MessageEvent) => void) | null = null;
  postMessage(data: unknown): void {
    if (!isWorkerRequest(data)) return;
    queueMicrotask(() => {
      const { results } = computeFactorialRange(data.n);
      this.onmessage?.({
        data: { type: WORKER_MESSAGE.FACTORIAL_RESULT, id: data.id, results },
      } as MessageEvent);
    });
  }
}
```

Factorial logic lives in `shared/math/`, not inside the worker file. The worker is a thin message router around pure functions.

**Problem 2: Testing IndexedDB in Node**

Use `fake-indexeddb` - a spec-compliant in-memory implementation:

```typescript
import 'fake-indexeddb/auto'; // Polyfills globalThis.indexedDB
```

**Problem 3: Testing Office.js interactions**

Mock at the global level for store and persistence tests.

### 8.4 Test Coverage Map

| Module | What | Mock Required |
|---|---|---|
| `shared/math/factorial.ts` | Correctness (0!=1, 5!=120, 170! known value, 500! 1135 digits), incremental cache, hydration, edge cases | None |
| `shared/worker/indexeddb.ts` | Write/read round-trip, hydration flow | `fake-indexeddb` |
| `shared/worker/types.ts` | Type guards: valid inputs pass, malformed rejected | None |
| `features/factorial-compute/client.ts` | Promise resolution, error propagation, concurrent requests, correlation IDs, malformed message handling | `FakeWorker` |
| `features/factorial-compute/functions.ts` | Row/column output shaping, validation errors | Worker mock + Office.js mock |
| `entities/settings/model/store.ts` | Default orientation, toggle, persist adapter | Office.js mock |
| `features/orientation-toggle/` | Radio renders, change handler fires | React Testing Library |

Tests are co-located with source files (e.g., `factorial.ts` and `factorial.test.ts` in the same folder).

---

## 9. Technology Choices

| Concern | Choice | Rationale |
|---|---|---|
| Framework | Office.js + Shared Runtime | Required by spec; shared runtime enables state sharing between task pane and custom function |
| Language | TypeScript (strict) | Required by spec; strict mode enforces shift-left validation |
| UI | React | Well-supported by Office Add-in tooling |
| State | Zustand | Readable outside React tree via `getState()` (critical for custom function); custom storage adapter for Office.Settings sync |
| Persistence | `Office.context.document.settings` | Per-document (not per-browser), survives reload, travels with `.xlsx` file |
| Precision | Native `BigInt` | No library needed; handles 500! (1,135 digits) natively |
| Computation | Web Worker | Offloads BigInt math from main thread; cache stays in worker memory |
| Cache | In-memory Map + IndexedDB | Hot layer for instant reads, cold layer survives page reload |
| Build | Webpack 5 | Default Office Add-in tooling; supports `import.meta.url` for worker bundling |
| Testing | Vitest + fake-indexeddb + React Testing Library | Fast, TS-native, ESM support |
