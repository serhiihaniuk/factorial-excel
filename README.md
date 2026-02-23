# TESTVELIXO.FACTORIALROW

Excel custom function add-in that returns a spill range of factorials from `0!` to `N!`.

## Demo

![Demo](./assets/factorial_demo.gif)

## AI Disclosure

I approached this task the same way I approach my everyday work. AI assisted with implementation, but every architectural decision, code review, and refactor was mine. This project is not blind AI generation.

1. **System design (~1.5 hrs)** - Designed the architecture through iterative discussion, making every technical decision personally. Documented in `SYSTEM-DESIGN.md`.
2. **Implementation** - Split the design into isolated tasks and fed them to Claude Code one at a time.
3. **Manual verification (~20 min)** - Sideloaded in Excel Online, made sure every requirement and every optional feature was implemented properly, fixed errors.
4. **Code review and refactoring (~1.5 hrs)** - Reviewed every file and function manually, refactored project to fully match my vision.

### All core requirements and all 5 optional features are implemented:

- Task pane with row/column toggle that recalculates the workbook
- Setting survives page reload, saved per document via Office.Settings (not localStorage)
- Incremental factorial cache
- BigInt precision up to N=500
- Web Worker offloading

### Beyond the spec:

- Cache persisted in IndexedDB from Worker, hydrated on load (survives page reload)
- Deferred cache warm-up (0!-49! pre-computed non-blocking via setTimeout)

### Would be nice

- Migrate from Webpack to Vite. Office.js scaffolding defaults to Webpack, but Vite would align with the rest of the tooling (already using Vitest) and improve dev server startup and HMR.
- Async batch scheduler (time-slicing) instead of Web Worker. During the design phase I concluded that Web Worker is harmful here: native BigInt computes 500! in <1ms, so the postMessage serialization overhead exceeds the computation itself. An async scheduler would yield to the event loop without the IPC tax. Implemented Web Worker to satisfy the requirement regardless.

## Architecture

Project follows Feature-Sliced Design (FSD), trimmed to the minimum required layers. Well-documented, proven pattern that enforces separation of concerns, clear dependency direction, and testability by design. Allows quick onboarding and easy extension of the project.

Each `shared/` segment (`math/`, `worker/`, `types/`) has zero cross-imports and can be extracted to its own npm package as-is. Orchestration lives in `features/`, keeping shared code pure and reusable.

`shared/math/` is a standalone factorial engine with zero dependencies - not bound to any framework, can be replaced or extracted to npm as-is.

TypeScript strict mode as a shift-left strategy: branded types enforce validation order at compile time, as const objects are the single source of truth for all discriminators, and runtime type guards validate data at every async boundary (Worker IPC, IndexedDB, Office.Settings). Invalid states are unrepresentable.

State management via Zustand - minimal, no boilerplate, exposes `getState()` for synchronous reads from the custom function outside the React tree. Custom storage adapter allowed seamless sync between Zustand store and Office.Settings framework.

Testing via Vitest with co-located test files. Unit-heavy by design - architecture pushes business logic into pure modules with zero external dependencies. Worker IPC tested via FakeWorker, IndexedDB via fake-indexeddb. No automated E2E - Office.js custom functions require a live Excel host with no headless option if I understood it correctly.

### Data flow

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

## Project Structure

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
│   │   │   ├── factorial.worker.ts     # Web Worker: connects math engine ↔ persistent storage
│   │   │   ├── client.ts               # Promise-based Worker IPC with correlation IDs
│   │   │   └── functions.ts            # TESTVELIXO.FACTORIALROW - validates, delegates, shapes spill range
│   │   └── index.ts
│   ├── orientation-toggle/             # Row/Column toggle with workbook recalculation
│   │   ├── ui/
│   │   │   └── OrientationToggle.tsx
│   │   └── index.ts
│   └── recalculate-sheet/              # Full workbook recalculation trigger
│       ├── model/
│       │   └── recalculate.ts          # Excel.run → calculate('Full') - documented why not Recalculate
│       └── index.ts
│
├── entities/                           # Entities layer - business domain state
│   └── settings/                       # Per-document orientation preference
│       ├── model/
│       │   ├── store.ts                # Zustand store with runtime-validated hydration
│       │   └── office-storage.ts       # Custom storage adapter: Office.Settings (per-document, not per-browser)
│       └── index.ts                    # Exports store + settingsHydrated promise
│
└── shared/                             # Shared layer - zero cross-imports, each segment independently packageable
    │
    ├── math/                           # 📦 Standalone factorial engine
    │   │                               #    Zero dependencies. Pure BigInt arithmetic.
    │   │                               #    Incremental computation with injectable cache.
    │   │                               #    Deferred warm-up (0!-49!) via setTimeout.
    │   │                               #    Could be extracted to its own npm package as-is.
    │   ├── factorial.ts
    │   └── index.ts
    │
    ├── worker/                         # 📦 Standalone Web Worker infrastructure
    │   │                               #    Typed IPC protocol (discriminated unions + runtime guards).
    │   │                               #    Generic IndexedDB persistence layer.
    │   │                               #    Framework-agnostic - no Office.js, no React, no Zustand.
    │   ├── types.ts                    #    WORKER_MESSAGE const, WorkerRequest/Response, type guards
    │   ├── indexeddb.ts                #    FactorialDB - typed IndexedDB wrapper with batch writes
    │   └── index.ts
    │
    └── types/                          # 📦 Standalone domain types & validators
        │                               #    Const-derived types (single source of truth).
        │                               #    Branded types for compile-time validation enforcement.
        │                               #    Runtime type guards at every async boundary.
        ├── orientation.ts              #    ORIENTATION const → Orientation type + isOrientation guard
        ├── factorial-input.ts          #    ValidFactorialInput branded type + MAX_N + validateInput
        └── index.ts
```

## Getting Started

```bash
npm install
npm run start
```

This will sideload the add-in in Excel. For Excel Online, follow the [manual sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing).

## Tests

```bash
npm run test          # single run
npm run test:watch    # watch mode
```
