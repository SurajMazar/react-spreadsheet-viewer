# Sheet Viewer — Project Guide for AI Agents

> **Purpose of this file:** Provide any LLM or AI coding assistant with full context to understand, navigate, modify, and extend this project without needing to re-explore the codebase from scratch.

---

## 1. What This Project Is

**Sheet Viewer** is a reusable React component library that parses and renders Excel (`.xlsx`, `.xls`) and CSV files in a Google Sheets-like UI. It is published on npm as **`rc-sheet-viewer-17`**. It is designed to:

- Handle very large datasets (100k+ rows, 100+ columns) via virtualized rendering.
- Be embedded in any React application as a drop-in `<SheetViewer />` component.
- Support both **view** and **edit** modes.
- Accept data via props (URL string, `File`, `ArrayBuffer`, or `ArrayBufferView`) — not through an internal upload UI.
- Expose an imperative API via `React.forwardRef` for programmatic access to sheet data and navigation.

The project also includes a **demo application** (with file upload) and **Storybook** stories for component documentation and visual testing with **Chromatic**.

### Installation (for consumers)

```bash
npm install rc-sheet-viewer-17
# or
pnpm add rc-sheet-viewer-17
```

```tsx
import { SheetViewer } from 'rc-sheet-viewer-17';
import 'rc-sheet-viewer-17/style.css';
```

Full TypeScript support is included — all props, handle types, and data types are exported.

---

## 2. Tech Stack

| Concern | Library / Tool | Notes |
|---|---|---|
| Framework | React 17 / 18 / 19 | Uses `forwardRef`, `useImperativeHandle`; peer dep supports 17+ |
| Build | Vite 7 | Dual build: demo app + library package |
| Language | TypeScript (strict) | Full codebase, no JS files in `src/` |
| Type Generation | vite-plugin-dts | Generates rolled-up `.d.ts` declarations during library build |
| State | Zustand 5 (`zustand/vanilla` + `zustand/traditional`) | Instance-scoped stores; uses `use-sync-external-store` shim for React 17 compat |
| Virtualization | @tanstack/react-virtual 3 | Two `useVirtualizer` instances (rows + columns) |
| Excel Parsing | xlsx (SheetJS) 0.18 | Dynamic `import()` for code-splitting |
| CSV Parsing | Custom RFC 4180 parser | `utils/csvParser.ts` (quote-aware, no trimming), no external dep for CSV |
| Charts | Chart.js 4 + react-chartjs-2 5 | Statically imported; tree-shakeable; bar, line, pie, area |
| ZIP/Decompression | fflate | For reading XLSX internal XML (charts, pivots) |
| Styling | Plain CSS | All classes prefixed `sv-` or scoped under `.sheet-viewer` |
| Testing | Vitest 4 + React Testing Library | JSDOM environment |
| Visual Testing | Storybook 10 + Chromatic | Visual regression |
| Package Manager | pnpm | `pnpm-lock.yaml` is the lockfile |
| Linting | ESLint 9 (flat config) | React Hooks + React Refresh plugins |

---

## 3. Directory Structure

```
sheet-viewer/
├── .storybook/
│   ├── main.ts              # Storybook config (stories path, addons, framework)
│   └── preview.ts            # Storybook preview (fullscreen layout)
├── public/
│   └── vite.svg
├── src/
│   ├── assets/
│   │   └── react.svg
│   ├── demo/                 # Demo app (not part of the library package)
│   │   ├── DemoApp.tsx       # File upload wrapper + SheetViewer usage
│   │   └── demo.css          # Demo-specific styles
│   ├── lib/                  # === THE LIBRARY (published package) ===
│   │   ├── index.ts          # Public entry point — re-exports component + types
│   │   ├── SheetViewer.tsx   # Root component (forwardRef, ViewerProvider, inner logic)
│   │   ├── types.ts          # All shared TypeScript types and interfaces
│   │   ├── context/
│   │   │   └── ViewerContext.tsx  # Zustand store (instance-scoped), Provider, hooks
│   │   ├── hooks/
│   │   │   ├── useSourceLoader.ts   # Normalizes source prop → ArrayBuffer
│   │   │   └── useFileParser.ts     # Parses buffer → sheet data (worker, main-thread fallback)
│   │   ├── components/
│   │   │   ├── Grid/
│   │   │   │   ├── VirtualGrid.tsx  # Virtualized spreadsheet grid (row + col virtualizers, resize handles)
│   │   │   │   ├── Cell.tsx         # Read-only cell renderer (wrapping, comments, conditional formatting)
│   │   │   │   └── EditableCell.tsx # Editable cell (with data validation: dropdowns, number/date rules)
│   │   │   ├── Toolbar.tsx          # Top toolbar (download, chart toggle)
│   │   │   ├── ZoomControl.tsx      # Google Sheets-style zoom picker (hosted by FormulaBar)
│   │   │   ├── ToolsSection.tsx     # Renders consumer-registered tools + builds their context
│   │   │   ├── FormulaBar.tsx       # Cell reference input + value display + tools/zoom actions
│   │   │   ├── SheetTabs.tsx        # Bottom sheet tab bar
│   │   │   ├── StatusBar.tsx        # Bottom status bar (row/col count, selection info)
│   │   │   ├── SearchBar.tsx        # Ctrl+F search overlay
│   │   │   ├── ChartPanel.tsx       # Side panel for creating charts from selection
│   │   │   └── ChartOverlays.tsx    # Floating chart overlays extracted from Excel
│   │   ├── formula/                 # Formula engine
│   │   │   ├── parser.ts           # Tokenizer + recursive descent AST parser
│   │   │   ├── evaluator.ts        # AST evaluator with cell reference resolution
│   │   │   ├── functions.ts        # 24 built-in functions (SUM, IF, VLOOKUP, etc.)
│   │   │   └── index.ts            # Public API
│   │   ├── conditionalFormat/
│   │   │   └── evaluator.ts        # Rule evaluator (greaterThan, colorScale, dataBar, etc.)
│   │   ├── validation/
│   │   │   └── validator.ts        # Data validation (list, number, date, custom)
│   │   ├── tools/
│   │   │   └── defineTool.ts       # defineSheetViewerTool — binds a tool's typed config
│   │   ├── utils/
│   │   │   ├── rangeParser.ts       # A1-style reference parsing (A1, A1:B10, A:A, 1:1)
│   │   │   ├── zoom.ts              # Zoom clamping/stepping + pixel scaling
│   │   │   ├── autoFit.ts           # Canvas-based column auto-fit measurement
│   │   │   ├── columnWidths.ts      # Excel !cols → pixel widths
│   │   │   ├── sheetBounds.ts       # Used-range clamping + parse limits (cell budget)
│   │   │   ├── worksheetCells.ts    # Reads a worksheet's cells in either SheetJS layout
│   │   │   ├── worksheetData.ts     # One SheetJS worksheet → SheetData (bounded)
│   │   │   ├── csvParser.ts         # RFC 4180 CSV reader, resumable in chunks
│   │   │   ├── clipboard.ts         # TSV + HTML copy/paste with style preservation
│   │   │   ├── download.ts          # Export as XLSX or CSV
│   │   │   ├── pivotReconstructor.ts # Reconstruct pivot tables from XLSX XML
│   │   │   ├── chartExtractor.ts    # Extract embedded charts from XLSX XML
│   │   │   └── styleExtractor.ts    # Extract cell styles from XLSX XML
│   │   ├── styles/
│   │   │   └── sheet-viewer.css     # All component styles (CSS custom properties)
│   │   └── __tests__/
│   │       └── SheetViewer.test.tsx  # Integration tests for the root component
│   └── main.tsx              # Demo app entry point (renders DemoApp in StrictMode)
├── stories/
│   └── SheetViewer.stories.tsx  # 10 Storybook stories (view, edit, highlight, ref, etc.)
├── index.html                # Demo HTML (loads /src/main.tsx)
├── package.json
├── pnpm-lock.yaml
├── tsconfig.json             # TypeScript config (strict, ES2020, React JSX)
├── vite.config.ts            # Vite + Vitest config (dual build modes)
├── vitest.setup.ts           # Test setup (polyfills for JSDOM: ResizeObserver, File.arrayBuffer)
├── vercel.json               # Vercel deployment config (SPA rewrites for demo app)
└── eslint.config.js          # ESLint flat config
```

---

## 4. Architecture Overview

### Data Flow

```
Source Prop (URL | File | ArrayBuffer | ArrayBufferView)
  │
  ▼
useSourceLoader (hook)
  │  Normalizes to { buffer: ArrayBuffer, fileName }
  ▼
useFileParser (hook)
  │  Main-thread async parsing with requestAnimationFrame yields
  │  Dynamic import('xlsx') for code-splitting
  │  Progress reported to Zustand store
  ▼
Zustand Store (ViewerContext)
  │  Instance-scoped via createStore + React Context
  │  Holds: sheets, sheetNames, selections, parseState, mode
  ▼
SheetViewer (component tree)
  ├── Toolbar (conditionally shows Charts button via `chartable` prop)
  ├── FormulaBar
  ├── VirtualGrid (row + col virtualizers from @tanstack/react-virtual)
  │   ├── Cell / EditableCell (with merged cell rendering)
  │   ├── ChartOverlays (floating)
  │   ├── Keyboard: Ctrl+C/V for clipboard (TSV, Excel-compatible)
  │   └── Wheel handler: nested-container-safe horizontal scroll
  ├── ChartPanel (side panel, hidden when chartable=false)
  ├── SearchBar
  ├── SheetTabs (scrollable with visible scrollbar)
  └── StatusBar
```

### Instance-Scoped State

Each `<SheetViewer />` instance gets its own Zustand store, created inside `ViewerProvider`. This means multiple viewers on the same page are fully isolated. The store is created via `createStore()` from `zustand/vanilla` (pure JS, no React dependency), and accessed through React Context with `useStoreWithEqualityFn` from `zustand/traditional` (which uses the `use-sync-external-store/shim` for React 17 compatibility):

- `useViewerStore(selector)` — reactive selector hook (wraps `useStoreWithEqualityFn`)
- `useViewerStoreApi()` — returns the raw `StoreApi` for imperative access (used in `useImperativeHandle`)

**React 17 Compatibility:** The standard `useStore` from `zustand` uses `React.useSyncExternalStore` (React 18+ only). By using `zustand/traditional` instead, the library uses the `use-sync-external-store/shim` which provides a backward-compatible implementation for React 17+. This shim is bundled into the library output — consumers do not need to install it.

### Parsing Strategy

An Excel workbook is parsed in a **Web Worker**, so the tab stays interactive while it happens. `useFileParser` tries the worker once per parse and falls back to this thread only when one cannot be *started* — a `worker-src` CSP that refuses `blob:`, or an environment with no `Worker` (jsdom, SSR). A workbook the worker read and *rejected* is not re-read here: that would freeze the tab and then fail the same way.

Both paths run the same code, `utils/parseWorkbook.ts`, which takes an `onProgress` and a `yieldToHost`. In the worker `yieldToHost` is a no-op (nothing else wants the thread); on the main thread it is a `requestAnimationFrame` boundary. One pipeline, so the CSP-restricted path cannot drift from the one everybody else gets.

CSV stays on the main thread either way: it reads in chunks already, and 18 MB parses in about 100 ms.

The pipeline:

1. Reads the workbook
3. Processes each sheet (converts to `CellValue[][]`, handles offsets, merges, column widths) — reading only the range the sheet really uses and refusing sheets over `limits` (see §10, "Never trust the declared range")
4. Reconstructs pivot tables from XLSX internal XML (`pivotReconstructor.ts`)
5. Extracts embedded chart overlays from XLSX internal XML (`chartExtractor.ts`)
6. Reports progress (0-100%) to the store at each step

### Virtualization

`VirtualGrid.tsx` creates two `useVirtualizer` instances:
- **Row virtualizer** — virtualizes data rows
- **Column virtualizer** — virtualizes data columns

Constants: `ROW_HEIGHT = 26px`, `COL_WIDTH = 100px`, `ROW_HEADER_WIDTH = 50px`, `COL_HEADER_HEIGHT = 28px`.

Column headers use `colIndexToLetter()` from `rangeParser.ts` for A, B, ..., Z, AA, AB, ... style labels.

---

## 5. Public API

### Component Props (`SheetViewerProps`)

```typescript
interface SheetViewerProps {
  source?: string | File | ArrayBuffer | ArrayBufferView;  // Data source
  mode?: 'view' | 'edit';       // Default: 'view'
  activeSheet?: string;          // Controlled sheet selection
  highlight?: string;            // Excel-style range to highlight (e.g. "A1:D10")
  highlightColor?: string;       // Custom fill color for the selected range (e.g. "rgba(255,0,0,0.1)")
  highlightBorderColor?: string; // Custom border color for the selected range (e.g. "#ff0000")
  highlightable?: boolean;       // Enable cell/range highlighting visuals (default: true)
  gridLines?: GridLineConfig[];  // Data-driven cell borders on arbitrary ranges (Excel "All Borders")
  tools?: SheetViewerTool[];     // Tools registered into the formula bar's action group
  toolsPlacement?: 'left' | 'right';  // Which end the tools sit at (default: 'left')
  renderLoading?: (state: SheetViewerLoadingState) => ReactNode;  // Replace the loading UI
  zoomable?: boolean;            // Show the zoom control in the formula bar (default: true)
  zoomPlacement?: 'left' | 'right';   // Which end the zoom control sits at (default: 'left')
  zoom?: number;                 // Zoom factor (1 = 100%); user can still zoom afterwards
  defaultZoom?: number;          // Starting zoom when `zoom` is not supplied (default: 1)
  zoomLevels?: number[];         // Levels offered by the control (default: [0.5,0.75,0.9,1,1.25,1.5,2])
  minZoom?: number;              // Lowest allowed zoom (default: 0.25)
  maxZoom?: number;              // Highest allowed zoom (default: 4)
  onZoomChange?: (zoom: number) => void;
  showToolbar?: boolean;         // Show/hide the entire toolbar row (default: true)
  showFileName?: boolean;        // Show/hide only the filename/logo in the toolbar (default: true)
  theme?: SheetViewerTheme;      // Override the entire library color palette
  searchMatchColor?: string;     // Background color for search match cells (default: yellow-ish)
  searchActiveColor?: string;    // Background color for the current active search match (default: orange-ish)
  onSheetChange?: (sheetName: string) => void;
  onSheetSelect?: (sheetName: string) => void;  // Callback when a sheet tab is clicked
  onCellChange?: (sheet: string, row: number, col: number, value: CellValue) => void;
  onSelectionChange?: (ranges: CellRange[], cellInfo?: { element: HTMLElement; rect: DOMRect }) => void;
  downloadable?: boolean;        // Show download button
  chartable?: boolean;           // Show Charts button in toolbar (default: true)
  searchable?: boolean;          // Enable Ctrl+F search (default: true)
  tabNavigation?: boolean;       // Tab/Shift+Tab move between cells (default: true)
  keyboardInteractions?: boolean | SheetViewerKeyboardConfig;  // Disable keyboard handling, wholly or by group (default: true)
  height?: number | string;      // Container height
  width?: number | string;       // Container width
  className?: string;            // Extra CSS class
}
```

### Imperative Handle (`SheetViewerHandle`)

Access via `React.useRef<SheetViewerHandle>()`:

```typescript
interface SheetViewerHandle {
  getSheetNames(): string[];
  getSheetData(sheetName?: string): SheetData | null;
  getActiveSheet(): string | null;
  getAllSheets(): Record<string, SheetData>;
  getFileName(): string | null;
  getCellRangeData(range: string, sheetName?: string): CellValue[][] | null;
  getSelectedRangeData(): CellValue[][] | null;
  setActiveSheet(sheetName: string): void;
  setHighlight(range: string, options?: { silent?: boolean }): void;
  clearHighlight(options?: { silent?: boolean }): void;
  getHighlight(): string | null;
  setColumnWidth(colIndex: number, width: number, sheetName?: string): void;
  autoFitColumn(colIndex: number, sheetName?: string): number | null;
  setRowHeight(rowIndex: number, height: number, sheetName?: string): void;
  getZoom(): number;
  setZoom(zoom: number): void;
  zoomIn(): void;
  zoomOut(): void;
  resetZoom(): void;
  getCellComment(cellRef: string, sheetName?: string): CellComment | null;
  setCellComment(cellRef: string, text: string | null, author?: string, sheetName?: string): void;
  undo(): void;
  redo(): void;
  canUndo(): boolean;
  canRedo(): boolean;
}
```

### Library Exports (`src/lib/index.ts`)

```typescript
export { SheetViewer } from './SheetViewer';
export { defineSheetViewerTool } from './tools/defineTool';
export { ZOOM_LEVELS, MIN_ZOOM, MAX_ZOOM, DEFAULT_ZOOM } from './utils/zoom';
export { AUTO_FIT_MIN_WIDTH, AUTO_FIT_MAX_WIDTH } from './utils/autoFit';
export type {
  SheetViewerProps, SheetViewerHandle, SheetViewerSource, SheetViewerMode,
  SheetViewerTheme,
  SheetViewerTool, SheetViewerToolDefinition,
  SheetViewerToolContext, SheetViewerToolClickContext,
  SheetViewerToolIcon, SheetViewerToolIconProps, SheetViewerToolsPlacement,
  SheetViewerLoadingState,
  SheetData, CellRange, CellValue, CellComment, CellStyle,
  ChartOverlay, ChartSeries, ChartType,
  ConditionalFormatRule, ConditionalFormatRuleType,
  GridLineConfig, GridLineBorderStyle, ParsedGridLineConfig,
  MergeCell, SelectionState,
  UndoEntry, ValidationRule, ValidationRuleType,
} from './types';
```

**CSS import:** Consumers must also import the stylesheet:
```typescript
import 'rc-sheet-viewer-17/style.css';
```

---

## 6. Build Modes

Vite is configured with two build modes in `vite.config.ts`:

### Demo App Build (`pnpm build`)
- Entry: `index.html` → `src/main.tsx`
- Bundles everything including React, xlsx, Chart.js
- Manual chunks: `xlsx`, `chartjs`, `react-vendor`
- Output: `dist/` (deployable static site)

### Library Build (`pnpm build:lib`)
- Entry: `src/lib/index.ts`
- ES module entry: `dist/sheet-viewer.js` (~0.1KB, re-exports from main chunk)
- Main chunk: `dist/index-*.js` (~70KB gzipped: ~18KB) — component code, virtualization, zustand, shim
- Chart chunk: `dist/index-*.js` (~255KB gzipped: ~73KB) — chart.js + react-chartjs-2, lazy-loaded
- Chart components: `dist/ChartPanel-*.js` + `dist/ChartOverlays-*.js` (~9KB) — lazy-loaded
- CSS output: `dist/sheet-viewer.css`
- TypeScript declarations: `dist/types/index.d.ts` (generated by `vite-plugin-dts` with `rollupTypes: true`)
- Externalizes: `react`, `react-dom`, `react/jsx-runtime` (consumers provide their own React)
- Code-split dynamic chunks: `xlsx`, `fflate` (browser), `chartExtractor`, `pivotReconstructor`, `styleExtractor`

**Initial load size:** Consumers only load ~70KB of JavaScript on first render. Chart.js (~255KB) and xlsx (~695KB) load lazily on demand.

### Dependency Strategy

```
peerDependencies:  react, react-dom           → Consumer provides (React 17, 18, or 19)
dependencies:      xlsx, zustand, fflate, etc. → Bundled into library output at build time
devDependencies:   react, react-dom, vite, ... → Local dev/test only, not shipped
```

**Important:** `react` and `react-dom` must remain as `peerDependencies` (not `dependencies`). If moved to `dependencies`, consumers get a duplicate React runtime which breaks hooks with "Invalid hook call" errors.

---

## 7. NPM Scripts

| Script | Command | Purpose |
|---|---|---|
| `dev` | `vite` | Start dev server (demo app) |
| `build` | `vite build` | Build demo app |
| `build:lib` | `vite build --mode lib` | Build library package |
| `preview` | `vite preview` | Preview built demo |
| `typecheck` | `tsc --noEmit` | TypeScript type checking |
| `test` | `vitest run` | Run all tests once |
| `test:watch` | `vitest` | Run tests in watch mode |
| `lint` | `eslint .` | Lint the codebase |
| `storybook` | `storybook dev -p 6006` | Start Storybook dev server |
| `build-storybook` | `storybook build` | Build static Storybook |
| `chromatic` | `chromatic --exit-zero-on-changes` | Run Chromatic visual tests |

---

## 8. Testing

### Unit Tests (Vitest + React Testing Library)

Test files follow the `__tests__/` directory convention next to the code they test. **421 tests** across **12 test files**:

- `src/lib/utils/__tests__/rangeParser.test.ts` — 21 tests for cell reference parsing
- `src/lib/utils/__tests__/clipboard.test.ts` — 42 tests for TSV/HTML serialization, style extraction, and roundtrips
- `src/lib/utils/__tests__/download.test.ts` — 8 tests for export utilities
- `src/lib/hooks/__tests__/useSourceLoader.test.ts` — 4 tests for source normalization
- `src/lib/__tests__/SheetViewer.test.tsx` — 28 integration tests for the root component and imperative handle
- `src/lib/components/Grid/__tests__/Cell.test.tsx` — 42 tests (rendering, selection, merged cells, text wrapping, comments)
- `src/lib/components/Grid/__tests__/EditableCell.test.tsx` — 18 tests for editable cell (commit moves, validation)
- `src/lib/components/Grid/__tests__/stepCell.test.ts` — 3 tests for the cell a committed edit moves to
- `src/lib/context/__tests__/ViewerContext.undoSelection.test.ts` — 7 tests for where undo/redo leave the selection
- `src/lib/__tests__/SheetViewer.keyboardEditing.test.tsx` — 12 integration tests for editing from the keyboard (Enter/Tab moves, F2, type-to-edit, Alt+Down, undo back to the edited cell)
- `src/lib/context/__tests__/ViewerContext.test.ts` — 41 tests for store actions (including setCellStyle, setColumnWidth, setRowHeight, setCellComment, undo/redo)
- `src/lib/formula/__tests__/parser.test.ts` — 39 tests for formula tokenizer and parser
- `src/lib/formula/__tests__/evaluator.test.ts` — 41 tests for formula evaluation and cell resolution
- `src/lib/formula/__tests__/functions.test.ts` — 94 tests for 24 formula functions (math, logical, text, lookup)
- `src/lib/validation/__tests__/validator.test.ts` — 27 tests for data validation (list, number, date, custom)
- `src/lib/conditionalFormat/__tests__/evaluator.test.ts` — 37 tests for conditional format rule evaluation

**Test environment:** JSDOM with polyfills in `vitest.setup.ts`:
- `ResizeObserver` mock (needed by `@tanstack/react-virtual`)
- `File.prototype.arrayBuffer` polyfill (not available in JSDOM)
- `@testing-library/jest-dom/vitest` matchers

**Note:** `requestAnimationFrame` is mocked in `SheetViewer.test.tsx` to run callbacks synchronously (JSDOM doesn't process rAF automatically).

### Visual Tests (Storybook + Chromatic)

21 stories in `stories/SheetViewer.stories.tsx`:
Original 10: `FromFile`, `ViewMode`, `EditMode`, `WithHighlight`, `WithDownload`, `CustomSize`, `MultipleInstances`, `ControlledSheet`, `WithRef`, `NoSource`
New 11: `CustomHighlightColors`, `SeparateSearchHighlight`, `SearchHighlightCustomColors`, `GridLinesStory`, `ShowToolbarProp`, `ThemePresets`, `SelectionChangeWithCellInfo`, `HighlightableOff`, `LargeDataset`, `AllFeaturesEnabled`, `ClearHighlight`

Stories use `createMockCsvFile()` to generate test data inline (no external fixture files needed).

---

## 9. Styling Conventions

- All styles in `src/lib/styles/sheet-viewer.css`
- CSS custom properties defined on `.sheet-viewer` root (colors, dimensions, fonts)
- All class names prefixed with `sv-` (e.g. `sv-toolbar`, `sv-grid-wrapper`, `sv-cell`)
- No CSS modules, no Tailwind, no CSS-in-JS
- Layout uses CSS Grid for the main shell; the virtual grid uses absolute positioning

---

## 10. Key Design Decisions & Gotchas

### React StrictMode Compatibility
Effects must not use ref-based deduplication patterns like:
```typescript
// BAD — breaks under StrictMode double-fire
if (source === prevRef.current) return;
prevRef.current = source;
```
Instead, rely on the dependency array + cleanup cancellation pattern. This was a real bug that caused the loading UI to freeze at 0%.

### Parsing in a Worker

This section used to say parsing stayed on the main thread because "parsing is I/O-bound and the rAF yields keep the UI at ~60fps". **Both halves of that were wrong.** Parsing is CPU-bound, and `XLSX.read` is a *single synchronous call* — the rAF yields sit between pipeline steps and cannot interrupt it. Measured on a 250k × 12 workbook, the old path painted **16 frames in 15.2 s** and blocked the main thread for **14.9 s** of it, with a single 8.1 s freeze. No scrolling, no clicks, not even a spinner that animates.

The worker fixes the freeze, which is the part users feel:

| 250k × 12, 41 MB | main thread | worker |
|---|---|---|
| total | 15,187 ms | 10,112 ms |
| **longest freeze** | **8,067 ms** | **356 ms** |
| main thread blocked | 14,949 ms | 356 ms |
| frames painted | 16 | 307 |

The serialization cost the old note worried about is real but small: handing a 3M-cell `ParsedWorkbook` back across `postMessage` costs ~570 ms of main-thread deserialization (~300 ms at 2M cells). That is the 356 ms above, and it is what is left to optimise — not the parse.

**Packaging.** The worker is built standalone and inlined (`?worker&inline` in `workers/parseClient.ts`), reached only through a dynamic `import()`. Vite's own worker emission is unusable for a published library: in lib mode it writes `new Worker(new URL("/assets/worker-<hash>.js", import.meta.url))` — root-absolute and marked `@vite-ignore`, so a consumer's bundler will neither rewrite it nor emit the file. Inlining costs a 362 kB lazy chunk and makes the worker start from a `blob:` URL (hence the CSP fallback), but needs nothing of the consumer: no asset path, no copy step, no bundler config.

Two rules follow:

- **Nothing in `utils/parseWorkbook.ts` or anything it reaches may use a dynamic `import()`.** A worker that code-splits cannot be inlined — Vite fails the build with *"Invalid value iife for option worker.format"*. Keeping `xlsx` out of the library's main chunk is instead the job of the single dynamic import in `useFileParser`, which reaches `parseWorkbook` only on the fallback path.
- **Nothing in that module may touch the DOM**, including anything imported for types only at runtime.

### Zoom Scales Geometry, Not a CSS Transform
Zoom multiplies the sizes the virtualizer measures — column widths, row heights, header bands — and scales grid type/padding through the `--sv-zoom` custom property. It deliberately does **not** wrap the scroll container in `transform: scale()`. Because every measurement stays in real screen pixels, hit testing, scroll offsets, `measurementsCache` and every overlay derived from it (highlight area, copy indicator, merged spans) remain correct at any zoom with no coordinate translation.

Two consequences to keep in mind when touching the grid:
- The store holds **base** (unzoomed) sizes. Anything reading a pointer delta must divide by `zoom` before writing a width/height back (see the resize handler).
- Changing zoom must call `colVirtualizer.measure()` / `rowVirtualizer.measure()`, or the cached offsets drift away from the headers.

`ChartOverlays` is the one exception: it anchors in unzoomed grid coordinates, so `VirtualGrid` scales that whole layer with a transform instead.

### `dense: true`, and the Two Worksheet Layouts

`XLSX.read` is given `dense: true`. SheetJS then stores a worksheet's cells in row arrays (`ws[6][1]`) instead of one object property per A1 address (`ws.B7`), which skips building a few million property keys: on a 100k-row × 20-column workbook that is ~18.0 s → ~12.1 s for the whole in-browser load, and 8,162 ms → 4,401 ms for the `XLSX.read` + `worksheetToSheetData` stage on its own (best of 5, fresh process).

`!ref`, `!cols` and `!merges` are unaffected, and `sheet_to_json` reads either layout, so most of the pipeline never notices. **Anything that walks a worksheet's cells does, and it fails silently.** The natural `for (const key in ws)` sees row indices rather than cell addresses, decodes them to nonsense, and reports a sheet with no cells — which is indistinguishable from a genuinely empty sheet, so nothing throws. `planSheetBounds` and `extractHyperlinks` both did exactly this before the flag went on.

`utils/worksheetCells.ts` is the one place that knows the difference. `denseRows(ws)` returns `null` for the sparse layout (walk A1 keys) or a reader for the dense one. It handles both dense layouts SheetJS has shipped: row arrays at numeric keys (through 0.19, which is what this package pins) and a single `!data` array (0.20+), so the upgrade does not reopen the bug. Any new code that reads cells off a worksheet goes through it.

Two consequences worth knowing:

- `findUsedRange` is now O(rows) on a dense sheet, not O(cells): a row's reach is its last real cell, found by scanning back from the end of the array. Merges are then walked once each and their anchors looked up directly, instead of testing every cell against the merge list.
- `sheet_to_json` fills a row's gaps from `defval` only for rows it built. A row the file left empty comes back as a full row of `defval` from a sparse sheet and as `[]` from a dense one, and trailing empty rows do not come back at all. `squareOff` in `worksheetData.ts` pads `data` back to the full rectangle, because that is what `getSheetData()` has always returned and what the grid's renderers index into.

### Column Widths Need `cellStyles: true`
SheetJS only parses `<cols>` into `worksheet['!cols']` when the workbook is read with `cellStyles: true`. Without that flag it is `undefined` and every author-set column width is silently dropped. `src/lib/utils/columnWidths.ts` converts the resulting entries (`wpx` → `wch` → raw `width`) to pixels. Columns the author never sized are left as **holes** in `colWidths`, so they fall back to the viewer's 100px default rather than Excel's narrower 64px one.

### Never Trust the Declared Range
A sheet's `!ref` is the file's own `<dimension ref>`, and `sheet_to_json` with `defval` + `blankrows` materialises every cell of it — a 1 KB file declaring `A1:XFD1048576` used to allocate ~17 billion cells and kill the tab. `utils/sheetBounds.ts` instead scans the cells the worksheet object really holds (bounded by the file's real content, in whichever layout SheetJS used — see `worksheetCells.ts`), keeps the declared start, shrinks the end to the last real row/col (a merge anchored on a real cell counts to its far corner) and never grows past the declared end. `worksheetData.ts` passes that range to `sheet_to_json` via its `range` option (the worksheet is not mutated), clips `!merges` to it, and holds rows/cols/cells and the total merged area (the grid expands every merged cell into `mergeMap`) to `limits`. Over budget → `SheetData.tooLarge`, rendered by `SheetTooLarge` in place of `VirtualGrid`. Anything else that walks a file-supplied range needs the same treatment: chart series references share one cell budget (`chartExtractor.ts`), pivot fills are skipped when their location would land outside the limits, and CSV is held to `rows × widest row`.

### XLSX Internal XML Access
For features that SheetJS doesn't expose (pivot tables, embedded charts), the raw `.xlsx` ZIP is decompressed with `fflate` and the internal XML files are parsed manually:
- `pivotReconstructor.ts` reads `xl/pivotTables/*.xml` and `xl/pivotCache/*.xml`
- `chartExtractor.ts` reads `xl/charts/*.xml` and `xl/drawings/*.xml`

### CellRange → Pixels
`getRangeBox(range, rowMeasurements, colMeasurements)` in `src/lib/utils/gridGeometry.ts` is the **canonical** way to convert a `CellRange` into a pixel box. Pass the virtualizers' public `measurementsCache` arrays (`getVirtualItems()` populates them, so call it first). Never multiply by `COL_WIDTH`/`ROW_HEIGHT` — that ignores resized columns/rows. `unionRanges()` in `rangeParser.ts` collapses multiple ranges into one bounding box first.

Known remaining offenders that still use the constants: merged-cell sizing (`VirtualGrid.tsx`) and chart anchor offsets (`ChartOverlays.tsx`).

### Column Labels
`colIndexToLetter()` in `rangeParser.ts` generates Excel-style column labels: A, B, ..., Z, AA, AB, ..., up to any column count. The inverse is `colLetterToIndex()`.

### Zustand Store Shape
The store holds everything: file data, parsing state, selections (per-sheet), UI state, and mode. Actions are colocated in the store (not separate action creators). Selectors should be granular to avoid unnecessary re-renders.

### React 17 Compatibility
The library supports React 17, 18, and 19. Key considerations:
- **Zustand:** Uses `zustand/vanilla` (pure JS store creation) + `zustand/traditional` (React hook with `use-sync-external-store/shim`). Do NOT switch to `useStore` from `zustand` — it uses `React.useSyncExternalStore` which is React 18+ only.
- **No React 18+ APIs:** The library must not use `useId`, `useTransition`, `useDeferredValue`, `useInsertionEffect`, or `startTransition`.
- **JSX transform:** Uses `"jsx": "react"` (classic transform) with explicit `import React from 'react'` in all JSX files. The build uses `jsxRuntime: 'classic'` in `vite.config.ts`.
- **`@tanstack/react-virtual`:** Does NOT use `useSyncExternalStore`; it uses `useState` + `onChange` internally, so it works with React 17. Virtual item `key` values are wrapped with `String()` because React 17's `Key` type does not include `bigint`.
- **Testing:** Uses `@testing-library/react@12` (the last version supporting React 17). A custom `renderHook` helper is used for hook tests since v12 does not export `renderHook`. The `react-chartjs-2` package is inlined via `server.deps.inline` in Vitest config to resolve `react/jsx-runtime` imports.

### Chart Components
`ChartPanel` and `ChartOverlays` are statically imported. The `chartable` prop (default: `true`) controls whether the Charts button appears in the toolbar. When `chartable={false}`, neither the chart button nor the chart panel renders.

### CSS Scoping
All styles are scoped to `.sheet-viewer` or prefixed with `sv-`. The component does not use global styles and should not conflict with host application styles.

---

## 11. How to Add Features

### Adding a new component
1. Create `src/lib/components/MyComponent.tsx`
2. Define a `Props` interface in the file
3. Use `useViewerStore(selector)` to read from the store
4. Import and render it in `SheetViewer.tsx` inside `SheetViewerInner`
5. Add styles to `sheet-viewer.css` with `sv-` prefix

### Adding a new store field
1. Add the field to the `ViewerState` interface in `types.ts`
2. Add the initial value and any actions in `createViewerStore()` in `ViewerContext.tsx`
3. Use `useViewerStore((s) => s.yourField)` in components

### Adding a new prop
1. Add to `SheetViewerProps` in `types.ts`
2. Destructure in `SheetViewerInner` in `SheetViewer.tsx`
3. If it needs imperative access, add to `SheetViewerHandle` in `types.ts` and the `useImperativeHandle` block

### Adding a new utility
1. Create `src/lib/utils/myUtil.ts`
2. Add tests in `src/lib/utils/__tests__/myUtil.test.ts`
3. If it should be publicly exported, add to `src/lib/index.ts`

### Adding a Storybook story
1. Add a new exported function in `stories/SheetViewer.stories.tsx`
2. Use `createMockCsvFile()` for inline test data
3. Add `chromatic: { delay: 1000 }` in parameters if the story needs time to render

---

## 12. Common Commands

```bash
# Install dependencies
pnpm install

# Development
pnpm dev                    # Start demo app at localhost:5173+

# Type checking
pnpm typecheck              # Must pass with 0 errors

# Testing
pnpm test                   # Run all 421 tests
pnpm test:watch             # Watch mode

# Building
pnpm build                  # Build demo app → dist/
pnpm build:lib              # Build library → dist/sheet-viewer.js + .css + .d.ts

# Storybook
pnpm storybook              # Dev server at localhost:6006
pnpm build-storybook        # Static build
pnpm chromatic              # Visual regression (needs CHROMATIC_PROJECT_TOKEN)

# Publishing to npm (as rc-sheet-viewer-17)
# pnpm build:lib runs automatically via prepublishOnly script
npm publish --otp=<code>    # Requires 2FA OTP from authenticator app
```

---

## 13. File-by-File Reference

| File | Lines | Purpose |
|---|---|---|
| `src/lib/types.ts` | ~320 | All shared TypeScript types (incl. GridLineConfig, SheetViewerTheme) |
| `src/lib/index.ts` | ~14 | Public library entry point |
| `src/lib/SheetViewer.tsx` | ~280 | Root component with forwardRef (theme vars, gridLines parsing, cellInfo callback) |
| `src/lib/context/ViewerContext.tsx` | ~230 | Zustand store + provider (incl. searchMatches, searchActiveIndex) |
| `src/lib/hooks/useSourceLoader.ts` | ~75 | Source → ArrayBuffer normalization |
| `src/lib/hooks/useKeyboardLockdown.ts` | ~120 | Takes the viewer off the keyboard when `navigation` is disabled |
| `src/lib/hooks/useFileParser.ts` | ~297 | Buffer → parsed sheet data |
| `src/lib/components/Grid/VirtualGrid.tsx` | ~550 | Virtualized grid (main render, merge handling, copy/paste, scroll fixes) |
| `src/lib/components/Grid/Cell.tsx` | ~135 | Read-only cell (highlight colors, search match, grid lines, data-cell attr) |
| `src/lib/components/Grid/EditableCell.tsx` | ~90 | Editable cell |
| `src/lib/components/Toolbar.tsx` | ~110 | Top toolbar (charts, download, filename) |
| `src/lib/components/ZoomControl.tsx` | ~100 | Zoom picker dropdown (levels/bounds read from the store) |
| `src/lib/components/ToolsSection.tsx` | ~110 | Renders registered tools; assembles each tool's context |
| `src/lib/tools/defineTool.ts` | ~50 | `defineSheetViewerTool` — infers and binds a tool's config |
| `src/lib/components/FormulaBar.tsx` | ~130 | Formula/range input bar; hosts the tools + zoom action group |
| `src/lib/components/SheetTabs.tsx` | ~40 | Sheet tab bar |
| `src/lib/components/StatusBar.tsx` | ~40 | Bottom status bar |
| `src/lib/components/SearchBar.tsx` | ~150 | Ctrl+F search (uses dedicated searchMatches store state, not selection) |
| `src/lib/components/ChartPanel.tsx` | ~130 | Chart creation panel |
| `src/lib/components/ChartOverlays.tsx` | ~100 | Floating embedded charts |
| `src/lib/utils/rangeParser.ts` | ~185 | Excel reference parsing |
| `src/lib/utils/zoom.ts` | ~85 | Zoom clamping, level stepping, label formatting, pixel scaling |
| `src/lib/utils/autoFit.ts` | ~180 | Canvas text measurement + per-column auto-fit width |
| `src/lib/utils/keyboard.ts` | ~60 | Normalizes `keyboardInteractions` into one flat set of group flags |
| `src/lib/utils/columnWidths.ts` | ~100 | SheetJS `!cols` → pixel widths (wpx/wch/width, clamped) |
| `src/lib/utils/sheetBounds.ts` | ~290 | Used range from the cells really held, merge clipping, parse limits (`DEFAULT_SHEET_LIMITS`) |
| `src/lib/utils/worksheetCells.ts` | ~95 | Reads a worksheet's cells whichever layout SheetJS stored them in (sparse / dense) |
| `src/lib/utils/worksheetData.ts` | ~100 | One worksheet → `SheetData`, bounded or marked `tooLarge` |
| `src/lib/utils/csvParser.ts` | ~110 | RFC 4180 CSV reader (quoted newlines/commas, `""`, CRLF/LF/CR), resumable |
| `src/lib/components/SheetTooLarge.tsx` | ~20 | "This sheet is too large to preview" in place of the grid |
| `src/lib/utils/clipboard.ts` | ~147 | TSV copy/paste utilities for Excel-compatible clipboard |
| `src/lib/utils/download.ts` | ~60 | XLSX/CSV export |
| `src/lib/utils/pivotReconstructor.ts` | ~438 | Pivot table reconstruction |
| `src/lib/utils/chartExtractor.ts` | ~315 | Embedded chart extraction |
| `src/lib/styles/sheet-viewer.css` | ~950 | All component styles (incl. --sv-search-match-color, sv-cell-search-match/active) |
| `src/demo/DemoApp.tsx` | ~280 | Interactive demo with collapsible side panel (4 tabs, all props exposed) |
| `src/demo/demo.css` | ~310 | Demo styles for side panel layout |
| `stories/SheetViewer.stories.tsx` | ~380 | 20 Storybook stories (10 original + 10 new feature stories) |
| `vite.config.ts` | ~54 | Build config (dual mode + vite-plugin-dts) |
| `tsconfig.json` | ~20 | TypeScript config |
| `vitest.setup.ts` | ~30 | Test polyfills |
| `vercel.json` | ~8 | Vercel deployment config (SPA rewrites for demo) |

---

## 14. npm Package Details

| Field | Value |
|---|---|
| Package name | `rc-sheet-viewer-17` |
| Registry | https://registry.npmjs.org/ |
| Entry (ESM) | `./dist/sheet-viewer.js` |
| Types | `./dist/types/index.d.ts` |
| CSS | `./dist/sheet-viewer.css` (import as `rc-sheet-viewer-17/style.css`) |
| Peer deps | `react` (17, 18, or 19), `react-dom` (17, 18, or 19) |
| `files` field | `["dist"]` — only the `dist/` directory is included in the tarball |

### Publishing Checklist

1. Bump version in `package.json`
2. Run `pnpm build:lib` (generates JS, CSS, and `.d.ts` types — also runs automatically via `prepublishOnly`)
3. Verify `dist/types/index.d.ts` exists and exports `SheetViewer`
4. Run `npm publish --otp=<2FA code>` (account requires two-factor auth)

---

## 15. Known Limitations & Future Work

- **Parsing blocks for as long as the result takes to deserialize** — the parse itself is in a worker, but handing the result back costs the main thread ~570 ms at 3M cells. Shrinking that means a flatter wire format (typed arrays over arrays of strings), not another thread.
- **No dark mode** — CSS variables are defined but only light theme values exist.
- **Freeze panes only through `data`** — `frozenRows`/`frozenCols` on a `SheetInput` are honoured; panes frozen in an `.xlsx` file are not read. The highlight-area anchor (`highlightAreaRef`) is placed in scrolling content coordinates, so over a frozen range it does not follow the pinned cells.
- **No sort/filter** — data is displayed as-is from the file.
- **Hidden columns in files render** — `hidden="1"` on a `<col>` in an `.xlsx` is not honoured; such columns render at the default width. (`hiddenCols` given through the `data` prop is honoured.)
- **File formulas are not re-evaluated** — `.xlsx` cells show their cached values; only formulas from `data` or typed in edit mode are evaluated.
- **Number formats** — only the formats Docsumo's data uses (`0.00`-style decimals, `#,##0`, `%`, `@`, serial dates). Others show the raw value.
- **Row heights are not preserved** — `!rows` is available now that `cellStyles: true` is set, but is not read.
- **Image extraction** — SheetJS `!images` support is limited; images may not render for all files.
- **README.md** — comprehensive; update if the public API changes.

## 16. Recently Added Features

These features were added after the initial release:

### Workbook from data, custom formulas, programmatic cell updates (2.5.0)
Added to replace the Syncfusion spreadsheet in Docsumo's Excel review screen — only what that screen uses, nothing more.
- `data` prop (`WorkbookInput`): sheets of `SheetCellInput` cells (`value`, `formula`, `format`, `style`, `meta`, `validation`, `comment`, `colSpan`/`rowSpan`) plus `colWidths`, `rowHeights`, `hiddenCols`, `readOnly`, `merges`. Built by `utils/workbookInput.ts` (`buildWorkbook`, `buildSheetFromRows`); `sheetToCellRows` is the inverse and backs `getCellRows()`. `data` wins over `source` (the source is not fetched).
- `SheetData` gained `formulas`, `formats`, `meta`, `hiddenCols`, `readOnly`. `CellStyle` gained `borders` (CSS border strings per side, drawn under the selection outline).
- Formulas: `formula/recalculate.ts` evaluates `sheet.formulas` on demand with memoisation and cycle detection, upper-cases outside string literals, and writes results into `data`. The store recalculates on load, on every value write, on undo/redo and when `customFunctions` change. `evaluate()` takes the function table as a parameter and turns a throwing function into `#VALUE!`.
- Store: `setCellValue(…, { silent })` — a `=` string becomes a formula; `updateCell`; `setCustomFunctions`; `recalculateSheet`; `lastCellChange` (`seq` increments) which `onCellChange` now follows, so paste and undo report the right cell and handle updates never fire it. Undo entries record a formula cell's formula text (`getCellInputValue`), so undo restores the formula.
- Grid: `readOnly` blocks editing and paste even in edit mode; hidden columns get width 0 and are not rendered; `Cell` renders through `formatCellValue` (`utils/numberFormat.ts`); the editor and formula bar show a cell's formula.
- Handle: `setCellValue`, `setCellStyle` (range), `updateCell`, `getCellMeta`, `getCellRows`, `recalculate`.
- Frozen panes (`frozenRows`/`frozenCols`): the virtualizers pin the frozen indexes with a `rangeExtractor` (`withPinned`) and use `scrollPaddingStart` so scrollToIndex treats cells under the frozen band as hidden. Frozen cells render in three zero-sized, in-flow `position: sticky` layers inside the sizer (`.sv-frozen-top/-left/-corner`), so they keep content coordinates and need no scroll listener. Frozen headers are separate, non-translated header bands (`.sv-col-headers-frozen`, `.sv-row-headers-frozen`). Clicking a frozen cell does not scroll that axis. The divider is an inset box-shadow (`--sv-color-frozen-line`).
- `textAlign` now also sets `justify-content` (the cell is a flex row, so `text-align` alone never moved the text). A list-validated cell's dropdown starts on the shown value, not the formula.
- Demo: `?demo=data` (`src/demo/DataDemo.tsx`) shows all of the above on a P&L-shaped workbook.

### Spreadsheet-style editing keys (2.6.0)
The keys follow Syncfusion's spreadsheet (and Excel), so a Syncfusion user finds nothing changed:
- In the editor, Enter saves and moves down, Shift+Enter up, Tab right, Shift+Tab left. `EditableCell` passes the direction as `onCommit`'s fourth argument (`CommitMove`). `VirtualGrid.onEditCommit` saves, then steps with `Grid/stepCell.ts` (clamped to the grid, unit-tested) through `moveActiveCellTo`, the same helper the arrow keys use. The move is gated by the `navigation` group. A blur (click-away) commit passes no direction and stays put; so does the list dropdown.
- On a selected cell, Enter and Shift+Enter move down and up. They used to open the editor; F2 does that now, as does typing.
- Typing a character on a selected cell opens the editor with that character in place of the value, caret at the end (`EditingCell.initialText` → `EditableCell` `initialText`). Keys with Ctrl/Cmd/Alt, IME composition, list cells, and keys whose target is an editable or interactive element of the host page (`TYPING_TARGET_SELECTOR`, or contenteditable) never start an edit, because the listener is on `window`.
- Alt+Down opens a list cell's dropdown, the keyboard route Enter used to be.
- Undo and redo select what they changed: `selectionAfter` in `ViewerContext.tsx` makes the entry's sheet active, selects the box around its cell and style changes, and puts the active cell on the box's top-left, so the grid's auto-scroll brings it into view. It lives in the store, so `ref.undo()`/`ref.redo()` behave the same as Ctrl+Z/Ctrl+Y (`context/__tests__/ViewerContext.undoSelection.test.ts`).

`__tests__/SheetViewer.keyboardEditing.test.tsx` drives this through the real viewer. It stubs `getBoundingClientRect`/`offsetWidth`/`offsetHeight` so jsdom gives the grid a size and the virtualizer renders cells and the editor.

### Merged cells scrolled partly out of view (2.5.2)
The grid draws a merged cell only from its top-left cell, and only cells inside the virtual window are drawn. A merge whose top-left cell had scrolled out (a title spanning A:O once column A left the view, or a tall merge once its first row did) vanished although most of it was on screen. After the normal loop, `offscreenMergeAnchors` (exported from VirtualGrid, unit-tested) lists merges that cross the window without their anchor, and the grid draws each one from the virtualizer's `measurementsCache` entry for that anchor cell.

### In-cell dropdown (2.5.1)
List-validated cells edit through `Grid/DropdownEditor.tsx` instead of a native `<select>`: the cell with an arrow, and a `listbox` of the allowed values under it (`.sv-dropdown-list`, flipped upwards with `.sv-dropdown-list-up` when there is little room below in `.sv-grid-scroll`). The selected, editable list cell shows a `.sv-cell-dropdown-btn` (Cell's `showDropdownButton`/`onDropdownOpen`, wired in VirtualGrid) that opens the editor directly; its mousedown/dblclick stop propagating so they do not start a selection drag or a second edit. Items `preventDefault` on mousedown so the editor keeps focus; a blur to outside the editor cancels. No blank placeholder item, as in a spreadsheet's in-cell list.

### Custom Loading UI
`renderLoading` replaces the built-in card, receiving `{ progress, status, fileName, isFetching }`. It renders inside the viewer's own `.sv-loading-overlay`, so consumers describe content only; returning `null` shows nothing.

### Zoom
Dropdown at the start of the formula bar row (`ZoomControl`, hosted by `FormulaBar`) plus Ctrl/Cmd + wheel over the grid, backed by `zoom` / `zoomLevels` / `minZoom` / `maxZoom` / `onZoomChange` props and `getZoom`/`setZoom`/`zoomIn`/`zoomOut`/`resetZoom` on the handle. Store state lives in `ViewerContext`; the maths is in `src/lib/utils/zoom.ts`. `zoomIn`/`zoomOut` walk the `zoomLevels` ladder and stop at its ends — `minZoom`/`maxZoom` bound `setZoom`, they are not extra rungs, so stepping never lands on a level the picker does not offer. See §10 for why it scales geometry rather than transforming.

### Disabling Keyboard Interactions
`keyboardInteractions` (`boolean | SheetViewerKeyboardConfig`) switches the viewer's keyboard handling off wholesale or per group — `navigation`, `editing`, `clipboard`, `history`, `search`. `src/lib/utils/keyboard.ts` flattens the union into five booleans, `SheetViewer` keeps that object referentially stable (an inline literal would otherwise re-bind the grid's key listeners every render), and the flags gate the two `window` keydown effects in `VirtualGrid` plus `SearchBar`'s Ctrl+F.

Blocking the viewer's own handlers is not enough to make the grid inert, so `navigation: false` additionally runs `useKeyboardLockdown`: it swallows the keys the browser acts on by itself (arrows, Page keys, Home/End, Space scroll the grid whenever focus sits inside the viewer) and stamps `tabindex="-1"` on every focusable descendant, maintained by a `MutationObserver` over added nodes so late-mounted controls — search bar, chart panel, cell editor — are covered too. Scoping matters in both directions: key events aimed outside the viewer are left alone so the host page still scrolls, text-entry targets are skipped so the caret still moves inside the cell editor, and nothing traps focus (Tab from inside moves on past the viewer). Originals are restored on cleanup, so toggling the prop back on returns the tab order.

### Excel Column Width Preservation
`XLSX.read` now passes `cellStyles: true` so `!cols` is populated, and `src/lib/utils/columnWidths.ts` converts it to pixels. See §10.

### Auto-Fit Column Width
Double-clicking a column header's resize handle sizes it to its widest cell. Measurement is canvas-based (`src/lib/utils/autoFit.ts`) because the grid is virtualized and most cells have no DOM node. Per-cell bold/italic/font-size are honoured, multi-column merges are excluded, results are clamped to 30–500px, and the scan stops at `AUTO_FIT_MAX_SCAN_ROWS` so the gesture stays instant on huge sheets. Also exposed as `ref.autoFitColumn(col)`.

### Extensible Tools
The `tools` prop registers tools into a formula bar action group (`.sv-formula-bar-actions-left` / `-right`), next to the zoom control — deliberately not the toolbar, so both stay reachable under `showToolbar={false}`. `toolsPlacement` and `zoomPlacement` pick the end independently, and a tool's own `placement` overrides `toolsPlacement` so one tool can sit opposite the rest. `ToolsSection` renders them and builds each tool's context, injecting the same `SheetViewerHandle` the ref exposes. Tools needing options use `defineSheetViewerTool`, which infers `TConfig` from `config`, type-checks the callbacks against it, and binds it in — so `tools` stays a homogeneous `SheetViewerTool[]` with no `any` while each tool's config is checked at its definition site. The viewer knows nothing about any specific tool.

### Copy & Paste with Style Preservation
Full clipboard support writing both HTML (with inline styles) and TSV formats via `navigator.clipboard.write()`. On paste, HTML is preferred (preserving colors, bold, italic); falls back to TSV for plain-text sources. Utility functions in `src/lib/utils/clipboard.ts`.

### Column/Row Resize
Draggable resize handles on column and row headers. Column handles on the right edge (7px grab zone), row handles on the bottom edge (7px grab zone). Minimum widths: column 30px, row 20px. Store actions: `setColumnWidth`, `setRowHeight`. Imperative API: `ref.setColumnWidth(col, width)`, `ref.setRowHeight(row, height)`. Virtualizer cache is invalidated via `measure()` when sizes change. Cursor locks to `col-resize`/`row-resize` during active drag.

### Text Wrapping
Cells with `wrapText: true` in their `CellStyle` render with `white-space: normal` and word wrapping. The `.sv-cell-text-wrap` CSS class enables multi-line display.

### Hyperlinks
Workbook hyperlinks (SheetJS `cell.l`) are read in `worksheetToSheetData` via `extractHyperlinks` (`src/lib/utils/hyperlinks.ts`) into `SheetData.hyperlinks` (sparse, keyed `"row,col"`, type `CellHyperlink`). A workbook is untrusted content, so `getSafeLinkHref` keeps only absolute `http:`/`https:`/`mailto:`/`tel:` targets (checked with the WHATWG URL parser, normalized `href` returned); everything else is dropped and its cell renders as plain text. `Cell` re-checks before rendering `<a target="_blank" rel="noopener noreferrer">`. In edit mode a plain click on a link is `preventDefault`ed (selects the cell); Ctrl/Cmd+click opens it. Only cells SheetJS created are visited, never the declared rectangle — through `worksheetCells.ts`, since on a dense read the links hang off row arrays and a walk over A1 addresses would quietly find none. Theme field `linkColor` → `--sv-color-link`.

### Cell Comments
Red triangle indicator in the top-right corner of cells with comments. Hover shows author and text via native `title` attribute. Store action: `setCellComment`. Imperative API: `ref.getCellComment("A1")`, `ref.setCellComment("A1", "text", "author")`. Comment type exported as `CellComment`.

### Conditional Formatting
Rule-based cell styling evaluated at render time. Supports: `greaterThan`, `lessThan`, `between`, `equalTo`, `textContains`, `top10`, `bottom10`, `colorScale` (2/3-color gradients), `dataBar`. Rules stored in `SheetData.conditionalFormats`. Evaluator in `src/lib/conditionalFormat/evaluator.ts`.

### Data Validation
Cell input validation with UI feedback. Types: `list` (renders `<select>` dropdown), `number` (min/max range), `date` (range constraints), `custom`. Invalid input shows red border and error tooltip. Rules stored in `SheetData.validations`. Validator in `src/lib/validation/validator.ts`.

### Formula Engine
Recursive descent parser + evaluator for Excel-style formulas. 24 built-in functions: SUM, AVERAGE, COUNT, COUNTA, MIN, MAX, ABS, SQRT, POWER, ROUND, IF, AND, OR, NOT, CONCATENATE, LEFT, RIGHT, MID, LEN, UPPER, LOWER, TRIM, VLOOKUP, HLOOKUP, INDEX, MATCH. Supports cell references (A1, $A$1), ranges (A1:B10), arithmetic, comparisons, string concatenation, and nested function calls. Source in `src/lib/formula/`.

### Merged Cell Rendering
Cells that are merged in the source Excel file are rendered as a single visual cell spanning the merged area. Uses a `mergeMap` lookup in `VirtualGrid.tsx`.

### Chartable Prop
The `chartable` prop (default: `true`) controls visibility of the Charts button in the toolbar and the ChartPanel side panel.

### getCellRangeData Imperative Method
`ref.current.getCellRangeData('A1:C5')` returns a 2D array of cell values for any Excel-style range. Supports optional `sheetName` parameter.

### getHighlight Imperative Method
`ref.current.getHighlight()` returns the current highlight/selection range as an Excel-style string (e.g. `"A1:D10"`), or `null` if no range is selected. Complements `setHighlight`.

### Silent setHighlight
`ref.current.setHighlight('A1:D10', { silent: true })` highlights a range without triggering `onSelectionChange`. Useful for programmatic highlights that should not loop back into callback logic. Uses a ref-based suppression flag in SheetViewerInner.

### clearHighlight Imperative Method
`ref.current.clearHighlight()` removes the current highlighted range and clears the active anchor cell. `ref.current.clearHighlight({ silent: true })` performs the same update without triggering `onSelectionChange`. `setHighlight('')` now delegates to the same clearing logic.

### No Single-Cell Selection Visual
Single-cell clicks and keyboard navigation now clear any existing range highlight instead of creating a visible 1x1 selection. The grid still updates `activeCell` and the formula bar reference, but only drag selections or programmatic highlights render a visible range.

### Scrollable Sheet Tabs
The sheet tab bar now has a visible thin scrollbar for workbooks with many sheets.

### Improved Selection Highlight
Google Sheets-style mutually exclusive selection: active cell outline OR range tint, never both. Marching ants copy indicator.

### Scroll-to-View for Highlights
When `highlight` prop is set or `setHighlight` is called, the grid scrolls only if the entire highlighted range is not fully visible in the viewport. If it is already visible, no scroll occurs. When scrolling is needed, the end of the range is scrolled into view first (`align: 'end'`), then the start (`align: 'start'`), ensuring the full area is visible — or at least the start corner when the range is larger than the viewport.

### Nested Container Horizontal Scroll
Trackpad/mouse horizontal scrolling works correctly even when the SheetViewer is embedded in nested scrollable containers.

### Undo/Redo
Ctrl+Z (undo) and Ctrl+Y or Ctrl+Shift+Z (redo) for cell edits and paste operations. Store holds `undoStack` and `redoStack` (max 100 entries). Each entry tracks cell value and style changes per sheet. Imperative API: `ref.undo()`, `ref.redo()`, `ref.canUndo()`, `ref.canRedo()`.

### Empty Cell Edit Fix
Editing cells beyond the current data bounds (in the extended "Google Sheets-like" empty area) now correctly persists. `setCellValue` extends the data array and updates `rows`/`cols` metadata as needed. Paste into empty areas also works.

### Large Cell Content (Google Sheets Behavior)
When the active cell has long content, the text expands to show the full value (overflow visible, `flex-shrink: 0` on the text span). Inactive cells remain truncated with ellipsis. The formula bar always shows the full value.

### Highlightable Prop
The `highlightable` prop (default: `true`) controls whether cell/range highlight visuals are shown. When `false`, active cell outlines, range tint, range border highlights, and the marching ants copy indicator are all suppressed. Cell clicks and selection state still work internally (for imperative API access), only the visual rendering is disabled.

### onSheetSelect Callback
The `onSheetSelect` prop fires when the user clicks a sheet tab. Receives the selected sheet name. Works alongside the existing `onSheetChange` prop (both are called on tab click).

### Customizable Highlight Colors (`highlightColor`, `highlightBorderColor`)
Two new props override the default blue selection visuals. `highlightColor` (e.g. `"rgba(255,0,0,0.12)"`) sets the range fill; `highlightBorderColor` (e.g. `"#e53935"`) sets the selection border. Passed through `SheetViewer` → `VirtualGrid` → `Cell`. In `Cell.tsx`, they replace the hardcoded `var(--sv-color-primary)` inline border value. CSS variable `--sv-color-selection-hover` replaces the previously hardcoded `rgba(26,115,232,0.14)` in `.sv-cell-in-range:hover`.

### Separate Search Highlight
`SearchBar` previously called `setActiveCell`/`setRangeInput` (same pipeline as user selection), causing search and selection to conflict. Now it uses dedicated store fields:
- `searchMatches: { row: number; col: number }[]` — all match positions
- `searchActiveIndex: number` — current focused match
- Actions: `setSearchMatches(matches)`, `setSearchActiveIndex(index)`

`SearchBar` calls `setSearchMatches` (all hits) and `setSearchActiveIndex` (current) instead of touching selection ranges. `VirtualGrid` reads these fields and passes `isSearchMatch`/`isSearchActive` to each `Cell`. Cells render with `sv-cell-search-match` (all matches) or `sv-cell-search-active` (current match). Search matches are cleared when the search bar closes or the active sheet changes.

### Search Match Color Props (`searchMatchColor`, `searchActiveColor`)
Override search highlight colors via CSS variables. Applied as inline style on the root `.sheet-viewer` element alongside the `theme` vars. Defaults: `--sv-search-match-color: rgba(255,213,79,0.35)`, `--sv-search-active-color: rgba(255,152,0,0.55)`.

### Grid Lines (`gridLines: GridLineConfig[]`)
Data-driven visible cell borders drawn on arbitrary ranges. Each config: `{ range, borderColor?, borderWidth?, borderStyle?, bgColor? }`. `SheetViewer` parses each range via `parseRangeExpression` into `ParsedGridLineConfig[]` inside a `useMemo`. `VirtualGrid` receives `parsedGridLines` and passes per-cell filtered configs to `Cell`. `Cell` applies border/bg inline for all sides (all interior cells get all four sides bordered). Works in both view and edit mode. Types: `GridLineConfig`, `GridLineBorderStyle`, `ParsedGridLineConfig` — all exported.

### Show / Hide Toolbar (`showToolbar`, `showFileName`)
- `showToolbar?: boolean` (default: `true`) — when `false`, the entire `<Toolbar>` component is not rendered at all.
- `showFileName?: boolean` (default: `true`) — when `false`, only the logo + filename section inside the toolbar is hidden; the Charts and Download buttons remain visible. Implemented as a conditional render in `Toolbar.tsx` wrapping the `sv-toolbar-left` div.

### Search Priority Over Selection Highlight
Search match highlights now always win over range selection highlight. In `Cell.tsx`, `showInRangeTint` and `showActiveInRange` are set to `false` when the cell is a search hit (`isSearchMatch || isSearchActive`). This means the `sv-cell-in-range` class is never applied to search match cells, avoiding any CSS conflict between the two highlights.

### Theme Object (`theme: SheetViewerTheme`)
Full palette override via a single prop. `SheetViewerTheme` has 15 optional fields mapping to CSS custom properties. In `SheetViewerInner`, a `useMemo` computes a `CSSProperties` record of `--sv-color-*` overrides and merges it into the root `.sheet-viewer` `style` prop. Since every component already uses `var(--sv-color-*)`, no component changes are needed — the overrides cascade automatically. `SheetViewerTheme` is exported from the library.

### Cell Element Ref in `onSelectionChange`
The `onSelectionChange` signature is now `(ranges: CellRange[], cellInfo?: { element: HTMLElement; rect: DOMRect }) => void`. Every `Cell` now has `data-cell="${row},${col}"` attribute. When selection changes, `SheetViewerInner` looks up the active cell's DOM element via `document.querySelector('[data-cell="..."]')`, calls `getBoundingClientRect()`, and passes both to the callback. Useful for positioning custom popovers or tooltips aligned to the selected cell.

### Interactive Demo App Overhaul
`DemoApp.tsx` now features a collapsible side panel with four tabs:
- **Display** — mode toggle, toolbar/download/charts/search/highlightable checkboxes, highlight range input with apply/silent/clear/getInfo actions
- **Colors** — theme preset selector (5 presets: Default, Dark, Forest Green, Purple, Warm Amber), selection highlight fill/border color pickers, search match/active color pickers
- **Grid Lines** — preset selector (None, Header Row, Data Table, Dashed Zone, Multi-zone) + custom range and color
- **Events** — live `onSelectionChange` info (range string, anchor cell rect), and imperative ref action buttons including `clearHighlight()`
`demo.css` fully rewritten to support the panel layout.
