/**
 * The Excel parse pipeline, with nothing in it that needs a DOM.
 *
 * This runs in two places — inside the parse worker, and on the main thread
 * when a worker cannot be created (see `workers/parseClient.ts`). Keeping one
 * copy is the point: a pipeline that only ran in the worker would drift from
 * the one users on a strict CSP actually get.
 *
 * The caller supplies `onProgress` and `yieldToHost`. In the worker nothing
 * else is competing for the thread, so `yieldToHost` does nothing; on the main
 * thread it is a frame boundary, which is all that keeps the tab breathing.
 *
 * Everything here is imported statically, `xlsx` included. A worker that
 * code-splits cannot be inlined into the library as a single file, and inside
 * the worker there is nothing to defer — every one of these modules runs on
 * every parse. Keeping `xlsx` out of the library's main chunk is instead the
 * job of the one dynamic `import()` in `useFileParser`, which reaches this
 * module only when the worker is unavailable.
 */
import * as XLSX from 'xlsx';
import type { WorkBook } from 'xlsx';
import { extractChartOverlays } from './chartExtractor';
import { reconstructPivotTables } from './pivotReconstructor';
import { extractSheetStyles } from './styleExtractor';
import { worksheetToSheetData } from './worksheetData';
import type { ResolvedSheetLimits } from './sheetBounds';
import type { SheetData, ChartOverlay } from '../types';

/** Everything the viewer needs from one workbook. Structured-cloneable. */
export interface ParsedWorkbook {
  fileName: string;
  sheetNames: string[];
  sheets: Record<string, SheetData>;
  images: Record<string, unknown>;
  chartOverlays: Record<string, ChartOverlay[]>;
}

export interface ParseHooks {
  /** Report progress, 0–100, with a line for the progress bar. */
  onProgress: (progress: number, status?: string) => void;
  /** Give the host a chance to paint. A no-op off the main thread. */
  yieldToHost: () => Promise<void>;
}

/**
 * Parse an `.xlsx`/`.xls` buffer into the viewer's own shape.
 *
 * The buffer is read once and the workbook is never handed out — only
 * `ParsedWorkbook`, which holds plain arrays, objects, strings and dates, so
 * it survives `postMessage` unchanged.
 */
export async function parseWorkbookBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  limits: ResolvedSheetLimits,
  hooks: ParseHooks,
): Promise<ParsedWorkbook> {
  const { onProgress, yieldToHost } = hooks;

  onProgress(5, 'Loading parser...');
  await yieldToHost();

  onProgress(25, 'Parsing workbook...');
  await yieldToHost();

  // cellStyles is what makes SheetJS parse `<cols>` into `!cols`; without it the
  // column widths the author set in Excel are dropped on the floor.
  //
  // dense stores cells in row arrays instead of one object property per A1
  // address, which is the single biggest saving in this pipeline — it skips
  // building a few million property keys. `!ref`, `!cols` and `!merges` are
  // unaffected, and `sheet_to_json` reads either layout. Anything else that
  // walks a worksheet's cells must go through `utils/worksheetCells`.
  const workbook: WorkBook = XLSX.read(buffer, {
    type: 'array',
    cellDates: true,
    cellNF: true,
    sheetStubs: true,
    cellStyles: true,
    dense: true,
  });

  onProgress(45, 'Processing sheets...');
  await yieldToHost();

  const sheetNames = workbook.SheetNames;
  const sheets: Record<string, SheetData> = {};

  for (let i = 0; i < sheetNames.length; i++) {
    const name = sheetNames[i];
    const worksheet = workbook.Sheets[name];

    if (!worksheet['!ref']) {
      sheets[name] = { data: [], cols: 0, rows: 0, merges: [], colWidths: [] };
      continue;
    }

    // Only the range the sheet really uses is read, and a sheet over `limits`
    // is marked tooLarge instead of parsed — see utils/sheetBounds.ts.
    sheets[name] = worksheetToSheetData(worksheet, XLSX.utils, limits);

    onProgress(45 + ((i + 1) / sheetNames.length) * 41, `Parsed sheet "${name}"...`);
    await yieldToHost();
  }

  // Pivots, charts and styles all read the workbook's raw XML.
  onProgress(88, 'Reconstructing pivot tables...');
  await yieldToHost();

  try {
    reconstructPivotTables(buffer, sheets, sheetNames, limits);
  } catch (err) {
    console.warn('Pivot reconstruction skipped:', (err as Error).message);
  }

  onProgress(92, 'Extracting charts...');
  await yieldToHost();

  let chartOverlays: Record<string, ChartOverlay[]> = {};
  try {
    chartOverlays = extractChartOverlays(buffer, sheets, sheetNames, limits.maxCells);
  } catch (err) {
    console.warn('Chart extraction skipped:', (err as Error).message);
  }

  onProgress(94, 'Extracting styles...');
  await yieldToHost();

  try {
    // A refused sheet shows no grid, so reading its styles is wasted work.
    const sheetStyles = extractSheetStyles(buffer, sheetNames, (name) => !!sheets[name]?.tooLarge);
    for (const name of sheetNames) {
      if (sheetStyles[name] && sheets[name] && !sheets[name].tooLarge) {
        sheets[name].styles = sheetStyles[name];
      }
    }
  } catch (err) {
    console.warn('Style extraction skipped:', (err as Error).message);
  }

  // Images are best-effort: SheetJS only populates `!images` in some builds.
  const images: Record<string, unknown> = {};
  try {
    for (const name of sheetNames) {
      const ws = workbook.Sheets[name] as Record<string, unknown>;
      if (ws['!images']) images[name] = ws['!images'];
    }
  } catch {
    // Image extraction is optional
  }

  onProgress(97, 'Finalizing...');
  await yieldToHost();

  return { fileName, sheetNames, sheets, images, chartOverlays };
}
