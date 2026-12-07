import { useCallback, useRef } from 'react';
import { useViewerStore } from '../context/ViewerContext';
import { exceedsSheetLimits, resolveSheetLimits, type ResolvedSheetLimits } from '../utils/sheetBounds';
import { isBlankCsvRow, readCsvRows } from '../utils/csvParser';
import type { ParsedWorkbook } from '../utils/parseWorkbook';
import type { SheetData, CellValue, SheetViewerLimits } from '../types';

export interface FileParserOptions {
  /** Per-sheet parse limits; defaults fill in anything left out. */
  limits?: SheetViewerLimits;
  /** Called with the error when parsing fails. */
  onError?: (error: Error) => void;
}

/**
 * Hook to manage file parsing.
 *
 * An Excel workbook is parsed in a worker, so the tab stays interactive while
 * it happens; the main thread only pays for receiving the result. Where a
 * worker cannot be started — a `worker-src` CSP that refuses `blob:`, a test
 * environment with no `Worker` — the same pipeline runs here instead, with
 * `requestAnimationFrame` between its steps. CSV is parsed on this thread
 * either way: it reads in chunks already and is fast enough not to be worth
 * the round trip.
 */
export function useFileParser(
  options: FileParserOptions = {},
): { parseBuffer: (buffer: ArrayBuffer, fileName: string) => Promise<void> } {
  const startParsing = useViewerStore((s) => s.startParsing);
  const setParseProgress = useViewerStore((s) => s.setParseProgress);
  const setFileData = useViewerStore((s) => s.setFileData);
  const setParseError = useViewerStore((s) => s.setParseError);
  const parsingRef = useRef(false);

  // Read at parse time through a ref, so inline `limits`/`onError` values do
  // not give parseBuffer a new identity every render (and re-trigger parsing).
  const optionsRef = useRef(options);
  optionsRef.current = options;

  const parseBuffer = useCallback(
    async (buffer: ArrayBuffer, fileName: string) => {
      if (!buffer || parsingRef.current) return;
      parsingRef.current = true;

      const extension = fileName.split('.').pop()?.toLowerCase() ?? '';

      try {
        startParsing();
        await nextFrame();

        const limits = resolveSheetLimits(optionsRef.current.limits);
        if (extension === 'csv') {
          const text = new TextDecoder().decode(buffer);
          await parseCSVText(text, fileName, limits, setParseProgress, setFileData);
        } else {
          await parseExcelBuffer(buffer, fileName, limits, setParseProgress, setFileData);
        }
      } catch (err) {
        console.error('Parse error:', err);
        const error = err instanceof Error ? err : new Error(String(err));
        setParseError(error.message || 'Failed to parse file');
        optionsRef.current.onError?.(error);
      } finally {
        parsingRef.current = false;
      }
    },
    [startParsing, setParseProgress, setFileData, setParseError]
  );

  return { parseBuffer };
}

function nextFrame(): Promise<number> {
  return new Promise((resolve) => requestAnimationFrame(resolve));
}

type SetProgressFn = (progress: number, status?: string) => void;
type SetFileDataFn = (payload: {
  fileName: string;
  sheetNames: string[];
  sheets: Record<string, SheetData>;
  images?: Record<string, unknown>;
  chartOverlays?: Record<string, import('../types').ChartOverlay[]>;
}) => void;

/**
 * Parse an Excel workbook, in a worker where that is possible.
 *
 * The worker path is tried once per parse. Only a failure to *start* it falls
 * back — a workbook the worker read and rejected is a bad workbook, and
 * re-reading it here would just freeze the tab before failing the same way.
 */
async function parseExcelBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  limits: ResolvedSheetLimits,
  setParseProgress: SetProgressFn,
  setFileData: SetFileDataFn,
): Promise<void> {
  let parsed: ParsedWorkbook | null = null;

  if (typeof Worker !== 'undefined') {
    try {
      const { runParseInWorker } = await import('../workers/parseClient');
      parsed = await runParseInWorker(buffer, fileName, limits, setParseProgress);
    } catch (err) {
      if ((err as Error)?.name !== 'WorkerUnavailableError') throw err;
      console.warn('Parsing in a worker is unavailable, falling back to the main thread:', (err as Error).message);
    }
  }

  if (!parsed) {
    // Imported here, not at the top: this chunk carries `xlsx` and the three
    // raw-XML readers, and the worker path never needs them on this thread.
    const { parseWorkbookBuffer } = await import('../utils/parseWorkbook');
    parsed = await parseWorkbookBuffer(buffer, fileName, limits, {
      onProgress: setParseProgress,
      yieldToHost: async () => {
        await nextFrame();
      },
    });
  }

  setFileData(parsed);
}

async function parseCSVText(
  text: string,
  fileName: string,
  limits: ResolvedSheetLimits,
  setParseProgress: SetProgressFn,
  setFileData: SetFileDataFn,
): Promise<void> {
  setParseProgress(10, 'Reading CSV...');
  await nextFrame();

  setParseProgress(20, 'Parsing rows...');
  await nextFrame();

  const totalChars = text.length;
  const data: CellValue[][] = [];
  const rows = data as string[][];
  let maxCols = 0;
  // Rows up to and including the last one with content: trailing blank rows
  // are dropped at the end, so they do not count against the limits.
  let usedRows = 0;
  let tooLarge = false;

  const CHUNK_SIZE = 5000;
  let pos = 0;

  while (pos < totalChars) {
    const first = rows.length;
    pos = readCsvRows(text, pos, CHUNK_SIZE, rows);

    for (let j = first; j < rows.length; j++) {
      const row = rows[j];
      if (row.length > maxCols) maxCols = row.length;
      if (!isBlankCsvRow(row)) usedRows = j + 1;
    }

    // Stop as soon as the sheet is over budget rather than reading on
    if (exceedsSheetLimits(usedRows, maxCols, limits)) {
      tooLarge = true;
      break;
    }

    const progress = 20 + (pos / totalChars) * 70;
    setParseProgress(Math.min(progress, 92), `Parsed ${rows.length.toLocaleString()} rows...`);
    await nextFrame();
  }

  // Remove trailing empty rows
  data.length = tooLarge ? 0 : usedRows;

  setParseProgress(95, 'Finalizing...');
  await nextFrame();

  const sheetName = 'Sheet1';
  setFileData({
    fileName,
    sheetNames: [sheetName],
    sheets: {
      [sheetName]: tooLarge
        ? { data: [], cols: 0, rows: 0, merges: [], colWidths: [], tooLarge: true }
        : {
            data,
            cols: maxCols,
            rows: data.length,
            merges: [],
            colWidths: [],
          },
    },
    images: {},
  });
}
