import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { render, waitFor } from '@testing-library/react';
import React, { createRef } from 'react';
import * as XLSX from 'xlsx';
import { SheetViewer } from '../index';
import type { SheetViewerHandle } from '../types';
import type { ParsedWorkbook } from '../utils/parseWorkbook';

/**
 * Which thread a workbook is parsed on.
 *
 * The worker is tried first and only a failure to *start* it falls back —
 * re-reading a workbook the worker already rejected would freeze the tab and
 * then fail the same way. Both branches are covered here because neither is
 * visible in the rendered output: a user cannot tell which thread parsed
 * their file, which is exactly why a regression would go unnoticed.
 */

/** Matches the class `parseClient` throws when the worker will not start. */
class WorkerUnavailableError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'WorkerUnavailableError';
  }
}

const runParseInWorker = vi.fn();

vi.mock('../workers/parseClient', () => ({
  WorkerUnavailableError: class extends Error {
    constructor(message: string) {
      super(message);
      this.name = 'WorkerUnavailableError';
    }
  },
  runParseInWorker: (...args: unknown[]) => runParseInWorker(...args),
}));

beforeEach(() => {
  runParseInWorker.mockReset();
  vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => {
    cb(0);
    return 0;
  });
  // jsdom has no Worker; the hook checks for one before it tries the worker.
  vi.stubGlobal('Worker', class {} as unknown as typeof Worker);
});

afterEach(() => {
  vi.unstubAllGlobals();
});

/** A real two-cell workbook, so the fallback has something to parse. */
function workbook(): ArrayBuffer {
  const ws = XLSX.utils.aoa_to_sheet([
    ['Region', 'Qty'],
    ['EMEA', 12],
  ]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Sales');
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
}

/** What a worker would hand back. Deliberately unlike the real workbook. */
const fromWorker: ParsedWorkbook = {
  fileName: 'book.xlsx',
  sheetNames: ['FromWorker'],
  sheets: {
    FromWorker: {
      data: [['parsed', 'off-thread']],
      cols: 2,
      rows: 1,
      merges: [],
      colWidths: [],
    },
  },
  images: {},
  chartOverlays: {},
};

async function mount(onError?: (e: Error) => void) {
  const ref = createRef<SheetViewerHandle>();
  render(<SheetViewer ref={ref} source={workbook()} height={600} width={800} onError={onError} />);
  return ref;
}

describe('SheetViewer — where a workbook is parsed', () => {
  it('uses the worker when one can be started, and shows what it sends back', async () => {
    runParseInWorker.mockResolvedValue(fromWorker);
    const ref = await mount();

    await waitFor(() => expect(ref.current?.getSheetNames()).toEqual(['FromWorker']), { timeout: 10000 });
    expect(ref.current!.getSheetData('FromWorker')!.data).toEqual([['parsed', 'off-thread']]);
    expect(runParseInWorker).toHaveBeenCalledTimes(1);
  }, 15000);

  it('passes the buffer, the file name and the resolved limits to the worker', async () => {
    runParseInWorker.mockResolvedValue(fromWorker);
    await mount();

    await waitFor(() => expect(runParseInWorker).toHaveBeenCalled(), { timeout: 10000 });
    const [buffer, fileName, limits, onProgress] = runParseInWorker.mock.calls[0];
    expect(buffer).toBeInstanceOf(ArrayBuffer);
    expect((buffer as ArrayBuffer).byteLength).toBeGreaterThan(0);
    expect(typeof fileName).toBe('string');
    expect(limits).toMatchObject({ maxRows: expect.any(Number), maxCells: expect.any(Number) });
    expect(typeof onProgress).toBe('function');
  }, 15000);

  it('parses on this thread when the worker cannot be started', async () => {
    runParseInWorker.mockRejectedValue(new WorkerUnavailableError('Refused to create a worker from blob:'));
    const ref = await mount();

    // The real pipeline ran: these are the workbook's own cells, not the
    // worker's stand-in payload.
    await waitFor(() => expect(ref.current?.getSheetNames()).toEqual(['Sales']), { timeout: 10000 });
    expect(ref.current!.getSheetData('Sales')!.data).toEqual([
      ['Region', 'Qty'],
      ['EMEA', '12'],
    ]);
  }, 15000);

  it('reports a parse error from the worker instead of re-parsing here', async () => {
    runParseInWorker.mockRejectedValue(new Error('Unsupported ZIP file'));
    const onError = vi.fn();
    const ref = await mount(onError);

    await waitFor(() => expect(onError).toHaveBeenCalled(), { timeout: 10000 });
    expect((onError.mock.calls[0][0] as Error).message).toBe('Unsupported ZIP file');
    // A workbook the worker rejected is not read again on this thread.
    expect(runParseInWorker).toHaveBeenCalledTimes(1);
    expect(ref.current?.getSheetNames() ?? []).toEqual([]);
  }, 15000);

  it('skips the worker entirely where the environment has none', async () => {
    vi.stubGlobal('Worker', undefined);
    const ref = await mount();

    await waitFor(() => expect(ref.current?.getSheetNames()).toEqual(['Sales']), { timeout: 10000 });
    expect(runParseInWorker).not.toHaveBeenCalled();
  }, 15000);
});
