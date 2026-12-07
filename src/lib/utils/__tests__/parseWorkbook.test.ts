import { describe, it, expect, vi } from 'vitest';
import * as XLSX from 'xlsx';
import { parseWorkbookBuffer } from '../parseWorkbook';
import { DEFAULT_SHEET_LIMITS, resolveSheetLimits } from '../sheetBounds';

/**
 * The pipeline both the worker and the main-thread fallback run.
 *
 * It is tested directly because the two callers differ only in what they pass
 * for `yieldToHost`: if this drifts, users on a strict CSP get a different
 * parse from everybody else and nothing would say so.
 */

const limits = resolveSheetLimits(DEFAULT_SHEET_LIMITS);

function workbookBuffer(sheets: Record<string, XLSX.WorkSheet>): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  for (const [name, ws] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, ws, name);
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
}

const noHooks = () => ({
  onProgress: vi.fn(),
  yieldToHost: vi.fn(async () => {}),
});

describe('parseWorkbookBuffer', () => {
  it('turns a workbook into the payload the store is given', async () => {
    const buffer = workbookBuffer({
      Sales: XLSX.utils.aoa_to_sheet([
        ['Region', 'Qty'],
        ['EMEA', 12],
      ]),
      Notes: XLSX.utils.aoa_to_sheet([['hello']]),
    });

    const parsed = await parseWorkbookBuffer(buffer, 'book.xlsx', limits, noHooks());

    expect(parsed.fileName).toBe('book.xlsx');
    expect(parsed.sheetNames).toEqual(['Sales', 'Notes']);
    expect(parsed.sheets.Sales.data).toEqual([
      ['Region', 'Qty'],
      ['EMEA', '12'],
    ]);
    expect(parsed.sheets.Notes.data).toEqual([['hello']]);
  });

  it('reports progress that climbs to the end', async () => {
    const hooks = noHooks();
    await parseWorkbookBuffer(workbookBuffer({ S: XLSX.utils.aoa_to_sheet([['a']]) }), 'a.xlsx', limits, hooks);

    const values = hooks.onProgress.mock.calls.map((c) => c[0] as number);
    expect(values.length).toBeGreaterThan(3);
    expect(values[0]).toBeLessThan(20);
    expect(Math.max(...values)).toBeGreaterThanOrEqual(97);
    expect([...values].sort((a, b) => a - b)).toEqual(values);
  });

  it('gives the host a chance to paint between steps', async () => {
    const hooks = noHooks();
    await parseWorkbookBuffer(workbookBuffer({ S: XLSX.utils.aoa_to_sheet([['a']]) }), 'a.xlsx', limits, hooks);
    expect(hooks.yieldToHost.mock.calls.length).toBeGreaterThan(3);
  });

  it('returns a payload that survives a structured clone', async () => {
    // This is the whole point of the shape: the worker has to postMessage it.
    const buffer = workbookBuffer({
      S: XLSX.utils.aoa_to_sheet([
        ['Region', 'Qty', 'When'],
        ['EMEA', 12, new Date(Date.UTC(2024, 0, 15))],
      ]),
    });
    const parsed = await parseWorkbookBuffer(buffer, 'book.xlsx', limits, noHooks());

    const copy = structuredClone(parsed);
    expect(copy).toEqual(parsed);
  });

  it('marks a sheet over the limits rather than parsing it', async () => {
    const buffer = workbookBuffer({
      Big: XLSX.utils.aoa_to_sheet([
        ['a', 'b', 'c'],
        ['d', 'e', 'f'],
      ]),
    });
    const parsed = await parseWorkbookBuffer(buffer, 'big.xlsx', { ...limits, maxCells: 2 }, noHooks());
    expect(parsed.sheets.Big.tooLarge).toBe(true);
    expect(parsed.sheets.Big.data).toEqual([]);
  });

  it('gives an empty sheet the empty shape instead of failing', async () => {
    const parsed = await parseWorkbookBuffer(
      workbookBuffer({ Blank: {}, S: XLSX.utils.aoa_to_sheet([['x']]) }),
      'b.xlsx',
      limits,
      noHooks(),
    );
    expect(parsed.sheets.Blank).toEqual({ data: [], cols: 0, rows: 0, merges: [], colWidths: [] });
  });

  it('does not throw on bytes that are not a workbook — SheetJS reads them as text', async () => {
    // Worth pinning: `XLSX.read` sniffs the buffer and falls back to reading
    // it as delimited text, so junk comes back as a one-cell sheet rather than
    // an error. Nothing downstream may assume a bad file surfaces as a throw.
    const notAWorkbook = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]).buffer;
    const parsed = await parseWorkbookBuffer(notAWorkbook, 'bad.xlsx', limits, noHooks());

    expect(parsed.sheetNames).toEqual(['Sheet1']);
    expect(parsed.sheets.Sheet1.rows).toBe(1);
  });
});
