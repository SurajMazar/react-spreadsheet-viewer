import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { denseRows } from '../worksheetCells';

/**
 * The layouts SheetJS may hand back for the same worksheet. `denseRows` is
 * what stops the rest of the library walking A1 keys on a sheet that has none.
 */

/** Row arrays at numeric keys on the sheet — `dense: true` up to SheetJS 0.19. */
function rowKeyLayout(): Record<string, unknown> {
  return {
    '!ref': 'A1:C3',
    0: [{ v: 'a' }, { v: 'b' }],
    2: [undefined, undefined, { v: 'z' }],
  };
}

/** Rows in a single `!data` array — `dense: true` from SheetJS 0.20. */
function dataArrayLayout(): Record<string, unknown> {
  return {
    '!ref': 'A1:C3',
    '!data': [[{ v: 'a' }, { v: 'b' }], undefined, [undefined, undefined, { v: 'z' }]],
  };
}

describe('denseRows', () => {
  it('returns null for the ordinary sparse layout, so callers walk A1 keys', () => {
    expect(denseRows({ '!ref': 'A1:B2', A1: { v: 1 }, B2: { v: 2 } })).toBeNull();
  });

  it('is not fooled by the metadata keys a sparse sheet carries', () => {
    const ws = { '!ref': 'A1:B2', '!cols': [{ wch: 5 }], '!merges': [], A1: { v: 1 } };
    expect(denseRows(ws)).toBeNull();
  });

  it.each([
    ['row-index keys (<= 0.19)', rowKeyLayout],
    ['!data array (>= 0.20)', dataArrayLayout],
  ])('reads the dense layout stored as %s', (_label, build) => {
    const rows = denseRows(build());
    expect(rows).not.toBeNull();

    const seen: Array<[number, number]> = [];
    rows!.forEachRow((r, row) => seen.push([r, row.length]));
    expect(seen.sort((a, b) => a[0] - b[0])).toEqual([
      [0, 2],
      [2, 3],
    ]);

    expect(rows!.at(0, 0)).toEqual({ v: 'a' });
    expect(rows!.at(2, 2)).toEqual({ v: 'z' });
  });

  it.each([
    ['row-index keys (<= 0.19)', rowKeyLayout],
    ['!data array (>= 0.20)', dataArrayLayout],
  ])('reports no cell for a hole or a row the file skipped — %s', (_label, build) => {
    const rows = denseRows(build())!;
    expect(rows.at(2, 0)).toBeUndefined(); // hole inside a row
    expect(rows.at(1, 0)).toBeUndefined(); // row the file never built
    expect(rows.at(9, 9)).toBeUndefined(); // past the end
  });

  it('skips the rows a dense sheet left empty rather than visiting every index', () => {
    const rows = denseRows({ '!ref': 'A1:A500', 400: [{ v: 'deep' }] })!;
    const visited: number[] = [];
    rows.forEachRow((r) => visited.push(r));
    expect(visited).toEqual([400]);
  });

  it('matches what SheetJS really produces for each read mode', () => {
    const ws = XLSX.utils.aoa_to_sheet([
      ['Region', 'Qty'],
      ['EMEA', 12],
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'S');
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as ArrayBuffer;

    const sparse = XLSX.read(buf, { type: 'buffer' }).Sheets.S;
    const dense = XLSX.read(buf, { type: 'buffer', dense: true }).Sheets.S;

    expect(denseRows(sparse as unknown as Record<string, unknown>)).toBeNull();

    const rows = denseRows(dense as unknown as Record<string, unknown>);
    expect(rows).not.toBeNull();
    expect((rows!.at(1, 0) as { v: unknown }).v).toBe('EMEA');
  });
});
