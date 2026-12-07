/**
 * Reading a worksheet's cells whichever way SheetJS stored them.
 *
 * SheetJS has two layouts for the same worksheet. The default *sparse* one
 * puts each cell on the sheet object under its A1 address (`ws.B7`). The
 * *dense* one (`XLSX.read(…, { dense: true })`) puts rows in arrays indexed by
 * row and column (`ws[6][1]`), which is far cheaper to build on a large sheet
 * because it never creates the address strings.
 *
 * Nothing on the sheet says which layout was used, and the dense layout itself
 * has changed: through 0.19 the row arrays sit at numeric keys on the sheet
 * object, and from 0.20 they sit in a single `!data` array. Both are read here
 * so the rest of the library can stop caring.
 *
 * Why this matters beyond tidiness: the natural way to walk a sparse sheet is
 * `for (const key in ws)`, and on a dense sheet that loop sees row indices (or,
 * on 0.20+, nothing at all) rather than cell addresses. Code that walks keys
 * without checking the layout does not fail loudly — it silently measures an
 * empty sheet. Use {@link denseRows} before any such loop.
 *
 * Kept free of any `xlsx` import, so it stays cheap to load and easy to test.
 */

/** One cell, as SheetJS builds it. The fields vary; callers read what they need. */
export type WorksheetCell = Record<string, unknown>;

/** A worksheet's rows, when SheetJS stored them as arrays. */
export interface DenseRows {
  /**
   * Calls `visit` once for every row the sheet holds. Rows the file left empty
   * are skipped, so a sheet whose data starts at row 400 costs 1 call, not 400.
   */
  forEachRow(visit: (r: number, row: ReadonlyArray<WorksheetCell | undefined>) => void): void;
  /** The cell at `(r, c)`, or `undefined` where the file holds none. */
  at(r: number, c: number): WorksheetCell | undefined;
}

/** Whether `key` could only be a row index, never an A1 address. */
function isRowIndexKey(key: string): boolean {
  const code = key.charCodeAt(0);
  return code >= 48 /* 0 */ && code <= 57 /* 9 */;
}

type RowArray = ReadonlyArray<WorksheetCell | undefined>;

/** Reads `!data`, the dense layout SheetJS 0.20 and later build. */
function fromDataArray(data: ReadonlyArray<RowArray | undefined>): DenseRows {
  return {
    forEachRow(visit) {
      for (let r = 0; r < data.length; r++) {
        const row = data[r];
        if (row) visit(r, row);
      }
    },
    at(r, c) {
      return data[r]?.[c];
    },
  };
}

/** Reads row arrays held at numeric keys, the dense layout up to SheetJS 0.19. */
function fromRowKeys(sheet: Readonly<Record<string, unknown>>): DenseRows {
  return {
    forEachRow(visit) {
      for (const key in sheet) {
        if (!isRowIndexKey(key)) continue;
        const row = sheet[key];
        if (Array.isArray(row)) visit(Number(key), row as RowArray);
      }
    },
    at(r, c) {
      const row = sheet[r] as RowArray | undefined;
      return Array.isArray(row) ? row[c] : undefined;
    },
  };
}

/**
 * The sheet's rows if SheetJS read it densely, or `null` for the ordinary
 * sparse layout — in which case the caller's own `for (const key in sheet)`
 * over A1 addresses is right.
 *
 * A dense sheet with no rows at all is indistinguishable from a sparse one on
 * the 0.19-and-earlier layout and reports as sparse. Both layouts answer "no
 * cells" for it, so the distinction does not reach the caller's result.
 */
export function denseRows(sheet: Readonly<Record<string, unknown>>): DenseRows | null {
  const data = sheet['!data'];
  if (Array.isArray(data)) return fromDataArray(data as ReadonlyArray<RowArray | undefined>);

  for (const key in sheet) {
    if (isRowIndexKey(key)) return fromRowKeys(sheet);
  }
  return null;
}
