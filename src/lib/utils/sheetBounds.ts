/**
 * Bounding the part of a worksheet the parser materialises.
 *
 * A sheet's declared range (`!ref`) comes straight from the file — the
 * `<dimension ref>` element of an `.xlsx` — and SheetJS trusts it. The parser
 * asks `sheet_to_json` for `defval` + `blankrows`, which fills in every cell of
 * that range, so a 1 KB file declaring `A1:XFD1048576` asks for ~17 billion
 * cells and takes the tab down before the grid can render anything.
 *
 * Everything here works from what the sheet object actually holds instead: the
 * cell keys SheetJS created while reading the file. Their count is bounded by
 * the file's own content, so scanning them is safe, and the range they span is
 * the most a faithful render ever needs. That range is then held to a cell
 * budget; a sheet that is still over it is refused rather than parsed.
 *
 * Kept free of any `xlsx` import so it stays cheap to load and easy to test —
 * the caller passes SheetJS's own `decode_cell` in.
 */
import { denseRows } from './worksheetCells';
import type { SheetViewerLimits } from '../types';

/** A 0-based cell address, the shape SheetJS uses. */
export interface CellAddress {
  r: number;
  c: number;
}

/** A 0-based inclusive range, the shape SheetJS uses for `!ref` and `!merges`. */
export interface SheetRange {
  s: CellAddress;
  e: CellAddress;
}

/** Fully resolved parse limits — every field set. */
export type ResolvedSheetLimits = Required<SheetViewerLimits>;

/**
 * Default parse limits.
 *
 * Rows and columns default to Excel's own maxima, so they never bite on a
 * well-formed file; the cell budget is what stops an over-declared range.
 *
 * The cell budget and file size come from measurement (Chrome, Apple silicon,
 * 20-column sheets): 2M cells parsed in ~13 s / ~720 MB of heap, 4M cells in
 * ~26 s / ~1.6 GB, without the tab crashing. SheetJS parses the whole workbook
 * before any per-sheet limit can be applied, so `maxBytes` is what bounds that
 * cost; 50 MB admits the 4M-cell test file (42 MB).
 */
export const DEFAULT_SHEET_LIMITS: Readonly<ResolvedSheetLimits> = Object.freeze({
  maxRows: 1_048_576,
  maxCols: 16_384,
  maxCells: 4_000_000,
  maxBytes: 50 * 1024 * 1024,
});

/** Shown, and passed to `onError`, when a file is over `maxBytes`. */
export const FILE_TOO_LARGE_MESSAGE = 'This file is too large to preview.';

/** A file over the `maxBytes` limit. Refused before it is parsed. */
export class FileTooLargeError extends Error {
  constructor(message: string = FILE_TOO_LARGE_MESSAGE) {
    super(message);
    this.name = 'FileTooLargeError';
  }
}

/**
 * Fill in any limit the consumer left out, or gave as something that is not a
 * usable positive number (NaN, zero, negative), from the defaults. `Infinity`
 * is accepted and switches that one limit off.
 */
export function resolveSheetLimits(
  limits?: SheetViewerLimits | null,
): ResolvedSheetLimits {
  const pick = (value: number | undefined, fallback: number): number =>
    typeof value === 'number' && value > 0 ? value : fallback;
  return {
    maxRows: pick(limits?.maxRows, DEFAULT_SHEET_LIMITS.maxRows),
    maxCols: pick(limits?.maxCols, DEFAULT_SHEET_LIMITS.maxCols),
    maxCells: pick(limits?.maxCells, DEFAULT_SHEET_LIMITS.maxCells),
    maxBytes: pick(limits?.maxBytes, DEFAULT_SHEET_LIMITS.maxBytes),
  };
}

/**
 * Cells the parser builds for `range`: one per column from A to the last
 * column (leading empty columns are padded in so indices line up with the
 * sheet), for every row from the first to the last. Rows above the range are
 * empty arrays and cost nothing worth counting.
 */
export function rangeCellCount(range: SheetRange): number {
  return (range.e.r - range.s.r + 1) * (range.e.c + 1);
}

/**
 * Whether a grid of `rows` × `cols` is over `limits`. Used where there is no
 * declared range to bound — CSV, whose rows can be ragged — with `cols` the
 * widest row.
 */
export function exceedsSheetLimits(rows: number, cols: number, limits: ResolvedSheetLimits): boolean {
  return rows > limits.maxRows || cols > limits.maxCols || rows * cols > limits.maxCells;
}

/** Area of a range, in cells. */
function area(range: SheetRange): number {
  return (range.e.r - range.s.r + 1) * (range.e.c - range.s.c + 1);
}

function isAddress(addr: CellAddress): boolean {
  return Number.isInteger(addr.r) && Number.isInteger(addr.c) && addr.r >= 0 && addr.c >= 0;
}

function contains(range: SheetRange, r: number, c: number): boolean {
  return r >= range.s.r && r <= range.e.r && c >= range.s.c && c <= range.e.c;
}

/**
 * The part of the declared range the sheet really uses.
 *
 * Keeps the declared start, so data that begins at, say, C4 is still placed at
 * C4. The end shrinks to the last row and the last column holding a real cell,
 * and never grows past the declared end. A merge whose top-left cell is a real
 * cell counts out to its far corner as well, so a merged title hanging past
 * the last value keeps its full width.
 *
 * Only cells the sheet object really holds are visited, never the range
 * itself, in whichever layout SheetJS used — see `./worksheetCells`. Returns
 * `null` when no real cell falls inside the declared range.
 */
export function findUsedRange(
  sheet: Readonly<Record<string, unknown>>,
  declared: SheetRange,
  merges: ReadonlyArray<SheetRange> | undefined,
  decodeCell: (address: string) => CellAddress,
): SheetRange | null {
  const anchors = mergeAnchors(merges);

  let endRow = -1;
  let endCol = -1;
  const reach = (r: number, c: number): void => {
    if (r > endRow) endRow = r;
    if (c > endCol) endCol = c;
  };

  const rows = denseRows(sheet);
  if (rows) {
    rows.forEachRow((r, row) => {
      if (r < declared.s.r || r > declared.e.r) return;
      // The row's own reach is its last real cell; everything to the left of
      // that is already covered, so there is no need to walk the whole row.
      let c = Math.min(row.length - 1, declared.e.c);
      while (c >= declared.s.c && row[c] === undefined) c--;
      if (c >= declared.s.c) reach(r, c);
    });
  } else {
    for (const key in sheet) {
      if (key.charCodeAt(0) === 33 /* '!' */) continue;
      const addr = decodeCell(key);
      if (!isAddress(addr) || !contains(declared, addr.r, addr.c)) continue;
      reach(addr.r, addr.c);
    }
  }

  // A merge anchored on a real cell reaches out to its far corner, so a merged
  // title hanging past the last value keeps its full width. Walking the merges
  // rather than testing every cell against them costs one lookup per merge.
  if (anchors) {
    for (const [key, far] of anchors) {
      const comma = key.indexOf(',');
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      if (!contains(declared, r, c)) continue;
      if (!hasCell(sheet, rows, r, c)) continue;
      reach(far.r, far.c);
    }
  }

  if (endRow < 0) return null;

  return {
    s: { r: declared.s.r, c: declared.s.c },
    e: { r: Math.min(endRow, declared.e.r), c: Math.min(endCol, declared.e.c) },
  };
}

/** Far corner of each merge, keyed `"row,col"` by its top-left cell. */
function mergeAnchors(
  merges: ReadonlyArray<SheetRange> | undefined,
): Map<string, CellAddress> | null {
  if (!merges || merges.length === 0) return null;
  const anchors = new Map<string, CellAddress>();
  for (const m of merges) {
    if (!isAddress(m.s) || !isAddress(m.e)) continue;
    const key = `${m.s.r},${m.s.c}`;
    const prev = anchors.get(key);
    anchors.set(key, {
      r: Math.max(prev?.r ?? -1, m.e.r),
      c: Math.max(prev?.c ?? -1, m.e.c),
    });
  }
  return anchors.size > 0 ? anchors : null;
}

/**
 * Whether the sheet holds a real cell at `(r, c)`. One lookup either way.
 *
 * The sparse layout is keyed by address, so the address has to be built to
 * ask, and `decode_cell` — the only SheetJS helper this module takes — goes
 * the wrong way. Encoding a column is three lines, so it is done here rather
 * than widening what every caller has to pass in.
 */
function hasCell(
  sheet: Readonly<Record<string, unknown>>,
  rows: ReturnType<typeof denseRows>,
  r: number,
  c: number,
): boolean {
  if (rows) return rows.at(r, c) !== undefined;
  return sheet[`${encodeCol(c)}${r + 1}`] !== undefined;
}

/** 0-based column index to its spreadsheet letters: 0 → A, 26 → AA. */
function encodeCol(c: number): string {
  let out = '';
  for (let n = c; n >= 0; n = Math.floor(n / 26) - 1) {
    out = String.fromCharCode(65 + (n % 26)) + out;
  }
  return out;
}

/**
 * Clip merges to `range`: a merge whose top-left cell lies outside it is
 * dropped, and one that runs past its end is cut back to it. Also returns the
 * merged area left after clipping, which the grid expands cell by cell.
 */
export function clipMerges(
  merges: ReadonlyArray<SheetRange> | undefined,
  range: SheetRange,
): { merges: SheetRange[]; mergedCells: number } {
  const out: SheetRange[] = [];
  let mergedCells = 0;
  if (!merges) return { merges: out, mergedCells };

  for (const m of merges) {
    if (!isAddress(m.s) || !isAddress(m.e)) continue;
    if (!contains(range, m.s.r, m.s.c)) continue;
    const clipped: SheetRange = {
      s: { r: m.s.r, c: m.s.c },
      e: { r: Math.min(m.e.r, range.e.r), c: Math.min(m.e.c, range.e.c) },
    };
    if (clipped.e.r < clipped.s.r || clipped.e.c < clipped.s.c) continue;
    out.push(clipped);
    mergedCells += area(clipped);
  }

  return { merges: out, mergedCells };
}

/** Why a sheet was refused. */
export type SheetTooLargeReason = 'rows' | 'cols' | 'cells' | 'merges';

/** What the parser should do with one worksheet. */
export type SheetBoundsPlan =
  /** No real cell inside the declared range. */
  | { kind: 'empty' }
  /** Over budget: do not parse. `range` is the used range that was measured. */
  | { kind: 'tooLarge'; reason: SheetTooLargeReason; range: SheetRange }
  /** Parse `range` only, with `merges` already clipped to it. */
  | { kind: 'ok'; range: SheetRange; merges: SheetRange[] };

/**
 * Decide how much of a worksheet to parse: find the used range, clip the
 * merges to it, and hold both to `limits`.
 *
 * Row and column limits apply to the sheet's extent as the grid sees it (last
 * row + 1, last column + 1). The cell limit applies to the cells the parser
 * builds (see {@link rangeCellCount}) and, separately, to the total merged
 * area after clipping — the grid expands every merged cell into a lookup, and
 * merges may overlap, so their sum can exceed the range itself.
 */
export function planSheetBounds(
  sheet: Readonly<Record<string, unknown>>,
  declared: SheetRange,
  merges: ReadonlyArray<SheetRange> | undefined,
  limits: ResolvedSheetLimits,
  decodeCell: (address: string) => CellAddress,
): SheetBoundsPlan {
  if (!isAddress(declared.s) || !isAddress(declared.e)) return { kind: 'empty' };

  const range = findUsedRange(sheet, declared, merges, decodeCell);
  if (!range) return { kind: 'empty' };

  if (range.e.r + 1 > limits.maxRows) return { kind: 'tooLarge', reason: 'rows', range };
  if (range.e.c + 1 > limits.maxCols) return { kind: 'tooLarge', reason: 'cols', range };
  if (rangeCellCount(range) > limits.maxCells) return { kind: 'tooLarge', reason: 'cells', range };

  const clipped = clipMerges(merges, range);
  if (clipped.mergedCells > limits.maxCells) return { kind: 'tooLarge', reason: 'merges', range };

  return { kind: 'ok', range, merges: clipped.merges };
}
