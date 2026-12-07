/**
 * One decompression of the workbook archive, shared by every reader that needs
 * the raw XLSX XML.
 *
 * Style, chart and pivot extraction each used to call `unzipSync` on the whole
 * buffer for themselves. `unzipSync` inflates every entry, so on a large
 * workbook that re-inflated the same tens of megabytes of sheet XML three
 * times over — more time than the parsing those readers actually do. The
 * parser now opens the archive once and hands the entries to each of them.
 */
import { unzipSync, strFromU8 } from 'fflate';

/** The workbook archive's files, keyed by their path inside the zip. */
export type ZipEntries = Record<string, Uint8Array>;

/**
 * Inflate the workbook archive.
 *
 * Throws whatever `fflate` throws when `buffer` is not a readable zip; callers
 * that treat the raw XML as optional should catch it and carry on.
 */
export function openWorkbookZip(buffer: ArrayBuffer): ZipEntries {
  return unzipSync(new Uint8Array(buffer));
}

/** The entry at `path` decoded as text, or null when the archive has no such entry. */
export function readZipText(zip: ZipEntries, path: string): string | null {
  const entry = zip[path];
  return entry ? strFromU8(entry) : null;
}
