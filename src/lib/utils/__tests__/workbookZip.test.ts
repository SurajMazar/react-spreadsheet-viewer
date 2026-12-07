import { describe, it, expect } from 'vitest';
import { zipSync, strToU8 } from 'fflate';
import { openWorkbookZip, readZipText } from '../workbookZip';

function zipOf(files: Record<string, string>): ArrayBuffer {
  const entries: Record<string, Uint8Array> = {};
  for (const [path, text] of Object.entries(files)) {
    entries[path] = new Uint8Array(strToU8(text));
  }
  const zipped = zipSync(entries);
  return zipped.buffer.slice(zipped.byteOffset, zipped.byteOffset + zipped.byteLength) as ArrayBuffer;
}

describe('openWorkbookZip', () => {
  it('inflates every entry, keyed by its path in the archive', () => {
    const zip = openWorkbookZip(
      zipOf({
        'xl/workbook.xml': '<workbook/>',
        'xl/worksheets/sheet1.xml': '<worksheet/>',
      }),
    );

    expect(Object.keys(zip).sort()).toEqual(['xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
    expect(zip['xl/workbook.xml']).toBeInstanceOf(Uint8Array);
  });

  it('round-trips content unchanged, non-ASCII included', () => {
    const zip = openWorkbookZip(zipOf({ 'xl/sharedStrings.xml': '<si><t>café ☕ 日本</t></si>' }));
    expect(readZipText(zip, 'xl/sharedStrings.xml')).toBe('<si><t>café ☕ 日本</t></si>');
  });

  it('throws on something that is not a zip, so the caller can skip raw-XML work', () => {
    const notAZip = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]).buffer;
    expect(() => openWorkbookZip(notAZip)).toThrow();
  });
});

describe('readZipText', () => {
  it('decodes an entry that is present', () => {
    const zip = openWorkbookZip(zipOf({ 'xl/styles.xml': '<styleSheet/>' }));
    expect(readZipText(zip, 'xl/styles.xml')).toBe('<styleSheet/>');
  });

  it('returns null for a path the archive does not hold', () => {
    const zip = openWorkbookZip(zipOf({ 'xl/styles.xml': '<styleSheet/>' }));
    expect(readZipText(zip, 'xl/theme/theme1.xml')).toBeNull();
  });

  it('returns an empty string, not null, for an entry that is empty', () => {
    const zip = openWorkbookZip(zipOf({ 'xl/empty.xml': '' }));
    expect(readZipText(zip, 'xl/empty.xml')).toBe('');
  });
});
