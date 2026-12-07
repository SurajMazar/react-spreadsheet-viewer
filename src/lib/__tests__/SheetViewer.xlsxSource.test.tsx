import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { render, waitFor } from '@testing-library/react';
import React, { createRef } from 'react';
import { zipSync, strToU8 } from 'fflate';
import { SheetViewer } from '../index';
import type { SheetViewerHandle } from '../types';

/**
 * Parsing an `.xlsx` buffer end to end.
 *
 * `useFileParser` inflates the archive once and hands the entries to the
 * pivot, chart and style readers; nothing else exercises that wiring, so a
 * reader wired to the wrong argument would otherwise fail silently — the
 * extractors all swallow their own errors and return nothing.
 */

beforeEach(() => {
  vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => {
    cb(0);
    return 0;
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
});

const u8 = (s: string) => new Uint8Array(strToU8(s));

/** A real, minimal `.xlsx`: SheetJS can read the cells, and row 1 carries a style. */
function styledXlsx(): ArrayBuffer {
  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': u8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '</Types>',
    ),
    '_rels/.rels': u8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>',
    ),
    'xl/workbook.xml': u8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': u8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '</Relationships>',
    ),
    'xl/styles.xml': u8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2">' +
        '<font><sz val="11"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
        '</fonts>' +
        '<fills count="3">' +
        '<fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FF4472C4"/></patternFill></fill>' +
        '</fills>' +
        '<borders count="1"><border/></borders>' +
        '<cellXfs count="2">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/>' +
        '</cellXfs>' +
        '</styleSheet>',
    ),
    'xl/worksheets/sheet1.xml': u8(
      '<?xml version="1.0" encoding="UTF-8"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<dimension ref="A1:B2"/>' +
        '<sheetData>' +
        '<row r="1">' +
        '<c r="A1" s="1" t="inlineStr"><is><t>Region</t></is></c>' +
        '<c r="B1" s="1" t="inlineStr"><is><t>Revenue</t></is></c>' +
        '</row>' +
        '<row r="2">' +
        '<c r="A2" t="inlineStr"><is><t>EMEA</t></is></c>' +
        '<c r="B2"><v>4210</v></c>' +
        '</row>' +
        '</sheetData></worksheet>',
    ),
  };
  const zipped = zipSync(files);
  return zipped.buffer.slice(zipped.byteOffset, zipped.byteOffset + zipped.byteLength) as ArrayBuffer;
}

describe('SheetViewer — parsing an .xlsx buffer', () => {
  async function load() {
    const ref = createRef<SheetViewerHandle>();
    render(<SheetViewer ref={ref} source={styledXlsx()} height={600} width={800} />);
    await waitFor(() => {
      expect(ref.current?.getSheetNames().length).toBeGreaterThan(0);
    }, { timeout: 10000 });
    return ref;
  }

  it('reads the cells out of the archive', async () => {
    const ref = await load();
    const sheet = ref.current!.getSheetData('Sheet1');

    expect(sheet).not.toBeNull();
    expect(sheet!.data[0]).toEqual(['Region', 'Revenue']);
    expect(sheet!.data[1]).toEqual(['EMEA', '4210']);
  }, 15000);

  it('attaches the styles read from the archive to the sheet', async () => {
    // Styles only land here if useFileParser passed the shared zip entries
    // through to extractSheetStyles — every extractor swallows its own
    // errors, so a misrouted argument would otherwise fail silently.
    const ref = await load();
    const sheet = ref.current!.getSheetData('Sheet1');

    expect(sheet!.styles).toEqual({
      '0,0': { bgColor: '#4472C4', bold: true, fontColor: '#FFFFFF' },
      '0,1': { bgColor: '#4472C4', bold: true, fontColor: '#FFFFFF' },
    });
  }, 15000);

  it('leaves unstyled cells out of the style map', async () => {
    const ref = await load();
    const styles = ref.current!.getSheetData('Sheet1')!.styles!;

    expect(styles['1,0']).toBeUndefined();
    expect(styles['1,1']).toBeUndefined();
  }, 15000);
});
