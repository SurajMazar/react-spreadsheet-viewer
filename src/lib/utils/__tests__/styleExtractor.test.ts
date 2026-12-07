import { describe, it, expect } from 'vitest';
import { strToU8 } from 'fflate';
import { extractSheetStyles } from '../styleExtractor';
import type { ZipEntries } from '../workbookZip';

const u8 = (s: string) => new Uint8Array(strToU8(s));

const STYLES_XML =
  '<styleSheet>' +
  '<fonts count="2">' +
  '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
  '</fonts>' +
  '<fills count="3">' +
  '<fill><patternFill patternType="none"/></fill>' +
  '<fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FF4472C4"/></patternFill></fill>' +
  '</fills>' +
  '<cellXfs count="2">' +
  '<xf numFmtId="0" fontId="0" fillId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="2" applyFont="1" applyFill="1"/>' +
  '</cellXfs>' +
  '</styleSheet>';

/** Entries of a minimal .xlsx whose first row carries style index 1 (bold, white on blue). */
function styledWorkbook(): ZipEntries {
  return {
    'xl/workbook.xml': u8(
      '<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': u8(
      '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
    ),
    'xl/styles.xml': u8(STYLES_XML),
    'xl/worksheets/sheet1.xml': u8(
      '<worksheet><sheetData>' +
        '<row r="1">' +
        '<c r="A1" s="1" t="inlineStr"><is><t>Name</t></is></c>' +
        '<c r="B1" s="1" t="inlineStr"><is><t>Qty</t></is></c>' +
        '</row>' +
        '<row r="2">' +
        '<c r="A2" t="inlineStr"><is><t>alpha</t></is></c>' +
        '<c r="B2"><v>1</v></c>' +
        '</row>' +
        '</sheetData></worksheet>',
    ),
  };
}

describe('extractSheetStyles', () => {
  it('reads fill, font colour and weight for styled cells, keyed "row,col"', () => {
    const styles = extractSheetStyles(styledWorkbook(), ['Sheet1']);

    expect(styles.Sheet1).toEqual({
      '0,0': { bgColor: '#4472C4', bold: true, fontColor: '#FFFFFF' },
      '0,1': { bgColor: '#4472C4', bold: true, fontColor: '#FFFFFF' },
    });
  });

  it('leaves cells on the default xf out of the map', () => {
    const styles = extractSheetStyles(styledWorkbook(), ['Sheet1']);
    expect(styles.Sheet1['1,0']).toBeUndefined();
    expect(styles.Sheet1['1,1']).toBeUndefined();
  });

  it('skips the sheets the caller refuses', () => {
    const styles = extractSheetStyles(styledWorkbook(), ['Sheet1'], (name) => name === 'Sheet1');
    expect(styles).toEqual({});
  });

  it('returns nothing when the archive declares no cell formats', () => {
    const zip = styledWorkbook();
    zip['xl/styles.xml'] = u8('<styleSheet><fonts count="0"/><fills count="0"/></styleSheet>');
    expect(extractSheetStyles(zip, ['Sheet1'])).toEqual({});
  });

  it('returns nothing, rather than throwing, when styles.xml is absent', () => {
    const zip = styledWorkbook();
    delete zip['xl/styles.xml'];
    expect(extractSheetStyles(zip, ['Sheet1'])).toEqual({});
  });

  it('ignores a sheet name the workbook does not hold', () => {
    const styles = extractSheetStyles(styledWorkbook(), ['Sheet1', 'Nope']);
    expect(styles.Nope).toBeUndefined();
    expect(styles.Sheet1).toBeDefined();
  });
});
