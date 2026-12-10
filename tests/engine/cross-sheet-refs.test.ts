/**
 * A reference held on one sheet to rows of another moves with them (fourth
 * review, item 7): a dropdown's list source, a hyperlink's location, a rule's
 * formula, an x14 rule; and the places a sheet holds references to its own
 * rows that were not moved before: protected ranges, ignored errors and
 * manual page breaks.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { itemWorkbook } from './builders/items';
import { newProblems } from './builders/valid';

const LISTS = { name: 'Lists', rows: [['Red'], ['Green'], ['Blue'], ['Gold'], ['Grey']] };

async function sheetTail(buffer: Buffer, n: number): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const xml = must(await zip.file(`xl/worksheets/sheet${n}.xml`)?.async('string'), 'sheet');
  return xml.slice(xml.indexOf('</sheetData>'));
}

describe('a row inserted on one sheet', () => {
  it('moves the references other sheets hold to it', async () => {
    const form = {
      name: 'Form',
      rows: [['Red']],
      tail:
        '<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1"><formula>A1=Lists!$A$3</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="A1"><formula1>Lists!$A$1:$A$3</formula1></dataValidation></dataValidations>' +
        '<hyperlinks><hyperlink ref="B1" location="Lists!A3" display="Blue row"/></hyperlinks>',
    };
    const buf = itemWorkbook({ sheets: [LISTS, form], dxfs: ['<dxf/>'] });
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'Lists', row: 1 }]);
    expect(out.writer).toBe('patch');
    const tail = await sheetTail(out.buffer, 2);
    expect(tail).toContain('<formula>A1=Lists!$A$4</formula>');
    expect(tail).toContain('<formula1>Lists!$A$2:$A$4</formula1>');
    expect(tail).toContain('location="Lists!A4"');
    expect(newProblems(out.buffer, [buf], out.notices)).toEqual([]);
  });
});

describe('a row deleted', () => {
  it('moves protected ranges, ignored errors and page breaks on its own sheet', async () => {
    const sheet = {
      ...LISTS,
      tail:
        '<protectedRanges><protectedRange sqref="A4:A5" name="Locked"/></protectedRanges>' +
        '<rowBreaks count="2" manualBreakCount="2"><brk id="2" max="16383" man="1"/><brk id="4" max="16383" man="1"/></rowBreaks>' +
        '<ignoredErrors><ignoredError sqref="A5" numberStoredAsText="1"/></ignoredErrors>',
    };
    const buf = itemWorkbook({ sheets: [sheet], dxfs: [] });
    const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: 'Lists', row: 2 }]);
    const tail = await sheetTail(out.buffer, 1);
    expect(tail).toContain('<protectedRange sqref="A3:A4" name="Locked"/>');
    expect(tail).toContain(
      '<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>',
    );
    expect(tail).toContain('<ignoredError sqref="A4" numberStoredAsText="1"/>');
  });
});
