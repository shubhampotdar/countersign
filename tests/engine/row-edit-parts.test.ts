/**
 * The patch writer keeps a sheet's parts through a row insert or delete, each
 * pointing at the rows it pointed at: tables, pivot caches, extended rules,
 * sparklines, and the anchors of embedded objects. What Excel itself would
 * not do (deleting a table's header row) goes to the rebuild writer, with
 * the reason.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { itemWorkbook } from './builders/items';

const real = (name: string): Buffer => readFileSync(join(__dirname, '../fixtures/real/xlsx', name));

async function part(buffer: Buffer, path: string): Promise<string> {
  return must((await JSZip.loadAsync(buffer)).file(path), path).async('string');
}

describe('a pivot table fed by the sheet', () => {
  const buf = real('ExcelPivotTableSample.xlsx');

  it('reads the moved rows, and refreshes when the file opens', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'Tabelle1', row: 3 }]);
    expect(out.writer).toBe('patch');
    const cache = await part(out.buffer, 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect(cache).toContain('<worksheetSource ref="A1:C5" sheet="Tabelle1"/>');
    expect(cache).toMatch(/<pivotCacheDefinition [^>]*refreshOnLoad="1"/);
    expect(await part(out.buffer, 'xl/tables/table1.xml')).toMatch(/<table [^>]*ref="E1:G5"/);
  });

  it('goes to the rebuild writer when an edit deletes the table’s header row', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: 'Tabelle1', row: 1 }]);
    expect(out.writer).toBe('rebuild');
    expect(out.reason).toMatch(
      /^a row edit deletes the header row of the table “.+” on “Tabelle1”$/,
    );
  });
});

const EXTENSIONS = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000001}"><xm:f>$A3&gt;0</xm:f><x14:dxf/></x14:cfRule><xm:sqref>A3:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidations count="2"><x14:dataValidation type="list"><x14:formula1><xm:f>S!$B$1:$B$4</xm:f></x14:formula1><xm:sqref>C2</xm:sqref></x14:dataValidation><x14:dataValidation type="list"><x14:formula1><xm:f>S!$B$1:$B$4</xm:f></x14:formula1><xm:sqref>C4</xm:sqref></x14:dataValidation></x14:dataValidations></ext><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>S!A2:B2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline><x14:sparkline><xm:f>S!A5:B5</xm:f><xm:sqref>D5</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;

const ROWS = [
  [1, 1],
  [2, 2],
  [3, 3],
  [4, 4],
  [5, 5],
];

describe('extended rules and sparklines', () => {
  const buf = itemWorkbook({ sheets: [{ name: 'S', rows: ROWS, tail: EXTENSIONS }] });

  it('follow an inserted row', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 3 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain(
      '<xm:f>$A4&gt;0</xm:f><x14:dxf/></x14:cfRule><xm:sqref>A4:A6</xm:sqref>',
    );
    expect(sheet).toContain('<xm:f>S!$B$1:$B$5</xm:f></x14:formula1><xm:sqref>C2</xm:sqref>');
    expect(sheet).toContain('<xm:sqref>C5</xm:sqref>');
    expect(sheet).toContain('<xm:f>S!A2:B2</xm:f><xm:sqref>D2</xm:sqref>');
    expect(sheet).toContain('<xm:f>S!A6:B6</xm:f><xm:sqref>D6</xm:sqref>');
  });

  it('go with a deleted row, and their lists keep their counts', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: 'S', row: 4 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    // the rule on C4 went with its row; the list says one is left
    expect(sheet).toContain('<x14:dataValidations count="1">');
    expect(sheet).not.toContain('<xm:sqref>C4</xm:sqref>');
    expect(sheet).toContain('<xm:sqref>A3:A4</xm:sqref>');
    expect(sheet).toContain('<xm:f>S!A4:B4</xm:f><xm:sqref>D4</xm:sqref>');
  });

  it('drop a sparkline group left with none', async () => {
    const out = await applyEditsDetailed(buf, [
      { kind: 'deleteRow', sheet: 'S', row: 5 },
      { kind: 'deleteRow', sheet: 'S', row: 2 },
    ]);
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    expect(sheet).not.toContain('<x14:sparklineGroup>');
    expect(sheet).toContain('<x14:sparklineGroups></x14:sparklineGroups>');
  });
});

describe('an embedded object', () => {
  const OBJECT = `<oleObjects><oleObject progId="Package" shapeId="1025" r:id="rIdObj" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><objectPr defaultSize="0"><anchor moveWithCells="1"><from><xdr:col xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">1</xdr:col><xdr:colOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:colOff><xdr:row xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">2</xdr:row><xdr:rowOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">5</xdr:rowOff></from><to><xdr:col xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">2</xdr:col><xdr:colOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:colOff><xdr:row xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">4</xdr:row><xdr:rowOff xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">0</xdr:rowOff></to></anchor></objectPr></oleObject></oleObjects>`;

  it('keeps its anchor on its rows', async () => {
    const buf = itemWorkbook({ sheets: [{ name: 'S', rows: ROWS, tail: OBJECT }] });
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 1 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    const rows = [...sheet.matchAll(/<xdr:row [^>]*>(\d+)<\/xdr:row>/g)].map((m) => Number(m[1]));
    expect(rows).toEqual([3, 5]);
  });
});
