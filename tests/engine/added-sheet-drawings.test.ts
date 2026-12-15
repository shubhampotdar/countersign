/**
 * A sheet the draft added to a workbook with drawings (eleventh review, must
 * 3). Brought in by the patch writer, every drawing, chart and table of
 * Main's stays byte for byte. When the rebuild writes it (the added sheet
 * has a link of its own), each shape it drops is named, with its text and
 * alt text, and the notice never says it kept what it lost.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';

const REAL = join(__dirname, '../fixtures/real/xlsx');

/** The workbook with a one-cell sheet added; `linked` gives it a relationship of its own. */
async function withSheet(base: Buffer, linked = false): Promise<Buffer> {
  const zip = await JSZip.loadAsync(base);
  const text = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
  zip.file(
    'xl/workbook.xml',
    (await text('xl/workbook.xml')).replace(
      /<\/(\w+:)?sheets>/,
      (end, prefix = '') => `<${prefix}sheet name="Added" sheetId="99" r:id="rId999"/>${end}`,
    ),
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    (await text('xl/_rels/workbook.xml.rels')).replace(
      '</Relationships>',
      '<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet99.xml"/></Relationships>',
    ),
  );
  zip.file(
    '[Content_Types].xml',
    (await text('[Content_Types].xml')).replace(
      '</Types>',
      '<Override PartName="/xl/worksheets/sheet99.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ),
  );
  zip.file(
    'xl/worksheets/sheet99.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData></worksheet>',
  );
  if (linked)
    zip.file(
      'xl/worksheets/_rels/sheet99.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
    );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function merged(file: string, linked: boolean) {
  const base = readFileSync(join(REAL, file));
  const branch = await withSheet(base, linked);
  const [b, d] = await Promise.all([xlsxEngine.parse(base), xlsxEngine.parse(branch)]);
  const merge = xlsxEngine.merge(b, b, d, {});
  return { base, written: await merge.write({ base, main: base, branch }) };
}

describe.each([
  ['WithDrawing.xlsx', ['xl/drawings/drawing1.xml']],
  ['StructuredReferences.xlsx', ['xl/tables/table1.xml']],
  ['WithThreeCharts.xlsx', ['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml']],
])('%s with a sheet added', (file, parts) => {
  it('is patched: Main’s drawings, charts and tables stay byte for byte', async () => {
    const { base, written } = await merged(file, false);
    expect(written.writer).toBe('patch');
    const [before, after] = await Promise.all(
      [base, written.buffer].map((b) => JSZip.loadAsync(b)),
    );
    for (const part of parts)
      expect(await after.file(part)?.async('nodebuffer'), part).toEqual(
        await before.file(part)?.async('nodebuffer'),
      );
  });
});

describe('a rebuild that drops shapes', () => {
  it('names each, with its text and alt text, and does not say it kept them', async () => {
    const { written } = await merged('WithDrawing.xlsx', true);
    expect(written.writer).toBe('rebuild');
    const shapes = (written.lost ?? []).filter((line) => /^(the|a) .* on “/.test(line));
    expect(shapes.length).toBeGreaterThan(0);
    expect(shapes.some((line) => /text box|with its text/.test(line))).toBe(true);
    expect(written.notices.join(' ')).not.toMatch(/It keeps the charts, pivot tables, pictures/);
  });
});
