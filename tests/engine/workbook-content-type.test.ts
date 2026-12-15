/**
 * Every writer keeps the workbook's own content type, whichever kind of
 * workbook it is (.xlsx, .xlsm, .xltx, .xltm), macros or not: the type is what
 * Excel opens the file as, and what the server checks a re-upload against.
 *
 * Until round 12 the rebuild writer wrote the plain workbook type for an
 * .xlsm with no VBA project (Excel saves a macro-free .xlsm that way), and
 * Excel refused the merged file under its .xlsm name.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { contentTypeOf } from '../../src/engine/common/content-types';
import { xlsxEngine } from '../../src/engine/xlsx/engine';

const MACRO_BOOK = readFileSync(join(__dirname, '../fixtures/real/xlsx/SimpleMacro.xlsm'));
const PLAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';

const KINDS: [string, string][] = [
  ['.xlsx', PLAIN],
  ['.xltx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml'],
  ['.xlsm', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'],
  ['.xltm', 'application/vnd.ms-excel.template.macroEnabled.main+xml'],
];

async function edit(
  bytes: Buffer,
  change: (zip: JSZip, text: (name: string) => Promise<string>) => Promise<void>,
) {
  const zip = await JSZip.loadAsync(bytes);
  await change(zip, async (name) => (await zip.file(name)?.async('string')) ?? '');
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/** The macro fixture with no VBA project, its workbook declared as `type`. */
const bookOf = (type: string) =>
  edit(MACRO_BOOK, async (zip, text) => {
    zip.remove('xl/vbaProject.bin');
    zip.file(
      'xl/_rels/workbook.xml.rels',
      (await text('xl/_rels/workbook.xml.rels')).replace(
        /<Relationship[^>]*vbaProject[^>]*\/>/,
        '',
      ),
    );
    const types = (await text('[Content_Types].xml'))
      .replace(/<(Default|Override)[^>]*vbaProject[^>]*\/>/g, '')
      .replace(/(PartName="\/xl\/workbook\.xml" ContentType=")[^"]*/, `$1${type}`);
    expect(contentTypeOf(types, 'xl/workbook.xml')).toBe(type);
    zip.file('[Content_Types].xml', types);
  });

/** The book with a value typed: the patch writer. */
const typed = (book: Buffer) =>
  edit(book, async (zip, text) => {
    const sheet = await text('xl/worksheets/sheet1.xml');
    expect(sheet).toContain('</row></sheetData>');
    zip.file(
      'xl/worksheets/sheet1.xml',
      sheet.replace('</row></sheetData>', '<c r="B1"><v>42</v></c></row></sheetData>'),
    );
  });

/** The book with a sheet added that links to a web page: the rebuild. */
const sheetAdded = (book: Buffer) =>
  edit(book, async (zip, text) => {
    zip.file(
      'xl/workbook.xml',
      (await text('xl/workbook.xml')).replace(
        '</sheets>',
        '<sheet name="Added" sheetId="99" r:id="rId999"/></sheets>',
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
    zip.file(
      'xl/worksheets/_rels/sheet99.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
    );
  });

async function workbookTypeOf(bytes: Buffer): Promise<string | undefined> {
  const zip = await JSZip.loadAsync(bytes);
  const rels = (await zip.file('_rels/.rels')?.async('string')) ?? '';
  const part = (
    /Type="[^"]*\/officeDocument"[^>]*Target="\/?([^"]*)"|Target="\/?([^"]*)"[^>]*Type="[^"]*\/officeDocument"/.exec(
      rels,
    ) ?? []
  )
    .slice(1)
    .find(Boolean);
  return contentTypeOf(
    (await zip.file('[Content_Types].xml')?.async('string')) ?? '',
    part ?? 'xl/workbook.xml',
  );
}

describe('the workbook’s content type through each writer', () => {
  it.each(
    KINDS.flatMap(([kind, type]) => [
      [kind, 'patch', type, typed] as const,
      [kind, 'rebuild', type, sheetAdded] as const,
    ]),
  )('%s (no macros), the %s writer: kept', async (_, writer, type, change) => {
    const base = await bookOf(type);
    const draft = await change(base);
    const [b, d] = await Promise.all([base, draft].map((bytes) => xlsxEngine.parse(bytes)));
    const written = await xlsxEngine.merge(b, b, d, {}).write({ base, main: base, branch: draft });
    expect(written.writer).toBe(writer);
    expect(await workbookTypeOf(written.buffer)).toBe(type);
  });
});
