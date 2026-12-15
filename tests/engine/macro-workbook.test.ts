/**
 * A macro workbook (.xlsm, Apache POI's SimpleMacro.xlsm) keeps its macros
 * through every writer: vbaProject.bin, the workbook's relationship to it
 * and the content types that declare it, byte for byte, and the merged file
 * is one the self-check passes with nothing named.
 *
 * Until round 11 a sheet renamed by the draft went to the rebuild writer,
 * which kept the macro bytes but rewrote their relationship and content
 * type, and dropped Main's settings; the patch writer now renames in place.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';

const BASE = readFileSync(join(__dirname, '../fixtures/real/xlsx/SimpleMacro.xlsm'));

/** What declares and holds the macros, as written. */
async function macros(bytes: Buffer) {
  const zip = await JSZip.loadAsync(bytes);
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  return {
    project: (await zip.file('xl/vbaProject.bin')?.async('nodebuffer'))?.toString('base64'),
    types: (await text('[Content_Types].xml')).match(
      /<(Default|Override)[^>]*(vba|macroEnabled)[^>]*>/gi,
    ),
    link: (await text('xl/_rels/workbook.xml.rels')).match(/<Relationship[^>]*vbaProject[^>]*>/g),
  };
}

/** The file with `change` made to its parts' text. */
async function changed(change: (zip: JSZip) => Promise<void>): Promise<Buffer> {
  const zip = await JSZip.loadAsync(BASE);
  await change(zip);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const replaced = (part: string, from: RegExp | string, to: string) => async (zip: JSZip) => {
  const text = (await zip.file(part)?.async('string')) ?? '';
  expect(text.replace(from, to)).not.toBe(text);
  zip.file(part, text.replace(from, to));
};

describe('a macro workbook keeps its macros', async () => {
  const before = await macros(BASE);
  const edited = await changed(
    replaced(
      'xl/worksheets/sheet1.xml',
      '</row></sheetData>',
      '<c r="B1"><v>42</v></c></row></sheetData>',
    ),
  );
  const renamed = await changed(async (zip) => {
    await replaced('xl/workbook.xml', 'name="Sheet1"', 'name="Macros"')(zip);
    await replaced(
      'docProps/app.xml',
      '<vt:lpstr>Sheet1</vt:lpstr>',
      '<vt:lpstr>Macros</vt:lpstr>',
    )(zip);
  });

  it('declares them in the file as it is', () => {
    expect(before.project).toBeDefined();
    expect(before.types?.length).toBe(2);
    expect(before.link?.length).toBe(1);
  });

  it.each([
    ['a value the draft typed', BASE, edited],
    ['a value Main typed', edited, BASE],
    ['the sheet the draft renamed', BASE, renamed],
    ['the sheet Main renamed', renamed, BASE],
  ])(
    'merging %s: the patch writer, the macros byte for byte, nothing named',
    async (_, main, draft) => {
      const [b, m, d] = await Promise.all(
        [BASE, main, draft].map((bytes) => xlsxEngine.parse(bytes)),
      );
      const result = xlsxEngine.merge(b, m, d, {});
      const written = await result.write({ base: BASE, main, branch: draft });
      expect(written.writer).toBe('patch');
      expect(await macros(written.buffer)).toEqual(before);
      const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
      expect(check.residue).toEqual([]);
      expect(check.notCarried ?? []).toEqual([]);
      expect(written.lost ?? []).toEqual([]);
    },
  );

  // the rebuild writes the macros' relationship and content type its own way (an Override and
  // rIdVba1 for the extension default and rId7): valid, not byte for byte; columns reach it today
  it.todo('the rebuild (columns inserted): the macros byte for byte');
});
