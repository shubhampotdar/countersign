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

/** The file with its VBA project taken out: what Excel saves for an .xlsm with no macros. */
async function withoutProject(bytes: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  zip.remove('xl/vbaProject.bin');
  zip.file(
    'xl/_rels/workbook.xml.rels',
    (await text('xl/_rels/workbook.xml.rels')).replace(/<Relationship[^>]*vbaProject[^>]*\/>/, ''),
  );
  zip.file(
    '[Content_Types].xml',
    (await text('[Content_Types].xml')).replace(/<(Default|Override)[^>]*vbaProject[^>]*\/>/g, ''),
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/** The draft with a sheet "Added" (code name `code`, a link of its own when `linked`). */
const added = (code: string, linked: boolean) =>
  changed(async (zip) => {
    await replaced(
      'xl/workbook.xml',
      /<\/sheets>/,
      '<sheet name="Added" sheetId="99" r:id="rId999"/></sheets>',
    )(zip);
    await replaced(
      'xl/_rels/workbook.xml.rels',
      '</Relationships>',
      '<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet99.xml"/></Relationships>',
    )(zip);
    await replaced(
      '[Content_Types].xml',
      '</Types>',
      '<Override PartName="/xl/worksheets/sheet99.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    )(zip);
    zip.file(
      'xl/worksheets/sheet99.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr codeName="${code}"/><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData></worksheet>`,
    );
    if (linked)
      zip.file(
        'xl/worksheets/_rels/sheet99.xml.rels',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
      );
  });

/** The workbook's code name and each sheet's, by the sheet's name. */
async function codeNames(bytes: Buffer) {
  const zip = await JSZip.loadAsync(bytes);
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  const workbook = await text('xl/workbook.xml');
  const rels = await text('xl/_rels/workbook.xml.rels');
  const sheets: Record<string, string | undefined> = {};
  for (const [, name, id] of workbook.matchAll(
    /<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]*)"/g,
  )) {
    const target = new RegExp(
      `Id="${id}"[^>]*Target="([^"]*)"|Target="([^"]*)"[^>]*Id="${id}"`,
    ).exec(rels);
    const path = `xl/${(target?.[1] ?? target?.[2] ?? '').replace(/^\/?xl\//, '')}`;
    sheets[name] = /<(?:\w+:)?sheetPr\b[^>]*?codeName="([^"]*)"/.exec(await text(path))?.[1];
  }
  return {
    workbook: /<(?:\w+:)?workbookPr\b[^>]*?codeName="([^"]*)"/.exec(workbook)?.[1],
    sheets,
  };
}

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

  describe('VBA code names (the names the macros call the workbook and sheets by)', async () => {
    const original = await codeNames(BASE);

    it.each([
      ['the patch writer', false, 'patch'],
      ['the rebuild', true, 'rebuild'],
    ])(
      '%s keeps the workbook’s and every sheet’s, and the added sheet’s own',
      async (_, linked, writer) => {
        expect(original.workbook).toBeDefined();
        const draft = await added('AddedCode', linked);
        const [b, d] = await Promise.all([BASE, draft].map((bytes) => xlsxEngine.parse(bytes)));
        const written = await xlsxEngine
          .merge(b, b, d, {})
          .write({ base: BASE, main: BASE, branch: draft });
        expect(written.writer).toBe(writer);
        expect(await codeNames(written.buffer)).toEqual({
          workbook: original.workbook,
          sheets: { ...original.sheets, Added: 'AddedCode' },
        });
        expect(await macros(written.buffer)).toEqual(
          expect.objectContaining({ project: before.project }),
        );
      },
    );

    it.each([
      ['the patch writer', false, 'patch'],
      ['the rebuild', true, 'rebuild'],
    ])(
      '%s gives an added sheet none when a sheet of Main’s has its code name',
      async (_, linked, writer) => {
        const draft = await added('Sheet1', linked);
        const [b, d] = await Promise.all([BASE, draft].map((bytes) => xlsxEngine.parse(bytes)));
        const written = await xlsxEngine
          .merge(b, b, d, {})
          .write({ base: BASE, main: BASE, branch: draft });
        expect(written.writer).toBe(writer);
        expect((await codeNames(written.buffer)).sheets).toEqual({
          ...original.sheets,
          Added: undefined,
        });
      },
    );
  });

  it('an .xlsm with no VBA project (as Excel saves one without macros), through the rebuild: still an .xlsm', async () => {
    const base = await withoutProject(BASE);
    const draft = await withoutProject(await added('AddedCode', true));
    expect((await macros(base)).project).toBeUndefined();
    const [b, d] = await Promise.all([base, draft].map((bytes) => xlsxEngine.parse(bytes)));
    const written = await xlsxEngine.merge(b, b, d, {}).write({ base, main: base, branch: draft });
    expect(written.writer).toBe('rebuild');
    const types = await (
      await JSZip.loadAsync(written.buffer)
    )
      .file('[Content_Types].xml')
      ?.async('string');
    expect(types).toMatch(
      /PartName="\/xl\/workbook\.xml" ContentType="application\/vnd\.ms-excel\.sheet\.macroEnabled\.main\+xml"/,
    );
    expect(await macros(written.buffer)).toEqual(
      expect.objectContaining({ project: undefined, link: null }),
    );
  });

  // the rebuild writes the macros' relationship and content type its own way (an Override and
  // rIdVba1 for the extension default and rId7): valid, not byte for byte; columns reach it today
  it.todo('the rebuild (columns inserted): the macros byte for byte');
});
