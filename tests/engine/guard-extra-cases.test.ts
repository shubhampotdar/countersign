/**
 * The cases review 8 named beside the right-or-marked table
 * (guard-right-or-marked.test.ts): a merge whose sides count dates from
 * different days, rows hidden by a collapsed group or a filter under
 * SUBTOTAL, Word cells merged, nested and holding tracked changes, and a
 * workbook just under the 80 MB unpacked limit through a merge.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { documentParts, oneSheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

const MB = 1024 * 1024;

async function mergeBooks(files: { base: Buffer; main: Buffer; branch: Buffer }) {
  const [b, m, d] = await Promise.all(
    [files.base, files.main, files.branch].map((file) => xlsxEngine.parse(file)),
  );
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.conflicts).toEqual([]);
  const written = await result.write(files);
  const model = await parseXlsx(written.buffer);
  expect(result.selfCheck(model).residue).toEqual([]);
  return { written, model, cells: model.sheets[0].cells };
}

/** Rows 3 and 4: hidden by the group or the filter. */
const hidden = (r: number) => r === 3 || r === 4;

// 2024-03-04 is 45,355 counted from 1900 and 43,893 from 1904; 2024-03-10 is 45,361 and 43,899
const day = (iso: string) => ({ date: `${iso}T00:00:00.000Z` });

// A1:A5; rows 3 and 4 hidden; C1 = SUBTOTAL(109,…), D1 = SUBTOTAL(9,…), E1 = SUM(…)
const filteredBook = (kind: 'group' | 'filter', a = [1, 2, 3, 4, 5]): Buffer => {
  const visible = a.filter((_, i) => !hidden(i + 1)).reduce((s, n) => s + n, 0);
  const all = a.reduce((s, n) => s + n, 0);
  // a filter leaves its rows out of every SUBTOTAL; a group only out of 101 to 111
  const d = kind === 'filter' ? visible : all;
  const attributes = (r: number) =>
    hidden(r)
      ? kind === 'group'
        ? ' outlineLevel="1" hidden="1"'
        : ' hidden="1"'
      : r === 5 && kind === 'group'
        ? ' collapsed="1"'
        : '';
  const rows = a
    .map(
      (v, i) =>
        `<row r="${i + 1}"${attributes(i + 1)}><c r="A${i + 1}"><v>${v}</v></c>${
          i === 0
            ? `<c r="C1"><f>SUBTOTAL(109,A1:A5)</f><v>${visible}</v></c><c r="D1"><f>SUBTOTAL(9,A1:A5)</f><v>${d}</v></c><c r="E1"><f>SUM(A1:A5)</f><v>${all}</v></c>`
            : ''
        }</row>`,
    )
    .join('');
  const outline =
    kind === 'group' ? '<sheetFormatPr defaultRowHeight="15" outlineLevelRow="1"/>' : '';
  const filter =
    kind === 'filter'
      ? '<autoFilter ref="A1:A5"><filterColumn colId="0"><filters><filter val="1"/><filter val="2"/><filter val="5"/></filters></filterColumn></autoFilter>'
      : '';
  return buildZip(oneSheet(`${outline}<sheetData>${rows}</sheetData>${filter}`));
};

/** C1, D1 and E1 as written: the value, or "marked". */
const outcome = async (out: { buffer: Buffer; notRecalculated?: string[] }) => {
  const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
  const marked = new Set(out.notRecalculated ?? []);
  return ['C', 'D', 'E'].map((column, i) =>
    marked.has(`'S1'!${column}1`) ? 'marked' : cells[`1:${i + 3}`]?.value,
  );
};

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (body: string, properties = '') =>
  `<w:tc>${properties ? `<w:tcPr>${properties}</w:tcPr>` : ''}${body}</w:tc>`;

describe('a merge whose sides count dates from different days (1900 and 1904)', () => {
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><fonts count="1"><font/></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`;
  // A1 a date (as a serial of its system), B1 = A1+1, C1 a number
  const book = (date1904: boolean, serial: number, c: number): Buffer => {
    const parts = oneSheet(
      `<sheetData><row r="1"><c r="A1" s="1"><v>${serial}</v></c><c r="B1" s="1"><f>A1+1</f><v>${serial + 1}</v></c><c r="C1"><v>${c}</v></c></row></sheetData>`,
    );
    const edit = (name: string, change: (xml: string) => string) => {
      for (const part of parts) if (part.name === name) part.content = change(String(part.content));
    };
    edit('xl/workbook.xml', (xml) =>
      xml.replace('<sheets>', `${date1904 ? '<workbookPr date1904="1"/>' : ''}<sheets>`),
    );
    edit('xl/_rels/workbook.xml.rels', (xml) =>
      xml.replace(
        '</Relationships>',
        '<Relationship Id="rS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
      ),
    );
    edit('[Content_Types].xml', (xml) =>
      xml.replace(
        '</Types>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
      ),
    );
    return buildZip([...parts, { name: 'xl/styles.xml', content: STYLES }]);
  };

  it('the draft’s date, from a 1904 file, lands on its calendar day, and what reads it is recomputed', async () => {
    const { cells, written } = await mergeBooks({
      base: book(false, 45_355, 1),
      main: book(false, 45_355, 2),
      branch: book(true, 43_899, 1),
    });
    expect(cells['1:1']?.value).toEqual(day('2024-03-10'));
    expect(cells['1:2']?.value).toEqual(day('2024-03-11'));
    expect(cells['1:3']?.value).toBe(2);
    expect(written.notRecalculated).toBeUndefined();
    // the draft's change of system is not carried, and says so
    expect(written.lost).toEqual([expect.stringMatching(/date system.*Main’s is kept/)]);
  });

  it('into a 1904 Main, the draft’s 1900 date lands on its calendar day', async () => {
    const { cells, model } = await mergeBooks({
      base: book(false, 45_355, 1),
      main: book(true, 43_893, 2),
      branch: book(false, 45_361, 1),
    });
    expect(model.date1904).toBe(true);
    expect(cells['1:1']?.value).toEqual(day('2024-03-10'));
    expect(cells['1:2']?.value).toEqual(day('2024-03-11'));
  });
});

describe('rows hidden by a collapsed group or a filter, under SUBTOTAL', () => {
  it.each([
    // a group: SUBTOTAL(9) and SUM count the hidden rows, and are right; 109 is marked
    ['group', 'A4', '40', ['marked', 51, 51]],
    ['group', 'A2', '20', ['marked', 33, 33]],
    // a filter: both SUBTOTALs leave its rows out, which the engine does not: marked
    ['filter', 'A4', '40', ['marked', 'marked', 51]],
    ['filter', 'A2', '20', ['marked', 'marked', 33]],
  ] as const)('%s: %s typed %s', async (kind, addr, input, expected) => {
    const out = await applyEditsDetailed(filteredBook(kind), [
      { kind: 'set', sheet: 'S1', addr, input },
    ]);
    expect(await outcome(out)).toEqual(expected);
  });

  it.each([
    ['group', ['marked', 87, 87]],
    ['filter', ['marked', 'marked', 87]],
  ] as const)(
    '%s: through a merge, Main changing a row shown and the draft one hidden',
    async (kind, expected) => {
      const { written } = await mergeBooks({
        base: filteredBook(kind),
        main: filteredBook(kind, [1, 2, 3, 4, 50]),
        branch: filteredBook(kind, [1, 2, 30, 4, 5]),
      });
      expect(await outcome(written)).toEqual(expected);
    },
  );
});

describe('Word cells merged, nested and holding tracked changes', () => {
  const SHAPES: Array<[string, (price: string) => string, RegExp]> = [
    [
      'merged across',
      (price) =>
        `<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>${tc(p('Rent and fees'), '<w:gridSpan w:val="2"/>')}${tc(p(price))}</w:tr><w:tr>${tc(p('a'))}${tc(p('b'))}${tc(p('c'))}</w:tr></w:tbl>`,
      /<w:gridSpan w:val="2"\/>/,
    ],
    [
      'merged down',
      (price) =>
        `<w:tbl><w:tr>${tc(p('Rent'), '<w:vMerge w:val="restart"/>')}${tc(p(price))}</w:tr><w:tr>${tc(p(''), '<w:vMerge/>')}${tc(p('Deposit'))}</w:tr></w:tbl>`,
      /<w:vMerge w:val="restart"\/>[\s\S]*<w:vMerge\/>/,
    ],
    [
      'nested',
      (price) =>
        `<w:tbl><w:tr>${tc(p('Item') + `<w:tbl><w:tr>${tc(p('Price'))}${tc(p(price))}</w:tr></w:tbl>` + p(''))}</w:tr></w:tbl>`,
      /<w:tbl>[\s\S]*<w:tbl>/,
    ],
    [
      'a tracked insertion in the cell',
      (price) =>
        `<w:tbl><w:tr>${tc(p('Rent'))}${tc(`<w:p><w:r><w:t xml:space="preserve">${price} </w:t></w:r><w:ins w:id="7" w:author="Ann"><w:r><w:t>monthly</w:t></w:r></w:ins></w:p>`)}</w:tr></w:tbl>`,
      /<w:ins w:id="7" w:author="Ann">/,
    ],
    [
      'a tracked deletion in the cell',
      (price) =>
        `<w:tbl><w:tr>${tc(p('Rent'))}${tc(`<w:p><w:r><w:t xml:space="preserve">${price} </w:t></w:r><w:del w:id="8" w:author="Ann"><w:r><w:delText>yearly</w:delText></w:r></w:del></w:p>`)}</w:tr></w:tbl>`,
      /<w:del w:id="8" w:author="Ann">/,
    ],
  ];

  describe.each(SHAPES)('%s', (_shape, shape, kept) => {
    const doc = (intro: string, price: string) =>
      buildZip(documentParts(p(intro) + shape(price) + p('End')));
    const merge = async (mainPrice: string) => {
      const files = {
        base: doc('Intro', 'EUR 100'),
        main: doc('Intro, reworded by Main', mainPrice),
        branch: doc('Intro', 'EUR 900'),
      };
      const [base, main, branch] = await Promise.all(
        [files.base, files.main, files.branch].map((file) => parseDocx(file)),
      );
      return { files, merged: docxEngine.merge(base, main, branch, {}) };
    };

    it('the draft’s cell and Main’s paragraph both arrive, the table as it was', async () => {
      const { files, merged } = await merge('EUR 100');
      expect(merged.conflicts).toEqual([]);
      const written = await merged.write(files);
      const after = await parseDocx(written.buffer);
      const text = after.blocks.map((block) => block.text).join('\n');
      expect(text).toContain('EUR 900');
      expect(text).toContain('reworded by Main');
      expect(merged.selfCheck(after).residue).toEqual([]);
      expect(written.lost).toBeUndefined();
      const xml = await (
        await JSZip.loadAsync(written.buffer)
      )
        .file('word/document.xml')
        ?.async('string');
      expect(xml).toMatch(kept);
    });

    it('both changing the cell is a conflict', async () => {
      const { merged } = await merge('EUR 500');
      expect(merged.conflicts.map((conflict) => conflict.kind)).toEqual(['paragraph']);
    });
  });
});

describe('a workbook just under the 80 MB unpacked limit, through a merge', () => {
  it('is merged by the patch writer, its 78 MB of media carried', async () => {
    expect(DEFAULT_LIMITS.uncompressedBytes).toBe(80 * MB);
    const media: RawEntry[] = [0, 1, 2].map((i) => ({
      name: `xl/media/big${i}.bin`,
      content: Buffer.alloc(26 * MB, i + 1),
    }));
    const book = (a: number, b: number) =>
      buildZip([
        ...oneSheet(
          `<sheetData><row r="1"><c r="A1"><v>${a}</v></c><c r="B1"><v>${b}</v></c><c r="C1"><f>A1+B1</f><v>${a + b}</v></c></row></sheetData>`,
        ),
        ...media,
      ]);
    const { written, cells } = await mergeBooks({
      base: book(1, 2),
      main: book(5, 2),
      branch: book(1, 7),
    });
    expect(written.writer).toBe('patch');
    expect(cells['1:3']?.value).toBe(12);
    const zip = await JSZip.loadAsync(written.buffer);
    expect((await zip.file('xl/media/big2.bin')?.async('nodebuffer'))?.length).toBe(26 * MB);
  });
});
