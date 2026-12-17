/**
 * What the web's cards need from a document merge (the fourteenth web look):
 * a table's merged cells, so each draws under its own columns, and for two
 * moves of one paragraph to different places, where each place is, by the
 * paragraphs around it.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, props = '') =>
  `<w:tc>${props ? `<w:tcPr>${props}</w:tcPr>` : ''}${p(text)}</w:tc>`;
const docx = (body: string) => buildZip(documentParts(body));

describe('a table’s merged cells', () => {
  it('gives each visible cell the columns and rows it covers; a continuing cell has row 0', async () => {
    const table =
      '<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>' +
      `<w:tr>${cell('Title', '<w:gridSpan w:val="2"/>')}${cell('Side', '<w:vMerge w:val="restart"/>')}</w:tr>` +
      `<w:tr>${cell('a')}${cell('b')}${cell('', '<w:vMerge/>')}</w:tr>` +
      `<w:tr>${cell('c')}${cell('d')}${cell('', '<w:vMerge/>')}</w:tr>` +
      `<w:tr>${cell('e')}${cell('f')}${cell('g')}</w:tr>` +
      '</w:tbl>';
    const { blocks } = await parseDocx(docx(table));
    expect(blocks[0].kind).toBe('table');
    expect(blocks[0].spans).toEqual([
      [
        { col: 2, row: 1 },
        { col: 1, row: 3 },
      ],
      [
        { col: 1, row: 1 },
        { col: 1, row: 1 },
        { col: 1, row: 0 },
      ],
      [
        { col: 1, row: 1 },
        { col: 1, row: 1 },
        { col: 1, row: 0 },
      ],
      [
        { col: 1, row: 1 },
        { col: 1, row: 1 },
        { col: 1, row: 1 },
      ],
    ]);
    expect(blocks[0].rows?.map((row) => row.length)).toEqual([2, 3, 3, 3]);
  });

  it('a table with no merged cell has no spans', async () => {
    const { blocks } = await parseDocx(
      docx(
        `<w:tbl><w:tr>${cell('a')}${cell('b')}</w:tr><w:tr>${cell('c')}${cell('d')}</w:tr></w:tbl>`,
      ),
    );
    expect(blocks[0].spans).toBeUndefined();
  });
});

describe('two moves of one paragraph to different places', () => {
  const CLAUSES = [
    '1. Parties. This agreement is between the landlord and the tenant named below.',
    '2. Term. The lease runs for five years from the start date written in schedule one.',
    '3. Rent. The tenant pays the rent monthly in advance on the first working day.',
    '4. Repairs. The landlord keeps the structure and the roof in good repair throughout.',
    '5. Insurance. The landlord insures the building against the usual risks each year.',
    '6. Notices. Notices are given in writing to the addresses written in schedule two.',
  ];
  const doc = (order: number[]) => docx(order.map((i) => p(CLAUSES[i])).join(''));

  it('each option says where its place is, by the paragraphs before and after it', async () => {
    const [b, m, d] = await Promise.all(
      [doc([0, 1, 2, 3, 4, 5]), doc([0, 2, 3, 1, 4, 5]), doc([0, 2, 3, 4, 5, 1])].map((file) =>
        docxEngine.parse(file),
      ),
    );
    const { conflicts } = docxEngine.merge(b, m, d, {});
    const move = conflicts.find((conflict) => conflict.id.startsWith('paramove|'));
    expect(move).toBeDefined();
    const places = (move?.options ?? []).map(
      (option) => (option as { place?: { after?: string; before?: string } }).place,
    );
    expect(places[0]?.after).toMatch(/^4\. Repairs/);
    expect(places[0]?.before).toMatch(/^5\. Insurance/);
    expect(places[1]?.after).toMatch(/^6\. Notices/);
    expect(places[1]?.before).toBeUndefined();
    for (const place of places) expect((place?.after ?? '').length).toBeLessThanOrEqual(80);
  });
});
