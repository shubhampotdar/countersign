/**
 * The model's text is what Word shows once every tracked change is accepted
 * (fourth review, check c and item 2). An accept-all reader written apart
 * from the engine (builders/accept-all.ts) is held against the model for the
 * real documents and for generated tracked changes, including deletions that
 * cross paragraph breaks and table cells; and a merge or redline of such a
 * document keeps the text, in order.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { must } from '../helpers';
import { acceptAllBlocks } from './builders/accept-all';
import { rejectAll } from './builders/revisions';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';
import { isKind } from '../../src/engine/common/file-kinds';

const REAL = join(__dirname, '../fixtures/real/docx');
const D = 'w:id="1" w:author="Ann" w:date="2026-01-01T00:00:00Z"';
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const gone = (text: string, kind = 'w:del'): string =>
  `<${kind} ${D}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></${kind}>`;
const added = (text: string, kind = 'w:ins'): string => `<${kind} ${D}>${t(text)}</${kind}>`;
const p = (...runs: string[]): string => `<w:p>${runs.join('')}</w:p>`;
/** a paragraph whose mark is deleted (or moved away, or inserted) */
const pMark = (kind: string, ...runs: string[]): string =>
  `<w:p><w:pPr><w:rPr><${kind} ${D}/></w:rPr></w:pPr>${runs.join('')}</w:p>`;
const cell = (...paragraphs: string[]): string => `<w:tc>${paragraphs.join('')}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join('')}</w:tr>`;
const deletedRow = (...cells: string[]): string =>
  `<w:tr><w:trPr><w:del ${D}/></w:trPr>${cells.join('')}</w:tr>`;
const table = (...rows: string[]): string => `<w:tbl>${rows.join('')}</w:tbl>`;
const docx = (body: string): Buffer => buildZip(documentParts(body));

async function documentXml(file: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(file);
  return must(await zip.file('word/document.xml')?.async('string'), 'document part');
}

async function modelText(file: Buffer): Promise<string[]> {
  return (await parseDocx(file)).blocks.map((block) => block.text);
}

const CASES: Array<[string, string, string[]]> = [
  [
    'a deletion from one paragraph into the next',
    pMark('w:del', t('2. Rent: the Tenant pays '), gone('1,000 euros each month.')) +
      p(gone('3. Late fees: '), t('on the first day.')),
    ['2. Rent: the Tenant pays on the first day.'],
  ],
  [
    'a deletion across three paragraphs',
    pMark('w:del', t('Alpha '), gone('one')) +
      pMark('w:del', gone('Beta, all of it')) +
      p(gone('Gamma '), t('omega')),
    ['Alpha omega'],
  ],
  [
    'a move away across a paragraph break',
    pMark('w:moveFrom', t('Kept '), gone('moved', 'w:moveFrom')) + p(t('and joined')),
    ['Kept and joined'],
  ],
  [
    'an inserted paragraph mark, which splits a paragraph',
    pMark('w:ins', t('First half'), added(' new')) + p(added('Second', 'w:moveTo'), t(' half')),
    ['First half new', 'Second half'],
  ],
  [
    'a deleted mark before a table, which cannot join it',
    p(t('Before')) +
      pMark('w:del', t('Stays')) +
      table(row(cell(p(t('a'))), cell(p(t('b'))))) +
      p(t('After')),
    ['Before', 'Stays', 'a | b', 'After'],
  ],
  [
    'paragraphs joined inside a table cell',
    table(
      row(
        cell(pMark('w:del', t('one '), gone('x')), p(gone('y'), t('two')), p(t('three'))),
        cell(p(t('b')), pMark('w:del', t('last stays'))),
      ),
    ),
    ['one two\nthree | b\nlast stays'],
  ],
  [
    'a deleted row, and a table whose rows are all deleted',
    table(row(cell(p(t('kept')))), deletedRow(cell(p(gone('gone'))))) +
      pMark('w:del', t('Joins ')) +
      table(deletedRow(cell(p(gone('all gone'))))) +
      p(t('over the deleted table')),
    ['kept', 'Joins over the deleted table'],
  ],
  [
    'a deletion at the end of the document',
    p(t('Body')) + pMark('w:del', t('Last'), gone(' words')),
    ['Body', 'Last'],
  ],
  [
    'a table cell whose deletion is tracked (w:cellDel): gone, as Word shows it accepted (fifth review, a04)',
    p(t('Before')) +
      table(
        row(
          cell(p(t('a'))),
          `<w:tc><w:tcPr><w:cellDel ${D}/></w:tcPr>${p(t('DELETED CELL'))}</w:tc>`,
          cell(p(t('c'))),
        ),
      ) +
      p(t('After')),
    ['Before', 'a | c', 'After'],
  ],
];

describe('the independent accept-all reader and the model', () => {
  it.each(CASES)('agree on %s', async (_, body, expected) => {
    const file = docx(body);
    expect(acceptAllBlocks(await documentXml(file))).toEqual(expected);
    expect(await modelText(file)).toEqual(expected);
  });

  it.each(readdirSync(REAL).filter((name) => isKind(name, 'docx')))(
    'agree on the real document %s',
    async (name) => {
      const file = readFileSync(join(REAL, name));
      expect(await modelText(file)).toEqual(acceptAllBlocks(await documentXml(file)));
    },
  );
});

describe('a deletion across a paragraph break, merged and redlined', () => {
  const plain =
    p(t('2. Rent: the Tenant pays 1,000 euros each month.')) +
    p(t('3. Late fees: on the first day.'));
  const tracked = CASES[0][1];
  const base = docx(p(t('1. Parties.')) + plain + p(t('4. Term.')));
  const main = docx(p(t('1. Parties and witnesses.')) + plain + p(t('4. Term.')));
  const draft = docx(p(t('1. Parties.')) + tracked + p(t('4. Term.')));
  const expected = [
    '1. Parties and witnesses.',
    '2. Rent: the Tenant pays on the first day.',
    '4. Term.',
  ];

  it.each([
    ['the draft', { base, main, branch: draft }],
    ['Main', { base, main: draft, branch: main }],
  ])('tracked in %s: the merge keeps its text, in order', async (_, files) => {
    const [b, m, d] = await Promise.all(
      [files.base, files.main, files.branch].map((f) => parseDocx(f)),
    );
    const merged = docxEngine.merge(b, m, d, {});
    const out = await merged.write(files);
    expect(acceptAllBlocks(await documentXml(out.buffer))).toEqual(expected);
    expect(await modelText(out.buffer)).toEqual(expected);
    expect(merged.selfCheck(await parseDocx(out.buffer)).ok).toBe(true);
  });

  it('a redline to it accepts to it and rejects to the starting point', async () => {
    const out = await redlineDocx(main, draft, 'Test', new Date('2026-12-10T00:00:00Z'));
    expect(acceptAllBlocks(await documentXml(out))).toEqual(await modelText(draft));
    expect(await modelText(await rejectAll(out))).toEqual(await modelText(main));
  });
});
